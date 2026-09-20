import json
import tkinter as tk
from tkinter import ttk, messagebox
from pathlib import Path
from datetime import datetime

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "bot_time.json"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"


def load_data():
    # 1. Створюємо шаблон з усіма актуальними полями програми
    # Сюди ви можете сміливо додавати будь-які нові змінні в майбутньому!
    default_structure = {
        "current_session": None, 
        "sessions": [],
        "total_tasks_completed": 0,  # Приклад: нове поле
        "project_name": "My Bot"      # Приклад: ще одне нове поле
    }

    if not DATA_FILE.exists():
        return default_structure

    try:
        with DATA_FILE.open("r", encoding="utf-8") as file:
            existing_data = json.load(file)
            
            # Якщо файл пустий або пошкоджений
            if not isinstance(existing_data, dict):
                return default_structure
            
            # 2. Магія: додаємо нові поля, яких немає в старому JSON
            for key, default_value in default_structure.items():
                existing_data.setdefault(key, default_value)
                
            return existing_data
            
    except (json.JSONDecodeError, OSError):
        return default_structure



def save_data(data):
    try:
        with DATA_FILE.open("w", encoding="utf-8") as file:
            json.dump(data, file, ensure_ascii=False, indent=2)
    except PermissionError:
        messagebox.showerror(
            "Помилка доступу", 
            f"Немає прав на запис у файл {DATA_FILE.name}.\nПеревірте права папки або запустіть від Адміністратора."
        )


def parse_time(value):
    return datetime.strptime(value, DATE_FORMAT)


def format_duration(seconds):
    seconds = max(0, int(seconds))
    hours, remainder = divmod(seconds, 3600)
    minutes, seconds = divmod(remainder, 60)
    return f"{hours:02d}:{minutes:02d}:{seconds:02d}"


def get_total_seconds(data):
    total = sum(session["duration_seconds"] for session in data["sessions"])

    if data["current_session"] is not None:
        started = parse_time(data["current_session"]["started_at"])
        total += (datetime.now() - started).total_seconds()

    return total


def get_today_seconds(data):
    today = datetime.now().date()
    total = 0

    for session in data["sessions"]:
        if parse_time(session["started_at"]).date() == today:
            total += session["duration_seconds"]

    if data["current_session"] is not None:
        started = parse_time(data["current_session"]["started_at"])
        if started.date() == today:
            total += (datetime.now() - started).total_seconds()

    return total


class BotTracker:
    def __init__(self, root):
        self.root = root
        self.root.title("Bot Time Tracker")
        self.root.geometry("700x560")
        self.root.minsize(620, 500)

        self.data = load_data()

        self.setup_style()
        self.build_ui()
        self.refresh_history()
        self.update_timer()

        self.root.protocol("WM_DELETE_WINDOW", self.on_close)

    def setup_style(self):
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"))
        style.configure("Timer.TLabel", font=("Segoe UI", 38, "bold"))
        style.configure("Stat.TLabel", font=("Segoe UI", 16, "bold"))
        style.configure("Small.TLabel", font=("Segoe UI", 10))

    def build_ui(self):
        main = ttk.Frame(self.root, padding=25)
        main.pack(fill="both", expand=True)

        ttk.Label(
            main,
            text="🤖 Bot Time Tracker",
            style="Title.TLabel"
        ).pack(pady=(0, 5))

        ttk.Label(
            main,
            text="Облік часу розробки Telegram-бота",
            style="Small.TLabel"
        ).pack(pady=(0, 20))

        timer_frame = ttk.Frame(main)
        timer_frame.pack(fill="x", pady=5)

        self.timer_label = ttk.Label(
            timer_frame,
            text="00:00:00",
            style="Timer.TLabel",
            anchor="center"
        )
        self.timer_label.pack()

        self.status_label = ttk.Label(
            timer_frame,
            text="● Сесію не запущено",
            style="Small.TLabel",
            anchor="center"
        )
        self.status_label.pack(pady=(0, 15))

        buttons = ttk.Frame(main)
        buttons.pack(pady=5)

        self.start_button = ttk.Button(
            buttons,
            text="▶ Почати",
            command=self.start_session,
            width=18
        )
        self.start_button.grid(row=0, column=0, padx=5)

        self.stop_button = ttk.Button(
            buttons,
            text="■ Завершити",
            command=self.stop_session,
            width=18
        )
        self.stop_button.grid(row=0, column=1, padx=5)

        self.update_buttons()

        stats = ttk.Frame(main)
        stats.pack(fill="x", pady=25)

        today_box = ttk.LabelFrame(stats, text="Сьогодні", padding=15)
        today_box.pack(side="left", fill="both", expand=True, padx=(0, 8))

        self.today_label = ttk.Label(
            today_box,
            text="00:00:00",
            style="Stat.TLabel",
            anchor="center"
        )
        self.today_label.pack()

        total_box = ttk.LabelFrame(stats, text="За весь час", padding=15)
        total_box.pack(side="left", fill="both", expand=True, padx=(8, 0))

        self.total_label = ttk.Label(
            total_box,
            text="00:00:00",
            style="Stat.TLabel",
            anchor="center"
        )
        self.total_label.pack()

        history_frame = ttk.LabelFrame(main, text="Останні сесії", padding=10)
        history_frame.pack(fill="both", expand=True)

        columns = ("date", "start", "end", "duration")
        self.history = ttk.Treeview(
            history_frame,
            columns=columns,
            show="headings",
            height=7
        )

        self.history.heading("date", text="Дата")
        self.history.heading("start", text="Початок")
        self.history.heading("end", text="Кінець")
        self.history.heading("duration", text="Тривалість")

        self.history.column("date", width=100, anchor="center")
        self.history.column("start", width=100, anchor="center")
        self.history.column("end", width=100, anchor="center")
        self.history.column("duration", width=120, anchor="center")

        scrollbar = ttk.Scrollbar(
            history_frame,
            orient="vertical",
            command=self.history.yview
        )
        self.history.configure(yscrollcommand=scrollbar.set)

        self.history.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def start_session(self):
        if self.data["current_session"] is not None:
            messagebox.showinfo("Інформація", "Сесія вже запущена.")
            return

        started_at = datetime.now().strftime(DATE_FORMAT)

        self.data["current_session"] = {
            "started_at": started_at
        }

        save_data(self.data)
        self.update_buttons()

    def stop_session(self):
        current = self.data["current_session"]

        if current is None:
            messagebox.showinfo("Інформація", "Активної сесії немає.")
            return

        started = parse_time(current["started_at"])
        ended = datetime.now()
        duration = int((ended - started).total_seconds())

        session = {
            "started_at": current["started_at"],
            "ended_at": ended.strftime(DATE_FORMAT),
            "duration_seconds": duration
        }

        self.data["sessions"].append(session)
        self.data["current_session"] = None

        save_data(self.data)

        self.refresh_history()
        self.update_buttons()

        messagebox.showinfo(
            "Сесію завершено",
            f"Тривалість: {format_duration(duration)}"
        )

    def update_buttons(self):
        active = self.data["current_session"] is not None

        if active:
            self.start_button.config(state="disabled")
            self.stop_button.config(state="normal")

            started = self.data["current_session"]["started_at"]
            self.status_label.config(
                text=f"● Робота триває з {started}"
            )
        else:
            self.start_button.config(state="normal")
            self.stop_button.config(state="disabled")
            self.status_label.config(text="● Сесію не запущено")

    def refresh_history(self):
        for item in self.history.get_children():
            self.history.delete(item)

        sessions = self.data["sessions"][-20:]
        sessions.reverse()

        for session in sessions:
            started = parse_time(session["started_at"])
            ended = parse_time(session["ended_at"])

            self.history.insert(
                "",
                "end",
                values=(
                    started.strftime("%d.%m.%Y"),
                    started.strftime("%H:%M:%S"),
                    ended.strftime("%H:%M:%S"),
                    format_duration(session["duration_seconds"])
                )
            )

    def update_timer(self):
        current = self.data["current_session"]
        
        if current is not None:
            started = parse_time(current["started_at"])
            elapsed = (datetime.now() - started).total_seconds()
            self.timer_label.config(text=format_duration(elapsed))
        else:
            self.timer_label.config(text="00:00:00")
            
        today_sec = get_today_seconds(self.data)
        total_sec = get_total_seconds(self.data)
        
        self.today_label.config(text=format_duration(today_sec))
        self.total_label.config(text=format_duration(total_sec))
        
        self.root.after(1000, self.update_timer)

    def on_close(self):
        save_data(self.data)
        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    app = BotTracker(root)
    root.mainloop()
