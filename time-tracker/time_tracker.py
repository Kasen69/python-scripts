"""Tkinter desktop GUI for tracking work sessions with local JSON persistence."""

from __future__ import annotations

import tkinter as tk
from datetime import datetime
from tkinter import messagebox, ttk

from storage import (
    DATA_FILE,
    DATE_FORMAT,
    CompletedSession,
    TrackerData,
    calculate_elapsed_seconds,
    format_duration,
    get_today_seconds,
    get_total_seconds,
    load_data,
    parse_timestamp,
    save_data,
)

TIMER_REFRESH_MS = 1000
MAX_HISTORY_ROWS = 20


class TimeTrackerApp:
    """Desktop session time tracker displaying live timers and session history."""

    def __init__(self, root: tk.Tk) -> None:
        """Initialize the tracker window, load saved state, and start timer updates."""
        self.root = root
        self.root.title("Time Tracker")
        self.root.geometry("700x560")
        self.root.minsize(620, 500)

        self.data: TrackerData = load_data()
        self._timer_job: str | None = None

        self._setup_style()
        self._build_ui()
        self._refresh_history()
        self._update_timer()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)

    def _setup_style(self) -> None:
        """Configure ttk theme and typography styles."""
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass

        style.configure("Title.TLabel", font=("Segoe UI", 22, "bold"))
        style.configure("Timer.TLabel", font=("Segoe UI", 38, "bold"))
        style.configure("Stat.TLabel", font=("Segoe UI", 16, "bold"))
        style.configure("Small.TLabel", font=("Segoe UI", 10))

    def _build_ui(self) -> None:
        """Create and lay out all UI widgets."""
        main = ttk.Frame(self.root, padding=25)
        main.pack(fill="both", expand=True)

        ttk.Label(
            main,
            text="Time Tracker",
            style="Title.TLabel",
        ).pack(pady=(0, 5))

        ttk.Label(
            main,
            text="Track work sessions and cumulative project time",
            style="Small.TLabel",
        ).pack(pady=(0, 20))

        timer_frame = ttk.Frame(main)
        timer_frame.pack(fill="x", pady=5)

        self.timer_label = ttk.Label(
            timer_frame,
            text="00:00:00",
            style="Timer.TLabel",
            anchor="center",
        )
        self.timer_label.pack()

        self.status_label = ttk.Label(
            timer_frame,
            text="● No active session",
            style="Small.TLabel",
            anchor="center",
        )
        self.status_label.pack(pady=(0, 15))

        buttons = ttk.Frame(main)
        buttons.pack(pady=5)

        self.start_button = ttk.Button(
            buttons,
            text="▶ Start",
            command=self._start_session,
            width=18,
        )
        self.start_button.grid(row=0, column=0, padx=5)

        self.stop_button = ttk.Button(
            buttons,
            text="■ Stop",
            command=self._stop_session,
            width=18,
        )
        self.stop_button.grid(row=0, column=1, padx=5)

        self._update_controls()

        stats = ttk.Frame(main)
        stats.pack(fill="x", pady=25)

        today_box = ttk.LabelFrame(stats, text="Today", padding=15)
        today_box.pack(side="left", fill="both", expand=True, padx=(0, 8))

        self.today_label = ttk.Label(
            today_box,
            text="00:00:00",
            style="Stat.TLabel",
            anchor="center",
        )
        self.today_label.pack()

        total_box = ttk.LabelFrame(stats, text="All Time", padding=15)
        total_box.pack(side="left", fill="both", expand=True, padx=(8, 0))

        self.total_label = ttk.Label(
            total_box,
            text="00:00:00",
            style="Stat.TLabel",
            anchor="center",
        )
        self.total_label.pack()

        history_frame = ttk.LabelFrame(main, text="Recent Sessions", padding=10)
        history_frame.pack(fill="both", expand=True)

        columns = ("date", "start", "end", "duration")
        self.history = ttk.Treeview(
            history_frame,
            columns=columns,
            show="headings",
            height=7,
        )

        self.history.heading("date", text="Date")
        self.history.heading("start", text="Start")
        self.history.heading("end", text="End")
        self.history.heading("duration", text="Duration")

        self.history.column("date", width=100, anchor="center")
        self.history.column("start", width=100, anchor="center")
        self.history.column("end", width=100, anchor="center")
        self.history.column("duration", width=120, anchor="center")

        scrollbar = ttk.Scrollbar(
            history_frame,
            orient="vertical",
            command=self.history.yview,
        )
        self.history.configure(yscrollcommand=scrollbar.set)

        self.history.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

    def _save_or_alert(self) -> bool:
        """Persist tracker state to disk and display an error dialog on failure."""
        try:
            save_data(self.data)
            return True
        except OSError as error:
            messagebox.showerror(
                "Save Error",
                f"Could not write to {DATA_FILE.name}.\n"
                f"Check folder permissions and try again.\n\n{error}",
            )
            return False

    def _start_session(self) -> None:
        """Begin a new active tracking session."""
        if self.data["current_session"] is not None:
            messagebox.showinfo("Info", "A session is already running.")
            return

        self.data["current_session"] = {
            "started_at": datetime.now().strftime(DATE_FORMAT),
        }
        self._save_or_alert()
        self._update_controls()

    def _stop_session(self) -> None:
        """End the active session, log its duration, and refresh the history table."""
        current = self.data["current_session"]
        if current is None:
            messagebox.showinfo("Info", "There is no active session.")
            return

        ended = datetime.now()
        duration = calculate_elapsed_seconds(current["started_at"], ended)

        session: CompletedSession = {
            "started_at": current["started_at"],
            "ended_at": ended.strftime(DATE_FORMAT),
            "duration_seconds": duration,
        }

        self.data["sessions"].append(session)
        self.data["current_session"] = None

        self._save_or_alert()
        self._refresh_history()
        self._update_controls()

        messagebox.showinfo(
            "Session Completed",
            f"Duration: {format_duration(duration)}",
        )

    def _update_controls(self) -> None:
        """Sync Start/Stop button states and the status text with session state."""
        current = self.data["current_session"]
        if current is not None:
            self.start_button.configure(state="disabled")
            self.stop_button.configure(state="normal")
            self.status_label.configure(
                text=f"● Session running since {current['started_at']}"
            )
        else:
            self.start_button.configure(state="normal")
            self.stop_button.configure(state="disabled")
            self.status_label.configure(text="● No active session")

    def _refresh_history(self) -> None:
        """Populate the history table with the most recent completed sessions."""
        for item_id in self.history.get_children():
            self.history.delete(item_id)

        recent_sessions = list(reversed(self.data["sessions"][-MAX_HISTORY_ROWS:]))

        for session in recent_sessions:
            started = parse_timestamp(session["started_at"])
            ended = parse_timestamp(session["ended_at"])
            self.history.insert(
                "",
                "end",
                values=(
                    started.strftime("%Y-%m-%d"),
                    started.strftime("%H:%M:%S"),
                    ended.strftime("%H:%M:%S"),
                    format_duration(session["duration_seconds"]),
                ),
            )

    def _update_timer(self) -> None:
        """Refresh the live timer and summary statistics every second."""
        now = datetime.now()
        current = self.data["current_session"]

        if current is not None:
            elapsed = calculate_elapsed_seconds(current["started_at"], now)
            self.timer_label.configure(text=format_duration(elapsed))
        else:
            self.timer_label.configure(text="00:00:00")

        self.today_label.configure(text=format_duration(get_today_seconds(self.data, now)))
        self.total_label.configure(text=format_duration(get_total_seconds(self.data, now)))

        self._timer_job = self.root.after(TIMER_REFRESH_MS, self._update_timer)

    def _on_close(self) -> None:
        """Cancel pending UI callbacks, save state, and close the window."""
        if self._timer_job is not None:
            self.root.after_cancel(self._timer_job)
            self._timer_job = None

        self._save_or_alert()
        self.root.destroy()


def main() -> None:
    """Launch the Time Tracker application."""
    root = tk.Tk()
    TimeTrackerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
