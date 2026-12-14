import os
import queue
import threading
import time
from pathlib import Path

import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText


def normalize(text):
    return (
        text.replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\v", "\n")
        .replace("\u00a0", " ")
        .replace("\u202f", " ")
    )


def find_word_fragment(story, start, text):
    """Пошук через Word із перевіркою меж результату."""
    if not text or start >= story.End:
        return None

    fragment = story.Duplicate
    fragment.SetRange(start, story.End)

    search = fragment.Find
    search.ClearFormatting()
    search.Text = text.replace("^", "^^")
    search.Forward = True
    search.Wrap = 0
    search.Format = False
    search.MatchCase = True
    search.MatchWholeWord = False
    search.MatchWildcards = False
    search.MatchSoundsLike = False
    search.MatchAllWordForms = False

    if not search.Execute():
        return None

    if (
        fragment.Start < start
        or fragment.End <= fragment.Start
        or fragment.End > story.End
    ):
        return None

    return fragment.Duplicate


def replace_in_story(story, old, new):
    """
    Word знаходить початок і кінець блоку.
    Заміна виконується лише після перевірки всього тексту.
    """
    def clean(text):
        return (
            text.replace("\r\n", "\n")
            .replace("\r", "\n")
            .replace("\v", "\n")
            .replace("\u00a0", " ")
            .replace("\u202f", " ")
        )

    target = clean(old)

    if not target.strip():
        return 0

    # Для пошуку беремо фрагменти першого та останнього рядків.
    lines = target.split("\n")

    if not lines[0] or not lines[-1]:
        raise RuntimeError(
            "Прибери порожні рядки на початку "
            "та в кінці тексту для пошуку."
        )

    prefix = lines[0][:100]
    suffix = lines[-1][-100:]

    replacement = new.replace("\r\n", "\n").replace("\r", "\n")
    replacement = replacement.replace("\n", "\r")

    cursor = story.Start
    matches = []
    attempts = 0
    deadline = time.monotonic() + 30

    while cursor < story.End:
        attempts += 1
        if time.monotonic() > deadline:
            raise RuntimeError("Пошук перевищив 30 секунд. Зміни не збережено.")

        if attempts > 1000:
            raise RuntimeError(
                "Перевищено ліміт пошуку в документі. "
                "Зміни не збережено."
            )

        first = find_word_fragment(story, cursor, prefix)

        if first is None:
            break

        # На наступній ітерації обов'язково рухаємося вперед.
        next_cursor = first.End

        # Короткий блок може повністю збігатися з першим фрагментом.
        if clean(first.Text or "") == target:
            matches.append(first.Duplicate)
            if next_cursor <= cursor:
                raise RuntimeError("Пошук не рухається вперед. Зміни не збережено.")
            cursor = next_cursor
            continue

        end_cursor = first.Start

        # Перевіряємо кінцеві фрагменти після знайденого початку.
        for _ in range(100):
            if time.monotonic() > deadline:
                raise RuntimeError("Пошук перевищив 30 секунд. Зміни не збережено.")
            last = find_word_fragment(story, end_cursor, suffix)

            if last is None:
                break

            candidate = story.Duplicate
            candidate.SetRange(first.Start, last.End)
            actual = clean(candidate.Text or "")

            if actual == target:
                matches.append(candidate.Duplicate)
                next_cursor = last.End
                break

            # Далі блок уже може бути тільки довшим.
            if len(actual) > len(target):
                break

            end_cursor = last.End

        if next_cursor <= cursor:
            raise RuntimeError(
                "Пошук перестав рухатися вперед. "
                "Документ не буде збережено."
            )

        cursor = next_cursor

    # Змінюємо з кінця, щоб не зміщувати попередні збіги.
    for fragment in reversed(matches):
        if clean(fragment.Text or "") != target:
            raise RuntimeError(
                "Текст перед заміною не відповідає шуканому. "
                "Зміни не збережено."
            )

        fragment.Text = replacement

        if clean(fragment.Text or "") != clean(replacement):
            raise RuntimeError(
                "Не вдалося перевірити результат заміни. "
                "Зміни не збережено."
            )

    return len(matches)


def process_document(word, path, old, new, events):
    document = None

    try:
        events.put(("log", "  Відкриття документа..."))
        document = word.Documents.Open(
            str(path.resolve()),
            ReadOnly=False,
            AddToRecentFiles=False,
        )

        events.put(("log", "  Документ відкрито. Перевірка доступу..."))

        if document.ReadOnly:
            raise RuntimeError(
                "Файл відкрито лише для читання. "
                "Закрий його у Word та перевір права доступу."
            )

        if document.ProtectionType != -1:
            raise RuntimeError("Документ захищено від редагування.")

        if document.Revisions.Count:
            raise RuntimeError(
                "У документі є невирішені виправлення Word. "
                "Спочатку переглянь і прийми або відхили їх."
            )

        tracking = document.TrackRevisions
        count = 0

        try:
            document.TrackRevisions = False

            events.put(("log", "  Пошук тексту..."))
            sections = 0
            for first_story in document.StoryRanges:
                story = first_story

                while story is not None:
                    sections += 1
                    if sections > 1000:
                        raise RuntimeError("Забагато текстових областей. Зміни не збережено.")
                    count += replace_in_story(story, old, new)
                    story = story.NextStoryRange

        finally:
            document.TrackRevisions = tracking

        if count:
            events.put(("log", "  Збереження документа..."))
            document.Save()

        return count

    finally:
        if document is not None:
            # У разі помилки незбережені зміни відкидаються.
            document.Close(SaveChanges=False)


def worker(folder, old, new, recursive, events):
    word = None
    pythoncom = None
    initialized = False

    try:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        initialized = True

        iterator = folder.rglob("*") if recursive else folder.iterdir()

        files = sorted(
            path
            for path in iterator
            if path.is_file()
            and path.suffix.lower() in {".doc", ".docx"}
            and not path.name.startswith("~$")
        )

        if not files:
            events.put((
                "error",
                "У вибраній папці немає файлів .doc або .docx."
            ))
            return

        events.put(("log", f"Знайдено файлів: {len(files)}"))
        events.put(("log", f"Папка: {folder}"))
        events.put(("log", "Запуск Microsoft Word...\n"))

        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = True
        word.DisplayAlerts = 0
        word.AutomationSecurity = 3

        changed = 0
        total_replacements = 0
        not_found = []
        errors = []

        for index, source in enumerate(files, start=1):
            relative = str(source.relative_to(folder))

            events.put((
                "log",
                f"[{index}/{len(files)}] {relative}"
            ))

            try:
                count = process_document(word, source, old, new, events)

                if count:
                    changed += 1
                    total_replacements += count
                    events.put((
                        "log",
                        f"  ЗБЕРЕЖЕНО. Замін: {count}"
                    ))
                else:
                    not_found.append(relative)
                    events.put((
                        "log",
                        "  Блок не знайдено. Файл не змінено."
                    ))

            except Exception as error:
                errors.append((relative, str(error)))
                events.put(("log", f"  ПОМИЛКА: {error}"))

            events.put(("progress", (index, len(files))))

        if not_found:
            events.put((
                "log",
                "\nФАЙЛИ, ДЕ ТЕКСТ НЕ ЗНАЙДЕНО:\n"
                + "\n".join(not_found)
            ))

        if errors:
            events.put((
                "log",
                "\nФАЙЛИ З ПОМИЛКАМИ:\n"
                + "\n".join(
                    f"{name}: {error}"
                    for name, error in errors
                )
            ))

        summary = (
            f"Знайдено файлів: {len(files)}\n"
            f"Змінено: {changed}\n"
            f"Без збігів: {len(not_found)}\n"
            f"Помилок: {len(errors)}\n"
            f"Усього замін: {total_replacements}"
        )

        events.put(("done", (folder, summary)))

    except ImportError:
        events.put((
            "error",
            "Не встановлено pywin32.\n\n"
            "Виконай у PowerShell:\n"
            "python -m pip install pywin32"
        ))

    except Exception as error:
        events.put((
            "error",
            "Обробку не завершено.\n"
            "Для роботи потрібен Microsoft Word.\n\n"
            f"{error}"
        ))

    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass

        if initialized:
            pythoncom.CoUninitialize()

        events.put(("finished", None))


class App:
    def __init__(self, root):
        self.root = root
        self.events = queue.Queue()
        self.running = False
        self.result_folder = None

        root.title("Заміна тексту в Word")
        root.geometry("950x800")
        root.minsize(700, 650)

        frame = ttk.Frame(root, padding=16)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)

        for row in (4, 6, 10):
            frame.rowconfigure(row, weight=1)

        ttk.Label(
            frame,
            text="Заміна тексту в DOC / DOCX",
            font=("Segoe UI", 15, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))

        folder_row = ttk.Frame(frame)
        folder_row.grid(row=1, column=0, sticky="ew")
        folder_row.columnconfigure(0, weight=1)

        self.folder = tk.StringVar()

        ttk.Entry(
            folder_row,
            textvariable=self.folder,
        ).grid(row=0, column=0, sticky="ew", padx=(0, 8))

        ttk.Button(
            folder_row,
            text="Обрати папку",
            command=self.choose_folder,
        ).grid(row=0, column=1)

        # За замовчуванням лише вибрана папка.
        self.recursive = tk.BooleanVar(value=False)

        ttk.Checkbutton(
            frame,
            text="Також обробляти підпапки",
            variable=self.recursive,
        ).grid(row=2, column=0, sticky="w", pady=(6, 10))

        ttk.Label(
            frame,
            text="Текст, який знайти:",
        ).grid(row=3, column=0, sticky="w")

        self.old_text = ScrolledText(
            frame,
            height=7,
            wrap="word",
            font=("Segoe UI", 11),
            undo=True,
        )
        self.old_text.grid(
            row=4, column=0, sticky="nsew", pady=(4, 10)
        )

        ttk.Label(
            frame,
            text="Замінити на:",
        ).grid(row=5, column=0, sticky="w")

        self.new_text = ScrolledText(
            frame,
            height=7,
            wrap="word",
            font=("Segoe UI", 11),
            undo=True,
        )
        self.new_text.grid(
            row=6, column=0, sticky="nsew", pady=(4, 10)
        )

        buttons = ttk.Frame(frame)
        buttons.grid(row=7, column=0, sticky="ew")

        self.start_button = ttk.Button(
            buttons,
            text="Замінити в усіх документах",
            command=self.start,
        )
        self.start_button.pack(side="left")

        self.open_button = ttk.Button(
            buttons,
            text="Відкрити папку",
            command=self.open_folder,
            state="disabled",
        )
        self.open_button.pack(side="left", padx=8)

        ttk.Button(
            buttons,
            text="Копіювати журнал",
            command=self.copy_log,
        ).pack(side="left")

        self.progress = ttk.Progressbar(
            frame,
            mode="determinate",
        )
        self.progress.grid(
            row=8, column=0, sticky="ew", pady=(12, 6)
        )

        ttk.Label(
            frame,
            text=(
                "Редагуються оригінали. "
                "Резервні копії не створюються."
            ),
            foreground="#b3261e",
            wraplength=650,
        ).grid(row=9, column=0, sticky="w")

        self.log = ScrolledText(
            frame,
            height=9,
            wrap="word",
            state="disabled",
        )
        self.log.grid(
            row=10, column=0, sticky="nsew", pady=(8, 0)
        )

        root.protocol("WM_DELETE_WINDOW", self.close)
        root.after(100, self.poll)

    def choose_folder(self):
        folder = filedialog.askdirectory(
            title="Обери папку документів"
        )
        if folder:
            self.folder.set(folder)

    def append_log(self, text):
        self.log.configure(state="normal")
        self.log.insert("end", text + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def copy_log(self):
        text = self.log.get("1.0", "end-1c")
        self.root.clipboard_clear()
        self.root.clipboard_append(text)

    def start(self):
        if self.running:
            return

        value = self.folder.get().strip().strip('"')

        if not value:
            messagebox.showerror("Помилка", "Обери папку.")
            return

        folder = Path(value).expanduser()

        if not folder.is_dir():
            messagebox.showerror("Помилка", "Такої папки немає.")
            return

        old = self.old_text.get("1.0", "end-1c")
        new = self.new_text.get("1.0", "end-1c")

        if not old.strip():
            messagebox.showerror(
                "Помилка",
                "Встав текст, який потрібно знайти.",
            )
            return

        if old.startswith(("\n", "\r")) or old.endswith(("\n", "\r")):
            messagebox.showerror(
                "Помилка",
                "Прибери порожні рядки на початку та в кінці старого тексту.",
            )
            return

        if "\x07" in old or "\x07" in new:
            messagebox.showerror(
                "Помилка",
                "Текст містить службовий розділювач таблиці. "
                "Копіюй текст усередині однієї клітинки.",
            )
            return

        if old == new:
            messagebox.showinfo(
                "Перевір текст",
                "Старий і новий тексти однакові.",
            )
            return

        if not new:
            if not messagebox.askyesno(
                "Видалення",
                "Новий текст порожній. Видалити знайдений блок?",
            ):
                return

        self.running = True
        self.result_folder = None
        self.start_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.progress["value"] = 0

        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

        self.append_log("Обробка розпочалася...")

        threading.Thread(
            target=worker,
            args=(
                folder.resolve(),
                old,
                new,
                self.recursive.get(),
                self.events,
            ),
            daemon=True,
        ).start()

    def poll(self):
        try:
            while True:
                event, data = self.events.get_nowait()

                if event == "log":
                    self.append_log(data)

                elif event == "progress":
                    current, total = data
                    self.progress["maximum"] = total
                    self.progress["value"] = current

                elif event == "done":
                    self.result_folder, summary = data
                    self.append_log("\n" + summary)
                    self.open_button.configure(state="normal")
                    messagebox.showinfo("Готово", summary)

                elif event == "error":
                    self.append_log(data)
                    messagebox.showerror("Помилка", data)

                elif event == "finished":
                    self.running = False
                    self.start_button.configure(state="normal")

        except queue.Empty:
            pass

        self.root.after(100, self.poll)

    def open_folder(self):
        if self.result_folder and self.result_folder.exists():
            os.startfile(str(self.result_folder))

    def close(self):
        if self.running:
            messagebox.showinfo(
                "Триває обробка",
                "Дочекайся завершення обробки.",
            )
            return

        self.root.destroy()


if __name__ == "__main__":
    root = tk.Tk()
    App(root)
    root.mainloop()
