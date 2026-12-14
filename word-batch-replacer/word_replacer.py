"""Tkinter GUI entry point for batch find-and-replace in Microsoft Word files."""

from __future__ import annotations

import os
import queue
import threading
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from document_processor import (
    WorkerEvent,
    run_batch_replacement,
    validate_replacement_inputs,
)

POLL_INTERVAL_MS = 100


class WordReplacerApp:
    """Desktop GUI for replacing multi-line text blocks across Word documents."""

    def __init__(self, root: tk.Tk) -> None:
        """Initialize the main window, widgets, and background event polling."""
        self.root = root
        self.events: queue.Queue[WorkerEvent] = queue.Queue()
        self.running = False
        self.result_folder: Path | None = None
        self._poll_job: str | None = None

        self.folder = tk.StringVar()
        self.recursive = tk.BooleanVar(value=False)

        self._configure_window()
        self._build_ui()

        self.root.protocol("WM_DELETE_WINDOW", self._on_close)
        self._schedule_poll()

    def _configure_window(self) -> None:
        """Configure window title and dimensions."""
        self.root.title("Word Batch Replacer")
        self.root.geometry("950x800")
        self.root.minsize(700, 650)

    def _build_ui(self) -> None:
        """Create and lay out all UI controls."""
        frame = ttk.Frame(self.root, padding=16)
        frame.pack(fill="both", expand=True)
        frame.columnconfigure(0, weight=1)

        for row in (4, 6, 10):
            frame.rowconfigure(row, weight=1)

        ttk.Label(
            frame,
            text="Batch Text Replacement for DOC / DOCX",
            font=("Segoe UI", 15, "bold"),
        ).grid(row=0, column=0, sticky="w", pady=(0, 12))

        folder_row = ttk.Frame(frame)
        folder_row.grid(row=1, column=0, sticky="ew")
        folder_row.columnconfigure(0, weight=1)

        ttk.Entry(folder_row, textvariable=self.folder).grid(
            row=0, column=0, sticky="ew", padx=(0, 8)
        )
        ttk.Button(
            folder_row,
            text="Browse Folder",
            command=self._choose_folder,
        ).grid(row=0, column=1)

        ttk.Checkbutton(
            frame,
            text="Include subfolders",
            variable=self.recursive,
        ).grid(row=2, column=0, sticky="w", pady=(6, 10))

        ttk.Label(frame, text="Text to find:").grid(row=3, column=0, sticky="w")
        self.old_text = ScrolledText(
            frame,
            height=7,
            wrap="word",
            font=("Segoe UI", 11),
            undo=True,
        )
        self.old_text.grid(row=4, column=0, sticky="nsew", pady=(4, 10))

        ttk.Label(frame, text="Replace with:").grid(row=5, column=0, sticky="w")
        self.new_text = ScrolledText(
            frame,
            height=7,
            wrap="word",
            font=("Segoe UI", 11),
            undo=True,
        )
        self.new_text.grid(row=6, column=0, sticky="nsew", pady=(4, 10))

        buttons = ttk.Frame(frame)
        buttons.grid(row=7, column=0, sticky="ew")

        self.start_button = ttk.Button(
            buttons,
            text="Replace in All Documents",
            command=self._start_processing,
        )
        self.start_button.pack(side="left")

        self.open_button = ttk.Button(
            buttons,
            text="Open Folder",
            command=self._open_result_folder,
            state="disabled",
        )
        self.open_button.pack(side="left", padx=8)

        ttk.Button(
            buttons,
            text="Copy Log",
            command=self._copy_log,
        ).pack(side="left")

        self.progress = ttk.Progressbar(frame, mode="determinate")
        self.progress.grid(row=8, column=0, sticky="ew", pady=(12, 6))

        ttk.Label(
            frame,
            text="Original files are modified in place. No backups are created.",
            foreground="#b3261e",
            wraplength=650,
        ).grid(row=9, column=0, sticky="w")

        self.log = ScrolledText(
            frame,
            height=9,
            wrap="word",
            state="disabled",
        )
        self.log.grid(row=10, column=0, sticky="nsew", pady=(8, 0))

    def _choose_folder(self) -> None:
        """Open a folder picker dialog and populate the folder path input."""
        selected = filedialog.askdirectory(title="Select Documents Folder")
        if selected:
            self.folder.set(selected)

    def _append_log(self, message: str) -> None:
        """Append a line to the read-only log viewer and scroll to the bottom."""
        self.log.configure(state="normal")
        self.log.insert("end", message + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _clear_log(self) -> None:
        """Clear all entries from the log viewer."""
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    def _copy_log(self) -> None:
        """Copy the entire log output to the system clipboard."""
        text = self.log.get("1.0", "end-1c")
        self.root.clipboard_clear()
        self.root.clipboard_append(text)

    def _validate_inputs(self) -> tuple[Path, str, str] | None:
        """Validate user inputs and return (folder, old_text, new_text) if valid."""
        raw_folder = self.folder.get().strip().strip('"')
        if not raw_folder:
            messagebox.showerror("Error", "Please select a folder.")
            return None

        folder = Path(raw_folder).expanduser()
        if not folder.is_dir():
            messagebox.showerror("Error", "The selected folder does not exist.")
            return None

        old_text = self.old_text.get("1.0", "end-1c")
        new_text = self.new_text.get("1.0", "end-1c")

        validation_error = validate_replacement_inputs(old_text, new_text)
        if validation_error is not None:
            messagebox.showerror("Error", validation_error)
            return None

        if old_text == new_text:
            messagebox.showinfo(
                "Check Input",
                "The search text and replacement text are identical.",
            )
            return None

        if not new_text:
            confirmed = messagebox.askyesno(
                "Confirm Deletion",
                "Replacement text is empty. Delete the matched text block?",
            )
            if not confirmed:
                return None

        return folder.resolve(), old_text, new_text

    def _start_processing(self) -> None:
        """Validate inputs and launch the Word COM worker thread."""
        if self.running:
            return

        validated = self._validate_inputs()
        if validated is None:
            return

        folder, old_text, new_text = validated

        self.running = True
        self.result_folder = None
        self.start_button.configure(state="disabled")
        self.open_button.configure(state="disabled")
        self.progress["value"] = 0

        self._clear_log()
        self._append_log("Processing started...")

        threading.Thread(
            target=run_batch_replacement,
            args=(folder, old_text, new_text, self.recursive.get(), self.events),
            daemon=True,
        ).start()

    def _schedule_poll(self) -> None:
        """Schedule the next worker queue poll on the Tk event loop."""
        self._poll_job = self.root.after(POLL_INTERVAL_MS, self._poll_events)

    def _poll_events(self) -> None:
        """Drain queued events from the worker thread and update the UI."""
        try:
            while True:
                event, payload = self.events.get_nowait()

                if event == "log":
                    self._append_log(payload)
                elif event == "progress":
                    current, total = payload
                    self.progress["maximum"] = total
                    self.progress["value"] = current
                elif event == "done":
                    self.result_folder, summary = payload
                    self._append_log("\n" + summary)
                    self.open_button.configure(state="normal")
                    messagebox.showinfo("Completed", summary)
                elif event == "error":
                    self._append_log(payload)
                    messagebox.showerror("Error", payload)
                elif event == "finished":
                    self.running = False
                    self.start_button.configure(state="normal")
        except queue.Empty:
            pass

        self._schedule_poll()

    def _open_result_folder(self) -> None:
        """Open the processed folder in Windows File Explorer."""
        if self.result_folder and self.result_folder.exists():
            os.startfile(str(self.result_folder))

    def _on_close(self) -> None:
        """Prevent closing while documents are actively being processed."""
        if self.running:
            messagebox.showinfo(
                "Processing in Progress",
                "Please wait for document processing to finish.",
            )
            return

        if self._poll_job is not None:
            self.root.after_cancel(self._poll_job)
            self._poll_job = None

        self.root.destroy()


def main() -> None:
    """Launch the Word Batch Replacer application."""
    root = tk.Tk()
    WordReplacerApp(root)
    root.mainloop()


if __name__ == "__main__":
    main()
