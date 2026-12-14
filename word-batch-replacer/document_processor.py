"""Word COM document search-and-replace engine for batch processing."""

from __future__ import annotations

import queue
import time
from pathlib import Path
from typing import Any, TypeAlias

SUPPORTED_EXTENSIONS: frozenset[str] = frozenset({".doc", ".docx"})
TEMP_FILE_PREFIX = "~$"

# Microsoft Word COM enumeration values.
WORD_FIND_WRAP_STOP = 0
WORD_NO_PROTECTION = -1
WORD_ALERTS_NONE = 0
WORD_SECURITY_FORCE_DISABLE = 3

# Search safety limits to prevent infinite loops on malformed ranges.
SEARCH_ANCHOR_LENGTH = 100
SEARCH_TIMEOUT_SECONDS = 30.0
MAX_SEARCH_ATTEMPTS = 1000
MAX_SUFFIX_ATTEMPTS = 100
MAX_STORY_RANGES = 1000

WorkerEvent: TypeAlias = tuple[str, Any]


def normalize_text(text: str) -> str:
    """Normalize line breaks and non-breaking spaces for reliable matching."""
    return (
        text.replace("\r\n", "\n")
        .replace("\r", "\n")
        .replace("\v", "\n")
        .replace("\u00a0", " ")
        .replace("\u202f", " ")
    )


def validate_replacement_inputs(old_text: str, new_text: str) -> str | None:
    """Validate search and replacement text, returning an error message if invalid."""
    normalized_old = normalize_text(old_text)

    if not normalized_old.strip():
        return "Enter the text block to search for."

    lines = normalized_old.split("\n")
    if not lines[0] or not lines[-1]:
        return "Remove leading and trailing empty lines from the search text."

    if "\x07" in old_text or "\x07" in new_text:
        return (
            "The text contains a Word table cell delimiter. "
            "Copy text from within a single table cell."
        )

    return None


def discover_documents(folder: Path, recursive: bool) -> list[Path]:
    """Return sorted .doc and .docx files in folder, skipping Word temp files."""
    iterator = folder.rglob("*") if recursive else folder.iterdir()
    return sorted(
        path
        for path in iterator
        if path.is_file()
        and path.suffix.lower() in SUPPORTED_EXTENSIONS
        and not path.name.startswith(TEMP_FILE_PREFIX)
    )


def find_word_fragment(story: Any, start: int, text: str) -> Any | None:
    """Find the next exact occurrence of text inside a Word StoryRange."""
    if not text or start >= story.End:
        return None

    fragment = story.Duplicate
    fragment.SetRange(start, story.End)

    search = fragment.Find
    search.ClearFormatting()
    search.Text = text.replace("^", "^^")
    search.Forward = True
    search.Wrap = WORD_FIND_WRAP_STOP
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


def _collect_story_matches(story: Any, target: str) -> list[Any]:
    """Locate all full-block range matches for target within a Word StoryRange."""
    lines = target.split("\n")
    if not lines[0] or not lines[-1]:
        raise RuntimeError(
            "Remove leading and trailing empty lines from the search text."
        )

    prefix = lines[0][:SEARCH_ANCHOR_LENGTH]
    suffix = lines[-1][-SEARCH_ANCHOR_LENGTH:]

    cursor = story.Start
    matches: list[Any] = []
    attempts = 0
    deadline = time.monotonic() + SEARCH_TIMEOUT_SECONDS

    while cursor < story.End:
        attempts += 1
        if time.monotonic() > deadline:
            raise RuntimeError("Search timed out after 30 seconds. Changes were not saved.")

        if attempts > MAX_SEARCH_ATTEMPTS:
            raise RuntimeError(
                "Search iteration limit exceeded in document. Changes were not saved."
            )

        first = find_word_fragment(story, cursor, prefix)
        if first is None:
            break

        next_cursor = first.End

        # Short blocks can match the prefix fragment directly.
        if normalize_text(first.Text or "") == target:
            matches.append(first.Duplicate)
            if next_cursor <= cursor:
                raise RuntimeError(
                    "Search cursor stopped advancing. Changes were not saved."
                )
            cursor = next_cursor
            continue

        end_cursor = first.Start

        # Scan candidate end fragments after the matched start anchor.
        for _ in range(MAX_SUFFIX_ATTEMPTS):
            if time.monotonic() > deadline:
                raise RuntimeError(
                    "Search timed out after 30 seconds. Changes were not saved."
                )

            last = find_word_fragment(story, end_cursor, suffix)
            if last is None:
                break

            candidate = story.Duplicate
            candidate.SetRange(first.Start, last.End)
            actual = normalize_text(candidate.Text or "")

            if actual == target:
                matches.append(candidate.Duplicate)
                next_cursor = last.End
                break

            if len(actual) > len(target):
                break

            end_cursor = last.End

        if next_cursor <= cursor:
            raise RuntimeError(
                "Search cursor stopped advancing. Document will not be saved."
            )

        cursor = next_cursor

    return matches


def replace_in_story(story: Any, old_text: str, new_text: str) -> int:
    """Replace all verified occurrences of old_text with new_text in a StoryRange."""
    target = normalize_text(old_text)
    if not target.strip():
        return 0

    replacement = new_text.replace("\r\n", "\n").replace("\r", "\n").replace("\n", "\r")
    matches = _collect_story_matches(story, target)

    # Apply replacements from back to front so earlier ranges stay valid.
    for fragment in reversed(matches):
        if normalize_text(fragment.Text or "") != target:
            raise RuntimeError(
                "Matched text changed before replacement. Changes were not saved."
            )

        fragment.Text = replacement

        if normalize_text(fragment.Text or "") != normalize_text(replacement):
            raise RuntimeError(
                "Failed to verify replacement result. Changes were not saved."
            )

    return len(matches)


def process_document(
    word_app: Any,
    path: Path,
    old_text: str,
    new_text: str,
    events: queue.Queue[WorkerEvent],
) -> int:
    """Open a Word document, replace text across all StoryRanges, and save if changed."""
    document = None

    try:
        events.put(("log", "  Opening document..."))
        document = word_app.Documents.Open(
            str(path.resolve()),
            ReadOnly=False,
            AddToRecentFiles=False,
        )

        events.put(("log", "  Document opened. Checking permissions..."))

        if document.ReadOnly:
            raise RuntimeError(
                "File opened as read-only. Close it in Word and check file permissions."
            )

        if document.ProtectionType != WORD_NO_PROTECTION:
            raise RuntimeError("Document is protected against editing.")

        if document.Revisions.Count:
            raise RuntimeError(
                "Document has unresolved Word tracked changes. "
                "Accept or reject them before running batch replacement."
            )

        previous_tracking = document.TrackRevisions
        replacement_count = 0

        try:
            document.TrackRevisions = False

            events.put(("log", "  Searching text..."))
            story_count = 0
            for first_story in document.StoryRanges:
                story = first_story

                while story is not None:
                    story_count += 1
                    if story_count > MAX_STORY_RANGES:
                        raise RuntimeError(
                            "Too many document story ranges. Changes were not saved."
                        )
                    replacement_count += replace_in_story(story, old_text, new_text)
                    story = story.NextStoryRange
        finally:
            document.TrackRevisions = previous_tracking

        if replacement_count:
            events.put(("log", "  Saving document..."))
            document.Save()

        return replacement_count

    finally:
        if document is not None:
            # Discard unsaved changes if any error occurred.
            document.Close(SaveChanges=False)


def run_batch_replacement(
    folder: Path,
    old_text: str,
    new_text: str,
    recursive: bool,
    events: queue.Queue[WorkerEvent],
) -> None:
    """Run batch find-and-replace across all Word documents in folder."""
    word_app = None
    pythoncom = None
    com_initialized = False

    try:
        import pythoncom as _pythoncom
        import win32com.client

        pythoncom = _pythoncom
        pythoncom.CoInitialize()
        com_initialized = True

        files = discover_documents(folder, recursive)
        if not files:
            events.put(("error", "No .doc or .docx files found in the selected folder."))
            return

        events.put(("log", f"Files found: {len(files)}"))
        events.put(("log", f"Folder: {folder}"))
        events.put(("log", "Starting Microsoft Word...\n"))

        word_app = win32com.client.DispatchEx("Word.Application")
        word_app.Visible = True
        word_app.DisplayAlerts = WORD_ALERTS_NONE
        word_app.AutomationSecurity = WORD_SECURITY_FORCE_DISABLE

        changed_files = 0
        total_replacements = 0
        not_found_files: list[str] = []
        failed_files: list[tuple[str, str]] = []

        for index, source_path in enumerate(files, start=1):
            relative_path = str(source_path.relative_to(folder))
            events.put(("log", f"[{index}/{len(files)}] {relative_path}"))

            try:
                count = process_document(word_app, source_path, old_text, new_text, events)

                if count:
                    changed_files += 1
                    total_replacements += count
                    events.put(("log", f"  SAVED. Replacements: {count}"))
                else:
                    not_found_files.append(relative_path)
                    events.put(("log", "  Text block not found. File unchanged."))
            except Exception as error:
                failed_files.append((relative_path, str(error)))
                events.put(("log", f"  ERROR: {error}"))

            events.put(("progress", (index, len(files))))

        if not_found_files:
            events.put(
                (
                    "log",
                    "\nFILES WITH NO MATCHES:\n" + "\n".join(not_found_files),
                )
            )

        if failed_files:
            events.put(
                (
                    "log",
                    "\nFILES WITH ERRORS:\n"
                    + "\n".join(f"{name}: {error}" for name, error in failed_files),
                )
            )

        summary = (
            f"Files found: {len(files)}\n"
            f"Modified: {changed_files}\n"
            f"Unmatched: {len(not_found_files)}\n"
            f"Errors: {len(failed_files)}\n"
            f"Total replacements: {total_replacements}"
        )
        events.put(("done", (folder, summary)))

    except ImportError:
        events.put(
            (
                "error",
                "pywin32 is not installed.\n\n"
                "Run in PowerShell:\n"
                "python -m pip install -r requirements.txt",
            )
        )
    except Exception as error:
        events.put(
            (
                "error",
                "Processing could not be completed.\n"
                "Microsoft Word is required to run this utility.\n\n"
                f"{error}",
            )
        )
    finally:
        if word_app is not None:
            try:
                word_app.Quit()
            except Exception:
                pass

        if com_initialized and pythoncom is not None:
            pythoncom.CoUninitialize()

        events.put(("finished", None))
