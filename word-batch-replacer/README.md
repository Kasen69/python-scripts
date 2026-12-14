# Word Batch Replacer

A Windows desktop utility for batch find-and-replace of single-line or multi-line text blocks across `.doc` and `.docx` files using Microsoft Word COM automation.

## Features

- Replaces exact single-line or multi-line text blocks while preserving surrounding Word formatting.
- Searches across all Word `StoryRanges` (main body, headers, footers, footnotes, and text boxes).
- Supports optional recursive subfolder scanning and skips temporary Word lock files (`~$*`).
- Verifies document safety before editing (skips read-only files, protected documents, and files with unresolved tracked changes).
- Runs processing in a background thread with a live progress bar, copyable execution log, and a shortcut to open the processed folder.

## Tech Stack

- Python 3.10+
- `tkinter` / `ttk` (standard library)
- `pywin32` (`win32com.client`, `pythoncom`)
- Microsoft Word (installed locally on Windows)

## Installation

```powershell
cd word-batch-replacer
python -m pip install -r requirements.txt
```

## Usage

```powershell
python word_replacer.py
```

1. Select a folder containing `.doc` or `.docx` files (optionally enable **Include subfolders**).
2. Enter the text block to find and the replacement text (leave replacement empty to delete matched blocks).
3. Click **Replace in All Documents** and monitor progress in the log panel.

> **Warning:** Files are edited in place without automatic backups. Create a backup copy of your target folder before running large batch replacements.
