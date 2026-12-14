# python-scripts

A curated collection of standalone, self-contained Python utility scripts for desktop automation, productivity, and everyday workflows.

## Scripts

| Script | Description | Key Stack | Folder |
| --- | --- | --- | --- |
| **Word Batch Replacer** | Desktop GUI for batch find-and-replace of multi-line text blocks across `.doc` / `.docx` files via Microsoft Word COM automation. | Python, `tkinter`, `pywin32`, Microsoft Word | [`word-batch-replacer/`](word-batch-replacer/) |
| **Time Tracker** | Lightweight desktop session time tracker with live daily/all-time counters, session history, local JSON persistence, and a silent Windows launcher. | Python, `tkinter`, `json`, `pathlib`, VBScript | [`time-tracker/`](time-tracker/) |

## Getting Started

Each utility lives in its own folder with dedicated documentation and (when needed) its own `requirements.txt`.

1. Open the folder for the utility you want to run.
2. Read its `README.md` for prerequisites and usage instructions.
3. Install dependencies only if a `requirements.txt` file is present inside that folder.

## Adding a New Script

Use the [`_template/`](_template/) directory as a starting point:

1. Copy `_template/` to a new `kebab-case` folder (e.g., `pdf-merger/`).
2. Rename `main.py` to a descriptive `snake_case` module name if appropriate, and implement your logic following the standards in [`AGENTS.md`](AGENTS.md).
3. Update `README.md` inside the new folder and remove `requirements.txt` if only the standard library is used.
4. Add a row for the new script in the **Scripts** table above.
