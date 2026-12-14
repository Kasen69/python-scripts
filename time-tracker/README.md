# Time Tracker

A lightweight desktop GUI for tracking work sessions, daily totals, and cumulative time with local JSON persistence.

## Features

- One-click **Start** and **Stop** session tracking with a live `HH:MM:SS` timer.
- Real-time **Today** and **All Time** summary counters.
- Scrollable **Recent Sessions** history table (last 20 sessions).
- Atomic local JSON storage (`time_log.json`) relative to the script directory, preserving active sessions across restarts.
- Silent Windows launcher (`run_tracker.vbs`) that runs without a console window using relative paths.

## Tech Stack

- Python 3.10+ (standard library only: `tkinter`, `json`, `pathlib`, `datetime`)
- VBScript (optional silent launcher on Windows)

## Usage

Run directly with Python:

```powershell
cd time-tracker
python time_tracker.py
```

Or double-click `run_tracker.vbs` on Windows to launch silently via `pythonw`.

## Data Storage

- Runtime session data is saved automatically to `time-tracker/time_log.json` (gitignored so personal logs are never committed).
- See `sample_time_log.json` for an example of the JSON format.
