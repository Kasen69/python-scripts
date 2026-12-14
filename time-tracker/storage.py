"""JSON persistence and duration calculations for the Time Tracker utility."""

from __future__ import annotations

import json
import os
from datetime import datetime
from pathlib import Path
from typing import TypedDict

BASE_DIR = Path(__file__).resolve().parent
DATA_FILE = BASE_DIR / "time_log.json"
DATE_FORMAT = "%Y-%m-%d %H:%M:%S"


class ActiveSession(TypedDict):
    """Schema for an in-progress tracking session."""

    started_at: str


class CompletedSession(TypedDict):
    """Schema for a finished tracking session."""

    started_at: str
    ended_at: str
    duration_seconds: int


class TrackerData(TypedDict):
    """Top-level JSON structure persisted to disk."""

    current_session: ActiveSession | None
    sessions: list[CompletedSession]


def default_data() -> TrackerData:
    """Return a clean initial tracker state."""
    return {
        "current_session": None,
        "sessions": [],
    }


def load_data(data_file: Path = DATA_FILE) -> TrackerData:
    """Load tracker state from JSON, falling back to defaults if missing or invalid."""
    if not data_file.exists():
        return default_data()

    try:
        with data_file.open("r", encoding="utf-8") as file:
            raw_data = json.load(file)
    except (json.JSONDecodeError, OSError):
        return default_data()

    if not isinstance(raw_data, dict):
        return default_data()

    current = raw_data.get("current_session")
    if not (isinstance(current, dict) and isinstance(current.get("started_at"), str)):
        current = None
    else:
        current = {"started_at": current["started_at"]}

    raw_sessions = raw_data.get("sessions")
    sessions: list[CompletedSession] = []
    if isinstance(raw_sessions, list):
        for entry in raw_sessions:
            if (
                isinstance(entry, dict)
                and isinstance(entry.get("started_at"), str)
                and isinstance(entry.get("ended_at"), str)
                and isinstance(entry.get("duration_seconds"), (int, float))
            ):
                sessions.append(
                    {
                        "started_at": entry["started_at"],
                        "ended_at": entry["ended_at"],
                        "duration_seconds": max(0, int(entry["duration_seconds"])),
                    }
                )

    return {
        "current_session": current,
        "sessions": sessions,
    }


def save_data(data: TrackerData, data_file: Path = DATA_FILE) -> None:
    """Persist tracker state to JSON atomically."""
    temp_file = data_file.with_suffix(f"{data_file.suffix}.tmp")
    with temp_file.open("w", encoding="utf-8") as file:
        json.dump(data, file, ensure_ascii=False, indent=2)
        file.write("\n")
    os.replace(temp_file, data_file)


def parse_timestamp(value: str) -> datetime:
    """Parse a persisted timestamp string using DATE_FORMAT."""
    return datetime.strptime(value, DATE_FORMAT)


def format_duration(seconds: float) -> str:
    """Format a duration in seconds as HH:MM:SS."""
    clamped = max(0, int(seconds))
    hours, remainder = divmod(clamped, 3600)
    minutes, secs = divmod(remainder, 60)
    return f"{hours:02d}:{minutes:02d}:{secs:02d}"


def calculate_elapsed_seconds(
    started_at: str,
    now: datetime | None = None,
) -> int:
    """Return non-negative elapsed whole seconds from started_at until now."""
    reference = now or datetime.now()
    started = parse_timestamp(started_at)
    return max(0, int((reference - started).total_seconds()))


def get_total_seconds(
    data: TrackerData,
    now: datetime | None = None,
) -> float:
    """Return total logged seconds across all sessions including any active session."""
    reference = now or datetime.now()
    total = float(sum(session["duration_seconds"] for session in data["sessions"]))

    current = data["current_session"]
    if current is not None:
        started = parse_timestamp(current["started_at"])
        total += max(0.0, (reference - started).total_seconds())

    return total


def get_today_seconds(
    data: TrackerData,
    now: datetime | None = None,
) -> float:
    """Return total logged seconds for sessions started today."""
    reference = now or datetime.now()
    today = reference.date()
    total = 0.0

    for session in data["sessions"]:
        if parse_timestamp(session["started_at"]).date() == today:
            total += session["duration_seconds"]

    current = data["current_session"]
    if current is not None:
        started = parse_timestamp(current["started_at"])
        if started.date() == today:
            total += max(0.0, (reference - started).total_seconds())

    return total
