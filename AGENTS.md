# AGENTS.md

Repository conventions and engineering standards for `python-scripts`. Follow these guidelines in all manual and AI-assisted sessions.

## Repository Structure

- Each utility must be self-contained in its own top-level folder using `kebab-case` (e.g., `word-batch-replacer/`, `time-tracker/`).
- Keep `_template/` intact as the reusable starter for new utilities.
- Inside each utility folder:
  - One or more focused `snake_case` Python modules (separate business/domain logic from GUI or CLI entry points when the script grows beyond a small utility).
  - A concise `README.md` covering purpose, features, tech stack, installation (if applicable), and usage.
  - A `requirements.txt` **only** when third-party packages are required; omit it for standard-library-only scripts.
  - Sample/example data files (e.g., `sample_*.json`) instead of real runtime logs or user data.

## Coding Standards

- Follow **PEP 8** formatting and naming conventions (`snake_case` functions/variables/modules, `PascalCase` classes, `UPPER_SNAKE_CASE` constants).
- Use `from __future__ import annotations` and explicit type hints on all functions, methods, and key attributes.
- Write concise English docstrings, comments, log messages, and UI strings.
- Guard all executable scripts with a `main()` function and `if __name__ == "__main__":`.
- Use `pathlib.Path` relative to `Path(__file__).resolve().parent` for local assets and runtime data; never hardcode absolute user paths.
- Keep modules cohesive and free of dead code, unused imports, or leftover debug `print()` calls.

## Security & Hygiene Rules

- Never commit personal data, real tracking logs, credentials, API keys, `.env` files, or absolute machine paths (including in helper `.vbs`, `.bat`, or `.ps1` launchers).
- Add any new runtime output files or caches to the root `.gitignore`.
- Prefer atomic file writes (`temp file` + `os.replace`) when persisting local state files.

## README & Documentation Checklist

Before finishing any new script or refactor:
- [ ] Tool folder has a focused `README.md` (purpose, features, tech stack, usage).
- [ ] `requirements.txt` is present if and only if external packages are used.
- [ ] Root `README.md` table lists the script with an accurate description, stack, and relative link.
- [ ] All Python files pass `python -m py_compile`.
