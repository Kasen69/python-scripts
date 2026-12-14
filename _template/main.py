"""Starter boilerplate for standalone Python utility scripts."""

from __future__ import annotations

import argparse
import logging
from pathlib import Path
from typing import Sequence

BASE_DIR = Path(__file__).resolve().parent
LOGGER = logging.getLogger(__name__)


def configure_logging(verbose: bool = False) -> None:
    """Configure application logging format and verbosity."""
    level = logging.DEBUG if verbose else logging.INFO
    logging.basicConfig(
        level=level,
        format="%(asctime)s [%(levelname)s] %(message)s",
        datefmt="%Y-%m-%d %H:%M:%S",
    )


def parse_args(argv: Sequence[str] | None = None) -> argparse.Namespace:
    """Parse command-line arguments."""
    parser = argparse.ArgumentParser(
        description="Describe what this utility script does.",
    )
    parser.add_argument(
        "-i",
        "--input",
        type=Path,
        default=BASE_DIR,
        help="Input file or directory path (default: script directory).",
    )
    parser.add_argument(
        "-v",
        "--verbose",
        action="store_true",
        help="Enable verbose debug logging.",
    )
    return parser.parse_args(argv)


def run(input_path: Path) -> int:
    """Execute the core script logic and return a process exit code."""
    resolved_path = input_path.expanduser().resolve()
    LOGGER.info("Running utility against: %s", resolved_path)
    return 0


def main(argv: Sequence[str] | None = None) -> int:
    """Entry point for CLI execution."""
    args = parse_args(argv)
    configure_logging(verbose=args.verbose)
    return run(input_path=args.input)


if __name__ == "__main__":
    raise SystemExit(main())
