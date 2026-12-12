#!/usr/bin/env python3
"""Startpunkt für den Positionsjournal-Verbinder (macOS & Windows 11)."""

import os

os.environ.setdefault("TK_SILENCE_DEPRECATION", "1")

from app.gui import run_gui


def main() -> None:
    run_gui()


if __name__ == "__main__":
    main()
