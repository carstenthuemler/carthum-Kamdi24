#!/usr/bin/env python3
"""Fenster-Startpunkt für Windows 11 (startet über pythonw ohne Konsolenfenster)."""

import os

os.environ.setdefault("TK_SILENCE_DEPRECATION", "1")

from app.gui import run_gui


if __name__ == "__main__":
    run_gui()
