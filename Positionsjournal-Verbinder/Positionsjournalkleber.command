#!/bin/bash
cd "$(dirname "$0")" || exit 1

export TK_SILENCE_DEPRECATION=1

# Bevorzugt eine aktuelle Python-Installation mit Tk >= 8.6
# (z. B. offizieller Installer von python.org oder Homebrew mit python-tk)
CANDIDATES=(
    "/Library/Frameworks/Python.framework/Versions/Current/bin/python3"
    "/usr/local/bin/python3"
    "/opt/homebrew/bin/python3"
    "$(command -v python3 2>/dev/null)"
)

SELECTED=""
for PY in "${CANDIDATES[@]}"; do
    [ -n "$PY" ] && [ -x "$PY" ] || continue
    if "$PY" -c "import tkinter; assert tkinter.TkVersion >= 8.6" >/dev/null 2>&1; then
        SELECTED="$PY"
        break
    fi
done

if [ -n "$SELECTED" ]; then
    exec "$SELECTED" main.py
fi

osascript -e 'display alert "Aktuelles Python 3 erforderlich" message "Auf diesem Mac wurde nur Apples veraltetes System-Python (Tk 8.5) gefunden, das unter aktuellem macOS ein leeres Fenster anzeigt.\n\nBitte installiere Python 3 von https://www.python.org/downloads/ (enthält modernes Tk automatisch) und starte Start_macOS.command erneut." as warning'
exit 1
