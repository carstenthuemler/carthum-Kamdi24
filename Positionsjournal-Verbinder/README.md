# Positionsjournal-Verbinder

Ein schlankes, plattformübergreifendes Desktop-Werkzeug für **macOS und Windows 11**, um monatliche ERP-Umsatzexporte (`.xlsx`) schnell, zuverlässig und nachweislich vollständig zu einer Gesamtdatei zu verbinden.

---

## Besonderheiten

* **Ohne externe Abhängigkeiten**: Nutzt ausschließlich Python 3 + die integrierte GUI-Bibliothek `tkinter` – kein `pip install`, kein Webserver.
* **Plattformübergreifend**: Läuft identisch auf **macOS** und **Windows 11**.
* **Wählbares Zielformat (`.xlsx` oder `.csv`)**:
  * **Excel (`.xlsx`)**: Behält exakt die 17 ERP-Spalten (inkl. Datumsformat `dd.MM.yyyy hh:mm:ss` und Textformat für `ARTIKELNR`). Dadurch kannst du im Folgemonat einfach die **bestehende Gesamtdatei + 1 neuen Monat** auswählen und verbinden.
  * **CSV (`.csv`)**: Kein Excel-Zeilenlimit, wahlweise als **Standard-CSV** (Komma, Dezimalpunkt, ISO-Datum, UTF-8 – ideal für Gemini, BI & Python) oder **Excel Deutsch** (Semikolon, Dezimalkomma, `TT.MM.JJJJ`, UTF-8-BOM für direktes Öffnen in Excel).
* **Vorab-Prüfungen**:
  * Exakte Prüfung auf die 17 erwarteten Spalten und deren Reihenfolge
  * Schutz vor doppelt gewählten Dateien und Warnung bei identischem Dateiinhalt
  * Warnung bei überlappenden Zeiträumen (`BELEGDAT`)
  * Automatische Sortierung nach Zeitraum (`BELEGDAT`) oder Dateiname
  * Auslastungsanzeige und Warnung vor dem Excel-Zeilenlimit (`1.048.576` Zeilen inkl. Kopfzeile)
* **Automatische Nachprüfung nach dem Speichern**:
  * Die neu erstellte `.xlsx`-Datei wird komplett neu eingelesen und unabhängig geprüft auf:
    1. Datei-Lesbarkeit (`.xlsx`-Struktur)
    2. Spaltenstruktur (17/17 identisch)
    3. Exakte Zeilenanzahl (Summe aller Quelldateien)
    4. Datumsbereich (`BELEGDAT` von–bis)
    5. Exakte Kontrollsummen (`Decimal`-Prüfung ohne Rundungsfehler) für `MENGE`, `UMSATZ_BRUTTO`, `UMSATZ_NETTO`, `WARENEINSATZ` und `ROHERTRAG`
    6. Grenzzeilen-Stichprobe (erste und letzte Position)

---

## Starten

### macOS
* **Voraussetzung**: Aktuelles Python 3 von [python.org](https://www.python.org/downloads/) (enthält modernes Tk ≥ 8.6 automatisch; bei Homebrew zusätzlich `brew install python-tk`). Apples vorinstalliertes System-Python nutzt Tk 8.5 und zeigt auf aktuellen macOS-Versionen ein leeres Fenster.
* **Per Doppelklick**: `Start_macOS.command` im Finder öffnen – erkennt automatisch die aktuelle Python-Installation *(beim ersten Start ggf. Rechtsklick → Öffnen)*.
* **Im Terminal**:
  ```bash
  python3 main.py
  ```

### Windows 11
* **Voraussetzung**: Python 3 von [python.org](https://www.python.org/downloads/) (Standardinstallation enthält `tkinter`).
* **Per Doppelklick**: `Start_Windows.bat` (startet direkt als Fenster-App ohne schwarzes Konsolenfenster) oder direkt `Positionsjournal_Verbinder.pyw`.
* **In PowerShell / Eingabeaufforderung**:
  ```powershell
  py main.py
  ```

### Optional: Eigenständige `.exe` für Windows 11 (ohne installiertes Python)
Falls das Tool auf Windows-11-PCs laufen soll, auf denen kein Python installiert ist, kann es einmalig mit PyInstaller verpackt werden:
```powershell
pip install pyinstaller
pyinstaller --onefile --windowed --name "Positionsjournal-Verbinder" main.py
```
Die fertige `Positionsjournal-Verbinder.exe` liegt anschließend im Ordner `dist\`.

---

## Tests ausführen

```bash
python3 -m unittest discover -s tests -v
```
