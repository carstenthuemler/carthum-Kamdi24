"""Streaming-Excel-Engine (.xlsx) ohne externe Abhängigkeiten.

Verarbeitet OOXML-Dateien direkt über zipfile + xml.etree.ElementTree:
- Speicherschonendes Einlesen großer Tabellen (>300.000 Zeilen)
- Exakter Erhalt von Datentypen (Text, Excel-Datumsstempel, Zahlen)
- Exakte Kontrollsummen mit Decimal-Arithmetik
- Kompaktes Schreiben mit deduplizierten sharedStrings, fixierter Kopfzeile & AutoFilter
- Atomares Speichern über temporäre Datei im Zielordner
- Unabhängige Nachprüfung durch vollständiges Wiedereinlesen der Zieldatei
"""

from __future__ import annotations

import csv
import hashlib
import os
import posixpath
import re
import tempfile
import threading
import time
import zipfile
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from datetime import datetime, timedelta, timezone
from decimal import Decimal, InvalidOperation
from pathlib import Path
from typing import Callable, Dict, Iterator, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape as xml_escape

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REL_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG_REL_NS = "http://schemas.openxmlformats.org/package/2006/relationships"

EXPECTED_HEADERS: Tuple[str, ...] = (
    "BELEGDAT",
    "BESTELLDATUM",
    "BA",
    "BELEGNR",
    "ORIGIN",
    "ISOA2LAND",
    "ARTIKELNR",
    "TEXT",
    "MARKE",
    "LIEFERANT",
    "WGR",
    "WARENGRUPPE",
    "MENGE",
    "UMSATZ_BRUTTO",
    "UMSATZ_NETTO",
    "WARENEINSATZ",
    "ROHERTRAG",
)

DATE_COL_INDICES = frozenset({0, 1})
INTEGER_COL_INDICES = frozenset({3})
NUMERIC_SUM_COLS: Dict[int, str] = {
    12: "MENGE",
    13: "UMSATZ_BRUTTO",
    14: "UMSATZ_NETTO",
    15: "WARENEINSATZ",
    16: "ROHERTRAG",
}

EXCEL_MAX_ROWS = 1_048_576
EXCEL_MAX_DATA_ROWS = EXCEL_MAX_ROWS - 1  # 1.048.575 Datenzeilen + 1 Kopfzeile
EXCEL_WARN_DATA_ROWS = 840_000  # ~80 % Auslastung

_EXCEL_EPOCH_1900 = datetime(1899, 12, 30)
_DAYS_1904_OFFSET = 1462

# Ungültige XML-1.0-Steuerzeichen entfernen (falls ERP-Texte solche enthalten)
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0B\x0C\x0E-\x1F\x7F]")
_CELL_COL_RE = re.compile(r"^([A-Za-z]+)")

# Spaltenbreiten (in Zeichen) für saubere Lesbarkeit in Excel/Numbers
_DEFAULT_COL_WIDTHS: Tuple[float, ...] = (
    19.0,  # BELEGDAT
    19.0,  # BESTELLDATUM
    6.0,   # BA
    12.0,  # BELEGNR
    16.0,  # ORIGIN
    11.0,  # ISOA2LAND
    18.0,  # ARTIKELNR
    42.0,  # TEXT
    16.0,  # MARKE
    28.0,  # LIEFERANT
    10.0,  # WGR
    24.0,  # WARENGRUPPE
    10.0,  # MENGE
    15.0,  # UMSATZ_BRUTTO
    15.0,  # UMSATZ_NETTO
    15.0,  # WARENEINSATZ
    15.0,  # ROHERTRAG
)

Cell = Tuple[str, Optional[str]]  # (type_code: ''|'s'|'n'|'b'|'e', value)
ProgressCallback = Callable[[str, int, int, str], None]


@dataclass(frozen=True)
class CsvProfile:
    """Formatierungsprofil für den CSV-Export."""

    key: str
    label: str
    delimiter: str
    decimal_sep: str
    date_fmt: str
    encoding: str


CSV_PROFILES: Dict[str, CsvProfile] = {
    "standard": CsvProfile(
        key="standard",
        label="Standard (Komma, Dezimalpunkt, ISO-Datum, UTF-8 – ideal für Gemini/BI/Python)",
        delimiter=",",
        decimal_sep=".",
        date_fmt="%Y-%m-%d %H:%M:%S",
        encoding="utf-8",
    ),
    "excel_de": CsvProfile(
        key="excel_de",
        label="Excel Deutsch (Semikolon, Dezimalkomma, TT.MM.JJJJ, UTF-8-BOM)",
        delimiter=";",
        decimal_sep=",",
        date_fmt="%d.%m.%Y %H:%M:%S",
        encoding="utf-8-sig",
    ),
}


@dataclass
class FileInspection:
    """Ergebnis der Analyse einer einzelnen .xlsx-Datei."""

    path: str
    filename: str
    file_size: int = 0
    sheet_name: str = ""
    sheet_count: int = 0
    headers: Tuple[str, ...] = ()
    data_rows: int = 0
    min_belegdat: Optional[float] = None
    max_belegdat: Optional[float] = None
    sums: Dict[str, Decimal] = field(
        default_factory=lambda: {name: Decimal("0") for name in NUMERIC_SUM_COLS.values()}
    )
    first_row: Optional[Tuple[str, ...]] = None
    last_row: Optional[Tuple[str, ...]] = None
    sha256: str = ""
    error: Optional[str] = None

    @property
    def min_belegdat_str(self) -> str:
        return format_excel_date(self.min_belegdat) if self.min_belegdat is not None else "–"

    @property
    def max_belegdat_str(self) -> str:
        return format_excel_date(self.max_belegdat) if self.max_belegdat is not None else "–"

    @property
    def date_range_str(self) -> str:
        if self.min_belegdat is None or self.max_belegdat is None:
            return "–"
        if self.min_belegdat_str == self.max_belegdat_str:
            return self.min_belegdat_str
        return f"{self.min_belegdat_str} – {self.max_belegdat_str}"


@dataclass
class VerificationCheck:
    """Ein einzelner Prüfpunkt im Nachprüfungsbericht."""

    name: str
    passed: bool
    expected: str
    actual: str
    detail: str = ""


@dataclass
class MergeReport:
    """Vollständiger Bericht über Zusammenführung und unabhängige Nachprüfung."""

    output_path: str
    output_size: int
    source_files: List[FileInspection]
    output_inspection: FileInspection
    checks: List[VerificationCheck]
    duration_seconds: float
    passed: bool
    output_format: str = "xlsx"
    format_description: str = "Excel (.xlsx)"

    def format_text(self) -> str:
        """Erzeugt einen übersichtlichen, deutschsprachigen Prüfbericht."""
        lines: List[str] = []
        status_banner = (
            "✓ PRÜFUNG BESTANDEN – Alle Daten wurden vollständig und korrekt verbunden."
            if self.passed
            else "✗ PRÜFUNG FEHLGESCHLAGEN – Bitte Details unten prüfen!"
        )
        lines.append(status_banner)
        lines.append("=" * 78)
        lines.append(f"Zieldatei:      {self.output_path}")
        lines.append(f"Dateiformat:    {self.format_description}")
        lines.append(f"Dateigröße:     {format_filesize(self.output_size)}")
        lines.append(f"Quelldateien:   {len(self.source_files)}")
        lines.append(f"Laufzeit:       {self.duration_seconds:.2f} Sekunden")
        lines.append("")

        lines.append("1. VERARBEITETE QUELLDATEIEN (in zusammengeführter Reihenfolge)")
        lines.append("-" * 78)
        for idx, src in enumerate(self.source_files, 1):
            lines.append(
                f"  {idx:>2}. {src.filename:<32} "
                f"{format_int(src.data_rows):>10} Zeilen   ({src.date_range_str})"
            )
        lines.append("")

        lines.append("2. AUTOMATISCHE NACHPRÜFUNG (Zieldatei unabhängig neu eingelesen)")
        lines.append("-" * 78)
        for chk in self.checks:
            mark = "[OK]    " if chk.passed else "[FEHLER]"
            lines.append(f"  {mark} {chk.name}")
            if chk.detail:
                lines.append(f"           {chk.detail}")
            else:
                lines.append(f"           Soll: {chk.expected}  |  Ist: {chk.actual}")
        lines.append("")

        lines.append("3. KONTROLLSUMMEN-ABGLEICH (Quelle gesamt vs. Zieldatei)")
        lines.append("-" * 78)
        lines.append(
            f"  {'Spalte':<16} {'Soll (Quellen)':>18} {'Ist (Zieldatei)':>18} {'Differenz':>14}  Status"
        )
        lines.append(f"  {'-' * 16} {'-' * 18} {'-' * 18} {'-' * 14}  ------")
        for col_name in NUMERIC_SUM_COLS.values():
            expected_sum = sum(
                (src.sums.get(col_name, Decimal("0")) for src in self.source_files),
                Decimal("0"),
            )
            actual_sum = self.output_inspection.sums.get(col_name, Decimal("0"))
            diff = actual_sum - expected_sum
            ok = diff == Decimal("0")
            decimals = 0 if col_name == "MENGE" and expected_sum == int(expected_sum) else 2
            lines.append(
                f"  {col_name:<16} "
                f"{format_decimal(expected_sum, decimals):>18} "
                f"{format_decimal(actual_sum, decimals):>18} "
                f"{format_decimal(diff, decimals):>14}  "
                f"{'OK' if ok else 'ABWEICHUNG!'}"
            )
        return "\n".join(lines)


class MergeCancelledError(Exception):
    """Wird ausgelöst, wenn der Nutzer den Vorgang abbricht."""


def col_letters_to_index(letters: str) -> int:
    """Konvertiert Excel-Spaltenbuchstaben ('A' -> 0, 'Q' -> 16, 'AA' -> 26)."""
    idx = 0
    for ch in letters.upper():
        idx = idx * 26 + (ord(ch) - ord("A") + 1)
    return idx - 1


def index_to_col_letters(idx: int) -> str:
    """Konvertiert 0-basierten Spaltenindex in Excel-Buchstaben (0 -> 'A', 16 -> 'Q')."""
    result: List[str] = []
    n = idx + 1
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result.append(chr(ord("A") + rem))
    return "".join(reversed(result))


def excel_serial_to_datetime(serial: float) -> datetime:
    """Wandelt eine Excel-Seriennummer (1900-System) in ein Python-datetime um."""
    return _EXCEL_EPOCH_1900 + timedelta(days=serial)


def format_excel_date(serial: float) -> str:
    """Formatiert eine Excel-Seriennummer als deutsches Datum (TT.MM.JJJJ)."""
    return excel_serial_to_datetime(serial).strftime("%d.%m.%Y")


def format_excel_datetime(serial: float, fmt: str) -> str:
    """Formatiert eine Excel-Seriennummer sekundengenau als Datums-/Zeitstring."""
    total_seconds = round(serial * 86400)
    dt = _EXCEL_EPOCH_1900 + timedelta(seconds=total_seconds)
    return dt.strftime(fmt)


def datetime_to_excel_serial(dt: datetime) -> float:
    """Wandelt ein Python-datetime zurück in eine Excel-Seriennummer (1900-System)."""
    return (dt - _EXCEL_EPOCH_1900).total_seconds() / 86400.0


def format_int(value: int) -> str:
    """Formatiert ganze Zahlen mit deutschem Tausenderpunkt."""
    return f"{value:,}".replace(",", ".")


def format_decimal(value: Decimal, decimals: int = 2) -> str:
    """Formatiert Dezimalzahlen im deutschen Format (1.234.567,89)."""
    quant = f"{value:,.{decimals}f}"
    return quant.replace(",", "_").replace(".", ",").replace("_", ".")


def format_filesize(size_bytes: int) -> str:
    """Formatiert Dateigrößen menschenlesbar."""
    if size_bytes < 1024:
        return f"{size_bytes} B"
    if size_bytes < 1024 * 1024:
        return f"{size_bytes / 1024:.1f} KB"
    return f"{size_bytes / (1024 * 1024):.2f} MB"


def _sanitize_xml_text(text: str) -> str:
    """Entfernt XML-1.0-inkompatible Steuerzeichen und maskiert Sonderzeichen."""
    cleaned = _ILLEGAL_XML_RE.sub("", text)
    return xml_escape(cleaned)


def _compute_sha256(path: str) -> str:
    """Berechnet den SHA-256-Hash einer Datei für exakte Duplikaterkennung."""
    h = hashlib.sha256()
    with open(path, "rb") as f:
        for chunk in iter(lambda: f.read(1024 * 1024), b""):
            h.update(chunk)
    return h.hexdigest()


def _resolve_first_sheet(zf: zipfile.ZipFile) -> Tuple[str, str, int, bool]:
    """Ermittelt Zielpfad und Namen des ersten Arbeitsblatts sowie date1904-Flag."""
    wb_root = ET.fromstring(zf.read("xl/workbook.xml"))

    date1904 = False
    wb_pr = wb_root.find(f"{{{MAIN_NS}}}workbookPr")
    if wb_pr is not None:
        d1904_attr = wb_pr.attrib.get("date1904", "").lower()
        date1904 = d1904_attr in ("1", "true")

    sheets = wb_root.findall(f".//{{{MAIN_NS}}}sheet")
    if not sheets:
        raise ValueError("Die Excel-Datei enthält kein Arbeitsblatt.")

    first_sheet = sheets[0]
    sheet_name = first_sheet.attrib.get("name", "Sheet1")
    rel_id = first_sheet.attrib.get(f"{{{REL_NS}}}id")

    target_path = "xl/worksheets/sheet1.xml"
    if rel_id and "xl/_rels/workbook.xml.rels" in zf.namelist():
        rels_root = ET.fromstring(zf.read("xl/_rels/workbook.xml.rels"))
        for rel in rels_root.findall(f"{{{PKG_REL_NS}}}Relationship"):
            if rel.attrib.get("Id") == rel_id:
                raw_target = rel.attrib.get("Target", "")
                if raw_target.startswith("/"):
                    target_path = raw_target.lstrip("/")
                else:
                    target_path = posixpath.normpath(posixpath.join("xl", raw_target))
                break

    if target_path not in zf.namelist():
        raise ValueError(f"Arbeitsblatt-XML '{target_path}' nicht im Archiv gefunden.")

    return target_path, sheet_name, len(sheets), date1904


def _load_shared_strings(zf: zipfile.ZipFile) -> List[str]:
    """Liest xl/sharedStrings.xml speicherschonend über iterparse."""
    if "xl/sharedStrings.xml" not in zf.namelist():
        return []

    si_tag = f"{{{MAIN_NS}}}si"
    t_tag = f"{{{MAIN_NS}}}t"
    strings: List[str] = []

    with zf.open("xl/sharedStrings.xml") as stream:
        for _event, elem in ET.iterparse(stream, events=("end",)):
            if elem.tag == si_tag:
                parts = [t.text or "" for t in elem.iter(t_tag)]
                strings.append("".join(parts))
                elem.clear()
    return strings


def iter_xlsx_rows(
    path: str,
) -> Tuple[str, int, Iterator[List[Cell]]]:
    """Öffnet eine .xlsx-Datei und liefert (sheet_name, sheet_count, row_iterator).

    Hinweis: Der zurückgegebene Generator schließt das ZIP-Archiv automatisch
    beim Beenden oder Garbage-Collection.
    """
    zf = zipfile.ZipFile(path, "r")
    try:
        sheet_path, sheet_name, sheet_count, date1904 = _resolve_first_sheet(zf)
    except Exception:
        zf.close()
        raise

    def _row_generator() -> Iterator[List[Cell]]:
        row_tag = f"{{{MAIN_NS}}}row"
        c_tag = f"{{{MAIN_NS}}}c"
        v_tag = f"{{{MAIN_NS}}}v"
        is_tag = f"{{{MAIN_NS}}}is"
        t_tag = f"{{{MAIN_NS}}}t"

        try:
            shared = _load_shared_strings(zf)
            with zf.open(sheet_path) as stream:
                for _event, elem in ET.iterparse(stream, events=("end",)):
                    if elem.tag != row_tag:
                        continue

                    cells_by_idx: Dict[int, Cell] = {}
                    max_col = -1
                    next_col = 0

                    for c in elem:
                        if c.tag != c_tag:
                            continue

                        ref = c.attrib.get("r", "")
                        if ref:
                            m = _CELL_COL_RE.match(ref)
                            col_idx = col_letters_to_index(m.group(1)) if m else next_col
                        else:
                            col_idx = next_col
                        next_col = col_idx + 1

                        cell_t = c.attrib.get("t", "")
                        v_elem = c.find(v_tag)
                        v_text = v_elem.text if (v_elem is not None and v_elem.text is not None) else None

                        cell_val: Cell = ("", None)
                        if cell_t == "s":
                            if v_text is not None:
                                s_idx = int(v_text)
                                text = shared[s_idx] if 0 <= s_idx < len(shared) else ""
                                cell_val = ("s", text)
                        elif cell_t == "inlineStr":
                            is_elem = c.find(is_tag)
                            if is_elem is not None:
                                text = "".join(t.text or "" for t in is_elem.iter(t_tag))
                                cell_val = ("s", text)
                        elif cell_t == "str":
                            if v_text is not None:
                                cell_val = ("s", v_text)
                        elif cell_t == "b":
                            if v_text is not None:
                                cell_val = ("b", v_text)
                        elif cell_t == "e":
                            if v_text is not None:
                                cell_val = ("e", v_text)
                        else:
                            # Standard-Zelltyp in OOXML ist numerisch ('n' oder leer)
                            if v_text is not None and v_text != "":
                                num_str = v_text
                                if date1904 and col_idx in DATE_COL_INDICES:
                                    try:
                                        num_str = str(Decimal(num_str) + _DAYS_1904_OFFSET)
                                    except InvalidOperation:
                                        pass
                                cell_val = ("n", num_str)

                        if cell_val[1] is not None:
                            cells_by_idx[col_idx] = cell_val
                            if col_idx > max_col:
                                max_col = col_idx

                    elem.clear()

                    if max_col < 0:
                        continue  # Komplett leere Zeile überspringen

                    row_list: List[Cell] = [("", None)] * (max_col + 1)
                    for idx, val in cells_by_idx.items():
                        row_list[idx] = val
                    yield row_list
        finally:
            zf.close()

    return sheet_name, sheet_count, _row_generator()


def _normalize_row_for_fingerprint(row: Sequence[Cell], num_cols: int) -> Tuple[str, ...]:
    """Erstellt einen normierten Vergleichs-Fingerprint einer Datenzeile."""
    result: List[str] = []
    for idx in range(num_cols):
        if idx >= len(row):
            result.append("")
            continue
        t, val = row[idx]
        if val is None:
            result.append("")
        elif t == "n":
            try:
                # Normalisiert z. B. "1.0" vs "1" ohne Präzisionsverlust
                d = Decimal(val.strip()).normalize()
                result.append(format(d, "f"))
            except InvalidOperation:
                result.append(val.strip())
        else:
            result.append(val)
    return tuple(result)


def inspect_xlsx(path: str, compute_hash: bool = True) -> FileInspection:
    """Analysiert eine .xlsx-Datei in einem einzigen Streaming-Durchlauf."""
    abs_path = str(Path(path).resolve())
    filename = os.path.basename(abs_path)
    info = FileInspection(path=abs_path, filename=filename)

    if not os.path.isfile(abs_path):
        info.error = f"Datei nicht gefunden: {abs_path}"
        return info

    info.file_size = os.path.getsize(abs_path)

    try:
        if compute_hash:
            info.sha256 = _compute_sha256(abs_path)

        sheet_name, sheet_count, rows_iter = iter_xlsx_rows(abs_path)
        info.sheet_name = sheet_name
        info.sheet_count = sheet_count

        header_row: Optional[List[Cell]] = None
        num_cols = len(EXPECTED_HEADERS)
        sums: Dict[str, Decimal] = {name: Decimal("0") for name in NUMERIC_SUM_COLS.values()}
        data_rows = 0
        min_date: Optional[float] = None
        max_date: Optional[float] = None
        first_row_fp: Optional[Tuple[str, ...]] = None
        last_row_fp: Optional[Tuple[str, ...]] = None

        for row in rows_iter:
            if header_row is None:
                header_row = row
                info.headers = tuple((val or "").strip() for _t, val in row)
                num_cols = max(len(info.headers), len(EXPECTED_HEADERS))
                continue

            data_rows += 1

            # Datumsspalte A (BELEGDAT)
            if len(row) > 0 and row[0][0] == "n" and row[0][1] is not None:
                try:
                    d_val = float(row[0][1])
                    if min_date is None or d_val < min_date:
                        min_date = d_val
                    if max_date is None or d_val > max_date:
                        max_date = d_val
                except ValueError:
                    pass

            # Kontrollsummen für die 5 Kennzahl-Spalten
            for col_idx, col_name in NUMERIC_SUM_COLS.items():
                if col_idx < len(row) and row[col_idx][1] is not None:
                    raw = row[col_idx][1].strip()
                    if raw:
                        try:
                            sums[col_name] += Decimal(raw)
                        except InvalidOperation:
                            pass

            if first_row_fp is None:
                first_row_fp = _normalize_row_for_fingerprint(row, num_cols)
            last_row_fp = _normalize_row_for_fingerprint(row, num_cols)

        info.data_rows = data_rows
        info.min_belegdat = min_date
        info.max_belegdat = max_date
        info.sums = sums
        info.first_row = first_row_fp
        info.last_row = last_row_fp

        if header_row is None:
            info.error = "Die Datei ist leer (keine Kopfzeile gefunden)."
    except zipfile.BadZipFile:
        info.error = "Ungültige oder beschädigte .xlsx-Datei (kein gültiges ZIP/OOXML-Archiv)."
    except Exception as exc:
        info.error = f"Fehler beim Lesen der Datei: {exc}"

    return info


def _format_csv_number(raw_val: str, decimal_sep: str) -> str:
    """Formatiert einen numerischen XML-Wert exakt für CSV (ohne Präzisionsverlust)."""
    s = raw_val.strip()
    if not s:
        return ""
    if "e" in s or "E" in s:
        try:
            s = format(Decimal(s).normalize(), "f")
        except InvalidOperation:
            pass
    if decimal_sep == ",":
        return s.replace(".", ",")
    return s


def _normalize_csv_row_for_fingerprint(
    row: Sequence[str],
    num_cols: int,
    profile: CsvProfile,
) -> Tuple[str, ...]:
    """Erstellt einen normierten Vergleichs-Fingerprint einer CSV-Datenzeile."""
    numeric_indices = set(NUMERIC_SUM_COLS.keys()) | set(INTEGER_COL_INDICES)
    result: List[str] = []
    for idx in range(num_cols):
        val = row[idx] if idx < len(row) else ""
        if not val:
            result.append("")
            continue
        if idx in numeric_indices:
            norm_num = val.strip().replace(profile.decimal_sep, ".") if profile.decimal_sep != "." else val.strip()
            try:
                d = Decimal(norm_num).normalize()
                result.append(format(d, "f"))
            except InvalidOperation:
                result.append(val)
        else:
            result.append(val)
    return tuple(result)


def _convert_source_fingerprint_for_csv(
    source_fp: Optional[Tuple[str, ...]],
    profile: CsvProfile,
) -> Optional[Tuple[str, ...]]:
    """Wandelt die Datums-Seriennummern eines Quell-Fingerprints in CSV-Zeitstempel um."""
    if source_fp is None:
        return None
    converted = list(source_fp)
    for idx in DATE_COL_INDICES:
        if idx < len(converted) and converted[idx]:
            try:
                converted[idx] = format_excel_datetime(float(converted[idx]), profile.date_fmt)
            except ValueError:
                pass
    return tuple(converted)


def inspect_csv(path: str, csv_profile_key: str = "standard") -> FileInspection:
    """Liest eine erzeugte CSV-Datei unabhängig ein und prüft Zeilen, Summen & Zeitraum."""
    abs_path = str(Path(path).resolve())
    filename = os.path.basename(abs_path)
    info = FileInspection(path=abs_path, filename=filename)

    if not os.path.isfile(abs_path):
        info.error = f"Datei nicht gefunden: {abs_path}"
        return info

    profile = CSV_PROFILES.get(csv_profile_key, CSV_PROFILES["standard"])
    info.file_size = os.path.getsize(abs_path)

    try:
        with open(abs_path, "r", encoding=profile.encoding, newline="") as f:
            reader = csv.reader(f, delimiter=profile.delimiter)
            header_row = next(reader, None)
            if header_row is None:
                info.error = "Die CSV-Datei ist leer (keine Kopfzeile gefunden)."
                return info

            info.headers = tuple(col.strip() for col in header_row)
            num_cols = max(len(info.headers), len(EXPECTED_HEADERS))

            sums: Dict[str, Decimal] = {name: Decimal("0") for name in NUMERIC_SUM_COLS.values()}
            data_rows = 0
            min_date: Optional[float] = None
            max_date: Optional[float] = None
            first_row_fp: Optional[Tuple[str, ...]] = None
            last_row_fp: Optional[Tuple[str, ...]] = None

            for row in reader:
                if not row or all(cell == "" for cell in row):
                    continue
                data_rows += 1

                # Datumsspalte A (BELEGDAT)
                if len(row) > 0 and row[0].strip():
                    try:
                        dt = datetime.strptime(row[0].strip(), profile.date_fmt)
                        d_val = datetime_to_excel_serial(dt)
                        if min_date is None or d_val < min_date:
                            min_date = d_val
                        if max_date is None or d_val > max_date:
                            max_date = d_val
                    except ValueError:
                        pass

                # Kontrollsummen für die 5 Kennzahl-Spalten
                for col_idx, col_name in NUMERIC_SUM_COLS.items():
                    if col_idx < len(row):
                        raw = row[col_idx].strip()
                        if raw:
                            if profile.decimal_sep != ".":
                                raw = raw.replace(profile.decimal_sep, ".")
                            try:
                                sums[col_name] += Decimal(raw)
                            except InvalidOperation:
                                pass

                if first_row_fp is None:
                    first_row_fp = _normalize_csv_row_for_fingerprint(row, num_cols, profile)
                last_row_fp = _normalize_csv_row_for_fingerprint(row, num_cols, profile)

            info.data_rows = data_rows
            info.min_belegdat = min_date
            info.max_belegdat = max_date
            info.sums = sums
            info.first_row = first_row_fp
            info.last_row = last_row_fp
    except Exception as exc:
        info.error = f"Fehler beim Lesen der CSV-Datei: {exc}"

    return info


def _build_styles_xml() -> str:
    """Erzeugt eine saubere styles.xml (Header, Datum dd.MM.yyyy hh:mm:ss, Text, Zahlen)."""
    # Style-Indizes (cellXfs):
    # 0: Standard
    # 1: Kopfzeile (fett, hellblauer Hintergrund, Rahmen)
    # 2: Datum gerade Zeile (dd.MM.yyyy hh:mm:ss)
    # 3: Text gerade Zeile (Format '@', damit ARTIKELNR/WGR nie umformatiert werden)
    # 4: Zahl gerade Zeile
    # 5: Datum ungerade Zeile (Zebra)
    # 6: Text ungerade Zeile (Zebra)
    # 7: Zahl ungerade Zeile (Zebra)
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<styleSheet xmlns="{MAIN_NS}">'
        '<numFmts count="1">'
        '<numFmt numFmtId="164" formatCode="dd.MM.yyyy hh:mm:ss"/>'
        "</numFmts>"
        '<fonts count="2">'
        '<font><sz val="10"/><color rgb="FF000000"/><name val="Calibri"/></font>'
        '<font><b/><sz val="10"/><color rgb="FF00156E"/><name val="Calibri"/></font>'
        "</fonts>"
        '<fills count="4">'
        '<fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFE3EEFF"/><bgColor indexed="64"/></patternFill></fill>'
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF7FAFF"/><bgColor indexed="64"/></patternFill></fill>'
        "</fills>"
        '<borders count="2">'
        "<border><left/><right/><top/><bottom/><diagonal/></border>"
        '<border>'
        '<left style="thin"><color rgb="FFD0D7DE"/></left>'
        '<right style="thin"><color rgb="FFD0D7DE"/></right>'
        '<top style="thin"><color rgb="FFD0D7DE"/></top>'
        '<bottom style="thin"><color rgb="FF9AA7B8"/></bottom>'
        "<diagonal/>"
        "</border>"
        "</borders>"
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>'
        '<cellXfs count="8">'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1">'
        '<alignment horizontal="left" vertical="center"/>'
        "</xf>"
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="49" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>'
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>'
        '<xf numFmtId="164" fontId="0" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>'
        '<xf numFmtId="49" fontId="0" fillId="3" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>'
        '<xf numFmtId="0" fontId="0" fillId="3" borderId="0" xfId="0" applyFill="1"/>'
        "</cellXfs>"
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )


def _build_content_types_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        '<Default Extension="xml" ContentType="application/xml"/>'
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>'
        '<Override PartName="/xl/worksheets/sheet1.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>'
        '<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>'
        '<Override PartName="/docProps/core.xml" ContentType="application/vnd.openxmlformats-package.core-properties+xml"/>'
        "</Types>"
    )


def _build_root_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties" Target="docProps/core.xml"/>'
        "</Relationships>"
    )


def _build_workbook_xml(sheet_name: str) -> str:
    safe_name = _sanitize_xml_text(sheet_name[:31])
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<workbook xmlns="{MAIN_NS}" xmlns:r="{REL_NS}">'
        "<sheets>"
        f'<sheet name="{safe_name}" sheetId="1" r:id="rId1"/>'
        "</sheets>"
        "</workbook>"
    )


def _build_workbook_rels_xml() -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        f'<Relationships xmlns="{PKG_REL_NS}">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        '<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>'
        '<Relationship Id="rId3" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/sharedStrings" Target="sharedStrings.xml"/>'
        "</Relationships>"
    )


def _build_core_props_xml() -> str:
    now_iso = datetime.now(timezone.utc).strftime("%Y-%m-%dT%H:%M:%SZ")
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
        '<cp:coreProperties xmlns:cp="http://schemas.openxmlformats.org/package/2006/metadata/core-properties" '
        'xmlns:dc="http://purl.org/dc/elements/1.1/" '
        'xmlns:dcterms="http://purl.org/dc/terms/" '
        'xmlns:xsi="http://www.w3.org/2001/XMLSchema-instance">'
        "<dc:creator>Positionsjournal-Verbinder</dc:creator>"
        "<cp:lastModifiedBy>Positionsjournal-Verbinder</cp:lastModifiedBy>"
        f'<dcterms:created xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:created>'
        f'<dcterms:modified xsi:type="dcterms:W3CDTF">{now_iso}</dcterms:modified>'
        "</cp:coreProperties>"
    )


def merge_and_verify(
    source_inspections: Sequence[FileInspection],
    output_path: str,
    sheet_name: str = "Positionsjournal",
    progress_callback: Optional[ProgressCallback] = None,
    cancel_event: Optional[threading.Event] = None,
    output_format: Optional[str] = None,
    csv_profile_key: str = "standard",
) -> MergeReport:
    """Verbindet die übergebenen Excel-Dateien als .xlsx oder .csv und prüft das Ergebnis unabhängig nach."""
    if not source_inspections:
        raise ValueError("Es wurden keine Quelldateien zum Zusammenführen angegeben.")

    start_time = time.monotonic()
    out_path = str(Path(output_path).resolve())
    out_dir = os.path.dirname(out_path)
    os.makedirs(out_dir, exist_ok=True)

    fmt = (output_format or ("csv" if out_path.lower().endswith(".csv") else "xlsx")).lower()
    if fmt not in ("xlsx", "csv"):
        raise ValueError(f"Nicht unterstütztes Zielformat: {fmt}")

    # Schutz: Quelldatei darf nicht direkt überschrieben werden
    source_paths_resolved = {str(Path(s.path).resolve()) for s in source_inspections}
    if out_path in source_paths_resolved:
        raise ValueError(
            "Die Zieldatei darf nicht identisch mit einer der Quelldateien sein. "
            "Bitte wähle einen neuen Dateinamen."
        )

    expected_total_data_rows = sum(s.data_rows for s in source_inspections)

    def check_cancelled() -> None:
        if cancel_event is not None and cancel_event.is_set():
            raise MergeCancelledError("Vorgang durch Benutzer abgebrochen.")

    if fmt == "csv":
        profile = CSV_PROFILES.get(csv_profile_key, CSV_PROFILES["standard"])
        _write_merged_csv(
            source_inspections=source_inspections,
            out_path=out_path,
            out_dir=out_dir,
            expected_total_data_rows=expected_total_data_rows,
            profile=profile,
            progress_callback=progress_callback,
            check_cancelled=check_cancelled,
        )

        if progress_callback:
            progress_callback(
                "verify",
                expected_total_data_rows,
                max(1, expected_total_data_rows),
                "Prüfe gespeicherte CSV-Datei unabhängig nach…",
            )

        output_inspection = inspect_csv(out_path, csv_profile_key=profile.key)
        checks = _verify_output(
            source_inspections,
            output_inspection,
            output_format="csv",
            csv_profile=profile,
        )
        all_passed = all(c.passed for c in checks) and output_inspection.error is None
        duration = time.monotonic() - start_time
        return MergeReport(
            output_path=out_path,
            output_size=os.path.getsize(out_path),
            source_files=list(source_inspections),
            output_inspection=output_inspection,
            checks=checks,
            duration_seconds=duration,
            passed=all_passed,
            output_format="csv",
            format_description=f"CSV – {profile.label}",
        )

    if expected_total_data_rows > EXCEL_MAX_DATA_ROWS:
        raise ValueError(
            f"Gesamtzeilenanzahl ({format_int(expected_total_data_rows)}) überschreitet "
            f"das Excel-Maximum von {format_int(EXCEL_MAX_DATA_ROWS)} Datenzeilen. "
            f"Wähle alternativ das Zielformat CSV (.csv)."
        )

    headers = source_inspections[0].headers
    num_cols = len(headers)
    col_letters = [index_to_col_letters(i) for i in range(num_cols)]

    shared_map: Dict[str, int] = {}
    shared_count_refs = 0

    def intern_string(text: str) -> int:
        nonlocal shared_count_refs
        shared_count_refs += 1
        idx = shared_map.get(text)
        if idx is None:
            idx = len(shared_map)
            shared_map[text] = idx
        return idx

    # Temporäre Dateien für atomares Schreiben und saubere ZIP-Header
    tmp_sheet_fd, tmp_sheet_path = tempfile.mkstemp(prefix=".pj_sheet_", suffix=".xml", dir=out_dir)
    tmp_sst_fd, tmp_sst_path = tempfile.mkstemp(prefix=".pj_sst_", suffix=".xml", dir=out_dir)
    tmp_xlsx_fd, tmp_xlsx_path = tempfile.mkstemp(prefix=".pj_out_", suffix=".xlsx", dir=out_dir)
    os.close(tmp_sheet_fd)
    os.close(tmp_sst_fd)
    os.close(tmp_xlsx_fd)

    written_data_rows = 0
    try:
        # 1. Arbeitsblatt-XML streamend erzeugen
        with open(tmp_sheet_path, "w", encoding="utf-8", buffering=1024 * 1024) as sf:
            last_col_letter = col_letters[-1]
            total_xml_rows_est = expected_total_data_rows + 1
            sf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            sf.write(f'<worksheet xmlns="{MAIN_NS}">')
            sf.write(f'<dimension ref="A1:{last_col_letter}{total_xml_rows_est}"/>')
            sf.write(
                "<sheetViews>"
                '<sheetView tabSelected="1" workbookViewId="0">'
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                "</sheetView>"
                "</sheetViews>"
            )
            sf.write('<sheetFormatPr defaultRowHeight="15"/>')
            sf.write("<cols>")
            for idx in range(num_cols):
                width = _DEFAULT_COL_WIDTHS[idx] if idx < len(_DEFAULT_COL_WIDTHS) else 15.0
                sf.write(
                    f'<col min="{idx + 1}" max="{idx + 1}" width="{width}" customWidth="1"/>'
                )
            sf.write("</cols>")
            sf.write("<sheetData>")

            # Kopfzeile (Zeile 1)
            header_cells: List[str] = []
            for idx, h_text in enumerate(headers):
                s_idx = intern_string(h_text)
                header_cells.append(f'<c r="{col_letters[idx]}1" t="s" s="1"><v>{s_idx}</v></c>')
            sf.write(f'<row r="1" ht="20" customHeight="1">{"".join(header_cells)}</row>')

            row_num = 1
            progress_step = max(1, expected_total_data_rows // 100)

            for file_idx, src in enumerate(source_inspections, 1):
                check_cancelled()
                if progress_callback:
                    progress_callback(
                        "merge",
                        written_data_rows,
                        max(1, expected_total_data_rows),
                        f"Verarbeite Datei {file_idx}/{len(source_inspections)}: {src.filename}…",
                    )

                _sname, _scount, rows_iter = iter_xlsx_rows(src.path)
                is_first_row = True
                for row in rows_iter:
                    if is_first_row:
                        is_first_row = False
                        continue  # Kopfzeile der Quelldatei überspringen

                    row_num += 1
                    written_data_rows += 1
                    is_odd_data_row = (written_data_rows % 2) == 0  # dezentes Zebra ab 2. Datenzeile
                    date_style = "5" if is_odd_data_row else "2"
                    text_style = "6" if is_odd_data_row else "3"
                    num_style = "7" if is_odd_data_row else "4"

                    row_parts: List[str] = [f'<row r="{row_num}">']
                    limit = min(len(row), num_cols)
                    for idx in range(limit):
                        cell_t, val = row[idx]
                        if val is None:
                            continue
                        ref = f"{col_letters[idx]}{row_num}"
                        if cell_t == "n":
                            style_id = date_style if idx in DATE_COL_INDICES else num_style
                            row_parts.append(f'<c r="{ref}" s="{style_id}"><v>{val}</v></c>')
                        elif cell_t == "b":
                            row_parts.append(f'<c r="{ref}" t="b" s="{num_style}"><v>{val}</v></c>')
                        elif cell_t == "e":
                            row_parts.append(f'<c r="{ref}" t="e" s="{text_style}"><v>{val}</v></c>')
                        else:
                            s_idx = intern_string(val)
                            row_parts.append(f'<c r="{ref}" t="s" s="{text_style}"><v>{s_idx}</v></c>')
                    row_parts.append("</row>")
                    sf.write("".join(row_parts))

                    if written_data_rows % progress_step == 0:
                        check_cancelled()
                        if progress_callback:
                            progress_callback(
                                "merge",
                                written_data_rows,
                                max(1, expected_total_data_rows),
                                f"Verarbeite {src.filename} ({format_int(written_data_rows)} / {format_int(expected_total_data_rows)} Zeilen)…",
                            )

            sf.write("</sheetData>")
            sf.write(f'<autoFilter ref="A1:{last_col_letter}{row_num}"/>')
            sf.write("</worksheet>")

        check_cancelled()
        if progress_callback:
            progress_callback(
                "pack",
                expected_total_data_rows,
                max(1, expected_total_data_rows),
                "Erstelle komprimierte Excel-Datei (.xlsx)…",
            )

        # 2. sharedStrings.xml schreiben
        with open(tmp_sst_path, "w", encoding="utf-8", buffering=1024 * 1024) as sstf:
            sstf.write('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>')
            sstf.write(
                f'<sst xmlns="{MAIN_NS}" count="{shared_count_refs}" uniqueCount="{len(shared_map)}">'
            )
            for text in shared_map:
                escaped = _sanitize_xml_text(text)
                if escaped != escaped.strip() or "\n" in escaped or "\t" in escaped:
                    sstf.write(f'<si><t xml:space="preserve">{escaped}</t></si>')
                else:
                    sstf.write(f"<si><t>{escaped}</t></si>")
            sstf.write("</sst>")

        # 3. Finale .xlsx-ZIP-Datei packen
        with zipfile.ZipFile(tmp_xlsx_path, "w", compression=zipfile.ZIP_DEFLATED, compresslevel=6) as zout:
            zout.writestr("[Content_Types].xml", _build_content_types_xml())
            zout.writestr("_rels/.rels", _build_root_rels_xml())
            zout.writestr("docProps/core.xml", _build_core_props_xml())
            zout.writestr("xl/workbook.xml", _build_workbook_xml(sheet_name))
            zout.writestr("xl/_rels/workbook.xml.rels", _build_workbook_rels_xml())
            zout.writestr("xl/styles.xml", _build_styles_xml())
            zout.write(tmp_sst_path, "xl/sharedStrings.xml")
            zout.write(tmp_sheet_path, "xl/worksheets/sheet1.xml")

        check_cancelled()

        # 4. Atomar an Zielort verschieben
        os.replace(tmp_xlsx_path, out_path)
        tmp_xlsx_path = ""  # nicht mehr im finally löschen
    finally:
        for p in (tmp_sheet_path, tmp_sst_path, tmp_xlsx_path):
            if p and os.path.exists(p):
                try:
                    os.remove(p)
                except OSError:
                    pass

    # 5. Unabhängige Nachprüfung: Zieldatei komplett neu einlesen & abgleichen
    if progress_callback:
        progress_callback(
            "verify",
            expected_total_data_rows,
            max(1, expected_total_data_rows),
            "Prüfe gespeicherte Zieldatei unabhängig nach…",
        )

    output_inspection = inspect_xlsx(out_path, compute_hash=False)
    checks = _verify_output(source_inspections, output_inspection, output_format="xlsx")
    all_passed = all(c.passed for c in checks) and output_inspection.error is None
    duration = time.monotonic() - start_time

    return MergeReport(
        output_path=out_path,
        output_size=os.path.getsize(out_path),
        source_files=list(source_inspections),
        output_inspection=output_inspection,
        checks=checks,
        duration_seconds=duration,
        passed=all_passed,
        output_format="xlsx",
        format_description="Excel (.xlsx)",
    )


def _write_merged_csv(
    source_inspections: Sequence[FileInspection],
    out_path: str,
    out_dir: str,
    expected_total_data_rows: int,
    profile: CsvProfile,
    progress_callback: Optional[ProgressCallback],
    check_cancelled: Callable[[], None],
) -> None:
    """Schreibt alle Quelldateien streamend und atomar in eine CSV-Datei."""
    headers = source_inspections[0].headers
    num_cols = len(headers)

    tmp_csv_fd, tmp_csv_path = tempfile.mkstemp(prefix=".pj_out_", suffix=".csv", dir=out_dir)
    os.close(tmp_csv_fd)

    written_data_rows = 0
    progress_step = max(1, expected_total_data_rows // 100)

    try:
        with open(tmp_csv_path, "w", encoding=profile.encoding, newline="", buffering=1024 * 1024) as f:
            writer = csv.writer(f, delimiter=profile.delimiter, lineterminator="\r\n")
            writer.writerow(headers)

            for file_idx, src in enumerate(source_inspections, 1):
                check_cancelled()
                if progress_callback:
                    progress_callback(
                        "merge",
                        written_data_rows,
                        max(1, expected_total_data_rows),
                        f"Verarbeite Datei {file_idx}/{len(source_inspections)}: {src.filename}…",
                    )

                _sname, _scount, rows_iter = iter_xlsx_rows(src.path)
                is_first_row = True
                for row in rows_iter:
                    if is_first_row:
                        is_first_row = False
                        continue

                    written_data_rows += 1
                    out_row: List[str] = [""] * num_cols
                    limit = min(len(row), num_cols)
                    for idx in range(limit):
                        cell_t, val = row[idx]
                        if val is None:
                            continue
                        if cell_t == "n":
                            if idx in DATE_COL_INDICES:
                                try:
                                    out_row[idx] = format_excel_datetime(float(val), profile.date_fmt)
                                except ValueError:
                                    out_row[idx] = val
                            else:
                                out_row[idx] = _format_csv_number(val, profile.decimal_sep)
                        else:
                            out_row[idx] = val
                    writer.writerow(out_row)

                    if written_data_rows % progress_step == 0:
                        check_cancelled()
                        if progress_callback:
                            progress_callback(
                                "merge",
                                written_data_rows,
                                max(1, expected_total_data_rows),
                                f"Schreibe CSV aus {src.filename} ({format_int(written_data_rows)} / {format_int(expected_total_data_rows)} Zeilen)…",
                            )

        check_cancelled()
        os.replace(tmp_csv_path, out_path)
        tmp_csv_path = ""
    finally:
        if tmp_csv_path and os.path.exists(tmp_csv_path):
            try:
                os.remove(tmp_csv_path)
            except OSError:
                pass


def _verify_output(
    sources: Sequence[FileInspection],
    output: FileInspection,
    output_format: str = "xlsx",
    csv_profile: Optional[CsvProfile] = None,
) -> List[VerificationCheck]:
    """Vergleicht die unabhängig eingelesene Zieldatei (.xlsx oder .csv) gegen die Quelldateien."""
    checks: List[VerificationCheck] = []
    is_csv = output_format == "csv"

    # 1. Lesbarkeit
    checks.append(
        VerificationCheck(
            name="Datei-Lesbarkeit (CSV-Struktur)" if is_csv else "Datei-Lesbarkeit (.xlsx-Struktur)",
            passed=output.error is None,
            expected="Fehlerfrei lesbar",
            actual="Fehlerfrei lesbar" if output.error is None else str(output.error),
        )
    )
    if output.error is not None:
        return checks

    # 2. Spaltenschema
    expected_headers = sources[0].headers
    headers_ok = output.headers == expected_headers
    checks.append(
        VerificationCheck(
            name=f"Spaltenstruktur ({len(expected_headers)} Spalten)",
            passed=headers_ok,
            expected=f"{len(expected_headers)} identische Spalten",
            actual=f"{len(output.headers)} Spalten ({'identisch' if headers_ok else 'ABWEICHEND'})",
        )
    )

    # 3. Zeilenanzahl
    expected_rows = sum(s.data_rows for s in sources)
    rows_ok = output.data_rows == expected_rows
    checks.append(
        VerificationCheck(
            name="Zeilenanzahl (Summe aller Quelldateien)",
            passed=rows_ok,
            expected=f"{format_int(expected_rows)} Datenzeilen",
            actual=f"{format_int(output.data_rows)} Datenzeilen",
        )
    )

    # 4. Datumsbereich (BELEGDAT)
    src_mins = [s.min_belegdat for s in sources if s.min_belegdat is not None]
    src_maxs = [s.max_belegdat for s in sources if s.max_belegdat is not None]
    exp_min = min(src_mins) if src_mins else None
    exp_max = max(src_maxs) if src_maxs else None
    # CSV speichert Zeitstempel sekundengenau (Toleranz <= 1 Sekunde), XLSX exakt als Seriennummer
    date_tol = (1.0 / 86400.0) + 1e-6 if is_csv else 1e-9
    dates_ok = (
        (exp_min is None and output.min_belegdat is None)
        or (
            exp_min is not None
            and output.min_belegdat is not None
            and abs(exp_min - output.min_belegdat) <= date_tol
        )
    ) and (
        (exp_max is None and output.max_belegdat is None)
        or (
            exp_max is not None
            and output.max_belegdat is not None
            and abs(exp_max - output.max_belegdat) <= date_tol
        )
    )
    exp_range = (
        f"{format_excel_date(exp_min)} – {format_excel_date(exp_max)}"
        if exp_min is not None and exp_max is not None
        else "–"
    )
    checks.append(
        VerificationCheck(
            name="Datumsbereich (BELEGDAT)",
            passed=dates_ok,
            expected=exp_range,
            actual=output.date_range_str,
        )
    )

    # 5. Kontrollsummen aller 5 Kennzahlen
    mismatched_cols: List[str] = []
    for col_name in NUMERIC_SUM_COLS.values():
        expected_sum = sum((s.sums.get(col_name, Decimal("0")) for s in sources), Decimal("0"))
        actual_sum = output.sums.get(col_name, Decimal("0"))
        if actual_sum != expected_sum:
            mismatched_cols.append(col_name)

    sums_ok = len(mismatched_cols) == 0
    checks.append(
        VerificationCheck(
            name="Kontrollsummen (5 Kennzahlen, exakte Dezimalprüfung)",
            passed=sums_ok,
            expected="Differenz = 0 in allen 5 Spalten",
            actual=(
                "Exakte Übereinstimmung (Differenz = 0,00)"
                if sums_ok
                else f"Abweichung in: {', '.join(mismatched_cols)}"
            ),
        )
    )

    # 6. Grenzzeilen-Prüfung (erste Position der 1. nicht-leeren Datei & letzte Position der letzten)
    non_empty_sources = [s for s in sources if s.data_rows > 0]
    if non_empty_sources:
        exp_first = non_empty_sources[0].first_row
        exp_last = non_empty_sources[-1].last_row
        if is_csv and csv_profile is not None:
            exp_first = _convert_source_fingerprint_for_csv(exp_first, csv_profile)
            exp_last = _convert_source_fingerprint_for_csv(exp_last, csv_profile)
        first_ok = output.first_row == exp_first
        last_ok = output.last_row == exp_last
        checks.append(
            VerificationCheck(
                name="Grenzzeilen-Stichprobe (erste & letzte Position)",
                passed=first_ok and last_ok,
                expected="Erste & letzte Zeile exakt identisch",
                actual=(
                    "Beide exakt identisch"
                    if (first_ok and last_ok)
                    else f"Abweichung ({'erste Zeile' if not first_ok else ''}{' & ' if (not first_ok and not last_ok) else ''}{'letzte Zeile' if not last_ok else ''})"
                ),
            )
        )

    return checks
