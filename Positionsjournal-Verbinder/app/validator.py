"""Vorab-Prüfungen, Sortierung und Dateinamen-Vorschläge für den Positionsjournal-Verbinder."""

from __future__ import annotations

import math
import re
from dataclasses import dataclass, field
from typing import Dict, List, Optional, Sequence, Tuple

from .xlsx_engine import (
    EXCEL_MAX_DATA_ROWS,
    EXCEL_MAX_ROWS,
    EXCEL_WARN_DATA_ROWS,
    EXPECTED_HEADERS,
    FileInspection,
    excel_serial_to_datetime,
    format_int,
)

_NAT_SORT_RE = re.compile(r"(\d+)")


@dataclass
class ValidationIssue:
    """Ein Hinweis, eine Warnung oder ein Blocker aus der Vorab-Prüfung."""

    level: str  # "error" | "warning" | "info"
    code: str
    message: str
    files: List[str] = field(default_factory=list)


@dataclass
class ValidationResult:
    """Zusammenfassung aller Vorab-Prüfungen über die gewählte Dateiliste."""

    can_merge: bool
    total_data_rows: int
    limit_percent: float
    issues: List[ValidationIssue]
    file_statuses: Dict[str, Tuple[str, str]]  # path -> (level: ok|warning|error, short_label)

    @property
    def errors(self) -> List[ValidationIssue]:
        return [i for i in self.issues if i.level == "error"]

    @property
    def warnings(self) -> List[ValidationIssue]:
        return [i for i in self.issues if i.level == "warning"]


def _natural_sort_key(text: str) -> List[object]:
    """Natürliche Sortierung (z. B. 2026_9 vor 2026_10)."""
    return [int(part) if part.isdigit() else part.lower() for part in _NAT_SORT_RE.split(text)]


def sort_by_date(inspections: Sequence[FileInspection]) -> List[FileInspection]:
    """Sortiert Dateien chronologisch nach frühestem BELEGDAT (Fallback: Dateiname)."""
    return sorted(
        inspections,
        key=lambda f: (
            0 if f.min_belegdat is not None else 1,
            f.min_belegdat if f.min_belegdat is not None else float("inf"),
            f.max_belegdat if f.max_belegdat is not None else float("inf"),
            _natural_sort_key(f.filename),
        ),
    )


def sort_by_name(inspections: Sequence[FileInspection]) -> List[FileInspection]:
    """Sortiert Dateien natürlich nach Dateiname."""
    return sorted(inspections, key=lambda f: _natural_sort_key(f.filename))


def _describe_header_diff(actual: Tuple[str, ...]) -> str:
    """Erstellt eine verständliche Beschreibung bei abweichenden Spalten."""
    expected_set = set(EXPECTED_HEADERS)
    actual_set = set(actual)
    missing = [h for h in EXPECTED_HEADERS if h not in actual_set]
    extra = [h for h in actual if h not in expected_set]

    parts: List[str] = []
    if len(actual) != len(EXPECTED_HEADERS):
        parts.append(f"{len(actual)} statt {len(EXPECTED_HEADERS)} Spalten")
    if missing:
        parts.append(f"fehlend: {', '.join(missing[:5])}{'…' if len(missing) > 5 else ''}")
    if extra:
        parts.append(f"unbekannt: {', '.join(extra[:5])}{'…' if len(extra) > 5 else ''}")
    if not missing and not extra:
        parts.append("Spaltenreihenfolge weicht ab")
    return "; ".join(parts)


def validate_inspections(
    inspections: Sequence[FileInspection],
    target_format: str = "xlsx",
) -> ValidationResult:
    """Prüft alle ausgewählten Dateien auf Schema, Duplikate, Überlappungen und Excel-Limit."""
    fmt = target_format.lower()
    issues: List[ValidationIssue] = []
    file_statuses: Dict[str, Tuple[str, str]] = {}

    def set_status(path: str, level: str, label: str) -> None:
        priority = {"ok": 0, "warning": 1, "error": 2}
        current = file_statuses.get(path)
        if current is None or priority[level] > priority[current[0]]:
            file_statuses[path] = (level, label)

    for info in inspections:
        set_status(info.path, "ok", "OK")

    if not inspections:
        return ValidationResult(
            can_merge=False,
            total_data_rows=0,
            limit_percent=0.0,
            issues=[],
            file_statuses={},
        )

    # 1. Lesefehler & Schema-Prüfung
    for info in inspections:
        if info.error:
            set_status(info.path, "error", "Lesefehler")
            issues.append(
                ValidationIssue(
                    level="error",
                    code="READ_ERROR",
                    message=f"„{info.filename}“ konnte nicht gelesen werden: {info.error}",
                    files=[info.path],
                )
            )
            continue

        if info.headers != EXPECTED_HEADERS:
            diff = _describe_header_diff(info.headers)
            set_status(info.path, "error", "Falsches Schema")
            issues.append(
                ValidationIssue(
                    level="error",
                    code="SCHEMA_MISMATCH",
                    message=f"„{info.filename}“ entspricht nicht dem erwarteten 17-Spalten-Format ({diff}).",
                    files=[info.path],
                )
            )
            continue

        if info.sheet_count > 1:
            set_status(info.path, "warning", f"{info.sheet_count} Blätter")
            issues.append(
                ValidationIssue(
                    level="warning",
                    code="MULTI_SHEET",
                    message=(
                        f"„{info.filename}“ enthält {info.sheet_count} Tabellenblätter. "
                        f"Es wird nur das erste Blatt („{info.sheet_name}“) übernommen."
                    ),
                    files=[info.path],
                )
            )

        if info.data_rows == 0:
            set_status(info.path, "warning", "Keine Datenzeilen")
            issues.append(
                ValidationIssue(
                    level="warning",
                    code="EMPTY_DATA",
                    message=f"„{info.filename}“ enthält keine Datenzeilen (nur Kopfzeile).",
                    files=[info.path],
                )
            )

    # 2. Doppelte Dateien (Pfad oder identischer Inhalt über SHA-256)
    seen_paths: Dict[str, FileInspection] = {}
    seen_hashes: Dict[str, FileInspection] = {}
    for info in inspections:
        if info.path in seen_paths:
            set_status(info.path, "error", "Doppelt gewählt")
            issues.append(
                ValidationIssue(
                    level="error",
                    code="DUPLICATE_PATH",
                    message=f"„{info.filename}“ wurde mehrfach zur Liste hinzugefügt.",
                    files=[info.path],
                )
            )
        else:
            seen_paths[info.path] = info

        if info.sha256:
            first = seen_hashes.get(info.sha256)
            if first is not None and first.path != info.path:
                set_status(first.path, "warning", "Identischer Inhalt")
                set_status(info.path, "warning", "Identischer Inhalt")
                issues.append(
                    ValidationIssue(
                        level="warning",
                        code="DUPLICATE_CONTENT",
                        message=(
                            f"„{first.filename}“ und „{info.filename}“ haben exakt denselben "
                            f"Dateiinhalt (mögliches Duplikat)."
                        ),
                        files=[first.path, info.path],
                    )
                )
            else:
                seen_hashes[info.sha256] = info

    # 3. Überlappende Zeiträume (BELEGDAT auf Kalendertagebene)
    dated_files = [
        f
        for f in inspections
        if f.error is None
        and f.headers == EXPECTED_HEADERS
        and f.min_belegdat is not None
        and f.max_belegdat is not None
    ]
    dated_sorted = sorted(dated_files, key=lambda f: (f.min_belegdat or 0.0, f.max_belegdat or 0.0))

    reported_pairs = set()
    for i in range(len(dated_sorted)):
        a = dated_sorted[i]
        a_min_day = math.floor(a.min_belegdat or 0.0)
        a_max_day = math.floor(a.max_belegdat or 0.0)
        for j in range(i + 1, len(dated_sorted)):
            b = dated_sorted[j]
            b_min_day = math.floor(b.min_belegdat or 0.0)
            b_max_day = math.floor(b.max_belegdat or 0.0)

            if b_min_day <= a_max_day and a_min_day <= b_max_day:
                pair_key = (a.path, b.path)
                if pair_key not in reported_pairs:
                    reported_pairs.add(pair_key)
                    set_status(a.path, "warning", "Zeitraum überschneidet sich")
                    set_status(b.path, "warning", "Zeitraum überschneidet sich")
                    issues.append(
                        ValidationIssue(
                            level="warning",
                            code="DATE_OVERLAP",
                            message=(
                                f"Zeitraum-Überschneidung zwischen „{a.filename}“ ({a.date_range_str}) "
                                f"und „{b.filename}“ ({b.date_range_str}). Bitte prüfen, ob ein Monat "
                                f"doppelt enthalten ist."
                            ),
                            files=[a.path, b.path],
                        )
                    )

    # 4. Excel-Zeilenlimit prüfen (gilt nur für .xlsx; CSV hat kein Zeilenlimit)
    total_data_rows = sum(f.data_rows for f in inspections if f.error is None)
    limit_percent = (total_data_rows / EXCEL_MAX_DATA_ROWS) * 100.0 if EXCEL_MAX_DATA_ROWS else 0.0

    if fmt == "xlsx":
        if total_data_rows > EXCEL_MAX_DATA_ROWS:
            issues.append(
                ValidationIssue(
                    level="error",
                    code="EXCEL_LIMIT_EXCEEDED",
                    message=(
                        f"Die Gesamtzeilenzahl ({format_int(total_data_rows)} Datenzeilen) überschreitet "
                        f"das Excel-Maximum von {format_int(EXCEL_MAX_ROWS)} Zeilen (inkl. Kopfzeile). "
                        f"Wähle unten das Zielformat CSV (.csv) oder teile die Daten auf mehrere Dateien auf."
                    ),
                )
            )
        elif total_data_rows >= EXCEL_WARN_DATA_ROWS:
            remaining = EXCEL_MAX_DATA_ROWS - total_data_rows
            issues.append(
                ValidationIssue(
                    level="warning",
                    code="EXCEL_LIMIT_WARNING",
                    message=(
                        f"Hohe Auslastung des Excel-Limits: {format_int(total_data_rows)} von "
                        f"{format_int(EXCEL_MAX_DATA_ROWS)} möglichen Datenzeilen ({limit_percent:.1f} %, "
                        f"noch Platz für ca. {format_int(remaining)} Zeilen – für noch mehr Zeilen steht CSV bereit)."
                    ),
                )
            )
    elif total_data_rows > EXCEL_MAX_DATA_ROWS:
        issues.append(
            ValidationIssue(
                level="info",
                code="CSV_BEYOND_EXCEL_LIMIT",
                message=(
                    f"CSV-Modus aktiv: {format_int(total_data_rows)} Datenzeilen werden vollständig exportiert "
                    f"(über dem Excel-.xlsx-Limit von {format_int(EXCEL_MAX_ROWS)} Zeilen)."
                ),
            )
        )

    # 5. Einzeldatei-Hinweis (technisch erlaubt, aber meist will man >= 2 verbinden)
    if len(inspections) == 1 and not any(i.level == "error" for i in issues):
        issues.append(
            ValidationIssue(
                level="info",
                code="SINGLE_FILE",
                message="Es ist aktuell nur 1 Datei ausgewählt. Wähle mindestens 2 Dateien zum Verbinden aus.",
            )
        )

    has_errors = any(i.level == "error" for i in issues)
    can_merge = (not has_errors) and (len(inspections) >= 1) and (total_data_rows > 0)

    return ValidationResult(
        can_merge=can_merge,
        total_data_rows=total_data_rows,
        limit_percent=limit_percent,
        issues=issues,
        file_statuses=file_statuses,
    )


def suggest_output_filename(
    inspections: Sequence[FileInspection],
    target_format: str = "xlsx",
) -> str:
    """Erzeugt einen sprechenden Standard-Dateinamen aus dem Zeitraum der gewählten Dateien."""
    ext = "csv" if target_format.lower() == "csv" else "xlsx"
    mins = [f.min_belegdat for f in inspections if f.min_belegdat is not None]
    maxs = [f.max_belegdat for f in inspections if f.max_belegdat is not None]

    if mins and maxs:
        start_dt = excel_serial_to_datetime(min(mins))
        end_dt = excel_serial_to_datetime(max(maxs))
        start_ym = start_dt.strftime("%Y-%m")
        end_ym = end_dt.strftime("%Y-%m")
        if start_ym == end_ym:
            return f"Positionsjournal_{start_ym}.{ext}"
        return f"Positionsjournal_{start_ym}_bis_{end_ym}.{ext}"

    return f"Positionsjournal_Gesamt.{ext}"
