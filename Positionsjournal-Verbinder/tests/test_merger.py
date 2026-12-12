"""Automatisierte Tests für den Positionsjournal-Verbinder (inkl. echter Beispieldaten)."""

from __future__ import annotations

import os
import shutil
import tempfile
import threading
import unittest
import zipfile
from decimal import Decimal
from pathlib import Path
from typing import Sequence
from xml.sax.saxutils import escape as xml_escape

from app.validator import (
    sort_by_date,
    sort_by_name,
    suggest_output_filename,
    validate_inspections,
)
from app.xlsx_engine import (
    EXCEL_MAX_DATA_ROWS,
    EXCEL_WARN_DATA_ROWS,
    EXPECTED_HEADERS,
    FileInspection,
    MAIN_NS,
    MergeCancelledError,
    inspect_xlsx,
    iter_xlsx_rows,
    merge_and_verify,
)

PROJECT_ROOT = Path(__file__).resolve().parent.parent
SAMPLE_DIR = PROJECT_ROOT / "Beispieldaten"
SAMPLE_FILES = [
    SAMPLE_DIR / "2026_09.xlsx",
    SAMPLE_DIR / "2026_10.xlsx",
    SAMPLE_DIR / "2026_11.xlsx",
]


def _create_minimal_xlsx(
    path: str,
    headers: Sequence[str],
    rows: Sequence[Sequence[tuple]],
    date1904: bool = False,
) -> None:
    """Hilfsfunktion zum Erzeugen kleiner Test-.xlsx-Dateien (inkl. inlineStr & date1904)."""
    wb_pr = '<workbookPr date1904="1"/>' if date1904 else ""
    sheet_rows = []

    def col_letter(idx: int) -> str:
        return chr(ord("A") + idx)

    # Header
    h_cells = "".join(
        f'<c r="{col_letter(i)}1" t="inlineStr"><is><t>{h}</t></is></c>'
        for i, h in enumerate(headers)
    )
    sheet_rows.append(f'<row r="1">{h_cells}</row>')

    # Datenzeilen
    for r_idx, row in enumerate(rows, 2):
        c_parts = []
        for c_idx, (ctype, val) in enumerate(row):
            if val is None:
                continue
            ref = f"{col_letter(c_idx)}{r_idx}"
            if ctype == "s":
                c_parts.append(f'<c r="{ref}" t="inlineStr"><is><t>{xml_escape(str(val))}</t></is></c>')
            else:
                c_parts.append(f'<c r="{ref}" t="n"><v>{val}</v></c>')
        sheet_rows.append(f'<row r="{r_idx}">{"".join(c_parts)}</row>')

    sheet_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<worksheet xmlns="{MAIN_NS}"><sheetData>{"".join(sheet_rows)}</sheetData></worksheet>'
    )
    wb_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        f'<workbook xmlns="{MAIN_NS}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">'
        f'{wb_pr}<sheets><sheet name="Test" sheetId="1" r:id="rId1"/></sheets></workbook>'
    )
    rels_xml = (
        '<?xml version="1.0" encoding="UTF-8"?>'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet1.xml"/>'
        "</Relationships>"
    )
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zf:
        zf.writestr("xl/workbook.xml", wb_xml)
        zf.writestr("xl/_rels/workbook.xml.rels", rels_xml)
        zf.writestr("xl/worksheets/sheet1.xml", sheet_xml)


class TestSampleDataMerge(unittest.TestCase):
    """Tests direkt gegen die 3 echten ERP-Beispieldateien (77.309 Positionen)."""

    def setUp(self) -> None:
        self.tmp_dir = tempfile.mkdtemp(prefix="pj_test_")

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    @unittest.skipUnless(all(p.is_file() for p in SAMPLE_FILES), "Beispieldateien nicht vorhanden")
    def test_merge_three_real_months_and_verify(self) -> None:
        inspections = [inspect_xlsx(str(p)) for p in SAMPLE_FILES]
        validation = validate_inspections(inspections)

        self.assertTrue(validation.can_merge)
        self.assertEqual(validation.errors, [])
        self.assertEqual(validation.warnings, [])
        self.assertEqual(validation.total_data_rows, 77_309)
        self.assertEqual(
            suggest_output_filename(inspections),
            "Positionsjournal_2026-09_bis_2026-11.xlsx",
        )

        out_path = os.path.join(self.tmp_dir, "gesamt_3_monate.xlsx")
        report = merge_and_verify(inspections, out_path)

        self.assertTrue(report.passed, msg=report.format_text())
        self.assertEqual(report.output_inspection.data_rows, 77_309)
        self.assertEqual(report.output_inspection.headers, EXPECTED_HEADERS)
        self.assertEqual(report.output_inspection.min_belegdat_str, "01.09.2026")
        self.assertEqual(report.output_inspection.max_belegdat_str, "30.11.2026")

        # Exakte Kontrollsummen über alle 3 Monate
        expected_sums = {
            "MENGE": sum((i.sums["MENGE"] for i in inspections), Decimal("0")),
            "UMSATZ_BRUTTO": sum((i.sums["UMSATZ_BRUTTO"] for i in inspections), Decimal("0")),
            "UMSATZ_NETTO": sum((i.sums["UMSATZ_NETTO"] for i in inspections), Decimal("0")),
            "WARENEINSATZ": sum((i.sums["WARENEINSATZ"] for i in inspections), Decimal("0")),
            "ROHERTRAG": sum((i.sums["ROHERTRAG"] for i in inspections), Decimal("0")),
        }
        self.assertEqual(report.output_inspection.sums, expected_sums)
        self.assertIn("PRÜFUNG BESTANDEN", report.format_text())

        # Prüfen, dass ZIP-Struktur inkl. autoFilter & frozen pane sauber ist
        with zipfile.ZipFile(out_path, "r") as zf:
            names = set(zf.namelist())
            self.assertIn("xl/worksheets/sheet1.xml", names)
            self.assertIn("xl/sharedStrings.xml", names)
            self.assertIn("xl/styles.xml", names)
            sheet_head = zf.read("xl/worksheets/sheet1.xml")[:1000].decode("utf-8")
            self.assertIn('state="frozen"', sheet_head)
            sheet_tail = zf.read("xl/worksheets/sheet1.xml")[-300:].decode("utf-8")
            self.assertIn("<autoFilter", sheet_tail)

    @unittest.skipUnless(all(p.is_file() for p in SAMPLE_FILES), "Beispieldateien nicht vorhanden")
    def test_incremental_merge_matches_full_merge(self) -> None:
        """Verbindet erst Sep+Okt und fügt danach Nov an die Gesamtdatei an."""
        insp_09 = inspect_xlsx(str(SAMPLE_FILES[0]))
        insp_10 = inspect_xlsx(str(SAMPLE_FILES[1]))
        insp_11 = inspect_xlsx(str(SAMPLE_FILES[2]))

        step1_path = os.path.join(self.tmp_dir, "gesamt_09_10.xlsx")
        rep1 = merge_and_verify([insp_09, insp_10], step1_path)
        self.assertTrue(rep1.passed)
        self.assertEqual(rep1.output_inspection.data_rows, 25_594 + 25_813)

        # Jetzt Gesamtdatei + November verbinden
        insp_09_10 = inspect_xlsx(step1_path)
        val_step2 = validate_inspections([insp_09_10, insp_11])
        self.assertTrue(val_step2.can_merge)
        self.assertEqual(val_step2.warnings, [])

        step2_path = os.path.join(self.tmp_dir, "gesamt_09_11_inkrementell.xlsx")
        rep2 = merge_and_verify([insp_09_10, insp_11], step2_path)
        self.assertTrue(rep2.passed)
        self.assertEqual(rep2.output_inspection.data_rows, 77_309)
        for col in ("MENGE", "UMSATZ_BRUTTO", "UMSATZ_NETTO", "WARENEINSATZ", "ROHERTRAG"):
            expected = insp_09.sums[col] + insp_10.sums[col] + insp_11.sums[col]
            self.assertEqual(rep2.output_inspection.sums[col], expected)

        # Überlappungs-Erkennung: Gesamtdatei (09-10) + Oktober erneut hinzufügen -> Warnung!
        val_overlap = validate_inspections([insp_09_10, insp_10])
        warning_codes = {w.code for w in val_overlap.warnings}
        self.assertIn("DATE_OVERLAP", warning_codes)


class TestValidationAndEdgeCases(unittest.TestCase):
    """Tests für Fehlerfälle, Sonderzeichen, führende Nullen, date1904 und Abbruch."""

    def setUp(self) -> None:
        self.tmp_dir = tempfile.mkdtemp(prefix="pj_edge_")

    def tearDown(self) -> None:
        shutil.rmtree(self.tmp_dir, ignore_errors=True)

    def test_schema_mismatch_blocks_merge(self) -> None:
        bad_path = os.path.join(self.tmp_dir, "falsches_schema.xlsx")
        _create_minimal_xlsx(bad_path, ["BELEGDAT", "FALSCH"], [[("n", "46000"), ("s", "X")]])

        info = inspect_xlsx(bad_path)
        val = validate_inspections([info])
        self.assertFalse(val.can_merge)
        self.assertEqual({e.code for e in val.errors}, {"SCHEMA_MISMATCH"})

    def test_duplicate_content_and_sorting(self) -> None:
        row_a = [
            ("n", "46266.5"), ("n", "46266.4"), ("s", "RE"), ("n", "1001"),
            ("s", "WebShop"), ("s", "DE"), ("s", "00789-A&B"), ("s", "Ofen <Spezial> \"Pro\" äöüß"),
            ("", None), ("s", "Lieferant GmbH"), ("s", "01001"), ("s", "Öfen"),
            ("n", "2"), ("n", "238.00"), ("n", "200.00"), ("n", "120.50"), ("n", "79.50"),
        ]
        row_b = [
            ("n", "46300.25"), ("n", "46300.1"), ("s", "GU"), ("n", "1002"),
            ("s", "Amazon"), ("s", "AT"), ("s", "00042"), ("s", "Rücksendung"),
            ("s", "MarkeX"), ("s", "Lieferant GmbH"), ("s", "01001"), ("s", "Öfen"),
            ("n", "-1"), ("n", "-119.00"), ("n", "-100.00"), ("n", "-60.25"), ("n", "-39.75"),
        ]

        f1 = os.path.join(self.tmp_dir, "2026_10.xlsx")
        f2 = os.path.join(self.tmp_dir, "2026_9.xlsx")
        f2_copy = os.path.join(self.tmp_dir, "2026_9_kopie.xlsx")
        _create_minimal_xlsx(f1, EXPECTED_HEADERS, [row_b])
        _create_minimal_xlsx(f2, EXPECTED_HEADERS, [row_a])
        shutil.copyfile(f2, f2_copy)

        i1, i2, i2c = inspect_xlsx(f1), inspect_xlsx(f2), inspect_xlsx(f2_copy)
        self.assertIsNone(i1.error)
        self.assertIsNone(i2.error)
        self.assertIsNone(i2c.error)

        # Sortierung nach Datum & Name
        by_date = sort_by_date([i1, i2])
        self.assertEqual([f.filename for f in by_date], ["2026_9.xlsx", "2026_10.xlsx"])
        by_name = sort_by_name([i1, i2])
        self.assertEqual([f.filename for f in by_name], ["2026_9.xlsx", "2026_10.xlsx"])

        # Duplikat-Inhalt erkannt
        val_dupe = validate_inspections([i2, i2c])
        self.assertIn("DUPLICATE_CONTENT", {w.code for w in val_dupe.warnings})

        # Zusammenführen erhält führende Nullen, Sonderzeichen und leere Zellen exakt
        out_path = os.path.join(self.tmp_dir, "out_special.xlsx")
        rep = merge_and_verify([i2, i1], out_path)
        self.assertTrue(rep.passed)
        self.assertEqual(rep.output_inspection.sums["MENGE"], Decimal("1"))
        self.assertEqual(rep.output_inspection.sums["UMSATZ_NETTO"], Decimal("100.00"))

        _sn, _sc, rows_iter = iter_xlsx_rows(out_path)
        all_rows = list(rows_iter)
        self.assertEqual(len(all_rows), 3)  # 1 Header + 2 Datenzeilen
        # Artikelnummer mit führenden Nullen und Sonderzeichen bleibt Text
        self.assertEqual(all_rows[1][6], ("s", "00789-A&B"))
        self.assertEqual(all_rows[1][7], ("s", 'Ofen <Spezial> "Pro" äöüß'))
        self.assertEqual(all_rows[1][8], ("", None))  # Leere Zelle MARKE bleibt leer
        self.assertEqual(all_rows[2][6], ("s", "00042"))

    def test_date1904_normalization(self) -> None:
        # 44804 im 1904-System entspricht 46266 im 1900-System (+1462 Tage)
        row = [
            ("n", "44804.5"), ("n", "44804.0"), ("s", "RE"), ("n", "1"),
            ("s", "Shop"), ("s", "DE"), ("s", "A1"), ("s", "Test"),
            ("s", "M"), ("s", "L"), ("s", "100"), ("s", "WG"),
            ("n", "1"), ("n", "10"), ("n", "8.4"), ("n", "5"), ("n", "3.4"),
        ]
        f1904 = os.path.join(self.tmp_dir, "mac1904.xlsx")
        _create_minimal_xlsx(f1904, EXPECTED_HEADERS, [row], date1904=True)

        info = inspect_xlsx(f1904)
        self.assertAlmostEqual(info.min_belegdat or 0.0, 46266.5, places=5)

    def test_excel_row_limit_warning_and_block(self) -> None:
        fake_warn = FileInspection(
            path="/tmp/a.xlsx",
            filename="a.xlsx",
            headers=EXPECTED_HEADERS,
            data_rows=EXCEL_WARN_DATA_ROWS + 1000,
        )
        val_warn = validate_inspections([fake_warn])
        self.assertTrue(val_warn.can_merge)
        self.assertIn("EXCEL_LIMIT_WARNING", {w.code for w in val_warn.warnings})

        fake_over = FileInspection(
            path="/tmp/b.xlsx",
            filename="b.xlsx",
            headers=EXPECTED_HEADERS,
            data_rows=EXCEL_MAX_DATA_ROWS + 1,
        )
        val_over = validate_inspections([fake_over], target_format="xlsx")
        self.assertFalse(val_over.can_merge)
        self.assertIn("EXCEL_LIMIT_EXCEEDED", {e.code for e in val_over.errors})

        # Im CSV-Modus ist das Excel-Zeilenlimit kein Blocker
        val_over_csv = validate_inspections([fake_over], target_format="csv")
        self.assertTrue(val_over_csv.can_merge)
        self.assertEqual(val_over_csv.errors, [])
        self.assertIn("CSV_BEYOND_EXCEL_LIMIT", {i.code for i in val_over_csv.issues})

    def test_csv_export_both_profiles_and_verification(self) -> None:
        row_a = [
            ("n", "46266.5"), ("n", "46266.4"), ("s", "RE"), ("n", "1001"),
            ("s", "WebShop"), ("s", "DE"), ("s", "00789-A,B;C"), ("s", 'Ofen, "Spezial" äöüß'),
            ("", None), ("s", "Lieferant GmbH"), ("s", "01001"), ("s", "Kaminöfen"),
            ("n", "2"), ("n", "238.55"), ("n", "200.46218487395"), ("n", "120.50"), ("n", "79.96218487395"),
        ]
        f1 = os.path.join(self.tmp_dir, "src_csv.xlsx")
        _create_minimal_xlsx(f1, EXPECTED_HEADERS, [row_a])
        insp = inspect_xlsx(f1)
        self.assertEqual(suggest_output_filename([insp], target_format="csv"), "Positionsjournal_2026-09.csv")

        for profile_key, expected_sep, expected_dec in (
            ("standard", ",", "200.46218487395"),
            ("excel_de", ";", "200,46218487395"),
        ):
            out_csv = os.path.join(self.tmp_dir, f"out_{profile_key}.csv")
            rep = merge_and_verify(
                [insp],
                out_csv,
                output_format="csv",
                csv_profile_key=profile_key,
            )
            self.assertTrue(rep.passed, msg=rep.format_text())
            self.assertEqual(rep.output_format, "csv")
            self.assertEqual(rep.output_inspection.data_rows, 1)
            self.assertEqual(rep.output_inspection.sums["UMSATZ_NETTO"], Decimal("200.46218487395"))

            raw_bytes = Path(out_csv).read_bytes()
            if profile_key == "excel_de":
                self.assertTrue(raw_bytes.startswith(b"\xef\xbb\xbf"))
            text = raw_bytes.decode("utf-8-sig")
            self.assertIn(expected_sep, text)
            self.assertIn(expected_dec, text)
            self.assertIn("00789-A,B;C", text)

    @unittest.skipUnless(all(p.is_file() for p in SAMPLE_FILES), "Beispieldateien nicht vorhanden")
    def test_merge_three_real_months_as_csv_standard(self) -> None:
        inspections = [inspect_xlsx(str(p)) for p in SAMPLE_FILES]
        out_csv = os.path.join(self.tmp_dir, "gesamt_3_monate.csv")
        rep = merge_and_verify(inspections, out_csv, output_format="csv", csv_profile_key="standard")
        self.assertTrue(rep.passed, msg=rep.format_text())
        self.assertEqual(rep.output_inspection.data_rows, 77_309)
        for col in ("MENGE", "UMSATZ_BRUTTO", "UMSATZ_NETTO", "WARENEINSATZ", "ROHERTRAG"):
            expected = sum((i.sums[col] for i in inspections), Decimal("0"))
            self.assertEqual(rep.output_inspection.sums[col], expected)

    def test_prevent_overwrite_source_and_cancellation(self) -> None:
        row = [
            ("n", "46266.5"), ("n", "46266.4"), ("s", "RE"), ("n", "1"),
            ("s", "Shop"), ("s", "DE"), ("s", "A1"), ("s", "Test"),
            ("s", "M"), ("s", "L"), ("s", "100"), ("s", "WG"),
            ("n", "1"), ("n", "10"), ("n", "8.4"), ("n", "5"), ("n", "3.4"),
        ]
        src = os.path.join(self.tmp_dir, "quelle.xlsx")
        _create_minimal_xlsx(src, EXPECTED_HEADERS, [row])
        info = inspect_xlsx(src)

        with self.assertRaises(ValueError):
            merge_and_verify([info], src)

        cancel = threading.Event()
        cancel.set()
        out = os.path.join(self.tmp_dir, "cancelled.xlsx")
        with self.assertRaises(MergeCancelledError):
            merge_and_verify([info], out, cancel_event=cancel)
        self.assertFalse(os.path.exists(out))
        # Keine temporären Dateien zurückgeblieben
        leftovers = [f for f in os.listdir(self.tmp_dir) if f.startswith(".pj_")]
        self.assertEqual(leftovers, [])


if __name__ == "__main__":
    unittest.main()
