#!/usr/bin/env python3
"""
Minimal, dependency-free Office Open XML (.xlsx) writer for product check reports.

Produces standards-compliant .xlsx files (ECMA-376) with multiple worksheets,
styled headers, status highlighting, currency formatting, frozen header rows,
AutoFilter, column widths, and clickable external hyperlinks.
"""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re
from typing import Any
from xml.sax.saxutils import escape
import zipfile


# Strip XML 1.0 illegal control characters
_ILLEGAL_XML_RE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f]")


def _clean_xml_text(val: Any) -> str:
    s = "" if val is None else str(val)
    return _ILLEGAL_XML_RE.sub("", s)


def _col_letter(col_idx_1based: int) -> str:
    result = []
    n = col_idx_1based
    while n > 0:
        n, rem = divmod(n - 1, 26)
        result.append(chr(65 + rem))
    return "".join(reversed(result))


# Style indices defined in xl/styles.xml:
STYLE_DEFAULT = 0       # Regular text, wrap off
STYLE_HEADER = 1        # Bold white on dark slate blue
STYLE_TITLE = 2         # Bold 14pt dark slate
STYLE_SECTION = 3       # Bold 11pt on light gray
STYLE_OK = 4            # Bold dark green on soft green
STYLE_ERR = 5           # Bold dark red on soft red
STYLE_ERR_ROW = 6       # Subtle light red fill for error rows
STYLE_PRICE = 7         # Currency #,##0.00 €
STYLE_PRICE_ERR = 8     # Currency on soft red fill
STYLE_LINK = 9          # Blue underlined hyperlink
STYLE_LINK_ERR = 10     # Blue underlined hyperlink on soft red fill
STYLE_BOLD = 11         # Bold label
STYLE_INT = 12          # Integer right-aligned
STYLE_INT_ERR = 13      # Integer on soft red fill


def _styles_xml() -> str:
    return """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
  <numFmts count="2">
    <numFmt numFmtId="164" formatCode="#,##0.00 &quot;€&quot;"/>
    <numFmt numFmtId="165" formatCode="#,##0"/>
  </numFmts>
  <fonts count="6">
    <font><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font>
    <font><b/><sz val="14"/><color rgb="FF1E3A5F"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF1F2937"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF166534"/><name val="Calibri"/></font>
    <font><b/><sz val="11"/><color rgb="FF991B1B"/><name val="Calibri"/></font>
  </fonts>
  <fills count="7">
    <fill><patternFill patternType="none"/></fill>
    <fill><patternFill patternType="gray125"/></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FF1E3A5F"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFE5E7EB"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFDCFCE7"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFEE2E2"/><bgColor indexed="64"/></patternFill></fill>
    <fill><patternFill patternType="solid"><fgColor rgb="FFFFF1F2"/><bgColor indexed="64"/></patternFill></fill>
  </fills>
  <borders count="2">
    <border><left/><right/><top/><bottom/><diagonal/></border>
    <border>
      <left style="thin"><color rgb="FFD1D5DB"/></left>
      <right style="thin"><color rgb="FFD1D5DB"/></right>
      <top style="thin"><color rgb="FFD1D5DB"/></top>
      <bottom style="thin"><color rgb="FFD1D5DB"/></bottom>
      <diagonal/>
    </border>
  </borders>
  <cellStyleXfs count="1">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>
  </cellStyleXfs>
  <cellXfs count="14">
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment vertical="top"/></xf>
    <xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0"><alignment vertical="center" wrapText="1"/></xf>
    <xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="3" fillId="3" borderId="1" xfId="0"><alignment vertical="center"/></xf>
    <xf numFmtId="0" fontId="4" fillId="4" borderId="1" xfId="0"><alignment horizontal="center" vertical="top"/></xf>
    <xf numFmtId="0" fontId="5" fillId="5" borderId="1" xfId="0"><alignment horizontal="center" vertical="top"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0"><alignment vertical="top"/></xf>
    <xf numFmtId="164" fontId="0" fillId="0" borderId="1" xfId="0"><alignment horizontal="right" vertical="top"/></xf>
    <xf numFmtId="164" fontId="0" fillId="6" borderId="1" xfId="0"><alignment horizontal="right" vertical="top"/></xf>
    <xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0"><alignment vertical="top"/></xf>
    <xf numFmtId="0" fontId="0" fillId="6" borderId="1" xfId="0"><alignment vertical="top"/></xf>
    <xf numFmtId="0" fontId="3" fillId="0" borderId="1" xfId="0"><alignment vertical="top"/></xf>
    <xf numFmtId="165" fontId="0" fillId="0" borderId="1" xfId="0"><alignment horizontal="right" vertical="top"/></xf>
    <xf numFmtId="165" fontId="0" fillId="6" borderId="1" xfId="0"><alignment horizontal="right" vertical="top"/></xf>
  </cellXfs>
</styleSheet>
"""


class _SheetBuilder:
    def __init__(self, name: str, col_widths: list[float], freeze_header: bool = True, autofilter: bool = True) -> None:
        self.name = name[:31]
        self.col_widths = col_widths
        self.freeze_header = freeze_header
        self.autofilter = autofilter
        self.rows: list[list[tuple[Any, int, str | None]]] = []  # (value, style_id, hyperlink_url)

    def add_row(self, cells: list[tuple[Any, int] | tuple[Any, int, str | None]]) -> None:
        normalized: list[tuple[Any, int, str | None]] = []
        for c in cells:
            if len(c) == 2:
                normalized.append((c[0], c[1], None))
            else:
                normalized.append((c[0], c[1], c[2]))
        self.rows.append(normalized)

    def build_xml(self) -> tuple[str, list[tuple[str, str]]]:
        """Returns (sheet_xml, [(rId, url), ...])."""
        hyperlinks: list[tuple[str, str, str]] = []  # (cell_ref, rId, url)
        rels: list[tuple[str, str]] = []

        parts: list[str] = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
        ]

        # 1. sheetViews (freeze header row if requested)
        if self.freeze_header:
            parts.append(
                '<sheetViews><sheetView workbookViewId="0">'
                '<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/>'
                "</sheetView></sheetViews>"
            )
        else:
            parts.append('<sheetViews><sheetView workbookViewId="0"/></sheetViews>')

        # 2. sheetFormatPr
        parts.append('<sheetFormatPr defaultRowHeight="18"/>')

        # 3. cols
        if self.col_widths:
            col_xml = ["<cols>"]
            for idx, w in enumerate(self.col_widths, 1):
                col_xml.append(
                    f'<col min="{idx}" max="{idx}" width="{w:.1f}" customWidth="1"/>'
                )
            col_xml.append("</cols>")
            parts.append("".join(col_xml))

        # 4. sheetData
        parts.append("<sheetData>")
        max_col = 1
        for r_idx, row in enumerate(self.rows, 1):
            row_attr = ' ht="24" customHeight="1"' if (r_idx == 1 and self.freeze_header) else ""
            row_parts = [f'<row r="{r_idx}"{row_attr}>']
            for c_idx, (val, style_id, url) in enumerate(row, 1):
                if c_idx > max_col:
                    max_col = c_idx
                ref = f"{_col_letter(c_idx)}{r_idx}"
                if url:
                    rid = f"rId{len(rels) + 1}"
                    rels.append((rid, url))
                    hyperlinks.append((ref, rid, url))

                if val is None or val == "":
                    row_parts.append(f'<c r="{ref}" s="{style_id}"/>')
                elif isinstance(val, bool):
                    txt = "Ja" if val else "Nein"
                    row_parts.append(
                        f'<c r="{ref}" s="{style_id}" t="inlineStr"><is><t>{txt}</t></is></c>'
                    )
                elif isinstance(val, (int, float)):
                    row_parts.append(f'<c r="{ref}" s="{style_id}"><v>{val}</v></c>')
                else:
                    clean = escape(_clean_xml_text(val))
                    row_parts.append(
                        f'<c r="{ref}" s="{style_id}" t="inlineStr">'
                        f'<is><t xml:space="preserve">{clean}</t></is></c>'
                    )
            row_parts.append("</row>")
            parts.append("".join(row_parts))
        parts.append("</sheetData>")

        # 5. autoFilter (must come after sheetData and before hyperlinks)
        if self.autofilter and len(self.rows) >= 1:
            end_col = _col_letter(max_col)
            end_row = len(self.rows)
            parts.append(f'<autoFilter ref="A1:{end_col}{end_row}"/>')

        # 6. hyperlinks
        if hyperlinks:
            hl_parts = ["<hyperlinks>"]
            for ref, rid, _ in hyperlinks:
                hl_parts.append(f'<hyperlink ref="{ref}" r:id="{rid}"/>')
            hl_parts.append("</hyperlinks>")
            parts.append("".join(hl_parts))

        parts.append("</worksheet>")
        return "\n".join(parts), rels


def _sheet_rels_xml(rels: list[tuple[str, str]]) -> str:
    lines = [
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
    ]
    for rid, url in rels:
        safe_url = escape(_clean_xml_text(url), {'"': "&quot;"})
        lines.append(
            f'  <Relationship Id="{rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink" '
            f'Target="{safe_url}" TargetMode="External"/>'
        )
    lines.append("</Relationships>")
    return "\n".join(lines)


def write_product_report_xlsx(
    output_path: Path,
    meta: dict[str, Any],
    results: list[dict[str, Any]],
    elapsed_sec: float,
) -> Path:
    total = len(results)
    ok_items = [r for r in results if not r["issues"]]
    err_items = [r for r in results if r["issues"]]

    cnt_link_fail = sum(1 for r in results if not r["link_ok"])
    cnt_desc_fail = sum(1 for r in results if r["link_ok"] and not r["description_ok"])
    cnt_price_fail = sum(1 for r in results if r["link_ok"] and not r["price_ok"])
    cnt_img_fail = sum(1 for r in results if r["link_ok"] and not r["image_ok"])
    cnt_brand_fail = sum(1 for r in results if r["link_ok"] and not r["brand_ok"])
    cnt_avail_fail = sum(1 for r in results if r["link_ok"] and not r["available_ok"])

    # --- Sheet 1: Übersicht ---
    s_overview = _SheetBuilder(
        "Übersicht",
        col_widths=[40.0, 62.0],
        freeze_header=False,
        autofilter=False,
    )
    subject = meta.get("subject") or Path(meta["file"]).name
    s_overview.add_row([(f"Prüfbericht: {subject}", STYLE_TITLE), ("", STYLE_DEFAULT)])
    s_overview.add_row([("", STYLE_DEFAULT), ("", STYLE_DEFAULT)])
    s_overview.add_row([("Allgemein", STYLE_SECTION), ("Wert", STYLE_SECTION)])
    s_overview.add_row([("Mail-Datei", STYLE_BOLD), (Path(meta["file"]).name, STYLE_DEFAULT)])
    if meta.get("date"):
        s_overview.add_row([("Mail-Datum", STYLE_BOLD), (meta["date"], STYLE_DEFAULT)])
    s_overview.add_row(
        [("Prüfzeitpunkt", STYLE_BOLD), (datetime.now().strftime("%d.%m.%Y %H:%M"), STYLE_DEFAULT)]
    )
    s_overview.add_row([("Prüfdauer", STYLE_BOLD), (f"{elapsed_sec:.1f} Sekunden", STYLE_DEFAULT)])
    s_overview.add_row([("Geprüfte Links gesamt", STYLE_BOLD), (total, STYLE_INT)])
    s_overview.add_row([("Vollständig OK", STYLE_BOLD), (len(ok_items), STYLE_OK)])
    s_overview.add_row(
        [
            ("Mit Auffälligkeiten", STYLE_BOLD),
            (len(err_items), STYLE_ERR if err_items else STYLE_OK),
        ]
    )
    s_overview.add_row([("", STYLE_DEFAULT), ("", STYLE_DEFAULT)])
    s_overview.add_row([("Prüfkriterium", STYLE_HEADER), ("Anzahl Fehler", STYLE_HEADER)])
    criteria_rows = [
        ("1. Link funktioniert (HTTP 200 / Produktseite)", cnt_link_fail),
        ("2. Beschreibung vorhanden", cnt_desc_fail),
        ("3. Preis > 0 €", cnt_price_fail),
        ("4. Mindestens 1 Produktbild", cnt_img_fail),
        ("5. Marke genannt", cnt_brand_fail),
        ("6. Status verfügbar (nicht „nicht verfügbar“ / OutOfStock)", cnt_avail_fail),
    ]
    for label, count in criteria_rows:
        s_overview.add_row(
            [(label, STYLE_DEFAULT), (count, STYLE_ERR if count > 0 else STYLE_OK)]
        )

    if meta.get("notes"):
        s_overview.add_row([("", STYLE_DEFAULT), ("", STYLE_DEFAULT)])
        s_overview.add_row([("Hinweise aus der Mail", STYLE_SECTION), ("", STYLE_SECTION)])
        for idx, note in enumerate(meta["notes"], 1):
            s_overview.add_row([(f"Hinweis {idx}", STYLE_BOLD), (note, STYLE_DEFAULT)])

    # --- Sheet 2: Fehler ---
    s_errors = _SheetBuilder(
        "Fehler",
        col_widths=[6.0, 34.0, 46.0, 40.0, 12.0, 13.0, 9.0, 14.0, 22.0, 16.0, 56.0],
        freeze_header=True,
        autofilter=True,
    )
    s_errors.add_row(
        [
            ("#", STYLE_HEADER),
            ("Kategorie", STYLE_HEADER),
            ("Produkt", STYLE_HEADER),
            ("Probleme", STYLE_HEADER),
            ("HTTP-Status", STYLE_HEADER),
            ("Preis (€)", STYLE_HEADER),
            ("Bilder", STYLE_HEADER),
            ("Marke", STYLE_HEADER),
            ("Verfügbarkeit", STYLE_HEADER),
            ("Beschreibung (Zeichen)", STYLE_HEADER),
            ("Link", STYLE_HEADER),
        ]
    )
    for idx, r in enumerate(err_items, 1):
        avail_label = r.get("delivery_text") or r.get("availability") or "–"
        s_errors.add_row(
            [
                (idx, STYLE_INT_ERR),
                (r.get("category") or "–", STYLE_ERR_ROW),
                (r.get("title") or "–", STYLE_ERR_ROW),
                (", ".join(r.get("issues", [])), STYLE_ERR_ROW),
                (r.get("http_status") or 0, STYLE_INT_ERR),
                (r.get("price"), STYLE_PRICE_ERR if r.get("price") is not None else STYLE_ERR_ROW),
                (r.get("image_count") or 0, STYLE_INT_ERR),
                (r.get("brand") or "–", STYLE_ERR_ROW),
                (avail_label, STYLE_ERR_ROW),
                (r.get("description_len") or 0, STYLE_INT_ERR),
                (r.get("url") or "", STYLE_LINK_ERR, r.get("url") or None),
            ]
        )

    # --- Sheet 3: Alle Produkte ---
    s_all = _SheetBuilder(
        "Alle Produkte",
        col_widths=[
            6.0, 10.0, 32.0, 44.0,
            10.0, 14.0, 10.0,
            10.0, 13.0,
            10.0, 9.0,
            10.0, 14.0,
            12.0, 16.0, 28.0,
            38.0, 54.0,
        ],
        freeze_header=True,
        autofilter=True,
    )
    s_all.add_row(
        [
            ("#", STYLE_HEADER),
            ("Status", STYLE_HEADER),
            ("Kategorie", STYLE_HEADER),
            ("Produkt", STYLE_HEADER),
            ("Link OK", STYLE_HEADER),
            ("Beschreibung OK", STYLE_HEADER),
            ("Zeichen", STYLE_HEADER),
            ("Preis OK", STYLE_HEADER),
            ("Preis (€)", STYLE_HEADER),
            ("Bild OK", STYLE_HEADER),
            ("Bilder", STYLE_HEADER),
            ("Marke OK", STYLE_HEADER),
            ("Marke", STYLE_HEADER),
            ("Verfügbar OK", STYLE_HEADER),
            ("Schema-Status", STYLE_HEADER),
            ("Lieferhinweis", STYLE_HEADER),
            ("Probleme", STYLE_HEADER),
            ("Link", STYLE_HEADER),
        ]
    )
    for idx, r in enumerate(results, 1):
        has_err = bool(r["issues"])
        row_style = STYLE_ERR_ROW if has_err else STYLE_DEFAULT
        int_style = STYLE_INT_ERR if has_err else STYLE_INT
        price_style = STYLE_PRICE_ERR if has_err else STYLE_PRICE
        link_style = STYLE_LINK_ERR if has_err else STYLE_LINK

        def _flag(ok: bool, applicable: bool = True) -> tuple[str, int]:
            if not applicable:
                return ("–", row_style)
            return ("OK", STYLE_OK) if ok else ("FEHLER", STYLE_ERR)

        link_ok = bool(r.get("link_ok"))
        s_all.add_row(
            [
                (idx, int_style),
                ("FEHLER" if has_err else "OK", STYLE_ERR if has_err else STYLE_OK),
                (r.get("category") or "–", row_style),
                (r.get("title") or "–", row_style),
                _flag(link_ok, True),
                _flag(bool(r.get("description_ok")), link_ok),
                (r.get("description_len") or 0, int_style),
                _flag(bool(r.get("price_ok")), link_ok),
                (r.get("price"), price_style if r.get("price") is not None else row_style),
                _flag(bool(r.get("image_ok")), link_ok),
                (r.get("image_count") or 0, int_style),
                _flag(bool(r.get("brand_ok")), link_ok),
                (r.get("brand") or "–", row_style),
                _flag(bool(r.get("available_ok")), link_ok),
                (r.get("availability") or "–", row_style),
                (r.get("delivery_text") or "–", row_style),
                (", ".join(r.get("issues", [])), row_style),
                (r.get("url") or "", link_style, r.get("url") or None),
            ]
        )

    sheets = [s_overview, s_errors, s_all]

    # Assemble ZIP archive
    output_path.parent.mkdir(parents=True, exist_ok=True)
    with zipfile.ZipFile(output_path, "w", compression=zipfile.ZIP_DEFLATED) as zf:
        # [Content_Types].xml
        ct_lines = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">',
            '  <Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>',
            '  <Default Extension="xml" ContentType="application/xml"/>',
            '  <Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>',
            '  <Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>',
        ]
        for i in range(1, len(sheets) + 1):
            ct_lines.append(
                f'  <Override PartName="/xl/worksheets/sheet{i}.xml" '
                'ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>'
            )
        ct_lines.append("</Types>")
        zf.writestr("[Content_Types].xml", "\n".join(ct_lines))

        # _rels/.rels
        zf.writestr(
            "_rels/.rels",
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">\n'
            '  <Relationship Id="rId1" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" '
            'Target="xl/workbook.xml"/>\n'
            "</Relationships>\n",
        )

        # xl/workbook.xml & xl/_rels/workbook.xml.rels
        wb_lines = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
            'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">',
            "  <sheets>",
        ]
        wb_rel_lines = [
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>',
            '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">',
        ]
        for i, sheet in enumerate(sheets, 1):
            safe_name = escape(sheet.name, {'"': "&quot;"})
            wb_lines.append(f'    <sheet name="{safe_name}" sheetId="{i}" r:id="rId{i}"/>')
            wb_rel_lines.append(
                f'  <Relationship Id="rId{i}" '
                'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" '
                f'Target="worksheets/sheet{i}.xml"/>'
            )
        style_rid = f"rId{len(sheets) + 1}"
        wb_rel_lines.append(
            f'  <Relationship Id="{style_rid}" '
            'Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" '
            'Target="styles.xml"/>'
        )
        wb_lines.append("  </sheets>")
        wb_lines.append("</workbook>")
        wb_rel_lines.append("</Relationships>")

        zf.writestr("xl/workbook.xml", "\n".join(wb_lines))
        zf.writestr("xl/_rels/workbook.xml.rels", "\n".join(wb_rel_lines))
        zf.writestr("xl/styles.xml", _styles_xml())

        # Worksheets + hyperlink rels
        for i, sheet in enumerate(sheets, 1):
            xml_str, rels = sheet.build_xml()
            zf.writestr(f"xl/worksheets/sheet{i}.xml", xml_str)
            if rels:
                zf.writestr(f"xl/worksheets/_rels/sheet{i}.xml.rels", _sheet_rels_xml(rels))

    return output_path
