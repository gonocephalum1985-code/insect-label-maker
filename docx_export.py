"""Generate print-ready specimen label .docx matching the user's exact hagaki Word template."""

from __future__ import annotations

import io
import os
from copy import deepcopy
from typing import Any, Dict, List

from docx import Document
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
TEMPLATE_PATH = os.path.join(BASE_DIR, "template_hagaki.docx")

ASCII_FONT = "PT Sans Narrow"
EAST_ASIA_FONT = "ヒラギノ角ゴシック W3"
CELL_WIDTH_TWIPS = 851  # 15.0 mm (exact value from user's template)


def _make_rpr(
    bold: bool = False,
    sz_half_pt: int = 7,
    w_scale: int | None = None,
    east_asia_hint: bool = False,
    include_bcs: bool = True,
) -> OxmlElement:
    """Create exact w:rPr matching user's Word template."""
    rPr = OxmlElement("w:rPr")

    rFonts = OxmlElement("w:rFonts")
    rFonts.set(qn("w:ascii"), ASCII_FONT)
    rFonts.set(qn("w:eastAsia"), EAST_ASIA_FONT)
    rFonts.set(qn("w:hAnsi"), ASCII_FONT)
    if east_asia_hint:
        rFonts.set(qn("w:hint"), "eastAsia")
    rPr.append(rFonts)

    if bold:
        rPr.append(OxmlElement("w:b"))
    elif include_bcs:
        rPr.append(OxmlElement("w:bCs"))

    color = OxmlElement("w:color")
    color.set(qn("w:val"), "000000")
    color.set(qn("w:themeColor"), "text1")
    rPr.append(color)

    if w_scale is not None:
        w_el = OxmlElement("w:w")
        w_el.set(qn("w:val"), str(w_scale))
        rPr.append(w_el)

    sz = OxmlElement("w:sz")
    sz.set(qn("w:val"), str(sz_half_pt))
    rPr.append(sz)

    szCs = OxmlElement("w:szCs")
    szCs.set(qn("w:val"), str(sz_half_pt))
    rPr.append(szCs)

    return rPr


def _make_paragraph(
    runs: List[tuple[str, bool]],
    line_twips: int = 80,
    sz_half_pt: int = 7,
    w_scale: int | None = None,
    is_japanese: bool = False,
) -> OxmlElement:
    """Create exact w:p element with exact line spacing and optional 90% horizontal scale."""
    p = OxmlElement("w:p")
    pPr = OxmlElement("w:pPr")

    spacing = OxmlElement("w:spacing")
    spacing.set(qn("w:line"), str(line_twips))
    spacing.set(qn("w:lineRule"), "exact")
    pPr.append(spacing)

    pPr.append(
        _make_rpr(
            bold=False,
            sz_half_pt=sz_half_pt,
            w_scale=w_scale,
            east_asia_hint=False,
            include_bcs=not is_japanese,
        )
    )
    p.append(pPr)

    for text, is_bold in runs:
        if not text:
            continue
        r = OxmlElement("w:r")
        r.append(
            _make_rpr(
                bold=is_bold,
                sz_half_pt=sz_half_pt,
                w_scale=w_scale,
                east_asia_hint=is_japanese,
                include_bcs=not is_japanese,
            )
        )
        t = OxmlElement("w:t")
        if text[0].isspace() or text[-1].isspace():
            t.set("{http://www.w3.org/XML/1998/namespace}space", "preserve")
        t.text = text
        r.append(t)
        p.append(r)

    return p


def _make_cell(label: Dict[str, Any] | None, sz_half_pt: int = 7) -> OxmlElement:
    """Build a single w:tc cell matching user's exact XML layout."""
    tc = OxmlElement("w:tc")
    tcPr = OxmlElement("w:tcPr")
    tcW = OxmlElement("w:tcW")
    tcW.set(qn("w:w"), str(CELL_WIDTH_TWIPS))
    tcW.set(qn("w:type"), "dxa")
    tcPr.append(tcW)
    tc.append(tcPr)

    if not label:
        tc.append(_make_paragraph([], line_twips=80, sz_half_pt=sz_half_pt))
        return tc

    # Paragraph 1: BOLD country + rest of English locality (line=80 exact = 4.0pt)
    country_bold = (label.get("country_bold") or "").strip()
    line1_rest = label.get("line1_rest") or ""
    p1_runs: List[tuple[str, bool]] = []
    if country_bold:
        p1_runs.append((country_bold, True))
    if line1_rest:
        p1_runs.append((line1_rest, False))
    if p1_runs:
        tc.append(_make_paragraph(p1_runs, line_twips=80, sz_half_pt=sz_half_pt))

    # Paragraph 2: coords + elevation (line=80 exact)
    line2 = (label.get("line2") or "").strip()
    if line2:
        tc.append(_make_paragraph([(line2, False)], line_twips=80, sz_half_pt=sz_half_pt))

    # Paragraph 3 (and optional 3b if method on newline): date + collector (+ method)
    line3 = (label.get("line3") or "").strip()
    if line3:
        for subline in line3.split("\n"):
            subline = subline.strip()
            if subline:
                tc.append(_make_paragraph([(subline, False)], line_twips=80, sz_half_pt=sz_half_pt))

    # Paragraph 4: Japanese 1-line locality (line=74 exact = 3.7pt, 90% horizontal scale!)
    line4 = (label.get("line4") or "").strip()
    if line4:
        tc.append(
            _make_paragraph(
                [(line4, False)],
                line_twips=74,
                sz_half_pt=sz_half_pt,
                w_scale=90,
                is_japanese=True,
            )
        )

    # Ensure at least one paragraph inside w:tc (required by OOXML spec)
    if tc.find(qn("w:p")) is None:
        tc.append(_make_paragraph([], line_twips=80, sz_half_pt=sz_half_pt))

    return tc


def _create_fallback_doc() -> Document:
    """Create hagaki landscape doc from scratch if template_hagaki.docx is missing."""
    doc = Document()
    body = doc.element.body
    sectPr = body.find(qn("w:sectPr"))
    if sectPr is None:
        sectPr = OxmlElement("w:sectPr")
        body.append(sectPr)
    for tag in ("w:pgSz", "w:pgMar", "w:cols", "w:docGrid"):
        old = sectPr.find(qn(tag))
        if old is not None:
            sectPr.remove(old)
    sectPr.append(
        parse_xml(f'<w:pgSz {nsdecls("w")} w:w="8380" w:h="5660" w:orient="landscape"/>')
    )
    sectPr.append(
        parse_xml(
            f'<w:pgMar {nsdecls("w")} w:top="284" w:right="284" w:bottom="284" '
            'w:left="284" w:header="851" w:footer="992" w:gutter="0"/>'
        )
    )
    sectPr.append(parse_xml(f'<w:cols {nsdecls("w")} w:space="425"/>'))
    sectPr.append(parse_xml(f'<w:docGrid {nsdecls("w")} w:type="lines" w:linePitch="400"/>'))

    tbl = parse_xml(
        f'<w:tbl {nsdecls("w")}>'
        "<w:tblPr>"
        '<w:tblW w:w="0" w:type="auto"/>'
        "<w:tblBorders>"
        '<w:top w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:left w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:bottom w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:right w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideH w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        '<w:insideV w:val="none" w:sz="0" w:space="0" w:color="auto"/>'
        "</w:tblBorders>"
        '<w:tblLayout w:type="fixed"/>'
        "<w:tblCellMar>"
        '<w:top w:w="6" w:type="dxa"/>'
        '<w:left w:w="6" w:type="dxa"/>'
        '<w:bottom w:w="6" w:type="dxa"/>'
        '<w:right w:w="11" w:type="dxa"/>'
        "</w:tblCellMar>"
        "</w:tblPr>"
        "<w:tblGrid>"
        + "".join(f'<w:gridCol w:w="{CELL_WIDTH_TWIPS}"/>' for _ in range(9))
        + "</w:tblGrid>"
        "</w:tbl>"
    )
    body.insert(0, tbl)
    return doc


def build_label_docx(
    items: List[Dict[str, Any]],
    cols: int = 9,
    font_size_pt: float = 3.5,
) -> bytes:
    """
    Build a print-ready .docx matching the user's exact hagaki landscape Word file:
      - Page: 147.8 mm × 99.8 mm (hagaki landscape, 8380 × 5660 twips), 5mm margins (284 twips)
      - Table: 9 columns × 851 twips (15.0 mm each), fixed layout, no borders, tiny cell padding
      - Font: PT Sans Narrow / ヒラギノ角ゴシック W3, 3.5 pt (sz=7)
      - Line spacing: exact 4.0pt (80 twips) for EN, exact 3.7pt (74 twips) + 90% width for JA
    """
    if os.path.isfile(TEMPLATE_PATH):
        doc = Document(TEMPLATE_PATH)
    else:
        doc = _create_fallback_doc()

    expanded: List[Dict[str, Any]] = []
    for it in items:
        copies = max(1, min(int(it.get("copies", 108)), 1080))
        for _ in range(copies):
            expanded.append(it)

    cols = 9  # Fixed to user's 9-column hagaki template
    sz_half_pt = max(4, int(round(float(font_size_pt) * 2)))

    tbl = doc.element.body.find(qn("w:tbl"))
    if tbl is None:
        doc = _create_fallback_doc()
        tbl = doc.element.body.find(qn("w:tbl"))

    # Remove all existing rows from template table, keeping exact tblPr & tblGrid intact
    for old_tr in list(tbl.findall(qn("w:tr"))):
        tbl.remove(old_tr)

    rows_needed = max(1, (len(expanded) + cols - 1) // cols)
    for r in range(rows_needed):
        tr = OxmlElement("w:tr")
        for c in range(cols):
            idx = r * cols + c
            label = expanded[idx] if idx < len(expanded) else None
            tr.append(_make_cell(label, sz_half_pt=sz_half_pt))
        tbl.append(tr)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def build_id_label_docx(specimen_ids: List[str], copies_each: int = 1) -> bytes:
    """
    Build compact sequential Specimen ID labels (e.g. 'NKHirai 1432', 'NKHirai 1433'...)
    on the same hagaki landscape template for pin tags & DNA extraction tubes.
    """
    if os.path.isfile(TEMPLATE_PATH):
        doc = Document(TEMPLATE_PATH)
    else:
        doc = _create_fallback_doc()

    expanded: List[str] = []
    copies_each = max(1, min(int(copies_each), 10))
    for sid in specimen_ids:
        s = str(sid or "").strip()
        if s:
            for _ in range(copies_each):
                expanded.append(s)

    cols = 9
    tbl = doc.element.body.find(qn("w:tbl"))
    if tbl is None:
        doc = _create_fallback_doc()
        tbl = doc.element.body.find(qn("w:tbl"))

    for old_tr in list(tbl.findall(qn("w:tr"))):
        tbl.remove(old_tr)

    rows_needed = max(1, (len(expanded) + cols - 1) // cols)
    for r in range(rows_needed):
        tr = OxmlElement("w:tr")
        for c in range(cols):
            idx = r * cols + c
            tc = OxmlElement("w:tc")
            tcPr = OxmlElement("w:tcPr")
            tcW = OxmlElement("w:tcW")
            tcW.set(qn("w:w"), str(CELL_WIDTH_TWIPS))
            tcW.set(qn("w:type"), "dxa")
            tcPr.append(tcW)
            tc.append(tcPr)
            sid = expanded[idx] if idx < len(expanded) else ""
            if sid:
                tc.append(_make_paragraph([(sid, True)], line_twips=110, sz_half_pt=9))
            else:
                tc.append(_make_paragraph([], line_twips=110, sz_half_pt=9))
            tr.append(tc)
        tbl.append(tr)

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()

