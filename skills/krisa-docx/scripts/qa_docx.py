#!/usr/bin/env python3
"""Hard post-build XML & visual style QA linter for KRISA .docx documents (exits non-zero on violations)."""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
EMU_PER_INCH = 914400
EMU_PER_TWIP = 635
W = f"{{{W_NS}}}"

PLACEHOLDER_PATTERNS = (
    "seksyen ini adalah ruangan untuk",
    "todo",
    "tbd",
    "<nama",
)

CAPTION_PREFIX_RE = re.compile(r"^(Jadual|Rajah)\s+", re.IGNORECASE)
HARDCODED_CAPTION_RE = re.compile(r"^(Jadual|Rajah)\s+\d+(?:\.\d+)*\b", re.IGNORECASE)
SEQ_FIELD_RE = re.compile(r"\bSEQ\s+(Jadual|Rajah)\b", re.IGNORECASE)
KRISA_ID_RE = re.compile(r"\b(?:BF|PFD|SF|DFD|DS|UI|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*\b")
UPPERCASE_ENTITY_LEAK_RE = re.compile(r"\bENTITI\s+TBL_[A-Z0-9_]+\b")

ALLOWED_KRISA_FILLS = {"011893", "031793", "031791", "D9D9D9", "F2F2F2", "FFFFFF", "auto"}

EXPECTED_SDS_REV_HEADERS = [
    "VERSI",
    "TARIKH",
    "DIKEMAS KINI OLEH",
    "RINGKASAN PINDAAN",
    "SENARAI EDARAN",
]
EXPECTED_BRS_KAWALAN_HEADERS = [
    "No. Versi",
    "Tarikh",
    "Ringkasan Pindaan",
    "Penyedia",
]


def _w(tag: str) -> str:
    return f"{W}{tag}"


def _p_text(p: etree._Element) -> str:
    return "".join(t.text or "" for t in p.iter(_w("t"))).strip()


def _p_style(p: etree._Element) -> str | None:
    ppr = p.find(_w("pPr"))
    if ppr is None:
        return None
    ps = ppr.find(_w("pStyle"))
    if ps is None:
        return None
    return ps.get(_w("val"))


def _p_align(p: etree._Element) -> str | None:
    ppr = p.find(_w("pPr"))
    if ppr is None:
        return None
    jc = ppr.find(_w("jc"))
    return jc.get(_w("val")) if jc is not None else None


def _has_seq_field(p: etree._Element) -> bool:
    for instr in p.iter(_w("instrText")):
        if instr.text and SEQ_FIELD_RE.search(instr.text):
            return True
    for fld in p.iter(_w("fldSimple")):
        val = fld.get(_w("instr")) or ""
        if SEQ_FIELD_RE.search(val):
            return True
    return False


def _load_style_bold_and_meta(styles_root: etree._Element) -> dict[str, dict[str, Any]]:
    meta: dict[str, dict[str, Any]] = {}
    for st in styles_root.findall(_w("style")):
        if st.get(_w("type")) != "paragraph":
            continue
        sid = st.get(_w("styleId")) or ""
        rpr = st.find(_w("rPr"))
        ppr = st.find(_w("pPr"))
        font = None
        size_pt = None
        color = None
        bold = False
        caps = False
        if rpr is not None:
            rf = rpr.find(_w("rFonts"))
            if rf is not None:
                font = rf.get(_w("ascii")) or rf.get(_w("hAnsi"))
            sz = rpr.find(_w("sz"))
            if sz is not None and sz.get(_w("val")):
                size_pt = int(sz.get(_w("val"))) / 2.0
            col = rpr.find(_w("color"))
            if col is not None:
                color = col.get(_w("val"))
            b = rpr.find(_w("b"))
            if b is not None and (b.get(_w("val")) or "true").lower() not in ("0", "false"):
                bold = True
            c = rpr.find(_w("caps"))
            if c is not None and (c.get(_w("val")) or "true").lower() not in ("0", "false"):
                caps = True
        align = None
        keep_next = False
        if ppr is not None:
            jc = ppr.find(_w("jc"))
            if jc is not None:
                align = jc.get(_w("val"))
            kn = ppr.find(_w("keepNext"))
            if kn is not None and (kn.get(_w("val")) or "true").lower() not in ("0", "false"):
                keep_next = True
        meta[sid] = {
            "font": font,
            "size_pt": size_pt,
            "color": color,
            "bold": bold,
            "caps": caps,
            "align": align,
            "keep_next": keep_next,
        }
    return meta


def lint_docx(docx_path: Path, *, check_style_fidelity: bool = True) -> dict[str, Any]:
    """Run all mandatory KRISA OOXML & visual fidelity QA gates against a compiled .docx."""
    docx_path = Path(docx_path)
    if not docx_path.is_file():
        raise FileNotFoundError(f"DOCX file not found: {docx_path}")

    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
        styles_root = (
            etree.fromstring(zf.read("word/styles.xml"))
            if "word/styles.xml" in zf.namelist()
            else None
        )
        settings_root = (
            etree.fromstring(zf.read("word/settings.xml"))
            if "word/settings.xml" in zf.namelist()
            else None
        )

    body = root.find(_w("body"))
    if body is None:
        raise ValueError("Invalid word/document.xml: missing <w:body>.")

    style_meta = _load_style_bold_and_meta(styles_root) if styles_root is not None else {}
    violations: list[dict[str, Any]] = []

    def _check_bold_krisa_ids(p: etree._Element, style_id: str | None, location: str) -> None:
        style_is_bold = bool(style_id and style_meta.get(style_id, {}).get("bold"))
        if style_is_bold:
            return
        for r in p.findall(_w("r")):
            txt = "".join(t.text or "" for t in r.findall(_w("t")))
            if not txt or not KRISA_ID_RE.search(txt):
                continue
            rpr = r.find(_w("rPr"))
            b_el = rpr.find(_w("b")) if rpr is not None else None
            is_bold = b_el is not None and (b_el.get(_w("val")) or "true").lower() not in ("0", "false")
            if not is_bold:
                violations.append(
                    {
                        "gate": "BOLD_KRISA_ID",
                        "location": location,
                        "detail": "KRISA identifier run is not bold.",
                        "snippet": txt[:80],
                    }
                )

    def _check_paragraph(p: etree._Element, location: str) -> None:
        # Check embedded image centering (Gambar style or centered jc) even when text is empty
        if check_style_fidelity and location.startswith("body.p["):
            if p.find(f".//{_w('drawing')}") is not None:
                img_st = _p_style(p)
                img_al = _p_align(p) or (style_meta.get(img_st or "", {}).get("align"))
                if img_st != "Gambar" or img_al != "center":
                    violations.append(
                        {
                            "gate": "IMAGE_CENTERING",
                            "location": location,
                            "detail": (
                                f"Embedded image paragraph must use 'Gambar' style and center alignment "
                                f"(got style={img_st!r}, align={img_al!r})."
                            ),
                            "snippet": "<drawing>",
                        }
                    )
        text = _p_text(p)
        if not text:
            return
        style_id = _p_style(p)
        # Gate 1: Zero Normal Style Gate
        if style_id is None or style_id.lower() == "normal":
            violations.append(
                {
                    "gate": "ZERO_NORMAL_STYLE",
                    "location": location,
                    "detail": f"Paragraph uses forbidden style '{style_id or '<missing>'}'.",
                    "snippet": text[:80],
                }
            )
        # Gate 2: Placeholder Gate
        lowered = text.lower()
        for pat in PLACEHOLDER_PATTERNS:
            if pat in lowered:
                violations.append(
                    {
                        "gate": "PLACEHOLDER_TEXT",
                        "location": location,
                        "detail": f"Leftover placeholder/instruction matched '{pat}'.",
                        "snippet": text[:80],
                    }
                )
        # Gate 4: Caption Field Gate & Named Caption Styles (Cap-Jadual / Cap-Rajah)
        is_caption_style = bool(
            style_id and ("caption" in style_id.lower() or "kapsyen" in style_id.lower() or "cap-" in style_id.lower())
        )
        if location.startswith("body.p[") and (
            (is_caption_style and CAPTION_PREFIX_RE.match(text))
            or HARDCODED_CAPTION_RE.match(text)
        ):
            if not _has_seq_field(p):
                violations.append(
                    {
                        "gate": "CAPTION_SEQ_FIELD",
                        "location": location,
                        "detail": "Caption starting with 'Jadual '/'Rajah ' lacks a real Word SEQ field.",
                        "snippet": text[:80],
                    }
                )
            elif check_style_fidelity:
                if text.lower().startswith("jadual ") and style_id != "Cap-Jadual":
                    violations.append(
                        {
                            "gate": "CAPTION_STYLE",
                            "location": location,
                            "detail": f"Jadual caption must use 'Cap-Jadual' style (got '{style_id}').",
                            "snippet": text[:80],
                        }
                    )
                elif text.lower().startswith("rajah ") and style_id != "Cap-Rajah":
                    violations.append(
                        {
                            "gate": "CAPTION_STYLE",
                            "location": location,
                            "detail": f"Rajah caption must use 'Cap-Rajah' style (got '{style_id}').",
                            "snippet": text[:80],
                        }
                    )
        # Gate 9: No uppercase ENTITI TBL_* leak
        if check_style_fidelity and location.startswith("body.p["):
            if UPPERCASE_ENTITY_LEAK_RE.search(text):
                violations.append(
                    {
                        "gate": "ENTITY_CASING",
                        "location": location,
                        "detail": "Uppercase 'ENTITI TBL_*' leak detected; entity heading must preserve lowercase table name.",
                        "snippet": text[:80],
                    }
                )
        # Gate 7: Bold KRISA ID Gate
        if check_style_fidelity:
            _check_bold_krisa_ids(p, style_id, location)

    # Pre-compute printable width, printable height, and orientation for each section in document order
    sect_dims: list[tuple[int, int, bool]] = []
    for sp in body.findall(f".//{_w('sectPr')}"):
        pgsz = sp.find(_w("pgSz"))
        pgmar = sp.find(_w("pgMar"))
        pw = int(pgsz.get(_w("w")) or "11906") if pgsz is not None else 11906
        ph = int(pgsz.get(_w("h")) or "16838") if pgsz is not None else 16838
        orient = (pgsz.get(_w("orient")) or "").lower() if pgsz is not None else ""
        is_landscape = orient == "landscape" or pw > ph
        mt = int(pgmar.get(_w("top")) or "1440") if pgmar is not None else 1440
        mb = int(pgmar.get(_w("bottom")) or "1440") if pgmar is not None else 1440
        ml = int(pgmar.get(_w("left")) or "873") if pgmar is not None else 873
        mr = int(pgmar.get(_w("right")) or "1440") if pgmar is not None else 1440
        mg = int(pgmar.get(_w("gutter")) or "454") if pgmar is not None else 454
        sect_dims.append((pw - ml - mr - mg, ph - mt - mb, is_landscape))

    body_p_idx = 0
    tbl_idx = 0
    sec_idx = 0
    body_headings_lower: list[str] = []
    seen_seq_nums: dict[str, list[int]] = {"Rajah": [], "Jadual": []}
    pending_entity_name: str | None = None

    for child in body:
        if child.tag == _w("p"):
            _check_paragraph(child, f"body.p[{body_p_idx}]")
            p_txt = _p_text(child)
            # Gate: Unique sequential Rajah / Jadual SEQ numbers
            if _has_seq_field(child):
                m_seq = re.match(r"^(Rajah|Jadual)\s+(\d+)\b", p_txt, re.IGNORECASE)
                if m_seq:
                    kind = "Rajah" if m_seq.group(1).lower() == "rajah" else "Jadual"
                    num = int(m_seq.group(2))
                    if num in seen_seq_nums[kind]:
                        violations.append(
                            {
                                "gate": "UNIQUE_SEQ_NUMBERS",
                                "location": f"body.p[{body_p_idx}]",
                                "detail": f"Duplicate {kind} sequence number '{num}' detected.",
                                "snippet": p_txt[:80],
                            }
                        )
                    seen_seq_nums[kind].append(num)
            # Track Entiti <nama_jadual> headings for entity-to-table parity
            m_ent = re.match(r"^Entiti\s+([a-z0-9_]+)$", p_txt)
            if m_ent:
                pending_entity_name = m_ent.group(1)
            if check_style_fidelity and sect_dims:
                avail_w_tw, avail_h_tw, is_land = sect_dims[min(sec_idx, len(sect_dims) - 1)]
                max_w_emu = avail_w_tw * EMU_PER_TWIP + 50 * EMU_PER_TWIP
                max_h_emu = min(
                    int((5.2 if is_land else 6.5) * EMU_PER_INCH),
                    avail_h_tw * EMU_PER_TWIP,
                )
                for ext in child.findall(f".//{{{WP_NS}}}extent"):
                    cx = int(ext.get("cx") or "0")
                    cy = int(ext.get("cy") or "0")
                    if cy > max_h_emu:
                        violations.append(
                            {
                                "gate": "IMAGE_HEIGHT_OVERFLOW",
                                "location": f"body.p[{body_p_idx}] (section[{sec_idx}])",
                                "detail": (
                                    f"Embedded image height ({cy / EMU_PER_INCH:.2f} in) exceeds safe "
                                    f"{'Landscape' if is_land else 'Portrait'} limit ({max_h_emu / EMU_PER_INCH:.2f} in)."
                                ),
                                "snippet": "<wp:extent>",
                            }
                        )
                    if cx > max_w_emu:
                        violations.append(
                            {
                                "gate": "IMAGE_WIDTH_OVERFLOW",
                                "location": f"body.p[{body_p_idx}] (section[{sec_idx}])",
                                "detail": (
                                    f"Embedded image width ({cx / EMU_PER_INCH:.2f} in) exceeds section "
                                    f"printable width ({avail_w_tw / 1440.0:.2f} in)."
                                ),
                                "snippet": "<wp:extent>",
                            }
                        )
            st = _p_style(child) or ""
            if "heading" in st.lower():
                body_headings_lower.append(_p_text(child).lower())
            if child.find(f"{_w('pPr')}/{_w('sectPr')}") is not None:
                sec_idx += 1
            body_p_idx += 1
        elif child.tag == _w("tbl"):
            tbl_grid = child.find(_w("tblGrid"))
            grid_col_els = tbl_grid.findall(_w("gridCol")) if tbl_grid is not None else []
            grid_cols = len(grid_col_els)
            total_tbl_w = sum(int(gc.get(_w("w")) or "0") for gc in grid_col_els)
            if check_style_fidelity and sect_dims and total_tbl_w > 0:
                avail_w = sect_dims[min(sec_idx, len(sect_dims) - 1)][0]
                if total_tbl_w > avail_w + 50:
                    violations.append(
                        {
                            "gate": "TABLE_WIDTH_OVERFLOW",
                            "location": f"table[{tbl_idx}] (section[{sec_idx}])",
                            "detail": (
                                f"Table total width ({total_tbl_w} twips) exceeds active section "
                                f"printable width ({avail_w} twips + 50 tolerance)."
                            ),
                            "snippet": "",
                        }
                    )

            if check_style_fidelity:
                tblpr = child.find(_w("tblPr"))
                borders = tblpr.find(_w("tblBorders")) if tblpr is not None else None
                if borders is None or borders.find(_w("top")) is None:
                    violations.append(
                        {
                            "gate": "TABLE_VISUAL_FIDELITY",
                            "location": f"table[{tbl_idx}]",
                            "detail": "Table is missing explicit <w:tblBorders>.",
                            "snippet": "",
                        }
                    )
                tbl_jc = tblpr.find(_w("jc")) if tblpr is not None else None
                if tbl_jc is None or tbl_jc.get(_w("val")) != "center":
                    violations.append(
                        {
                            "gate": "TABLE_CENTERING",
                            "location": f"table[{tbl_idx}]",
                            "detail": "Table must have <w:jc w:val='center'/> in <w:tblPr>.",
                            "snippet": "",
                        }
                    )

            rows = child.findall(_w("tr"))
            if check_style_fidelity and pending_entity_name is not None and rows:
                r0_cells = [
                    " ".join(_p_text(p) for p in tc.findall(_w("p"))).strip()
                    for tc in rows[0].findall(_w("tc"))
                ]
                if len(r0_cells) >= 2 and r0_cells[0].lower() == "nama jadual":
                    if r0_cells[1] != pending_entity_name:
                        violations.append(
                            {
                                "gate": "ENTITY_TABLE_PARITY",
                                "location": f"table[{tbl_idx}].row[0]",
                                "detail": (
                                    f"Entity heading 'Entiti {pending_entity_name}' does not match "
                                    f"Nama Jadual cell '{r0_cells[1]}'."
                                ),
                                "snippet": r0_cells[1],
                            }
                        )
                    pending_entity_name = None
            if check_style_fidelity and rows:
                r0_texts = [
                    " ".join(_p_text(p) for p in tc.findall(_w("p"))).strip()
                    for tc in rows[0].findall(_w("tc"))
                ]
                # Front-matter header exactness checks
                if grid_cols == 5 and any("versi" in t.lower() for t in r0_texts):
                    if r0_texts != EXPECTED_SDS_REV_HEADERS:
                        violations.append(
                            {
                                "gate": "FRONT_MATTER_HEADERS",
                                "location": f"table[{tbl_idx}].row[0]",
                                "detail": f"SDS Rekod Pengemaskinian headers must be {EXPECTED_SDS_REV_HEADERS} (got {r0_texts}).",
                                "snippet": " | ".join(r0_texts)[:80],
                            }
                        )
                elif grid_cols == 4 and any("versi" in t.lower() for t in r0_texts):
                    if r0_texts != EXPECTED_BRS_KAWALAN_HEADERS:
                        violations.append(
                            {
                                "gate": "FRONT_MATTER_HEADERS",
                                "location": f"table[{tbl_idx}].row[0]",
                                "detail": f"BRS Kawalan Dokumen headers must be {EXPECTED_BRS_KAWALAN_HEADERS} (got {r0_texts}).",
                                "snippet": " | ".join(r0_texts)[:80],
                            }
                        )
                # Minimum width checks: BIL. >= 700 twips, DFD sub-headers >= 1040 twips
                col_ws = [int(gc.get(_w("w")) or "0") for gc in grid_col_els]
                if r0_texts and r0_texts[0].lower().startswith("bil") and col_ws and col_ws[0] < 700:
                    violations.append(
                        {
                            "gate": "TABLE_MIN_COL_WIDTH",
                            "location": f"table[{tbl_idx}].col[0]",
                            "detail": f"BIL. column width ({col_ws[0]} twips) must be >= 700 twips.",
                            "snippet": r0_texts[0],
                        }
                    )
                if grid_cols == 12 and len(rows) >= 2 and "sumber" in " ".join(r0_texts).lower():
                    for ci in (2, 3, 4, 6, 7, 8):
                        if ci < len(col_ws) and col_ws[ci] < 1040:
                            violations.append(
                                {
                                    "gate": "TABLE_MIN_COL_WIDTH",
                                    "location": f"table[{tbl_idx}].col[{ci}]",
                                    "detail": f"DFD sub-header col {ci} width ({col_ws[ci]} twips) must be >= 1040 twips.",
                                    "snippet": "",
                                }
                            )
                # DFD 12-col Row 1 shading check: cols 0,1,10,11 = D9D9D9; cols 2..9 = 011893
                if grid_cols == 12 and len(rows) >= 2 and "sumber" in " ".join(r0_texts).lower():
                    r1_tcs = rows[1].findall(_w("tc"))
                    if len(r1_tcs) == 12:
                        for ci in (0, 1, 10, 11):
                            shd = r1_tcs[ci].find(f"{_w('tcPr')}/{_w('shd')}")
                            fill = (shd.get(_w("fill")) or "").upper() if shd is not None else ""
                            if fill != "D9D9D9":
                                violations.append(
                                    {
                                        "gate": "TABLE_VISUAL_FIDELITY",
                                        "location": f"table[{tbl_idx}].row[1].col[{ci}]",
                                        "detail": f"DFD Row 1 col {ci} must have fill 'D9D9D9' (got '{fill}').",
                                        "snippet": "",
                                    }
                                )

            for r_idx, tr in enumerate(rows):
                span_sum = 0
                for c_idx, tc in enumerate(tr.findall(_w("tc"))):
                    tcpr = tc.find(_w("tcPr"))
                    span = 1
                    if tcpr is not None:
                        gs = tcpr.find(_w("gridSpan"))
                        if gs is not None and gs.get(_w("val")):
                            span = int(gs.get(_w("val")))
                        if check_style_fidelity:
                            shd = tcpr.find(_w("shd"))
                            if shd is not None:
                                fill = (shd.get(_w("fill")) or "").upper()
                                if fill and fill not in ALLOWED_KRISA_FILLS:
                                    violations.append(
                                        {
                                            "gate": "TABLE_VISUAL_FIDELITY",
                                            "location": f"table[{tbl_idx}].row[{r_idx}].col[{c_idx}]",
                                            "detail": f"Unexpected table fill hex '{fill}' outside KRISA palette.",
                                            "snippet": "",
                                        }
                                    )
                    span_sum += span
                    for cp_idx, cp in enumerate(tc.findall(_w("p"))):
                        loc = f"table[{tbl_idx}].row[{r_idx}].col[{c_idx}].p[{cp_idx}]"
                        _check_paragraph(cp, loc)
                        # Centered + Segoe UI Symbol check on DFD tickmarks (✓)
                        if check_style_fidelity and _p_text(cp) == "✓":
                            al = _p_align(cp)
                            if al != "center":
                                violations.append(
                                    {
                                        "gate": "TABLE_VISUAL_FIDELITY",
                                        "location": loc,
                                        "detail": f"DFD tickmark '✓' must be centered (got '{al}').",
                                        "snippet": "✓",
                                    }
                                )
                            rfonts = cp.find(f"{_w('r')}/{_w('rPr')}/{_w('rFonts')}")
                            sym_font = rfonts.get(_w("ascii")) if rfonts is not None else None
                            if sym_font != "Segoe UI Symbol":
                                violations.append(
                                    {
                                        "gate": "TABLE_VISUAL_FIDELITY",
                                        "location": loc,
                                        "detail": f"DFD tickmark '✓' must use 'Segoe UI Symbol' font (got '{sym_font}').",
                                        "snippet": "✓",
                                    }
                                )
                if grid_cols == 0 or span_sum != grid_cols:
                    violations.append(
                        {
                            "gate": "TABLE_GRID_INTEGRITY",
                            "location": f"table[{tbl_idx}].row[{r_idx}]",
                            "detail": (
                                f"Row gridSpan sum ({span_sum}) does not match "
                                f"tblGrid column count ({grid_cols})."
                            ),
                            "snippet": "",
                        }
                    )
            tbl_idx += 1

    if check_style_fidelity:
        if "Text1" in style_meta:
            t1 = style_meta["Text1"]
            if t1.get("align") != "both" or t1.get("font") != "Arial" or t1.get("size_pt") != 12.0:
                violations.append(
                    {
                        "gate": "STYLE_SPEC_FIDELITY",
                        "location": "styles.xml#Text1",
                        "detail": f"Body style Text1 must be Arial 12pt justified (got {t1}).",
                        "snippet": "",
                    }
                )
        if "Heading1" in style_meta:
            h1 = style_meta["Heading1"]
            if h1.get("font") != "Arial" or not h1.get("bold") or (h1.get("size_pt") or 0) < 14.0:
                violations.append(
                    {
                        "gate": "STYLE_SPEC_FIDELITY",
                        "location": "styles.xml#Heading1",
                        "detail": f"Heading1 must be Arial >= 14pt bold (got {h1}).",
                        "snippet": "",
                    }
                )
        if "Cap-Jadual" in style_meta and not style_meta["Cap-Jadual"].get("keep_next"):
            violations.append(
                {
                    "gate": "STYLE_SPEC_FIDELITY",
                    "location": "styles.xml#Cap-Jadual",
                    "detail": "Caption style 'Cap-Jadual' must enable keepNext.",
                    "snippet": "",
                }
            )
        # Zero Aptos font leak gate across styles.xml and document.xml
        for xml_label, xml_root in (("styles.xml", styles_root), ("document.xml", root)):
            if xml_root is None:
                continue
            for rf in xml_root.iter(_w("rFonts")):
                vals = [rf.get(_w(a)) or "" for a in ("ascii", "hAnsi", "cs", "eastAsia")]
                if any("aptos" in v.lower() for v in vals):
                    violations.append(
                        {
                            "gate": "NO_APTOS_FONT",
                            "location": xml_label,
                            "detail": f"Forbidden 'Aptos' font leak detected in {xml_label}: {vals}.",
                            "snippet": "",
                        }
                    )
                    break

        uf_ok = False
        if settings_root is not None:
            uf = settings_root.find(_w("updateFields"))
            if uf is not None and (uf.get(_w("val")) or "true").lower() not in ("0", "false"):
                uf_ok = True
        if not uf_ok:
            violations.append(
                {
                    "gate": "TOC_AND_UPDATE_FIELDS",
                    "location": "word/settings.xml",
                    "detail": "Missing <w:updateFields w:val='true'/> in settings.xml.",
                    "snippet": "",
                }
            )

        instr_list = [(el.text or "").strip() for el in body.iter(_w("instrText"))]
        all_instrs = " | ".join(instr_list)
        seq_rajah_count = sum(1 for x in instr_list if "SEQ Rajah" in x)
        seq_jadual_count = sum(1 for x in instr_list if "SEQ Jadual" in x)

        # Standalone Cover Page has 0 tables, 0 SEQ fields, and no TOC/body sections
        is_standalone_cover = (
            tbl_idx == 0 and seq_rajah_count == 0 and seq_jadual_count == 0 and body_p_idx <= 10
        )

        if not is_standalone_cover:
            for required_tok in ('TOC \\o', 'TOC \\h \\z \\c "Jadual"'):
                if required_tok not in all_instrs:
                    violations.append(
                        {
                            "gate": "TOC_AND_UPDATE_FIELDS",
                            "location": "word/document.xml",
                            "detail": f"Missing required Word TOC field instruction containing '{required_tok}'.",
                            "snippet": "",
                        }
                    )

            has_senarai_rajah_toc = 'TOC \\h \\z \\c "Rajah"' in all_instrs
            has_senarai_rajah_hdr = any("senarai rajah" in h for h in body_headings_lower)
            if seq_rajah_count == 0 and (has_senarai_rajah_toc or has_senarai_rajah_hdr):
                violations.append(
                    {
                        "gate": "CONDITIONAL_SENARAI_RAJAH",
                        "location": "word/document.xml",
                        "detail": "Document has 0 figures (SEQ Rajah = 0) so SENARAI RAJAH must be omitted.",
                        "snippet": "",
                    }
                )
            elif seq_rajah_count > 0 and not has_senarai_rajah_toc:
                violations.append(
                    {
                        "gate": "CONDITIONAL_SENARAI_RAJAH",
                        "location": "word/document.xml",
                        "detail": f"Document has {seq_rajah_count} figure(s) but is missing TOC \\h \\z \\c \"Rajah\".",
                        "snippet": "",
                    }
                )

            pg_fmts = [
                pg.get(_w("fmt"))
                for pg in body.findall(f".//{_w('sectPr')}/{_w('pgNumType')}")
            ]
            if "lowerRoman" not in pg_fmts or "decimal" not in pg_fmts:
                violations.append(
                    {
                        "gate": "TOC_AND_UPDATE_FIELDS",
                        "location": "word/document.xml#sectPr",
                        "detail": f"Expected both 'lowerRoman' and 'decimal' page numbering sections (got {pg_fmts}).",
                        "snippet": "",
                    }
                )

    return {
        "docx": str(docx_path),
        "passed": len(violations) == 0,
        "violation_count": len(violations),
        "tables_checked": tbl_idx,
        "body_paragraphs_checked": body_p_idx,
        "violations": violations,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Hard QA XML & visual style linter for compiled KRISA .docx documents."
    )
    parser.add_argument("--docx", required=True, help="Path to compiled .docx file.")
    parser.add_argument("--json", action="store_true", help="Output JSON QA report.")
    args = parser.parse_args(argv)

    report = lint_docx(Path(args.docx))

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        if report["passed"]:
            print(
                f"[PASS] {report['docx']} passed all QA gates "
                f"(tables={report['tables_checked']}, "
                f"body_paragraphs={report['body_paragraphs_checked']}, violations=0)."
            )
        else:
            print(
                f"[FAIL] {report['docx']} failed QA with {report['violation_count']} violation(s):"
            )
            for v in report["violations"]:
                snip = f' | "{v["snippet"]}"' if v["snippet"] else ""
                print(f"  - [{v['gate']}] {v['location']}: {v['detail']}{snip}")

    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
