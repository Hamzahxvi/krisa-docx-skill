#!/usr/bin/env python3
"""Deterministic OOXML prototype cloner + style enforcer + native Word TOC/SEQ compiler.

Supports official KRISA document modes:
  --doc-type brs | sds_sf_dfd_erd | sds_ui | sds_senario | full

NEVER calls Document.add_table() to build KRISA tables. Deep-copies locked prototype
<w:tbl> XML elements and clones template <w:tr> rows so column widths, borders,
shading, cell margins, vertical alignment, per-column alignment, gridSpan, tblHeader,
and cantSplit remain 100% intact.
"""

from __future__ import annotations

import argparse
import copy
import json
import re
import struct
import sys
import zipfile
from pathlib import Path
from typing import Any

from docx import Document
from docx.image.image import Image as DocxImage
from docx.shared import Inches
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"

KRISA_ID_SPLIT_RE = re.compile(r"(\b(?:BF|PFD|SF|DFD|DS|UI|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*\b)")
LEADING_NUM_RE = re.compile(r"^\s*(?:\d+[\.\)]\s+|[-•]\s+)")

REQUIRED_STYLE_KEYS = (
    "heading_1",
    "heading_1_center",
    "heading_2",
    "heading_3",
    "body_text",
    "table_text",
    "table_header",
    "caption_table",
    "caption_figure",
)

PROTOTYPE_KEYS = (
    "brs_activity",
    "sds_actor_mapping",
    "sds_dfd",
    "sds_erd",
    "sds_ui_mapping",
    "sds_usecase",
    "kawalan_dokumen",
    "rekod_pengemaskinian",
    "definisi_akronim",
    "penghargaan",
    "brs_keterangan_fungsi",
    "brs_senarai_pengguna",
    "srs_notasi",
    "srs_senarai_aktor",
    "srs_keterangan_usecase",
)

DOC_TYPES = ("cover_page", "brs", "srs", "sds_sf_dfd_erd", "sds_ui", "sds_senario", "full")

DOC_TYPE_TITLES = {
    "cover_page": "SPESIFIKASI REKA BENTUK SISTEM (SDS)",
    "brs": "SPESIFIKASI KEPERLUAN BISNES (BRS)",
    "srs": "SPESIFIKASI KEPERLUAN SISTEM (SRS)",
    "sds_sf_dfd_erd": "SPESIFIKASI REKA BENTUK SISTEM (SDS) — FUNGSI SISTEM, DFD & SKEMA LOGIKAL",
    "sds_ui": "SPESIFIKASI REKA BENTUK SISTEM (SDS) — ANTARA MUKA PENGGUNA & PEMETAAN DATA",
    "sds_senario": "SPESIFIKASI REKA BENTUK SISTEM (SDS) — SENARIO USE CASE",
    "full": "DOKUMEN SPESIFIKASI LENGKAP KRISA (BRS & SDS)",
}

PORTRAIT_PRINTABLE_TWIPS = 11906 - 873 - 1440 - 454  # 9139
LANDSCAPE_PRINTABLE_TWIPS = 16838 - 1440 - 1440 - 454  # 13504

INSTRUCTION_PATTERNS = (
    "seksyen ini adalah ruangan untuk",
    "todo",
    "tbd",
    "<nama",
)


def _w(tag: str) -> str:
    return f"{W}{tag}"


def _extract_valid_style_ids(docx_path: Path) -> set[str]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        root = etree.fromstring(zf.read("word/styles.xml"))
    return {el.get(_w("styleId")) for el in root.findall(_w("style")) if el.get(_w("styleId"))}


def _validate_style_map(style_map: dict[str, str], master_docx: Path) -> None:
    valid_ids = _extract_valid_style_ids(master_docx)
    for key in REQUIRED_STYLE_KEYS:
        if key not in style_map:
            raise ValueError(f"style_map.json missing required key: '{key}'")
        val = style_map[key]
        if not isinstance(val, str) or not val.strip():
            raise ValueError(f"style_map.json key '{key}' must be a non-empty string.")
        if val.lower() == "normal":
            raise ValueError(f"style_map.json key '{key}' MUST NEVER map to 'Normal'.")
        if val not in valid_ids:
            raise ValueError(
                f"style_map.json key '{key}' -> '{val}' does not exist in {master_docx} styles.xml."
            )
    for opt_key in ("front_matter_heading", "heading_4", "figure_image", "table_header_dark", "entity_heading"):
        if opt_key in style_map:
            val = style_map[opt_key]
            if val.lower() == "normal" or val not in valid_ids:
                raise ValueError(f"style_map.json '{opt_key}' -> '{val}' is invalid.")


def _enable_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    uf = settings.find(_w("updateFields"))
    if uf is None:
        uf = etree.SubElement(settings, _w("updateFields"))
    uf.set(_w("val"), "true")


def _append_runs_with_bold_codes(
    p: etree._Element, text: str, *, force_bold: bool = False
) -> None:
    if not text:
        return
    if force_bold:
        r = etree.SubElement(p, _w("r"))
        rpr = etree.SubElement(r, _w("rPr"))
        etree.SubElement(rpr, _w("b"))
        etree.SubElement(rpr, _w("bCs"))
        t = etree.SubElement(r, _w("t"))
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = text
        return

    parts = KRISA_ID_SPLIT_RE.split(text)
    for part in parts:
        if not part:
            continue
        r = etree.SubElement(p, _w("r"))
        if KRISA_ID_SPLIT_RE.fullmatch(part):
            rpr = etree.SubElement(r, _w("rPr"))
            etree.SubElement(rpr, _w("b"))
            etree.SubElement(rpr, _w("bCs"))
        t = etree.SubElement(r, _w("t"))
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = part


def _make_paragraph(
    text: str,
    style_id: str,
    *,
    align: str | None = None,
    force_bold: bool = False,
    bold_krisa_ids: bool = True,
    num_id: str | None = None,
    symbol_font: str | None = None,
    symbol_size_pt: float | None = None,
) -> etree._Element:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    etree.SubElement(ppr, _w("pStyle")).set(_w("val"), style_id)
    if num_id:
        numpr = etree.SubElement(ppr, _w("numPr"))
        etree.SubElement(numpr, _w("ilvl")).set(_w("val"), "0")
        etree.SubElement(numpr, _w("numId")).set(_w("val"), num_id)
    if align:
        etree.SubElement(ppr, _w("jc")).set(_w("val"), align)

    if symbol_font:
        r = etree.SubElement(p, _w("r"))
        rpr = etree.SubElement(r, _w("rPr"))
        rf = etree.SubElement(rpr, _w("rFonts"))
        rf.set(_w("ascii"), symbol_font)
        rf.set(_w("hAnsi"), symbol_font)
        rf.set(_w("cs"), symbol_font)
        if symbol_size_pt is not None:
            sz_val = str(int(round(symbol_size_pt * 2)))
            etree.SubElement(rpr, _w("sz")).set(_w("val"), sz_val)
            etree.SubElement(rpr, _w("szCs")).set(_w("val"), sz_val)
        t = etree.SubElement(r, _w("t"))
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = text
        return p

    if bold_krisa_ids or force_bold:
        _append_runs_with_bold_codes(p, text, force_bold=force_bold)
    else:
        r = etree.SubElement(p, _w("r"))
        t = etree.SubElement(r, _w("t"))
        t.set(f"{{{XML_NS}}}space", "preserve")
        t.text = text
    return p


def _make_field_paragraph(
    field_instr: str,
    placeholder_display: str,
    style_id: str,
) -> etree._Element:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    etree.SubElement(ppr, _w("pStyle")).set(_w("val"), style_id)

    r_begin = etree.SubElement(p, _w("r"))
    etree.SubElement(r_begin, _w("fldChar")).set(_w("fldCharType"), "begin")

    r_instr = etree.SubElement(p, _w("r"))
    instr = etree.SubElement(r_instr, _w("instrText"))
    instr.set(f"{{{XML_NS}}}space", "preserve")
    instr.text = f" {field_instr} "

    r_sep = etree.SubElement(p, _w("r"))
    etree.SubElement(r_sep, _w("fldChar")).set(_w("fldCharType"), "separate")

    r_val = etree.SubElement(p, _w("r"))
    t_val = etree.SubElement(r_val, _w("t"))
    t_val.set(f"{{{XML_NS}}}space", "preserve")
    t_val.text = placeholder_display

    r_end = etree.SubElement(p, _w("r"))
    etree.SubElement(r_end, _w("fldChar")).set(_w("fldCharType"), "end")
    return p


def _make_seq_caption(
    prefix_label: str,
    seq_name: str,
    seq_num: int,
    caption_text: str,
    style_id: str,
) -> etree._Element:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    etree.SubElement(ppr, _w("pStyle")).set(_w("val"), style_id)

    r_pref = etree.SubElement(p, _w("r"))
    t_pref = etree.SubElement(r_pref, _w("t"))
    t_pref.set(f"{{{XML_NS}}}space", "preserve")
    t_pref.text = f"{prefix_label} "

    r_begin = etree.SubElement(p, _w("r"))
    etree.SubElement(r_begin, _w("fldChar")).set(_w("fldCharType"), "begin")

    r_instr = etree.SubElement(p, _w("r"))
    instr = etree.SubElement(r_instr, _w("instrText"))
    instr.set(f"{{{XML_NS}}}space", "preserve")
    instr.text = f" SEQ {seq_name} \\* ARABIC "

    r_sep = etree.SubElement(p, _w("r"))
    etree.SubElement(r_sep, _w("fldChar")).set(_w("fldCharType"), "separate")

    r_num = etree.SubElement(p, _w("r"))
    t_num = etree.SubElement(r_num, _w("t"))
    t_num.set(f"{{{XML_NS}}}space", "preserve")
    t_num.text = str(seq_num)

    r_end = etree.SubElement(p, _w("r"))
    etree.SubElement(r_end, _w("fldChar")).set(_w("fldCharType"), "end")

    _append_runs_with_bold_codes(p, f": {caption_text}")
    return p


def _build_sectpr_xml(
    *,
    landscape: bool = False,
    pg_num_fmt: str = "decimal",
    pg_num_start: int | None = 1,
    template_sectpr: etree._Element | None = None,
) -> etree._Element:
    sectpr = copy.deepcopy(template_sectpr) if template_sectpr is not None else etree.Element(_w("sectPr"))
    for tag in ("pgSz", "pgMar", "pgNumType", "type"):
        old = sectpr.find(_w(tag))
        if old is not None:
            sectpr.remove(old)

    etree.SubElement(sectpr, _w("type")).set(_w("val"), "nextPage")

    pgsz = etree.SubElement(sectpr, _w("pgSz"))
    if landscape:
        pgsz.set(_w("w"), "16838")
        pgsz.set(_w("h"), "11906")
        pgsz.set(_w("orient"), "landscape")
    else:
        pgsz.set(_w("w"), "11906")
        pgsz.set(_w("h"), "16838")

    pgmar = etree.SubElement(sectpr, _w("pgMar"))
    if landscape:
        pgmar.set(_w("top"), "873")
        pgmar.set(_w("right"), "1440")
        pgmar.set(_w("bottom"), "1440")
        pgmar.set(_w("left"), "1440")
    else:
        pgmar.set(_w("top"), "1440")
        pgmar.set(_w("right"), "1440")
        pgmar.set(_w("bottom"), "1440")
        pgmar.set(_w("left"), "873")
    pgmar.set(_w("header"), "454")
    pgmar.set(_w("footer"), "113")
    pgmar.set(_w("gutter"), "454")

    pgnum = etree.SubElement(sectpr, _w("pgNumType"))
    pgnum.set(_w("fmt"), pg_num_fmt)
    if pg_num_start is not None:
        pgnum.set(_w("start"), str(pg_num_start))
    return sectpr


def _make_section_break_paragraph(
    style_id: str,
    *,
    landscape: bool = False,
    pg_num_fmt: str = "lowerRoman",
    pg_num_start: int | None = 1,
    template_sectpr: etree._Element | None = None,
) -> etree._Element:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    etree.SubElement(ppr, _w("pStyle")).set(_w("val"), style_id)
    ppr.append(
        _build_sectpr_xml(
            landscape=landscape,
            pg_num_fmt=pg_num_fmt,
            pg_num_start=pg_num_start,
            template_sectpr=template_sectpr,
        )
    )
    return p


def _build_canonical_registry(data: dict[str, Any]) -> dict[str, str]:
    """Build {krisa_id: canonical_name} so headings, captions, and cross-refs never drift."""
    reg: dict[str, str] = {}
    if isinstance(data.get("brs_activity"), dict):
        brs = data["brs_activity"]
        if brs.get("bf_id") and brs.get("bf_name"):
            reg[brs["bf_id"]] = brs["bf_name"]
        for act in brs.get("activities", []):
            if act.get("rujukan_fungsi") and act.get("nama_fungsi"):
                reg.setdefault(act["rujukan_fungsi"], act["nama_fungsi"])
            if act.get("rujukan_aktiviti") and act.get("nama_aktiviti"):
                reg[act["rujukan_aktiviti"]] = act["nama_aktiviti"]
    if isinstance(data.get("sds_actor_mapping"), dict):
        am = data["sds_actor_mapping"]
        if am.get("root_sf_id") and am.get("root_name"):
            reg[am["root_sf_id"]] = am["root_name"]
        for grp in am.get("groups", []):
            if grp.get("group_sf_id") and grp.get("group_title"):
                reg[grp["group_sf_id"]] = grp["group_title"]
            for row in grp.get("rows", []):
                if row.get("sf_id") and row.get("nama_transaksi"):
                    reg[row["sf_id"]] = row["nama_transaksi"]
    if isinstance(data.get("sds_dfd"), dict):
        for diag in data["sds_dfd"].get("diagrams", []):
            if diag.get("dfd_id") and diag.get("dfd_name"):
                reg[diag["dfd_id"]] = diag["dfd_name"]
    if isinstance(data.get("sds_ui_mapping"), dict):
        for scr in data["sds_ui_mapping"].get("screens", []):
            if scr.get("ui_id") and scr.get("nama_skrin"):
                reg[scr["ui_id"]] = scr["nama_skrin"]
    if isinstance(data.get("sds_usecase"), dict):
        for uc in data["sds_usecase"].get("use_cases", []):
            if uc.get("rujukan") and uc.get("fungsi"):
                reg[uc["rujukan"]] = uc["fungsi"]
    return reg


def _infer_min_col_widths(tbl: etree._Element, col_count: int) -> list[int]:
    """Infer safe minimum widths so fixed-label columns (BIL., DFD sub-headers, CRUD) never wrap mid-word."""
    mins = [480] * col_count
    rows = tbl.findall(_w("tr"))
    if not rows:
        return mins
    r0_cells = rows[0].findall(_w("tc"))
    r0_texts = [
        "".join(t.text or "" for t in tc.iter(_w("t"))).strip().lower()
        for tc in r0_cells
    ]
    if r0_texts and r0_texts[0].startswith("bil"):
        mins[0] = 720
    if col_count == 12 and any("sumber" in t for t in r0_texts):
        return [720, 1100, 1080, 1080, 1080, 1050, 1080, 1080, 1080, 1050, 1200, 760]
    if col_count == 7 and any("nama label" in t for t in r0_texts):
        return [720, 1400, 1200, 1400, 1400, 780, 1600]
    return mins


def _fit_table_to_section(
    tbl: etree._Element,
    printable_width_twips: int,
    min_col_widths: list[int] | None = None,
) -> None:
    """Center table, enforce cantSplit on rows, and proportionally scale flexible columns if needed."""
    tbl_grid = tbl.find(_w("tblGrid"))
    if tbl_grid is None:
        return
    grid_cols = tbl_grid.findall(_w("gridCol"))
    widths = [int(gc.get(_w("w")) or "0") for gc in grid_cols]
    total = sum(widths)
    if total <= 0:
        return

    mins = min_col_widths or _infer_min_col_widths(tbl, len(widths))
    if len(mins) != len(widths):
        mins = [480] * len(widths)

    # First ensure fixed-label columns meet their minimums
    widths = [max(w, m) for w, m in zip(widths, mins)]
    total = sum(widths)

    if total > printable_width_twips:
        # Only flexible surplus above mins absorbs scaling
        surpluses = [max(0, w - m) for w, m in zip(widths, mins)]
        total_surplus = sum(surpluses)
        excess = total - printable_width_twips
        if total_surplus >= excess and total_surplus > 0:
            ratio = (total_surplus - excess) / float(total_surplus)
            widths = [m + int(round(s * ratio)) for m, s in zip(mins, surpluses)]
        else:
            # Extreme fallback if page is narrower than sum(mins)
            ratio = printable_width_twips / float(total)
            widths = [max(240, int(round(w * ratio))) for w in widths]
        diff = printable_width_twips - sum(widths)
        if diff != 0:
            widest_idx = max(range(len(widths)), key=lambda i: widths[i] - mins[i])
            widths[widest_idx] = max(240, widths[widest_idx] + diff)
        total = sum(widths)

    for gc, new_w in zip(grid_cols, widths):
        gc.set(_w("w"), str(new_w))

    tblpr = tbl.find(_w("tblPr"))
    if tblpr is None:
        tblpr = etree.Element(_w("tblPr"))
        tbl.insert(0, tblpr)
    tblw = tblpr.find(_w("tblW"))
    if tblw is None:
        tblw = etree.SubElement(tblpr, _w("tblW"))
    tblw.set(_w("w"), str(total))
    tblw.set(_w("type"), "dxa")

    jc = tblpr.find(_w("jc"))
    if jc is None:
        jc = etree.SubElement(tblpr, _w("jc"))
    jc.set(_w("val"), "center")

    layout = tblpr.find(_w("tblLayout"))
    if layout is None:
        layout = etree.SubElement(tblpr, _w("tblLayout"))
    layout.set(_w("type"), "fixed")

    for tr in tbl.findall(_w("tr")):
        trpr = tr.find(_w("trPr"))
        if trpr is None:
            trpr = etree.Element(_w("trPr"))
            tr.insert(0, trpr)
        if trpr.find(_w("cantSplit")) is None:
            etree.SubElement(trpr, _w("cantSplit"))
        col_pos = 0
        for tc in tr.findall(_w("tc")):
            tcpr = tc.find(_w("tcPr"))
            if tcpr is None:
                tcpr = etree.Element(_w("tcPr"))
                tc.insert(0, tcpr)
            gs = tcpr.find(_w("gridSpan"))
            span = int(gs.get(_w("val"))) if (gs is not None and gs.get(_w("val"))) else 1
            cell_w = sum(widths[col_pos : col_pos + span])
            tcw = tcpr.find(_w("tcW"))
            if tcw is None:
                tcw = etree.SubElement(tcpr, _w("tcW"))
            tcw.set(_w("w"), str(cell_w))
            tcw.set(_w("type"), "dxa")
            col_pos += span


def _insert_before_sectpr(body: etree._Element, elem: etree._Element) -> None:
    sectpr = body.find(_w("sectPr"))
    if sectpr is not None:
        sectpr.addprevious(elem)
    else:
        body.append(elem)


def _strip_instruction_paragraphs(body: etree._Element) -> int:
    removed = 0
    for p in list(body.findall(_w("p"))):
        text = "".join(t.text or "" for t in p.iter(_w("t"))).strip().lower()
        if any(pat in text for pat in INSTRUCTION_PATTERNS):
            body.remove(p)
            removed += 1
    return removed


def _extract_prototype_cell_align(tc: etree._Element) -> str | None:
    p = tc.find(_w("p"))
    if p is None:
        return None
    ppr = p.find(_w("pPr"))
    if ppr is None:
        return None
    jc = ppr.find(_w("jc"))
    return jc.get(_w("val")) if jc is not None else None


def _set_cell_text(
    tc: etree._Element,
    text: str,
    style_id: str,
    *,
    align: str | None = None,
    force_bold: bool = False,
    use_symbol_for_tick: bool = False,
) -> None:
    preserved_align = align if align is not None else _extract_prototype_cell_align(tc)
    for p in list(tc.findall(_w("p"))):
        tc.remove(p)
    if use_symbol_for_tick and text == "✓":
        tc.append(
            _make_paragraph(
                "✓",
                style_id,
                align="center",
                symbol_font="Segoe UI Symbol",
                symbol_size_pt=11.0,
            )
        )
        return
    lines = text.split("\n") if text else [""]
    for line in lines:
        tc.append(
            _make_paragraph(
                line,
                style_id,
                align=preserved_align,
                force_bold=force_bold,
                bold_krisa_ids=True,
            )
        )


def _set_cell_native_list(
    tc: etree._Element, text: str, style_id: str, *, num_id: str = "2"
) -> None:
    """Render multi-line cell text as native Word numbered/bulleted list (w:numPr)."""
    preserved_align = _extract_prototype_cell_align(tc)
    for p in list(tc.findall(_w("p"))):
        tc.remove(p)
    lines = [LEADING_NUM_RE.sub("", ln).strip() for ln in text.split("\n") if ln.strip()]
    if not lines:
        tc.append(_make_paragraph("", style_id, align=preserved_align))
        return
    for line in lines:
        tc.append(
            _make_paragraph(
                line,
                style_id,
                align=preserved_align,
                bold_krisa_ids=True,
                num_id=num_id,
            )
        )


def _set_cell_penggunaan_maklumat(
    tc: etree._Element, items: list[dict[str, Any]], style_id: str
) -> None:
    preserved_align = _extract_prototype_cell_align(tc)
    for p in list(tc.findall(_w("p"))):
        tc.remove(p)
    for item in items:
        header_line = f"{item['entiti']} ({item['crud']})"
        tc.append(
            _make_paragraph(header_line, style_id, align=preserved_align, force_bold=True)
        )
        fields = item["medan"]
        n = len(fields)
        for idx, fld in enumerate(fields):
            if n == 1 or idx == n - 1:
                suffix = "."
            elif idx == n - 2:
                suffix = "; dan"
            else:
                suffix = ";"
            tc.append(_make_paragraph(f"{fld}{suffix}", style_id, align=preserved_align))


def _set_row_values(
    tr: etree._Element,
    values: list[str],
    style_id: str,
    *,
    use_symbol_for_tick: bool = False,
) -> None:
    cells = tr.findall(_w("tc"))
    if len(cells) != len(values):
        raise ValueError(
            f"Prototype row has {len(cells)} cells, but {len(values)} values were supplied."
        )
    for tc, val in zip(cells, values):
        _set_cell_text(tc, val, style_id, use_symbol_for_tick=use_symbol_for_tick)


def _load_prototypes(prototypes_docx: Path) -> dict[str, etree._Element]:
    proto_doc = Document(str(prototypes_docx))
    body = proto_doc.element.body
    found: dict[str, etree._Element] = {}
    pending_key: str | None = None

    for child in body:
        if child.tag == _w("p"):
            txt = "".join(t.text or "" for t in child.iter(_w("t"))).strip()
            if txt.startswith("[PROTO:") and txt.endswith("]"):
                pending_key = txt[7:-1].strip()
        elif child.tag == _w("tbl") and pending_key:
            found[pending_key] = child
            pending_key = None

    all_tables = [t._tbl for t in proto_doc.tables]
    for idx, key in enumerate(PROTOTYPE_KEYS):
        if key not in found and idx < len(all_tables):
            found[key] = all_tables[idx]

    return found


def _clone_simple_table(
    proto_tbl: etree._Element, rows_values: list[list[str]], style_id: str
) -> etree._Element:
    tbl = copy.deepcopy(proto_tbl)
    rows = tbl.findall(_w("tr"))
    tpl = copy.deepcopy(rows[1])
    for r in rows[1:]:
        tbl.remove(r)
    for vals in rows_values:
        nr = copy.deepcopy(tpl)
        _set_row_values(nr, vals, style_id)
        tbl.append(nr)
    return tbl


def _resolve_manifest_entry(
    manifest: dict[str, Any], key: str | None
) -> tuple[str | None, float]:
    """Resolve a diagram manifest entry (supports both legacy str paths and {'path', 'export_scale'} dicts)."""
    default_scale = float(manifest.get("export_scale", 2)) if isinstance(manifest.get("export_scale"), (int, float)) else 2.0
    if not key:
        return None, default_scale
    entry = manifest.get(key)
    if isinstance(entry, dict):
        return entry.get("path"), float(entry.get("export_scale", default_scale))
    if isinstance(entry, str):
        return entry, default_scale
    return None, default_scale


def _read_image_pixel_size(img_path: Path) -> tuple[int, int] | None:
    """Read (width_px, height_px) from PNG IHDR header or python-docx Image fallback."""
    try:
        hdr = img_path.read_bytes()[:24]
        if len(hdr) >= 24 and hdr[:8] == b"\x89PNG\r\n\x1a\n" and hdr[12:16] == b"IHDR":
            w, h = struct.unpack(">II", hdr[16:24])
            if w > 0 and h > 0:
                return w, h
    except OSError:
        return None
    try:
        img = DocxImage.from_file(str(img_path))
        if img.px_width > 0 and img.px_height > 0:
            return int(img.px_width), int(img.px_height)
    except Exception:
        pass
    return None


def _will_emit_figures(
    data: dict[str, Any],
    doc_type: str,
    base_dir: Path,
    manifest: dict[str, Any],
) -> bool:
    """Predict whether the compiled deliverable will contain at least 1 Rajah caption."""
    def _exists(p_str: str | None) -> bool:
        if not p_str:
            return False
        p = Path(p_str)
        return p.is_file() or (base_dir / p).is_file()

    if doc_type in ("sds_ui", "full") and "sds_ui_mapping" in data:
        if data["sds_ui_mapping"].get("screens"):
            return True
    if doc_type in ("brs", "full") and "brs_activity" in data:
        brs = data["brs_activity"]
        bf_m, _ = _resolve_manifest_entry(manifest, brs.get("bf_id", ""))
        if _exists(brs.get("diagram_path") or bf_m):
            return True
        for act in brs.get("activities", []):
            pfd_m, _ = _resolve_manifest_entry(manifest, act.get("rujukan_fungsi", ""))
            if _exists(pfd_m):
                return True
    if doc_type in ("sds_sf_dfd_erd", "full"):
        if "sds_actor_mapping" in data:
            am = data["sds_actor_mapping"]
            sf_m, _ = _resolve_manifest_entry(manifest, am.get("root_sf_id", ""))
            if _exists(am.get("diagram_path") or sf_m):
                return True
        if "sds_dfd" in data:
            for d in data["sds_dfd"].get("diagrams", []):
                dfd_m, _ = _resolve_manifest_entry(manifest, d.get("dfd_id", ""))
                if _exists(d.get("diagram_path") or dfd_m):
                    return True
        if "sds_erd" in data and _exists(data["sds_erd"].get("diagram_path")):
            return True
    if doc_type in ("sds_senario", "full") and "sds_usecase" in data:
        uc_m, _ = _resolve_manifest_entry(manifest, "UC_DIAGRAM")
        if _exists(data["sds_usecase"].get("diagram_path") or uc_m):
            return True
    if doc_type == "srs":
        if "sds_actor_mapping" in data:
            am = data["sds_actor_mapping"]
            sf_m, _ = _resolve_manifest_entry(manifest, am.get("root_sf_id", ""))
            if _exists(am.get("diagram_path") or sf_m):
                return True
            for grp in am.get("groups", []):
                gm, _ = _resolve_manifest_entry(manifest, grp.get("group_sf_id", ""))
                if _exists(gm):
                    return True
        if "sds_usecase" in data:
            uc_m, _ = _resolve_manifest_entry(manifest, "UC_DIAGRAM")
            if _exists(data["sds_usecase"].get("diagram_path") or uc_m):
                return True
        srs_mod = data.get("srs_module") if isinstance(data.get("srs_module"), dict) else {}
        erd_m, _ = _resolve_manifest_entry(manifest, "ERD_MODULE")
        if _exists(srs_mod.get("erd_diagram_path") or (data.get("sds_erd") or {}).get("diagram_path") or erd_m):
            return True
    return False


def _append_front_matter(
    body: etree._Element,
    data: dict[str, Any],
    doc_type: str,
    prototypes: dict[str, etree._Element],
    style_map: dict[str, str],
    template_sectpr: etree._Element | None,
    *,
    include_senarai_rajah: bool,
) -> None:
    meta = data.get("module_meta") if isinstance(data.get("module_meta"), dict) else {}
    fm = data.get("front_matter") if isinstance(data.get("front_matter"), dict) else {}
    module_id = meta.get("module_id", "M01")
    module_name = meta.get("module_name", "Sistem Aplikasi Sektor Awam")
    version = meta.get("version", "1.0")
    tarikh = meta.get("tarikh_dokumen", "2026-01-01")
    author = meta.get("disediakan_oleh", "Pasukan Analis Sistem")
    edaran = meta.get("senarai_edaran", "Pasukan Projek")
    is_sds = doc_type != "brs"

    _insert_before_sectpr(
        body, _make_paragraph(DOC_TYPE_TITLES[doc_type], style_map["heading_1_center"])
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{module_id}: {module_name} — Versi {version}",
            style_map["heading_1_center"],
        ),
    )

    fm_h_style = style_map.get("front_matter_heading", style_map["heading_1"])

    def _fm_h(title: str) -> etree._Element:
        return _make_paragraph(title.upper(), fm_h_style)

    # 1. KETERANGAN DOKUMEN
    _insert_before_sectpr(body, _fm_h("KETERANGAN DOKUMEN"))
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"Dokumen ini menyediakan spesifikasi rasmi KRISA bagi modul {module_id}: {module_name}, Versi {version}, bertarikh {tarikh}.",
            style_map["body_text"],
        ),
    )

    # 2. PENAFIAN
    _insert_before_sectpr(body, _fm_h("PENAFIAN"))
    _insert_before_sectpr(
        body,
        _make_paragraph(
            "Dokumen ini disediakan mengikut garis panduan Kejuruteraan Sistem Aplikasi Sektor Awam (KRISA) bagi tujuan rujukan dan pembangunan sistem.",
            style_map["body_text"],
        ),
    )

    # 3. KAWALAN DOKUMEN (BRS 4-col) vs REKOD PENGEMASKINIAN DOKUMEN (SDS 5-col)
    if doc_type == "brs":
        _insert_before_sectpr(body, _fm_h("KAWALAN DOKUMEN"))
        kd_rows = fm.get("kawalan_dokumen") or [
            {
                "no_versi": version,
                "tarikh": tarikh,
                "ringkasan_pindaan": f"Terbitan awal BRS bagi {module_name}.",
                "penyedia": author,
            }
        ]
        if "kawalan_dokumen" in prototypes:
            tbl = _clone_simple_table(
                prototypes["kawalan_dokumen"],
                [
                    [
                        r.get("no_versi", r.get("versi", version)),
                        r.get("tarikh", tarikh),
                        r.get("ringkasan_pindaan", r.get("keterangan", "")),
                        r.get("penyedia", r.get("disediakan_oleh", author)),
                    ]
                    for r in kd_rows
                ],
                style_map["table_text"],
            )
            _insert_before_sectpr(body, tbl)
    else:
        _insert_before_sectpr(body, _fm_h("REKOD PENGEMASKINIAN DOKUMEN"))
        if doc_type == "srs":
            raw_rp = fm.get("rekod_pengemaskinian_srs") or fm.get("rekod_pengemaskinian") or [
                {
                    "versi": version,
                    "tarikh": tarikh,
                    "dikemas_kini_oleh": author,
                    "ringkasan_pindaan": (
                        f"Penyediaan dokumen awal Spesifikasi Keperluan Sistem bagi Modul {module_name}."
                    ),
                    "senarai_edaran": edaran,
                }
            ]
            rp_rows = []
            for r in raw_rp:
                summary_txt = str(r.get("ringkasan_pindaan", ""))
                summary_txt = re.sub(
                    r"Spesifikasi Reka Bentuk Sistem",
                    "Spesifikasi Keperluan Sistem",
                    summary_txt,
                    flags=re.IGNORECASE,
                )
                summary_txt = re.sub(r"\bSDS\b", "SRS", summary_txt)
                rp_rows.append({**r, "ringkasan_pindaan": summary_txt})
        else:
            rp_rows = fm.get("rekod_pengemaskinian") or [
                {
                    "versi": version,
                    "tarikh": tarikh,
                    "dikemas_kini_oleh": author,
                    "ringkasan_pindaan": f"Terbitan awal SDS bagi {module_name}.",
                    "senarai_edaran": edaran,
                }
            ]
        if "rekod_pengemaskinian" in prototypes:
            tbl = _clone_simple_table(
                prototypes["rekod_pengemaskinian"],
                [
                    [
                        r.get("versi", version),
                        r.get("tarikh", tarikh),
                        r.get("dikemas_kini_oleh", r.get("disediakan_oleh", author)),
                        r.get("ringkasan_pindaan", ""),
                        r.get("senarai_edaran", r.get("disemak_oleh", edaran)),
                    ]
                    for r in rp_rows
                ],
                style_map["table_text"],
            )
            _insert_before_sectpr(body, tbl)

    # 4. KANDUNGAN, (Conditional) SENARAI RAJAH, SENARAI JADUAL — BEFORE Definisi/Sumber/Penghargaan
    toc_levels = "1-4" if doc_type == "brs" else "1-3"
    _insert_before_sectpr(body, _fm_h("KANDUNGAN"))
    _insert_before_sectpr(
        body,
        _make_field_paragraph(
            f'TOC \\o "{toc_levels}" \\h \\z \\u',
            "Kemas kini medan Jadual Kandungan dalam Microsoft Word (Ctrl+A diikuti F9).",
            style_map["body_text"],
        ),
    )

    if include_senarai_rajah:
        _insert_before_sectpr(body, _fm_h("SENARAI RAJAH"))
        _insert_before_sectpr(
            body,
            _make_field_paragraph(
                'TOC \\h \\z \\c "Rajah"',
                "Kemas kini medan Senarai Rajah dalam Microsoft Word (Ctrl+A diikuti F9).",
                style_map["body_text"],
            ),
        )

    _insert_before_sectpr(body, _fm_h("SENARAI JADUAL"))
    _insert_before_sectpr(
        body,
        _make_field_paragraph(
            'TOC \\h \\z \\c "Jadual"',
            "Kemas kini medan Senarai Jadual dalam Microsoft Word (Ctrl+A diikuti F9).",
            style_map["body_text"],
        ),
    )

    # 5. BRS Optional Front-Matter (AFTER Kandungan/Senarai, still inside Roman front-matter)
    if doc_type in ("brs", "full"):
        # DEFINISI DAN AKRONIM (3-col: Bil. | Akronim | Keterangan)
        def_items = fm.get("definisi_akronim")
        if def_items and "definisi_akronim" in prototypes:
            _insert_before_sectpr(body, _fm_h("DEFINISI DAN AKRONIM"))
            tbl = _clone_simple_table(
                prototypes["definisi_akronim"],
                [
                    [str(i + 1), it["akronim"], it.get("keterangan", it.get("definisi", ""))]
                    for i, it in enumerate(def_items)
                ],
                style_map["table_text"],
            )
            _insert_before_sectpr(body, tbl)

        # SUMBER RUJUKAN (intro sentence + native Word bulleted list — NOT a table)
        ruj_items = fm.get("sumber_rujukan")
        if ruj_items:
            _insert_before_sectpr(body, _fm_h("SUMBER RUJUKAN"))
            _insert_before_sectpr(
                body,
                _make_paragraph(
                    "Sumber rujukan yang digunakan dalam penyediaan dokumen ini ialah:",
                    style_map["body_text"],
                ),
            )
            for item in ruj_items:
                txt = item if isinstance(item, str) else f"{item.get('rujukan', '')} — {item.get('keterangan', '')}"
                _insert_before_sectpr(
                    body, _make_paragraph(txt, style_map["body_text"], num_id="1")
                )

        # PENGHARGAAN (intro sentence + 4-col table: Bil | Nama | Jawatan | Agensi)
        png_items = fm.get("penghargaan")
        if png_items and "penghargaan" in prototypes:
            _insert_before_sectpr(body, _fm_h("PENGHARGAAN"))
            _insert_before_sectpr(
                body,
                _make_paragraph(
                    "Berikut merupakan senarai pegawai yang terlibat dalam penghasilan dokumen BRS.",
                    style_map["body_text"],
                ),
            )
            tbl = _clone_simple_table(
                prototypes["penghargaan"],
                [
                    [
                        str(i + 1),
                        it.get("nama", it.get("peranan", "")),
                        it.get("jawatan", "-"),
                        it.get("agensi", ""),
                    ]
                    for i, it in enumerate(png_items)
                ],
                style_map["table_text"],
            )
            _insert_before_sectpr(body, tbl)

    # Close Front Matter (lowerRoman i, ii, iii...) before Chapter 1 (Arabic 1, 2, 3...)
    _insert_before_sectpr(
        body,
        _make_section_break_paragraph(
            style_map["body_text"],
            landscape=False,
            pg_num_fmt="lowerRoman",
            pg_num_start=1,
            template_sectpr=template_sectpr,
        ),
    )


def _append_lampiran(body: etree._Element, style_map: dict[str, str]) -> None:
    fm_h_style = style_map.get("front_matter_heading", style_map["heading_1_center"])
    _insert_before_sectpr(body, _make_paragraph("LAMPIRAN", fm_h_style))
    _insert_before_sectpr(
        body,
        _make_paragraph(
            "Ruangan lampiran rujukan tambahan sekiranya berkaitan.",
            style_map["body_text"],
        ),
    )


def _append_optional_image(
    doc: Document,
    body: etree._Element,
    image_path: str | None,
    caption: str | None,
    base_dir: Path,
    style_map: dict[str, str],
    fig_counter: list[int],
    *,
    emit_caption_without_image: bool = False,
    landscape: bool = False,
    export_scale: float = 2.0,
) -> None:
    resolved: Path | None = None
    if image_path:
        p = Path(image_path)
        cand = p if p.is_file() else (base_dir / p)
        if cand.is_file():
            resolved = cand

    if resolved is not None:
        img_style = style_map.get("figure_image", style_map["body_text"])
        para = doc.add_paragraph()
        ppr = para._p.get_or_add_pPr()
        pstyle = ppr.find(_w("pStyle"))
        if pstyle is None:
            pstyle = etree.SubElement(ppr, _w("pStyle"))
        pstyle.set(_w("val"), img_style)
        jc = ppr.find(_w("jc"))
        if jc is None:
            jc = etree.SubElement(ppr, _w("jc"))
        jc.set(_w("val"), "center")
        if ppr.find(_w("keepNext")) is None:
            etree.SubElement(ppr, _w("keepNext"))

        # 3-constraint fit: natural size (capped at 1.15x upscale), section width, and section height
        printable_w_twips = 13504 if landscape else 9139
        printable_h_twips = 9593 if landscape else 13958
        max_w_in = (printable_w_twips / 1440.0) - 0.15
        max_h_in = min(4.8 if landscape else 5.5, (printable_h_twips / 1440.0) - 1.2)
        max_upscale = 1.15

        px_size = _read_image_pixel_size(resolved)
        if px_size is not None:
            png_w, png_h = px_size
            eff_scale = export_scale if export_scale > 0 else 2.0
            nat_w_in = png_w / (96.0 * eff_scale)
            nat_h_in = png_h / (96.0 * eff_scale)
            fit_scale = min(max_upscale, max_w_in / nat_w_in, max_h_in / nat_h_in)
            para.add_run().add_picture(
                str(resolved),
                width=Inches(nat_w_in * fit_scale),
                height=Inches(nat_h_in * fit_scale),
            )
        else:
            para.add_run().add_picture(str(resolved), width=Inches(min(5.5, max_w_in)))

    if caption and (resolved is not None or emit_caption_without_image):
        fig_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Rajah",
                "Rajah",
                fig_counter[0],
                caption,
                style_map["caption_figure"],
            ),
        )


def _compile_brs_chapter(
    doc: Document,
    body: etree._Element,
    data: dict[str, Any],
    prototypes: dict[str, etree._Element],
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, str],
    chap_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    canonical = _build_canonical_registry(data)
    meta = data.get("module_meta", {})
    fm = data.get("front_matter", {})
    section = data["brs_activity"]
    mod_id = meta.get("module_id", "M01")
    mod_name = meta.get("module_name", section["bf_name"])

    # H1: 1 Keperluan Pengoperasian Bisnes M01: Pengurusan Tempahan Bilik
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{chap_num} Keperluan Pengoperasian Bisnes {mod_id}: {mod_name}",
            style_map["heading_1"],
        ),
    )

    # H2: 1.1 Keperluan Fungsi Bisnes
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.1 Keperluan Fungsi Bisnes", style_map["heading_2"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.1.1 Penggunaan Notasi", style_map["heading_3"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            "Bahagian ini menggunakan notasi pemodelan fungsi bisnes KRISA bagi menggambarkan struktur fungsi dan subfungsi modul.",
            style_map["body_text"],
        ),
    )

    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.1.2 Model Fungsi Bisnes", style_map["heading_3"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"Hierarki Fungsi Bisnes bagi {section['bf_id']} ({section['bf_name']}) dan keterangan fungsinya adalah seperti berikut.",
            style_map["body_text"],
        ),
    )
    bf_img, bf_scale = _resolve_manifest_entry(manifest, section["bf_id"])
    if bf_img:
        _append_optional_image(
            doc,
            body,
            bf_img,
            f"Hierarki Fungsi Bisnes {section['bf_id']} {section['bf_name']}",
            base_dir,
            style_map,
            fig_counter,
            landscape=False,
            export_scale=bf_scale,
        )
    if "brs_keterangan_fungsi" in prototypes:
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Keterangan Fungsi Bisnes {section['bf_id']} {section['bf_name']}",
                style_map["caption_table"],
            ),
        )
        kf_tbl = _clone_simple_table(
            prototypes["brs_keterangan_fungsi"],
            [
                [
                    "1",
                    section["bf_id"],
                    section["bf_name"],
                    section.get("intro", section["bf_name"]),
                ]
            ],
            style_map["table_text"],
        )
        _insert_before_sectpr(body, kf_tbl)

    # H3: 1.1.3 Senarai Pengguna (3-col table)
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.1.3 Senarai Pengguna", style_map["heading_3"]),
    )
    users = fm.get("senarai_pengguna") or [
        {"pengguna": act["aktor"], "tanggungjawab": act["tanggungjawab"]}
        for act in section["activities"]
    ]
    if "brs_senarai_pengguna" in prototypes:
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Senarai Pengguna {mod_id}: {mod_name}",
                style_map["caption_table"],
            ),
        )
        sp_tbl = _clone_simple_table(
            prototypes["brs_senarai_pengguna"],
            [[str(i + 1), u["pengguna"], u["tanggungjawab"]] for i, u in enumerate(users)],
            style_map["table_text"],
        )
        _insert_before_sectpr(body, sp_tbl)

    # H2: 1.2 Keperluan Proses Bisnes
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.2 Keperluan Proses Bisnes", style_map["heading_2"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.2.1 Penggunaan Notasi", style_map["heading_3"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            "Notasi aliran proses bisnes (PFD) digunakan untuk memetakan urutan aktiviti, aktor, peraturan bisnes, dan penggunaan maklumat.",
            style_map["body_text"],
        ),
    )

    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.2.2 Model dan Definisi Proses Bisnes", style_map["heading_3"]),
    )
    _append_optional_image(
        doc,
        body,
        section.get("diagram_path"),
        section.get("diagram_caption"),
        base_dir,
        style_map,
        fig_counter,
        landscape=True,
    )
    # Embed each unique PFD-* swimlane PNG from diagram manifest under 1.2.2
    seen_pfd_imgs: set[str] = set()
    for act in section["activities"]:
        pfd_grp = act["rujukan_fungsi"]
        if pfd_grp in seen_pfd_imgs:
            continue
        seen_pfd_imgs.add(pfd_grp)
        pfd_img, pfd_scale = _resolve_manifest_entry(manifest, pfd_grp)
        if pfd_img:
            _append_optional_image(
                doc,
                body,
                pfd_img,
                f"Aliran Proses Bisnes {pfd_grp} {act['nama_fungsi']}",
                base_dir,
                style_map,
                fig_counter,
                landscape=False,
                export_scale=pfd_scale,
            )

    proto_tbl = prototypes["brs_activity"]
    h4_style = style_map.get("heading_4", style_map["heading_3"])
    for a_idx, act in enumerate(section["activities"], start=1):
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"{chap_num}.2.2.{a_idx} {act['rujukan_aktiviti']} {act['nama_aktiviti']}",
                h4_style,
            ),
        )
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Definisi Aktiviti {act['rujukan_aktiviti']} {act['nama_aktiviti']}",
                style_map["caption_table"],
            ),
        )

        tbl = copy.deepcopy(proto_tbl)
        rows = tbl.findall(_w("tr"))
        if len(rows) < 24:
            raise ValueError(
                f"brs_activity vertical form prototype must have 24 rows (found {len(rows)})."
            )

        meta_vals = [
            act["rujukan_fungsi"],
            act["nama_fungsi"],
            act["rujukan_aktiviti"],
            act["nama_aktiviti"],
            act["keterangan_aktiviti"],
            act["aktor"],
            act["tanggungjawab"],
        ]
        for idx_offset, val in enumerate(meta_vals, start=1):
            _set_cell_text(rows[idx_offset].findall(_w("tc"))[1], val, style_map["table_text"])

        r8_cells = rows[8].findall(_w("tc"))
        _set_cell_text(r8_cells[1], act["kekerapan"], style_map["table_text"])
        _set_cell_text(r8_cells[3], act["unit_kekerapan"], style_map["table_text"])

        r9_cells = rows[9].findall(_w("tc"))
        _set_cell_text(r9_cells[1], act["aktiviti_sebelum"], style_map["table_text"])
        _set_cell_text(r9_cells[3], act["aktiviti_selepas"], style_map["table_text"])

        # Native Word numbering (w:numPr) for Kaedah/Operasi and Peraturan Bisnes
        _set_cell_native_list(
            rows[11].findall(_w("tc"))[0], act["kaedah_operasi"], style_map["table_text"], num_id="2"
        )
        _set_cell_native_list(
            rows[13].findall(_w("tc"))[0], act["peraturan_bisnes"], style_map["table_text"], num_id="2"
        )
        _set_cell_penggunaan_maklumat(
            rows[15].findall(_w("tc"))[0], act["penggunaan_maklumat"], style_map["table_text"]
        )
        _set_cell_text(rows[17].findall(_w("tc"))[0], act["polisi_dasar"], style_map["table_text"])
        _set_cell_text(rows[19].findall(_w("tc"))[0], act["kaedah_alternatif"], style_map["table_text"])
        _set_cell_text(rows[21].findall(_w("tc"))[0], act["ciri_kualiti"], style_map["table_text"])
        _set_cell_text(rows[23].findall(_w("tc"))[0], act["catatan_tambahan"], style_map["table_text"])

        _insert_before_sectpr(body, tbl)


def _endpoint_cells(ep: dict[str, str]) -> list[str]:
    et = ep["type"]
    id_name = f"{ep['id']} {ep['name']}".strip() if ep.get("id") else ep["name"]
    return [
        "✓" if et == "external_entity" else "",
        "✓" if et == "system_function" else "",
        "✓" if et == "data_store" else "",
        id_name,
    ]


def _compile_sds_actor_section(
    doc: Document,
    body: etree._Element,
    section: dict[str, Any],
    proto_tbl: etree._Element,
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, str],
    chap_num: int,
    sub_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num} PEMODELAN FUNGSI SISTEM", style_map["heading_2"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num}.1 Penggunaan Notasi", style_map["heading_3"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            "Notasi hierarki fungsi sistem KRISA digunakan untuk memetakan struktur modul, submodul, dan transaksi sistem.",
            style_map["body_text"],
        ),
    )

    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{chap_num}.{sub_num}.2 Rajah Hierarki Fungsian Sistem", style_map["heading_3"]
        ),
    )
    sf_m, sf_scale = _resolve_manifest_entry(manifest, section["root_sf_id"])
    img_path = section.get("diagram_path") or sf_m
    img_cap = section.get("diagram_caption") or f"Hierarki Fungsi {section['root_sf_id']} {section['root_name']}"
    _append_optional_image(
        doc,
        body,
        img_path,
        img_cap,
        base_dir,
        style_map,
        fig_counter,
        landscape=False,
        export_scale=sf_scale,
    )
    if not img_path:
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Struktur hierarki fungsi sistem di bawah {section['root_sf_id']} ({section['root_name']}) diperincikan dalam jadual pemadanan aktor berikut.",
                style_map["body_text"],
            ),
        )

    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{chap_num}.{sub_num}.3 Jadual Pemadanan Aktor Dengan Fungsi Sistem",
            style_map["heading_3"],
        ),
    )
    if section.get("intro"):
        _insert_before_sectpr(body, _make_paragraph(section["intro"], style_map["body_text"]))

    tbl_counter[0] += 1
    _insert_before_sectpr(
        body,
        _make_seq_caption(
            "Jadual", "Jadual", tbl_counter[0], section["caption"], style_map["caption_table"]
        ),
    )

    tbl = copy.deepcopy(proto_tbl)
    rows = tbl.findall(_w("tr"))
    divider_tpl = copy.deepcopy(rows[1])
    data_tpl = copy.deepcopy(rows[2])
    for r in rows[1:]:
        tbl.remove(r)

    divider_style = style_map.get("table_header_dark", style_map["table_header"])
    bil = 0
    for grp in section["groups"]:
        div_row = copy.deepcopy(divider_tpl)
        _set_row_values(div_row, [f"{grp['group_sf_id']} — {grp['group_title']}"], divider_style)
        tbl.append(div_row)
        for item in grp["rows"]:
            bil += 1
            d_row = copy.deepcopy(data_tpl)
            _set_row_values(
                d_row,
                [str(bil), item["sf_id"], item["nama_transaksi"], item["aktor_sistem"]],
                style_map["table_text"],
            )
            tbl.append(d_row)

    _insert_before_sectpr(body, tbl)


def _compile_sds_dfd_section(
    doc: Document,
    body: etree._Element,
    section: dict[str, Any],
    proto_tbl: etree._Element,
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, str],
    chap_num: int,
    sub_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num} PEMODELAN PROSES SISTEM", style_map["heading_2"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num}.1 Penggunaan Notasi", style_map["heading_3"]),
    )
    if section.get("intro"):
        _insert_before_sectpr(body, _make_paragraph(section["intro"], style_map["body_text"]))

    h3_idx = 1
    for diag in section["diagrams"]:
        h3_idx += 1
        if diag["dfd_level"] == "Aras 0":
            h3_title = f"{chap_num}.{sub_num}.{h3_idx} Rajah Konteks"
        else:
            h3_title = f"{chap_num}.{sub_num}.{h3_idx} Aliran Data {diag['dfd_id']} {diag['dfd_name']}"
        _insert_before_sectpr(body, _make_paragraph(h3_title, style_map["heading_3"]))

        dfd_m, dfd_scale = _resolve_manifest_entry(manifest, diag["dfd_id"])
        img_path = diag.get("diagram_path") or dfd_m
        _append_optional_image(
            doc,
            body,
            img_path,
            f"Gambar Rajah Aliran Data {diag['dfd_id']} {diag['dfd_name']}",
            base_dir,
            style_map,
            fig_counter,
            landscape=True,
            export_scale=dfd_scale,
        )

        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Definisi Aliran Data {diag['dfd_id']} {diag['dfd_name']}",
                style_map["caption_table"],
            ),
        )

        tbl = copy.deepcopy(proto_tbl)
        rows = tbl.findall(_w("tr"))
        template_row = copy.deepcopy(rows[2])
        for r in rows[2:]:
            tbl.remove(r)

        for idx, flow in enumerate(diag["flows"], start=1):
            new_row = copy.deepcopy(template_row)
            vals = (
                [str(idx), flow["nama_aliran"]]
                + _endpoint_cells(flow["sumber"])
                + _endpoint_cells(flow["destinasi"])
                + [", ".join(flow["atribut"]), flow["crud"]]
            )
            _set_row_values(new_row, vals, style_map["table_text"], use_symbol_for_tick=True)
            tbl.append(new_row)

        _insert_before_sectpr(body, tbl)


def _compile_sds_erd_section(
    doc: Document,
    body: etree._Element,
    section: dict[str, Any],
    proto_tbl: etree._Element,
    style_map: dict[str, str],
    base_dir: Path,
    chap_num: int,
    sub_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num} REKA BENTUK PANGKALAN DATA", style_map["heading_2"]),
    )
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{chap_num}.{sub_num}.1 Skema Logikal Pangkalan Data", style_map["heading_3"]
        ),
    )
    if section.get("intro"):
        _insert_before_sectpr(body, _make_paragraph(section["intro"], style_map["body_text"]))

    _append_optional_image(
        doc,
        body,
        section.get("diagram_path"),
        section.get("diagram_caption"),
        base_dir,
        style_map,
        fig_counter,
        landscape=True,
    )

    entity_style = style_map.get("entity_heading", style_map["heading_3"])
    for ent in section["entities"]:
        tname = ent["nama_jadual"]
        # Def-Entiti style: preserves exact lowercase table name (NEVER ALL-CAPS!)
        _insert_before_sectpr(body, _make_paragraph(f"Entiti {tname}", entity_style))
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Definisi Entiti {tname}",
                style_map["caption_table"],
            ),
        )

        tbl = copy.deepcopy(proto_tbl)
        rows = tbl.findall(_w("tr"))
        _set_cell_text(rows[0].findall(_w("tc"))[1], tname, style_map["table_text"])
        _set_cell_text(rows[1].findall(_w("tc"))[1], ent["keterangan_jadual"], style_map["table_text"])

        attr_tpl = copy.deepcopy(rows[4])
        footer_row = copy.deepcopy(rows[5])
        for r in rows[4:]:
            tbl.remove(r)

        for attr in ent["attributes"]:
            new_row = copy.deepcopy(attr_tpl)
            _set_row_values(
                new_row,
                [
                    attr["nama"],
                    attr["pilihan"],
                    attr["format"],
                    attr["saiz"],
                    attr["tempat_perpuluhan"],
                    attr["keterangan"],
                ],
                style_map["table_text"],
            )
            tbl.append(new_row)

        tbl.append(footer_row)
        _insert_before_sectpr(body, tbl)


def _compile_sds_ui_section(
    doc: Document,
    body: etree._Element,
    data: dict[str, Any],
    proto_tbl: etree._Element,
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, str],
    chap_num: int,
    sub_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    section = data["sds_ui_mapping"]
    _insert_before_sectpr(
        body,
        _make_paragraph(
            f"{chap_num}.{sub_num} REKA BENTUK ANTARA MUKA PENGGUNA DAN PEMETAAN DATA",
            style_map["heading_2"],
        ),
    )
    if section.get("intro"):
        _insert_before_sectpr(body, _make_paragraph(section["intro"], style_map["body_text"]))

    # Map UI ID -> matching Use Case (if sds_usecase is present) for exact KRISA H3 titles
    ui_to_uc: dict[str, str] = {}
    if isinstance(data.get("sds_usecase"), dict):
        for uc in data["sds_usecase"].get("use_cases", []):
            for st in uc.get("steps", []):
                uid = st.get("rujukan_ui", "")
                if uid and uid not in ui_to_uc and uid != "Automasi Sistem":
                    ui_to_uc[uid] = f"{uc['rujukan']} {uc['fungsi']}"

    divider_style = style_map.get("table_header_dark", style_map["table_header"])
    for s_idx, scr in enumerate(section["screens"], start=1):
        h3_label = ui_to_uc.get(scr["ui_id"], f"{scr['ui_id']} {scr['nama_skrin']}")
        _insert_before_sectpr(
            body,
            _make_paragraph(f"{chap_num}.{sub_num}.{s_idx} {h3_label}", style_map["heading_3"]),
        )
        ui_m, ui_scale = _resolve_manifest_entry(manifest, scr["ui_id"])
        img_path = scr.get("screenshot_path") or ui_m
        _append_optional_image(
            doc,
            body,
            img_path,
            f"Skrin {scr['ui_id']} {scr['nama_skrin']}",
            base_dir,
            style_map,
            fig_counter,
            emit_caption_without_image=True,
            landscape=True,
            export_scale=ui_scale,
        )

        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Jadual Pemetaan Data Bagi Skrin {scr['ui_id']} {scr['nama_skrin']}",
                style_map["caption_table"],
            ),
        )

        tbl = copy.deepcopy(proto_tbl)
        rows = tbl.findall(_w("tr"))
        group_tpl = copy.deepcopy(rows[1])
        field_tpl = copy.deepcopy(rows[2])
        for r in rows[1:]:
            tbl.remove(r)

        field_idx = 0
        for grp in scr["groups"]:
            g_row = copy.deepcopy(group_tpl)
            _set_row_values(g_row, [grp["group_title"]], divider_style)
            tbl.append(g_row)
            for fld in grp["fields"]:
                field_idx += 1
                f_row = copy.deepcopy(field_tpl)
                _set_row_values(
                    f_row,
                    [
                        str(field_idx),
                        fld["nama_label"],
                        fld["jenis_objek"],
                        fld["nama_jadual"],
                        fld["nama_medan_data"],
                        fld["crud"],
                        fld["catatan"],
                    ],
                    style_map["table_text"],
                )
                tbl.append(f_row)

        _insert_before_sectpr(body, tbl)


def _compile_sds_usecase_section(
    doc: Document,
    body: etree._Element,
    section: dict[str, Any],
    proto_tbl: etree._Element,
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, str],
    chap_num: int,
    sub_num: int,
    tbl_counter: list[int],
    fig_counter: list[int],
) -> None:
    _insert_before_sectpr(
        body,
        _make_paragraph(f"{chap_num}.{sub_num} REKA BENTUK TRANSAKSI SISTEM", style_map["heading_2"]),
    )
    if section.get("intro"):
        _insert_before_sectpr(body, _make_paragraph(section["intro"], style_map["body_text"]))

    uc_m, uc_scale = _resolve_manifest_entry(manifest, "UC_DIAGRAM")
    uc_img = section.get("diagram_path") or uc_m
    if uc_img:
        _append_optional_image(
            doc,
            body,
            uc_img,
            section.get("diagram_caption") or "Gambar Rajah Use Case",
            base_dir,
            style_map,
            fig_counter,
            landscape=True,
            export_scale=uc_scale,
        )

    for u_idx, uc in enumerate(section["use_cases"], start=1):
        # H3: Title Case with bold KRISA ID (NEVER ALL-CAPS!)
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"{chap_num}.{sub_num}.{u_idx} {uc['rujukan']} {uc['fungsi']}",
                style_map["heading_3"],
            ),
        )
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                f"Senario Use Case {uc['rujukan']} {uc['fungsi']}",
                style_map["caption_table"],
            ),
        )

        tbl = copy.deepcopy(proto_tbl)
        rows = tbl.findall(_w("tr"))
        _set_cell_text(rows[0].findall(_w("tc"))[1], uc["rujukan"], style_map["table_text"])
        _set_cell_text(rows[1].findall(_w("tc"))[1], uc["fungsi"], style_map["table_text"])
        _set_cell_text(rows[2].findall(_w("tc"))[1], uc["keterangan"], style_map["table_text"])
        # Pra Syarat rendered with native Word bullet list (w:numPr)
        _set_cell_native_list(
            rows[3].findall(_w("tc"))[1], uc["pra_syarat"], style_map["table_text"], num_id="1"
        )
        _set_cell_text(rows[4].findall(_w("tc"))[1], uc["aktor"], style_map["table_text"])

        step_tpl = copy.deepcopy(rows[6])
        bottom_rows = [copy.deepcopy(rows[7]), copy.deepcopy(rows[8])]
        for r in rows[6:]:
            tbl.remove(r)

        for st in uc["steps"]:
            s_row = copy.deepcopy(step_tpl)
            clean_step = LEADING_NUM_RE.sub("", st["input_dan_proses"]).strip()
            _set_row_values(
                s_row,
                [clean_step, st["rujukan_ui"], st["keperluan_syarat"]],
                style_map["table_text"],
            )
            tbl.append(s_row)

        _set_cell_text(bottom_rows[0].findall(_w("tc"))[1], uc["pasca_syarat"], style_map["table_text"])
        _set_cell_text(
            bottom_rows[1].findall(_w("tc"))[1], uc["proses_alternatif"], style_map["table_text"]
        )
        tbl.append(bottom_rows[0])
        tbl.append(bottom_rows[1])

        _insert_before_sectpr(body, tbl)


def _append_srs_notasi_table(
    body: etree._Element,
    proto_tbl: etree._Element,
    items: list[dict[str, str]],
    caption_text: str,
    style_map: dict[str, str],
    tbl_counter: list[int],
) -> None:
    tbl_counter[0] += 1
    _insert_before_sectpr(
        body,
        _make_seq_caption("Jadual", "Jadual", tbl_counter[0], caption_text, style_map["caption_table"]),
    )
    tbl = copy.deepcopy(proto_tbl)
    rows = tbl.findall(_w("tr"))
    tpl = copy.deepcopy(rows[1])
    for r in rows[1:]:
        tbl.remove(r)
    for idx, it in enumerate(items, start=1):
        row = copy.deepcopy(tpl)
        _set_row_values(row, [str(idx), it["simbol"], it["keterangan"]], style_map["table_text"])
        tbl.append(row)
    _insert_before_sectpr(body, tbl)


def _compile_srs_document(
    doc: Document,
    body: etree._Element,
    data: dict[str, Any],
    prototypes: dict[str, etree._Element],
    style_map: dict[str, str],
    base_dir: Path,
    manifest: dict[str, Any],
    tbl_counter: list[int],
    fig_counter: list[int],
    switch_to_landscape_fn: Any,
) -> list[str]:
    """Compile standalone KRISA SRS (6 core sections + Lampiran 1 ERD Modul)."""
    meta = data.get("module_meta", {})
    mod_id = meta.get("module_id", "M01")
    mod_name = meta.get("module_name", "Modul Sistem")
    srs_mod = data.get("srs_module") if isinstance(data.get("srs_module"), dict) else {}
    am = data.get("sds_actor_mapping") if isinstance(data.get("sds_actor_mapping"), dict) else {}
    uc_sec = data.get("sds_usecase") if isinstance(data.get("sds_usecase"), dict) else {}
    erd_sec = data.get("sds_erd") if isinstance(data.get("sds_erd"), dict) else {}
    fm = data.get("front_matter") if isinstance(data.get("front_matter"), dict) else {}

    compiled: list[str] = []

    # 1. TUJUAN MODUL (Portrait)
    _insert_before_sectpr(body, _make_paragraph("1 TUJUAN MODUL", style_map["heading_1"]))
    tujuan = srs_mod.get("tujuan_modul") if isinstance(srs_mod.get("tujuan_modul"), dict) else {}
    overview = tujuan.get("pengenalan") or (
        f"Dokumen Spesifikasi Keperluan Sistem (SRS) ini memperincikan keperluan fungsian, aktor sistem, "
        f"pemodelan use case, dan pemodelan maklumat bagi Modul {mod_id}: {mod_name}."
    )
    _insert_before_sectpr(body, _make_paragraph(overview, style_map["body_text"]))

    submodul_list = tujuan.get("submodul")
    if not submodul_list and am.get("groups"):
        submodul_list = [
            {
                "sf_id": g["group_sf_id"],
                "nama": g["group_title"],
                "keterangan": f"Merangkumi {len(g.get('rows', []))} transaksi sistem di bawah {g['group_sf_id']}.",
            }
            for g in am.get("groups", [])
        ]
    if submodul_list:
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Modul {mod_id}: {mod_name} merangkumi submodul berikut:",
                style_map["body_text"],
            ),
        )
        for s_idx, sm in enumerate(submodul_list, start=1):
            _insert_before_sectpr(
                body,
                _make_paragraph(
                    f"{s_idx}. {sm['sf_id']} {sm['nama']} — {sm['keterangan']}",
                    style_map["body_text"],
                ),
            )
    compiled.append("srs_tujuan_modul")

    # 2. PEMODELAN FUNGSI SISTEM (Portrait)
    _insert_before_sectpr(body, _make_paragraph("2 PEMODELAN FUNGSI SISTEM", style_map["heading_1"]))
    _insert_before_sectpr(body, _make_paragraph("2.1 Penggunaan Notasi", style_map["heading_2"]))
    notasi_sf = srs_mod.get("notasi_fungsi_sistem") or [
        {"simbol": "Segi Empat Tepat Bucu Bulat", "keterangan": "Mewakili fungsi sistem, submodul, atau transaksi sistem (SF-*)."},
        {"simbol": "Garis Penyambung Hierarki", "keterangan": "Menunjukkan hubungan struktur induk dan anak antara fungsi sistem."},
        {"simbol": "Sempadan Bingkai", "keterangan": "Menunjukkan skop keseluruhan hierarki fungsi bagi modul sistem."},
    ]
    if "srs_notasi" in prototypes:
        _append_srs_notasi_table(
            body, prototypes["srs_notasi"], notasi_sf, "Notasi Pemodelan Fungsi Sistem", style_map, tbl_counter
        )

    _insert_before_sectpr(body, _make_paragraph("2.2 Hierarki Fungsi Sistem", style_map["heading_2"]))
    if am:
        root_sf_id = am.get("root_sf_id", "SF-MOD")
        root_name = am.get("root_name", mod_name)
        sf_m, sf_scale = _resolve_manifest_entry(manifest, root_sf_id)
        sf_img = am.get("diagram_path") or sf_m
        _append_optional_image(
            doc,
            body,
            sf_img,
            f"Hierarki Fungsi Sistem {root_sf_id} {root_name}",
            base_dir,
            style_map,
            fig_counter,
            landscape=False,
            export_scale=sf_scale,
        )
        for g_idx, grp in enumerate(am.get("groups", []), start=1):
            gid = grp["group_sf_id"]
            gtitle = grp["group_title"]
            _insert_before_sectpr(
                body,
                _make_paragraph(f"2.2.{g_idx} {gid} {gtitle}", style_map["heading_3"]),
            )
            gm, gscale = _resolve_manifest_entry(manifest, gid)
            if gm:
                _append_optional_image(
                    doc,
                    body,
                    gm,
                    f"Hierarki Submodul {gid} {gtitle}",
                    base_dir,
                    style_map,
                    fig_counter,
                    landscape=False,
                    export_scale=gscale,
                )
            else:
                _insert_before_sectpr(
                    body,
                    _make_paragraph(
                        f"Submodul {gid} ({gtitle}) terdiri daripada fungsi transaksi yang dipetakan dalam Bahagian 3.",
                        style_map["body_text"],
                    ),
                )
    compiled.append("srs_pemodelan_fungsi")

    # 3. SENARAI AKTOR SISTEM (Portrait)
    _insert_before_sectpr(body, _make_paragraph("3 SENARAI AKTOR SISTEM", style_map["heading_1"]))
    _insert_before_sectpr(body, _make_paragraph("3.1 Senarai Aktor Sistem", style_map["heading_2"]))
    aktor_rows = srs_mod.get("senarai_aktor") or [
        {"aktor": p.get("pengguna", "-"), "keterangan": p.get("tanggungjawab", "-")}
        for p in fm.get("senarai_pengguna", [])
    ]
    if aktor_rows and "srs_senarai_aktor" in prototypes:
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual", "Jadual", tbl_counter[0], f"Senarai Aktor Sistem {mod_name}", style_map["caption_table"]
            ),
        )
        sa_tbl = copy.deepcopy(prototypes["srs_senarai_aktor"])
        rows = sa_tbl.findall(_w("tr"))
        tpl = copy.deepcopy(rows[1])
        for r in rows[1:]:
            sa_tbl.remove(r)
        for idx, ak in enumerate(aktor_rows, start=1):
            row = copy.deepcopy(tpl)
            _set_row_values(row, [str(idx), ak["aktor"], ak["keterangan"]], style_map["table_text"])
            sa_tbl.append(row)
        _insert_before_sectpr(body, sa_tbl)

    if am and "sds_actor_mapping" in prototypes:
        _insert_before_sectpr(
            body, _make_paragraph("3.2 Pemadanan Aktor Dengan Fungsi Sistem", style_map["heading_2"])
        )
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual",
                "Jadual",
                tbl_counter[0],
                am.get("caption") or f"Pemadanan Aktor Dengan Fungsi Sistem {mod_name}",
                style_map["caption_table"],
            ),
        )
        am_tbl = copy.deepcopy(prototypes["sds_actor_mapping"])
        rows = am_tbl.findall(_w("tr"))
        grp_tpl = copy.deepcopy(rows[1])
        row_tpl = copy.deepcopy(rows[2])
        for r in rows[1:]:
            am_tbl.remove(r)
        divider_style = style_map.get("table_header_dark", style_map["table_header"])
        seq = 0
        for grp in am.get("groups", []):
            g_row = copy.deepcopy(grp_tpl)
            _set_row_values(g_row, [f"{grp['group_sf_id']} {grp['group_title']}"], divider_style)
            am_tbl.append(g_row)
            for item in grp.get("rows", []):
                seq += 1
                d_row = copy.deepcopy(row_tpl)
                _set_row_values(
                    d_row,
                    [str(seq), item["sf_id"], item["nama_transaksi"], item["aktor_sistem"]],
                    style_map["table_text"],
                )
                am_tbl.append(d_row)
        _insert_before_sectpr(body, am_tbl)
    compiled.append("srs_senarai_aktor")

    # Switch Portrait -> Landscape for wide Use Case diagram, ERD, Kamus Data, and Lampiran 1 ERD
    switch_to_landscape_fn()

    # 4. PEMODELAN USE CASE (Landscape)
    _insert_before_sectpr(body, _make_paragraph("4 PEMODELAN USE CASE", style_map["heading_1"]))
    _insert_before_sectpr(body, _make_paragraph("4.1 Penggunaan Notasi", style_map["heading_2"]))
    notasi_uc = srs_mod.get("notasi_usecase") or [
        {"simbol": "Aktor (Stick Figure)", "keterangan": "Pengguna atau sistem luaran yang berinteraksi dengan use case."},
        {"simbol": "Use Case (Bujur)", "keterangan": "Fungsi atau transaksi sistem yang dilaksanakan oleh aktor (UC-*)."},
        {"simbol": "Sempadan Sistem", "keterangan": "Kotak sempadan yang merangkumi semua use case dalam modul."},
        {"simbol": "<<include>>", "keterangan": "Hubungan mandatori di mana use case utama memanggil use case lain."},
        {"simbol": "<<extend>>", "keterangan": "Hubungan pilihan di mana use case tambahan dilanjutkan mengikut syarat."},
        {"simbol": "<<Artifact>>", "keterangan": "Output dokumen, slip, atau notifikasi yang dijana oleh use case."},
    ]
    if "srs_notasi" in prototypes:
        _append_srs_notasi_table(
            body, prototypes["srs_notasi"], notasi_uc, "Notasi Pemodelan Use Case", style_map, tbl_counter
        )

    _insert_before_sectpr(body, _make_paragraph("4.2 Gambar Rajah Use Case", style_map["heading_2"]))
    uc_m, uc_scale = _resolve_manifest_entry(manifest, "UC_DIAGRAM")
    uc_img = uc_sec.get("diagram_path") or uc_m
    if uc_img:
        _append_optional_image(
            doc,
            body,
            uc_img,
            uc_sec.get("diagram_caption") or f"Gambar Rajah Use Case {mod_name}",
            base_dir,
            style_map,
            fig_counter,
            landscape=True,
            export_scale=uc_scale,
        )

    _insert_before_sectpr(body, _make_paragraph("4.3 Keterangan Use Case", style_map["heading_2"]))
    srs_uc_overrides: dict[str, dict[str, Any]] = {
        u["rujukan"]: u
        for u in (srs_mod.get("use_cases") or [])
        if isinstance(u, dict) and u.get("rujukan")
    }
    uc_list = list(uc_sec.get("use_cases") or [])
    if not uc_list and srs_mod.get("use_cases"):
        uc_list = list(srs_mod["use_cases"])

    def _fmt_uc_field(val: Any) -> str:
        if isinstance(val, list):
            return "; ".join(str(x).strip() for x in val if str(x).strip())
        return str(val or "").strip()

    if uc_list and "srs_keterangan_usecase" in prototypes:
        tbl_counter[0] += 1
        _insert_before_sectpr(
            body,
            _make_seq_caption(
                "Jadual", "Jadual", tbl_counter[0], f"Keterangan Use Case {mod_name}", style_map["caption_table"]
            ),
        )
        kuc_tbl = copy.deepcopy(prototypes["srs_keterangan_usecase"])
        rows = kuc_tbl.findall(_w("tr"))
        tpl = copy.deepcopy(rows[1])
        for r in rows[1:]:
            kuc_tbl.remove(r)
        for idx, uc in enumerate(uc_list, start=1):
            merged = {**uc, **srs_uc_overrides.get(uc.get("rujukan", ""), {})}
            base_desc = (merged.get("description") or merged.get("keterangan") or "").strip()
            parts: list[str] = [base_desc] if base_desc else []
            for lbl, key in (
                ("Pra Syarat", "preconditions"),
                ("Input", "inputs"),
                ("Aliran Utama", "main_flow"),
                ("Aliran Alternatif", "alternative_flows"),
                ("Pasca Syarat", "postconditions"),
            ):
                fval = _fmt_uc_field(merged.get(key))
                if fval:
                    parts.append(f"{lbl}: {fval}")
            full_desc = "\n".join(parts) if parts else "-"
            row = copy.deepcopy(tpl)
            _set_row_values(
                row,
                [str(idx), merged["rujukan"], merged["fungsi"], full_desc],
                style_map["table_text"],
            )
            kuc_tbl.append(row)
        _insert_before_sectpr(body, kuc_tbl)
    compiled.append("srs_pemodelan_usecase")

    # 5. PEMODELAN MAKLUMAT (Landscape)
    _insert_before_sectpr(body, _make_paragraph("5 PEMODELAN MAKLUMAT", style_map["heading_1"]))
    _insert_before_sectpr(body, _make_paragraph("5.1 Penggunaan Notasi", style_map["heading_2"]))
    notasi_erd = srs_mod.get("notasi_erd") or [
        {"simbol": "#*", "keterangan": "Pengenal Unik (UID) Primer dan mandatori."},
        {"simbol": "U*", "keterangan": "Pengenal Unik (UID) Sekunder dan mandatori."},
        {"simbol": "FK* / FK°", "keterangan": "Kekunci Asing (mandatori * atau pilihan °)."},
        {"simbol": "* / °", "keterangan": "Atribut mandatori (*) atau atribut pilihan (°)."},
        {"simbol": "1..*", "keterangan": "Hubungan kardinaliti satu kepada banyak antara entiti."},
    ]
    if "srs_notasi" in prototypes:
        _append_srs_notasi_table(
            body, prototypes["srs_notasi"], notasi_erd, "Notasi Pemodelan Maklumat (ERD)", style_map, tbl_counter
        )

    _insert_before_sectpr(
        body, _make_paragraph("5.2 Gambar Rajah Hubungan Entiti (ERD)", style_map["heading_2"])
    )
    erd_m, erd_scale = _resolve_manifest_entry(manifest, "ERD_MODULE")
    erd_img = srs_mod.get("erd_diagram_path") or erd_sec.get("diagram_path") or erd_m
    erd_fig_num: int | None = None
    if erd_img:
        before_fig = fig_counter[0]
        _append_optional_image(
            doc,
            body,
            erd_img,
            f"Gambar Rajah Hubungan Entiti (ERD) {mod_name}",
            base_dir,
            style_map,
            fig_counter,
            landscape=True,
            export_scale=erd_scale,
        )
        if fig_counter[0] > before_fig:
            erd_fig_num = fig_counter[0]

    _insert_before_sectpr(
        body, _make_paragraph("5.3 Kamus Data (Definisi Entiti)", style_map["heading_2"])
    )
    if erd_sec.get("entities") and "sds_erd" in prototypes:
        entity_style = style_map.get("entity_heading", style_map["heading_3"])
        for ent in erd_sec["entities"]:
            tname = ent["nama_jadual"]
            _insert_before_sectpr(body, _make_paragraph(f"Entiti {tname}", entity_style))
            tbl_counter[0] += 1
            _insert_before_sectpr(
                body,
                _make_seq_caption(
                    "Jadual", "Jadual", tbl_counter[0], f"Definisi Entiti {tname}", style_map["caption_table"]
                ),
            )
            tbl = copy.deepcopy(prototypes["sds_erd"])
            rows = tbl.findall(_w("tr"))
            _set_cell_text(rows[0].findall(_w("tc"))[1], tname, style_map["table_text"])
            _set_cell_text(rows[1].findall(_w("tc"))[1], ent["keterangan_jadual"], style_map["table_text"])
            attr_tpl = copy.deepcopy(rows[4])
            legend_row = copy.deepcopy(rows[5])
            for r in rows[4:]:
                tbl.remove(r)
            for attr in ent["attributes"]:
                a_row = copy.deepcopy(attr_tpl)
                _set_row_values(
                    a_row,
                    [
                        attr["nama"],
                        attr["pilihan"],
                        attr["format"],
                        attr.get("saiz", ""),
                        attr.get("tempat_perpuluhan", ""),
                        attr["keterangan"],
                    ],
                    style_map["table_text"],
                )
                tbl.append(a_row)
            tbl.append(legend_row)
            _insert_before_sectpr(body, tbl)
    compiled.append("srs_pemodelan_maklumat")

    # 6. LAMPIRAN (Lampiran 1: ERD Modul — embed only if distinct high-detail ERD asset exists; avoid duplicate)
    fm_h_style = style_map.get("front_matter_heading", style_map["heading_1_center"])
    _insert_before_sectpr(body, _make_paragraph("LAMPIRAN", fm_h_style))
    _insert_before_sectpr(
        body,
        _make_paragraph(f"Lampiran 1: ERD Modul {mod_id}: {mod_name}", style_map["heading_2"]),
    )
    lampiran_erd_raw = srs_mod.get("lampiran_erd_diagram_path")
    distinct_lampiran_erd: str | None = None
    if lampiran_erd_raw:
        cand = Path(lampiran_erd_raw)
        cand = cand if cand.is_file() else (base_dir / cand)
        if cand.is_file():
            same_as_52 = False
            if erd_img:
                base_erd = Path(erd_img)
                base_erd = base_erd if base_erd.is_file() else (base_dir / base_erd)
                if base_erd.is_file() and (
                    cand.resolve() == base_erd.resolve()
                    or cand.read_bytes() == base_erd.read_bytes()
                ):
                    same_as_52 = True
            if not same_as_52:
                distinct_lampiran_erd = str(cand)

    if distinct_lampiran_erd:
        _append_optional_image(
            doc,
            body,
            distinct_lampiran_erd,
            srs_mod.get("lampiran_erd_caption") or f"Lampiran 1: ERD Modul {mod_id} {mod_name}",
            base_dir,
            style_map,
            fig_counter,
            landscape=True,
            export_scale=erd_scale,
        )
    elif erd_fig_num is not None:
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Rujuk Rajah {erd_fig_num} pada Bahagian 5.2 (Gambar Rajah Hubungan Entiti (ERD)) "
                f"bagi paparan lengkap ERD Modul {mod_id}: {mod_name}.",
                style_map["body_text"],
            ),
        )
    else:
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Ruangan Lampiran 1 bagi Gambar Rajah Hubungan Entiti (ERD) Modul {mod_id}: {mod_name}.",
                style_map["body_text"],
            ),
        )
    compiled.append("srs_lampiran_erd")
    return compiled


def compile_krisa_docx(
    *,
    input_json: Path,
    master_docx: Path,
    prototypes_docx: Path,
    style_map_json: Path,
    output_docx: Path,
    doc_type: str = "full",
    diagram_manifest_json: Path | None = None,
) -> dict[str, Any]:
    if doc_type not in DOC_TYPES:
        raise ValueError(f"Invalid doc_type '{doc_type}'. Choose from {DOC_TYPES}.")

    input_json = Path(input_json)
    master_docx = Path(master_docx)
    prototypes_docx = Path(prototypes_docx)
    style_map_json = Path(style_map_json)
    output_docx = Path(output_docx)

    data = json.loads(input_json.read_text(encoding="utf-8"))
    style_map = json.loads(style_map_json.read_text(encoding="utf-8"))
    _validate_style_map(style_map, master_docx)

    manifest: dict[str, str] = {}
    if diagram_manifest_json and Path(diagram_manifest_json).is_file():
        manifest = json.loads(Path(diagram_manifest_json).read_text(encoding="utf-8"))

    doc = Document(str(master_docx))
    _enable_update_fields(doc)
    # Optional client overrides for Heading 1 color/size via style_map.json
    if "heading1_color" in style_map or "heading1_size_pt" in style_map:
        h1_id = style_map["heading_1"]
        for st_el in doc.styles._element.findall(_w("style")):
            if st_el.get(_w("styleId")) == h1_id:
                rpr = st_el.find(_w("rPr"))
                if rpr is None:
                    rpr = etree.SubElement(st_el, _w("rPr"))
                if "heading1_color" in style_map:
                    col = rpr.find(_w("color"))
                    if col is None:
                        col = etree.SubElement(rpr, _w("color"))
                    col.set(_w("val"), str(style_map["heading1_color"]))
                if "heading1_size_pt" in style_map:
                    sz_val = str(int(round(float(style_map["heading1_size_pt"]) * 2)))
                    for sz_tag in ("sz", "szCs"):
                        sz_el = rpr.find(_w(sz_tag))
                        if sz_el is None:
                            sz_el = etree.SubElement(rpr, _w(sz_tag))
                        sz_el.set(_w("val"), sz_val)
                break
    body = doc.element.body
    stripped_count = _strip_instruction_paragraphs(body)
    prototypes = _load_prototypes(prototypes_docx)
    template_sectpr = body.find(_w("sectPr"))

    meta = data.get("module_meta") if isinstance(data.get("module_meta"), dict) else {}
    mod_id = meta.get("module_id", "M01")
    mod_name = meta.get("module_name", "Sistem Aplikasi")

    # Standalone Cover Page mode (A4 Portrait, Arial black typography, no TOC/body sections)
    if doc_type == "cover_page":
        version = meta.get("version", "1.0")
        tarikh = meta.get("tarikh_dokumen", "2026-01-01")
        author = meta.get("disediakan_oleh", "Pasukan Analis Sistem")
        _insert_before_sectpr(
            body, _make_paragraph(DOC_TYPE_TITLES["cover_page"], style_map["heading_1_center"])
        )
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"{mod_id}: {mod_name}".upper(),
                style_map["heading_1_center"],
            ),
        )
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Versi {version} | Tarikh: {tarikh}",
                style_map["body_text"],
                align="center",
            ),
        )
        _insert_before_sectpr(
            body,
            _make_paragraph(
                f"Disediakan oleh: {author}",
                style_map["body_text"],
                align="center",
            ),
        )
        new_cover_sectpr = _build_sectpr_xml(
            landscape=False,
            pg_num_fmt="lowerRoman",
            pg_num_start=1,
            template_sectpr=template_sectpr,
        )
        if template_sectpr is not None:
            body.replace(template_sectpr, new_cover_sectpr)
        else:
            body.append(new_cover_sectpr)
        output_docx.parent.mkdir(parents=True, exist_ok=True)
        doc.save(str(output_docx))
        return {
            "output_docx": str(output_docx),
            "doc_type": doc_type,
            "compiled_sections": ["cover_page"],
            "tables_emitted": 0,
            "figures_emitted": 0,
            "stripped_instruction_paragraphs": stripped_count,
            "canonical_ids_count": len(_build_canonical_registry(data)),
        }

    include_rajah = _will_emit_figures(data, doc_type, input_json.parent, manifest)
    _append_front_matter(
        body,
        data,
        doc_type,
        prototypes,
        style_map,
        template_sectpr,
        include_senarai_rajah=include_rajah,
    )

    # Final section orientation & numbering:
    # - brs: Portrait (decimal start=1)
    # - sds_ui / sds_senario: Landscape (decimal start=1)
    # - sds_sf_dfd_erd / srs / full: Portrait up through Actor Mapping (decimal start=1),
    #   then Landscape for wide diagrams/ERD/DFD/UI/Use Case (continuous decimal, no start reset)
    has_mid_landscape_switch = (
        doc_type == "srs"
        or (
            doc_type in ("sds_sf_dfd_erd", "full")
            and any(k in data for k in ("sds_dfd", "sds_erd", "sds_ui_mapping", "sds_usecase"))
        )
    )
    final_is_landscape = doc_type in ("sds_ui", "sds_senario") or has_mid_landscape_switch
    final_pg_start = None if has_mid_landscape_switch else 1

    new_final_sectpr = _build_sectpr_xml(
        landscape=final_is_landscape,
        pg_num_fmt="decimal",
        pg_num_start=final_pg_start,
        template_sectpr=template_sectpr,
    )
    if template_sectpr is not None:
        body.replace(template_sectpr, new_final_sectpr)
    else:
        body.append(new_final_sectpr)

    def _switch_to_landscape_section() -> None:
        """Close the preceding Portrait body section (decimal start=1) and start Landscape."""
        _insert_before_sectpr(
            body,
            _make_section_break_paragraph(
                style_map["body_text"],
                landscape=False,
                pg_num_fmt="decimal",
                pg_num_start=1,
                template_sectpr=template_sectpr,
            ),
        )

    canonical = _build_canonical_registry(data)
    meta = data.get("module_meta", {})
    mod_id = meta.get("module_id", "M01")
    mod_name = meta.get("module_name", "Sistem Aplikasi")

    tbl_counter = [0]
    fig_counter = [0]
    compiled_sections: list[str] = []

    if doc_type == "brs" and "brs_activity" in data:
        _compile_brs_chapter(
            doc, body, data, prototypes, style_map, input_json.parent, manifest, 1, tbl_counter, fig_counter
        )
        compiled_sections.append("brs_activity")

    elif doc_type == "srs":
        compiled_sections.extend(
            _compile_srs_document(
                doc,
                body,
                data,
                prototypes,
                style_map,
                input_json.parent,
                manifest,
                tbl_counter,
                fig_counter,
                _switch_to_landscape_section,
            )
        )

    elif doc_type == "sds_sf_dfd_erd":
        _insert_before_sectpr(
            body, _make_paragraph(f"1 {mod_id}: {mod_name}".upper(), style_map["heading_1"])
        )
        if "sds_actor_mapping" in data:
            _compile_sds_actor_section(
                doc, body, data["sds_actor_mapping"], prototypes["sds_actor_mapping"],
                style_map, input_json.parent, manifest, 1, 1, tbl_counter, fig_counter,
            )
            compiled_sections.append("sds_actor_mapping")
        if has_mid_landscape_switch:
            _switch_to_landscape_section()
        if "sds_dfd" in data:
            _compile_sds_dfd_section(
                doc, body, data["sds_dfd"], prototypes["sds_dfd"],
                style_map, input_json.parent, manifest, 1, 2, tbl_counter, fig_counter,
            )
            compiled_sections.append("sds_dfd")
        if "sds_erd" in data:
            _compile_sds_erd_section(
                doc, body, data["sds_erd"], prototypes["sds_erd"],
                style_map, input_json.parent, 1, 3, tbl_counter, fig_counter,
            )
            compiled_sections.append("sds_erd")

    elif doc_type == "sds_ui" and "sds_ui_mapping" in data:
        _insert_before_sectpr(
            body, _make_paragraph(f"1 {mod_id}: {mod_name}".upper(), style_map["heading_1"])
        )
        _compile_sds_ui_section(
            doc, body, data, prototypes["sds_ui_mapping"],
            style_map, input_json.parent, manifest, 1, 4, tbl_counter, fig_counter,
        )
        compiled_sections.append("sds_ui_mapping")

    elif doc_type == "sds_senario" and "sds_usecase" in data:
        _insert_before_sectpr(
            body, _make_paragraph(f"1 {mod_id}: {mod_name}".upper(), style_map["heading_1"])
        )
        _compile_sds_usecase_section(
            doc, body, data["sds_usecase"], prototypes["sds_usecase"],
            style_map, input_json.parent, manifest, 1, 5, tbl_counter, fig_counter,
        )
        compiled_sections.append("sds_usecase")

    elif doc_type == "full":
        chap = 1
        if "brs_activity" in data:
            _compile_brs_chapter(
                doc, body, data, prototypes, style_map, input_json.parent, manifest, chap, tbl_counter, fig_counter
            )
            compiled_sections.append("brs_activity")
            chap += 1
        if any(k in data for k in ("sds_actor_mapping", "sds_dfd", "sds_erd", "sds_ui_mapping", "sds_usecase")):
            _insert_before_sectpr(
                body, _make_paragraph(f"{chap} {mod_id}: {mod_name}".upper(), style_map["heading_1"])
            )
            if "sds_actor_mapping" in data:
                _compile_sds_actor_section(
                    doc, body, data["sds_actor_mapping"], prototypes["sds_actor_mapping"],
                    style_map, input_json.parent, manifest, chap, 1, tbl_counter, fig_counter,
                )
                compiled_sections.append("sds_actor_mapping")
            if has_mid_landscape_switch:
                _switch_to_landscape_section()
            if "sds_dfd" in data:
                _compile_sds_dfd_section(
                    doc, body, data["sds_dfd"], prototypes["sds_dfd"],
                    style_map, input_json.parent, manifest, chap, 2, tbl_counter, fig_counter,
                )
                compiled_sections.append("sds_dfd")
            if "sds_erd" in data:
                _compile_sds_erd_section(
                    doc, body, data["sds_erd"], prototypes["sds_erd"],
                    style_map, input_json.parent, chap, 3, tbl_counter, fig_counter,
                )
                compiled_sections.append("sds_erd")
            if "sds_ui_mapping" in data:
                _compile_sds_ui_section(
                    doc, body, data, prototypes["sds_ui_mapping"],
                    style_map, input_json.parent, manifest, chap, 4, tbl_counter, fig_counter,
                )
                compiled_sections.append("sds_ui_mapping")
            if "sds_usecase" in data:
                _compile_sds_usecase_section(
                    doc, body, data["sds_usecase"], prototypes["sds_usecase"],
                    style_map, input_json.parent, manifest, chap, 5, tbl_counter, fig_counter,
                )
                compiled_sections.append("sds_usecase")

    if doc_type != "srs":
        _append_lampiran(body, style_map)

    # Proportional auto-fit pass: guarantee EVERY table fits its active section's printable width
    sect_widths: list[int] = []
    for sp in body.findall(f".//{_w('sectPr')}"):
        pgsz = sp.find(_w("pgSz"))
        pgmar = sp.find(_w("pgMar"))
        pw = int(pgsz.get(_w("w")) or "11906") if pgsz is not None else 11906
        ml = int(pgmar.get(_w("left")) or "873") if pgmar is not None else 873
        mr = int(pgmar.get(_w("right")) or "1440") if pgmar is not None else 1440
        mg = int(pgmar.get(_w("gutter")) or "454") if pgmar is not None else 454
        sect_widths.append(pw - ml - mr - mg)

    sec_idx = 0
    for child in body:
        if child.tag == _w("p"):
            if child.find(f"{_w('pPr')}/{_w('sectPr')}") is not None:
                sec_idx += 1
        elif child.tag == _w("tbl"):
            avail = sect_widths[min(sec_idx, len(sect_widths) - 1)] if sect_widths else PORTRAIT_PRINTABLE_TWIPS
            _fit_table_to_section(child, avail)

    output_docx.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_docx))

    return {
        "output_docx": str(output_docx),
        "doc_type": doc_type,
        "compiled_sections": compiled_sections,
        "tables_emitted": tbl_counter[0],
        "figures_emitted": fig_counter[0],
        "stripped_instruction_paragraphs": stripped_count,
        "canonical_ids_count": len(canonical),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Compile validated KRISA JSON into .docx via locked OOXML prototypes."
    )
    parser.add_argument("--input", required=True, help="Path to validated KRISA JSON.")
    parser.add_argument("--master", required=True, help="Path to master.docx.")
    parser.add_argument("--prototypes", required=True, help="Path to prototypes.docx.")
    parser.add_argument("--style-map", required=True, help="Path to style_map.json.")
    parser.add_argument("--output", required=True, help="Path for compiled output .docx.")
    parser.add_argument(
        "--doc-type",
        choices=DOC_TYPES,
        default="sds_sf_dfd_erd",
        help="KRISA deliverable mode (cover_page, brs, sds_sf_dfd_erd, sds_ui, sds_senario, full [deprecated]).",
    )
    parser.add_argument(
        "--diagram-manifest",
        help="Optional diagram_manifest.json from export_drawio.py for auto-embedding PNGs.",
    )
    parser.add_argument("--json", action="store_true", help="Output JSON summary.")
    args = parser.parse_args(argv)

    summary = compile_krisa_docx(
        input_json=Path(args.input),
        master_docx=Path(args.master),
        prototypes_docx=Path(args.prototypes),
        style_map_json=Path(args.style_map),
        output_docx=Path(args.output),
        doc_type=args.doc_type,
        diagram_manifest_json=Path(args.diagram_manifest) if args.diagram_manifest else None,
    )

    if args.json:
        print(json.dumps(summary, indent=2, ensure_ascii=False))
    else:
        print(
            f"[OK] Compiled {summary['output_docx']} "
            f"(doc_type={summary['doc_type']}, "
            f"sections={summary['compiled_sections']}, "
            f"tables={summary['tables_emitted']}, "
            f"figures={summary['figures_emitted']}, "
            f"stripped_instructions={summary['stripped_instruction_paragraphs']})"
        )
    return 0


if __name__ == "__main__":
    sys.exit(main())
