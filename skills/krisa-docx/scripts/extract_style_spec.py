#!/usr/bin/env python3
"""Forensic OOXML style & layout extractor for KRISA reference .docx files.

Extracts ONLY styling, geometry, field instructions, and structural metadata
(ZERO confidential text, agency names, or document content) into a JSON spec.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
import zipfile
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
R_NS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
W = f"{{{W_NS}}}"
R = f"{{{R_NS}}}"

KRISA_ID_RE = re.compile(r"\b(?:BF|PFD|SF|DFD|DS|UI|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*\b")


def _w(tag: str) -> str:
    return f"{W}{tag}"


def _twips_to_mm(val: str | None) -> float | None:
    if val is None:
        return None
    try:
        return round(int(val) * 25.4 / 1440.0, 2)
    except ValueError:
        return None


def _halfpt_to_pt(val: str | None) -> float | None:
    if val is None:
        return None
    try:
        return round(int(val) / 2.0, 2)
    except ValueError:
        return None


def _bool_prop(parent: etree._Element | None, tag: str) -> bool | None:
    if parent is None:
        return None
    el = parent.find(_w(tag))
    if el is None:
        return None
    v = el.get(_w("val"))
    if v is None:
        return True
    return v.lower() not in ("0", "false", "off")


def _extract_rpr(rpr: etree._Element | None) -> dict[str, Any]:
    if rpr is None:
        return {}
    out: dict[str, Any] = {}
    rfonts = rpr.find(_w("rFonts"))
    if rfonts is not None:
        font = (
            rfonts.get(_w("ascii"))
            or rfonts.get(_w("hAnsi"))
            or rfonts.get(_w("cs"))
            or rfonts.get(_w("asciiTheme"))
        )
        if font:
            out["font"] = font
    sz = rpr.find(_w("sz"))
    if sz is not None:
        pt = _halfpt_to_pt(sz.get(_w("val")))
        if pt is not None:
            out["size_pt"] = pt
    color = rpr.find(_w("color"))
    if color is not None and color.get(_w("val")):
        out["color"] = color.get(_w("val"))
    for key, tag in (("bold", "b"), ("italic", "i"), ("caps", "caps")):
        bval = _bool_prop(rpr, tag)
        if bval is not None:
            out[key] = bval
    return out


def _extract_ppr(ppr: etree._Element | None) -> dict[str, Any]:
    if ppr is None:
        return {}
    out: dict[str, Any] = {}
    jc = ppr.find(_w("jc"))
    if jc is not None and jc.get(_w("val")):
        out["align"] = jc.get(_w("val"))
    ind = ppr.find(_w("ind"))
    if ind is not None:
        ind_map = {
            k: int(ind.get(_w(k)))
            for k in ("left", "right", "firstLine", "hanging")
            if ind.get(_w(k)) is not None and ind.get(_w(k)).lstrip("-").isdigit()
        }
        if ind_map:
            out["indent_twips"] = ind_map
    sp = ppr.find(_w("spacing"))
    if sp is not None:
        sp_map: dict[str, Any] = {}
        for k in ("before", "after", "line"):
            v = sp.get(_w(k))
            if v is not None and v.lstrip("-").isdigit():
                sp_map[k] = int(v)
        if sp.get(_w("lineRule")):
            sp_map["lineRule"] = sp.get(_w("lineRule"))
        if sp_map:
            out["spacing"] = sp_map
    for key, tag in (
        ("pageBreakBefore", "pageBreakBefore"),
        ("keepNext", "keepNext"),
        ("keepLines", "keepLines"),
    ):
        bval = _bool_prop(ppr, tag)
        if bval is not None:
            out[key] = bval
    numpr = ppr.find(_w("numPr"))
    if numpr is not None:
        ilvl = numpr.find(_w("ilvl"))
        numid = numpr.find(_w("numId"))
        out["numPr"] = {
            "ilvl": ilvl.get(_w("val")) if ilvl is not None else None,
            "numId": numid.get(_w("val")) if numid is not None else None,
        }
    return out


def _extract_sections(body: etree._Element) -> list[dict[str, Any]]:
    sectprs = list(body.findall(f".//{_w('sectPr')}"))
    sections: list[dict[str, Any]] = []
    for idx, sp in enumerate(sectprs):
        info: dict[str, Any] = {"section_index": idx}
        pgsz = sp.find(_w("pgSz"))
        if pgsz is not None:
            w_tw = pgsz.get(_w("w"))
            h_tw = pgsz.get(_w("h"))
            info["page_size"] = {
                "w_twips": int(w_tw) if w_tw and w_tw.isdigit() else None,
                "h_twips": int(h_tw) if h_tw and h_tw.isdigit() else None,
                "w_mm": _twips_to_mm(w_tw),
                "h_mm": _twips_to_mm(h_tw),
                "orient": pgsz.get(_w("orient")) or "portrait",
            }
        pgmar = sp.find(_w("pgMar"))
        if pgmar is not None:
            info["margins_twips"] = {
                k: int(pgmar.get(_w(k)))
                for k in ("top", "bottom", "left", "right", "header", "footer", "gutter")
                if pgmar.get(_w(k)) is not None and pgmar.get(_w(k)).lstrip("-").isdigit()
            }
            info["margins_mm"] = {
                k: _twips_to_mm(pgmar.get(_w(k)))
                for k in ("top", "bottom", "left", "right", "header", "footer")
                if pgmar.get(_w(k)) is not None
            }
        pgnum = sp.find(_w("pgNumType"))
        if pgnum is not None:
            info["page_numbering"] = {
                "fmt": pgnum.get(_w("fmt")),
                "start": pgnum.get(_w("start")),
            }
        hdrs = [h.get(_w("type")) for h in sp.findall(_w("headerReference"))]
        ftrs = [f.get(_w("type")) for f in sp.findall(_w("footerReference"))]
        if hdrs:
            info["headers"] = hdrs
        if ftrs:
            info["footers"] = ftrs
        if sp.find(_w("titlePg")) is not None:
            info["different_first_page"] = True
        sections.append(info)
    return sections


def _extract_styles(styles_root: etree._Element) -> dict[str, Any]:
    doc_defaults: dict[str, Any] = {}
    dd = styles_root.find(_w("docDefaults"))
    if dd is not None:
        rpr_def = dd.find(f"{_w('rPrDefault')}/{_w('rPr')}")
        ppr_def = dd.find(f"{_w('pPrDefault')}/{_w('pPr')}")
        doc_defaults["rPr"] = _extract_rpr(rpr_def)
        doc_defaults["pPr"] = _extract_ppr(ppr_def)

    styles: dict[str, dict[str, Any]] = {}
    for st in styles_root.findall(_w("style")):
        if st.get(_w("type")) != "paragraph":
            continue
        sid = st.get(_w("styleId")) or ""
        name_el = st.find(_w("name"))
        ui_name = name_el.get(_w("val")) if name_el is not None else sid
        based_el = st.find(_w("basedOn"))
        styles[sid] = {
            "ui_name": ui_name,
            "basedOn": based_el.get(_w("val")) if based_el is not None else None,
            "pPr": _extract_ppr(st.find(_w("pPr"))),
            "rPr": _extract_rpr(st.find(_w("rPr"))),
        }
    return {"docDefaults": doc_defaults, "paragraph_styles": styles}


def _classify_table(tbl: etree._Element, grid_cols: int) -> str:
    """Classify table into a generic KRISA archetype using ONLY structural keywords & grid size."""
    rows = tbl.findall(_w("tr"))
    if not rows:
        return f"unknown_{grid_cols}col"

    def _row_text_lower(tr: etree._Element) -> str:
        return " ".join(
            "".join(t.text or "" for t in tc.iter(_w("t"))).strip().lower()
            for tc in tr.findall(_w("tc"))
        )

    r0 = _row_text_lower(rows[0])
    r1 = _row_text_lower(rows[1]) if len(rows) > 1 else ""
    r2 = _row_text_lower(rows[2]) if len(rows) > 2 else ""
    r3 = _row_text_lower(rows[3]) if len(rows) > 3 else ""
    combined_top = f"{r0} | {r1} | {r2} | {r3}"

    if "definisi aktiviti fungsi bisnes" in r0 or ("rujukan fungsi" in combined_top and "rujukan aktiviti" in combined_top):
        return "brs_definisi_aktiviti"
    if grid_cols == 12 and "sumber" in r0 and "destinasi" in r0:
        return "sds_dfd_12col"
    if grid_cols == 6 and ("nama jadual" in r0 or "pilihan (y/t)" in combined_top):
        return "sds_erd_6col"
    if grid_cols == 7 and "nama label" in r0 and "jenis objek" in r0:
        return "sds_ui_mapping_7col"
    if grid_cols == 3 and "rujukan" in r0 and ("input dan proses" in combined_top or "pra syarat" in combined_top):
        return "sds_usecase_3col"
    if grid_cols == 4 and "id fungsi sistem" in r0 and "aktor sistem" in r0:
        return "sds_actor_mapping_4col"
    if "versi" in r0 and ("tarikh" in r0 or "pengemaskinian" in r0 or "disediakan" in r0):
        return f"front_matter_revision_{grid_cols}col"
    if "notasi" in r0 or "simbol" in r0:
        return f"notation_table_{grid_cols}col"
    if "akronim" in r0 or "singkatan" in r0 or "definisi" in r0:
        return f"glossary_table_{grid_cols}col"
    if "rujukan" in r0 and ("dokumen" in r0 or "sumber" in r0):
        return f"reference_table_{grid_cols}col"
    if "aktor" in r0 and ("peranan" in r0 or "pengguna" in r0):
        return f"user_list_{grid_cols}col"
    return f"other_{grid_cols}col"


def _extract_cell_style(tc: etree._Element) -> dict[str, Any]:
    tcpr = tc.find(_w("tcPr"))
    out: dict[str, Any] = {}
    if tcpr is not None:
        shd = tcpr.find(_w("shd"))
        if shd is not None and shd.get(_w("fill")):
            out["fill"] = shd.get(_w("fill"))
        va = tcpr.find(_w("vAlign"))
        if va is not None and va.get(_w("val")):
            out["vAlign"] = va.get(_w("val"))
        gs = tcpr.find(_w("gridSpan"))
        if gs is not None and gs.get(_w("val")):
            out["gridSpan"] = int(gs.get(_w("val")))
    p = tc.find(_w("p"))
    if p is not None:
        ppr = p.find(_w("pPr"))
        if ppr is not None:
            ps = ppr.find(_w("pStyle"))
            if ps is not None and ps.get(_w("val")):
                out["pStyle"] = ps.get(_w("val"))
            jc = ppr.find(_w("jc"))
            if jc is not None and jc.get(_w("val")):
                out["align"] = jc.get(_w("val"))
            if ppr.find(_w("numPr")) is not None:
                out["has_numPr"] = True
        r = p.find(_w("r"))
        if r is not None:
            rpr = _extract_rpr(r.find(_w("rPr")))
            if rpr:
                out["rPr"] = rpr
    return out


def _extract_tables(body: etree._Element) -> dict[str, Any]:
    by_type: dict[str, list[dict[str, Any]]] = defaultdict(list)

    for t_idx, tbl in enumerate(body.findall(_w("tbl"))):
        tbl_grid = tbl.find(_w("tblGrid"))
        col_widths = (
            [int(gc.get(_w("w"))) for gc in tbl_grid.findall(_w("gridCol")) if gc.get(_w("w"))]
            if tbl_grid is not None
            else []
        )
        grid_cols = len(col_widths)
        kind = _classify_table(tbl, grid_cols)

        tblpr = tbl.find(_w("tblPr"))
        borders: dict[str, Any] = {}
        cell_mar: dict[str, Any] = {}
        if tblpr is not None:
            tb = tblpr.find(_w("tblBorders"))
            if tb is not None:
                for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
                    el = tb.find(_w(side))
                    if el is not None:
                        borders[side] = {
                            "val": el.get(_w("val")),
                            "sz": el.get(_w("sz")),
                            "color": el.get(_w("color")),
                        }
            tcm = tblpr.find(_w("tblCellMar"))
            if tcm is not None:
                for side in ("top", "left", "bottom", "right"):
                    el = tcm.find(_w(side))
                    if el is not None and el.get(_w("w")):
                        cell_mar[side] = int(el.get(_w("w")))

        rows = tbl.findall(_w("tr"))
        header_rows: list[dict[str, Any]] = []
        divider_fills: Counter[str] = Counter()
        left_label_fills: Counter[str] = Counter()
        body_col_aligns: dict[int, Counter[str]] = defaultdict(Counter)
        body_fills: Counter[str] = Counter()
        body_fonts: Counter[str] = Counter()
        cant_split_count = 0
        bil_uses_numpr = 0
        bil_uses_literal = 0

        for r_idx, tr in enumerate(rows):
            trpr = tr.find(_w("trPr"))
            is_hdr = trpr is not None and trpr.find(_w("tblHeader")) is not None
            if trpr is not None and trpr.find(_w("cantSplit")) is not None:
                cant_split_count += 1
            tcs = tr.findall(_w("tc"))
            cell_styles = [_extract_cell_style(tc) for tc in tcs]

            if r_idx < 2 or is_hdr:
                header_rows.append(
                    {
                        "row_index": r_idx,
                        "tblHeader": is_hdr,
                        "cell_count": len(tcs),
                        "cells": cell_styles[:6],
                    }
                )
            else:
                if len(tcs) == 1 and cell_styles[0].get("gridSpan", 1) == grid_cols:
                    if cell_styles[0].get("fill"):
                        divider_fills[cell_styles[0]["fill"]] += 1
                else:
                    if cell_styles and cell_styles[0].get("fill"):
                        left_label_fills[cell_styles[0]["fill"]] += 1
                    col_pos = 0
                    for c_i, cs in enumerate(cell_styles):
                        span = cs.get("gridSpan", 1)
                        if cs.get("align"):
                            body_col_aligns[col_pos][cs["align"]] += 1
                        if cs.get("fill") and c_i > 0:
                            body_fills[cs["fill"]] += 1
                        if cs.get("rPr"):
                            rpr_key = json.dumps(cs["rPr"], sort_keys=True)
                            body_fonts[rpr_key] += 1
                        if c_i == 0:
                            if cs.get("has_numPr"):
                                bil_uses_numpr += 1
                            else:
                                txt0 = "".join(t.text or "" for t in tcs[0].iter(_w("t"))).strip()
                                if txt0.rstrip(".").isdigit():
                                    bil_uses_literal += 1
                        col_pos += span

        by_type[kind].append(
            {
                "table_index": t_idx,
                "row_count": len(rows),
                "grid_cols": grid_cols,
                "col_widths_twips": col_widths,
                "borders": borders,
                "cell_margins_twips": cell_mar,
                "cant_split_rows": cant_split_count,
                "header_rows": header_rows,
                "divider_fills": dict(divider_fills),
                "left_label_fills": dict(left_label_fills),
                "body_fills": dict(body_fills),
                "body_col_aligns": {str(k): dict(v) for k, v in sorted(body_col_aligns.items())},
                "top_body_rPr": [json.loads(k) for k, _ in body_fonts.most_common(3)],
                "bil_numbering": {
                    "numPr_rows": bil_uses_numpr,
                    "literal_int_rows": bil_uses_literal,
                },
            }
        )

    # Keep representative sample (first 2 instances per archetype) to keep JSON concise
    return {
        kind: {"count": len(items), "samples": items[:2]}
        for kind, items in sorted(by_type.items())
    }


def _extract_fields_and_bold_ids(
    body: etree._Element, settings_root: etree._Element | None
) -> dict[str, Any]:
    fields: Counter[str] = Counter()
    for instr in body.iter(_w("instrText")):
        txt = (instr.text or "").strip()
        if txt:
            # Normalize TOC / SEQ / PAGE / REF instructions without leaking any text
            norm = re.sub(r"\s+", " ", txt)
            fields[norm] += 1
    for fld in body.iter(_w("fldSimple")):
        txt = (fld.get(_w("instr")) or "").strip()
        if txt:
            fields[re.sub(r"\s+", " ", txt)] += 1

    update_fields = False
    if settings_root is not None:
        uf = settings_root.find(_w("updateFields"))
        if uf is not None and (uf.get(_w("val")) or "true").lower() not in ("0", "false"):
            update_fields = True

    page_break_count = sum(
        1 for br in body.iter(_w("br")) if br.get(_w("type")) == "page"
    )

    # Count bold vs regular KRISA IDs by context (ZERO IDs printed)
    id_bold_stats: dict[str, Counter[str]] = defaultdict(Counter)
    direct_overrides_by_style: dict[str, Counter[str]] = defaultdict(Counter)

    for p in body.iter(_w("p")):
        ppr = p.find(_w("pPr"))
        pstyle = "Normal"
        if ppr is not None:
            ps = ppr.find(_w("pStyle"))
            if ps is not None and ps.get(_w("val")):
                pstyle = ps.get(_w("val"))
            p_ov = _extract_ppr(ppr)
            if p_ov:
                direct_overrides_by_style[pstyle][json.dumps(p_ov, sort_keys=True)] += 1

        in_table = p.getparent() is not None and p.getparent().tag == _w("tc")
        if in_table:
            ctx = "table_cell"
        elif "heading" in pstyle.lower() or "tajuk" in pstyle.lower():
            ctx = "heading"
        elif "caption" in pstyle.lower() or "kapsyen" in pstyle.lower():
            ctx = "caption"
        else:
            ctx = "prose"

        for r in p.findall(_w("r")):
            txt = "".join(t.text or "" for t in r.findall(_w("t")))
            if not txt:
                continue
            matches = KRISA_ID_RE.findall(txt)
            if matches:
                rpr = r.find(_w("rPr"))
                is_bold = _bool_prop(rpr, "b") is True
                id_bold_stats[ctx]["bold" if is_bold else "regular"] += len(matches)

    return {
        "updateFields_in_settings": update_fields,
        "explicit_page_breaks": page_break_count,
        "word_fields": dict(fields.most_common(30)),
        "krisa_id_bolding": {k: dict(v) for k, v in id_bold_stats.items()},
        "top_paragraph_overrides_by_style": {
            st: [{"override": json.loads(k), "count": c} for k, c in cnt.most_common(2)]
            for st, cnt in sorted(direct_overrides_by_style.items())
        },
    }


def audit_docx(docx_path: Path, alias: str) -> dict[str, Any]:
    with zipfile.ZipFile(docx_path, "r") as zf:
        doc_root = etree.fromstring(zf.read("word/document.xml"))
        styles_root = etree.fromstring(zf.read("word/styles.xml"))
        settings_root = (
            etree.fromstring(zf.read("word/settings.xml"))
            if "word/settings.xml" in zf.namelist()
            else None
        )
    body = doc_root.find(_w("body"))
    assert body is not None
    return {
        "doc_alias": alias,
        "sections": _extract_sections(body),
        "styles": _extract_styles(styles_root),
        "tables": _extract_tables(body),
        "fields_and_formatting": _extract_fields_and_bold_ids(body, settings_root),
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Forensic OOXML style auditor (extracts ZERO confidential text)."
    )
    parser.add_argument(
        "--input-dir",
        default="skills/krisa-docx/assets/private",
        help="Directory containing reference .docx files.",
    )
    parser.add_argument(
        "--output",
        default="workspace/style_spec.json",
        help="Output JSON path for extracted style specification.",
    )
    args = parser.parse_args(argv)

    in_dir = Path(args.input_dir)
    if not in_dir.is_dir():
        print(f"[ERROR] Input directory not found: {in_dir}", file=sys.stderr)
        return 1

    docx_files = sorted(p for p in in_dir.glob("*.docx") if not p.name.startswith("~$"))
    if not docx_files:
        print(f"[ERROR] No .docx files found in {in_dir}", file=sys.stderr)
        return 1

    spec = {
        "file_count": len(docx_files),
        "documents": [
            audit_docx(p, alias=f"ref_doc_{idx + 1}")
            for idx, p in enumerate(docx_files)
        ],
    }

    out_path = Path(args.output)
    out_path.parent.mkdir(parents=True, exist_ok=True)
    out_path.write_text(json.dumps(spec, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    print(f"[OK] Audited {len(docx_files)} reference .docx file(s) -> {out_path}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
