#!/usr/bin/env python3
"""Generate synthetic sample_master.docx, sample_prototypes.docx, and sample_style_map.json
matching exact Malaysian KRISA OOXML typography, shading, borders, margins, numbering, and grids.
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH
from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
XML_NS = "http://www.w3.org/XML/1998/namespace"
W = f"{{{W_NS}}}"

DEFAULT_SAMPLE_DIR = Path(__file__).resolve().parent.parent / "assets" / "sample"

NAVY_FILL = "011893"
BRS_HDR_FILL = "D9D9D9"
BRS_LBL_FILL = "F2F2F2"
DIVIDER_FILL = "D9D9D9"
FOOTER_FILL = "F2F2F2"
BORDER_COLOR = "000000"


def _w(tag: str) -> str:
    return f"{W}{tag}"


def _set_style_xml_props(
    style_el: etree._Element,
    *,
    font_name: str = "Arial",
    size_pt: float = 12.0,
    color_hex: str = "000000",
    bold: bool = False,
    italic: bool = False,
    caps: bool = False,
    align: str | None = None,
    space_before_twips: int = 0,
    space_after_twips: int = 0,
    line_twips: int | None = None,
    page_break_before: bool = False,
    keep_next: bool = False,
    keep_lines: bool = False,
    outline_lvl: int | None = None,
    indent_left_twips: int | None = None,
    indent_hanging_twips: int | None = None,
) -> None:
    ppr = style_el.find(_w("pPr"))
    if ppr is None:
        ppr = etree.SubElement(style_el, _w("pPr"))
    for tag in ("jc", "spacing", "pageBreakBefore", "keepNext", "keepLines", "outlineLvl", "ind"):
        old = ppr.find(_w(tag))
        if old is not None:
            ppr.remove(old)

    if align:
        jc = etree.SubElement(ppr, _w("jc"))
        jc.set(_w("val"), align)
    if indent_left_twips is not None or indent_hanging_twips is not None:
        ind = etree.SubElement(ppr, _w("ind"))
        if indent_left_twips is not None:
            ind.set(_w("left"), str(indent_left_twips))
        if indent_hanging_twips is not None:
            ind.set(_w("hanging"), str(indent_hanging_twips))
    sp = etree.SubElement(ppr, _w("spacing"))
    sp.set(_w("before"), str(space_before_twips))
    sp.set(_w("after"), str(space_after_twips))
    if line_twips is not None:
        sp.set(_w("line"), str(line_twips))
        sp.set(_w("lineRule"), "auto")
    if page_break_before:
        etree.SubElement(ppr, _w("pageBreakBefore"))
    if keep_next:
        etree.SubElement(ppr, _w("keepNext"))
    if keep_lines:
        etree.SubElement(ppr, _w("keepLines"))
    if outline_lvl is not None:
        etree.SubElement(ppr, _w("outlineLvl")).set(_w("val"), str(outline_lvl))

    rpr = style_el.find(_w("rPr"))
    if rpr is None:
        rpr = etree.SubElement(style_el, _w("rPr"))
    for tag in ("rFonts", "sz", "szCs", "color", "b", "bCs", "i", "iCs", "caps"):
        old = rpr.find(_w(tag))
        if old is not None:
            rpr.remove(old)

    rf = etree.SubElement(rpr, _w("rFonts"))
    rf.set(_w("ascii"), font_name)
    rf.set(_w("hAnsi"), font_name)
    rf.set(_w("cs"), font_name)
    sz_val = str(int(round(size_pt * 2)))
    etree.SubElement(rpr, _w("sz")).set(_w("val"), sz_val)
    etree.SubElement(rpr, _w("szCs")).set(_w("val"), sz_val)
    etree.SubElement(rpr, _w("color")).set(_w("val"), color_hex)
    if bold:
        etree.SubElement(rpr, _w("b"))
        etree.SubElement(rpr, _w("bCs"))
    if italic:
        etree.SubElement(rpr, _w("i"))
        etree.SubElement(rpr, _w("iCs"))
    if caps:
        etree.SubElement(rpr, _w("caps"))


def _add_custom_styles(doc: Document) -> None:
    """Register exact KRISA custom paragraph styles (Arial black typography) so Normal is never needed."""
    styles = doc.styles

    # Enforce Arial in docDefaults so no Aptos/Calibri theme font leaks
    styles_root = styles._element
    dd = styles_root.find(_w("docDefaults"))
    if dd is not None:
        rpr_def = dd.find(f"{_w('rPrDefault')}/{_w('rPr')}")
        if rpr_def is not None:
            for rf in list(rpr_def.findall(_w("rFonts"))):
                rpr_def.remove(rf)
            rf_new = etree.SubElement(rpr_def, _w("rFonts"))
            rf_new.set(_w("ascii"), "Arial")
            rf_new.set(_w("hAnsi"), "Arial")
            rf_new.set(_w("cs"), "Arial")

    def _ensure(name: str, **kwargs: object) -> None:
        st = styles[name] if name in styles else styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        _set_style_xml_props(st._element, **kwargs)  # type: ignore[arg-type]

    # Standardized Chapter Heading 1: Arial 16pt Bold #000000 ALL-CAPS
    _ensure(
        "Heading 1",
        font_name="Arial",
        size_pt=16.0,
        color_hex="000000",
        bold=True,
        caps=True,
        align="left",
        space_before_twips=240,
        space_after_twips=240,
        page_break_before=True,
        keep_next=True,
        keep_lines=True,
        outline_lvl=0,
    )
    _ensure(
        "Heading 1 Center",
        font_name="Arial",
        size_pt=16.0,
        color_hex="000000",
        bold=True,
        caps=True,
        align="center",
        space_before_twips=240,
        space_after_twips=240,
        keep_next=True,
        keep_lines=True,
    )
    # Dedicated FrontMatterHeading: Arial 14pt Bold #000000 Centered ALL-CAPS, pageBreakBefore, outlineLvl=0
    _ensure(
        "FrontMatterHeading",
        font_name="Arial",
        size_pt=14.0,
        color_hex="000000",
        bold=True,
        caps=True,
        align="center",
        space_before_twips=240,
        space_after_twips=240,
        page_break_before=True,
        keep_next=True,
        keep_lines=True,
        outline_lvl=0,
    )
    _ensure(
        "Heading 2",
        font_name="Arial",
        size_pt=14.0,
        color_hex="000000",
        bold=True,
        caps=True,
        align="left",
        space_before_twips=240,
        space_after_twips=240,
        keep_next=True,
        outline_lvl=1,
    )
    _ensure(
        "Heading 3",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        bold=True,
        caps=False,
        align="left",
        space_before_twips=240,
        space_after_twips=240,
        keep_next=True,
        outline_lvl=2,
    )
    _ensure(
        "Heading 4",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        bold=True,
        caps=False,
        align="left",
        space_before_twips=180,
        space_after_twips=120,
        keep_next=True,
        keep_lines=True,
        outline_lvl=3,
    )
    _ensure(
        "Def-Entiti",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        bold=True,
        caps=False,
        align="left",
        space_before_twips=180,
        space_after_twips=60,
        keep_next=True,
    )
    _ensure(
        "Text 1",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        align="both",
        space_before_twips=120,
        space_after_twips=120,
        line_twips=360,
    )
    # Centered embedded diagram image style: Gambar
    _ensure(
        "Gambar",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        align="center",
        space_before_twips=120,
        space_after_twips=60,
        keep_next=True,
    )
    _ensure(
        "Jadual List",
        font_name="Arial",
        size_pt=11.0,
        color_hex="000000",
        align="left",
        space_before_twips=60,
        space_after_twips=60,
        line_twips=240,
    )
    _ensure(
        "Jadual Header",
        font_name="Arial",
        size_pt=11.0,
        color_hex="FFFFFF",
        bold=True,
        caps=True,
        align="center",
        space_before_twips=60,
        space_after_twips=60,
        line_twips=240,
        keep_next=True,
    )
    _ensure(
        "Jadual Header Dark",
        font_name="Arial",
        size_pt=11.0,
        color_hex="000000",
        bold=True,
        caps=False,
        align="left",
        space_before_twips=60,
        space_after_twips=60,
        line_twips=240,
        keep_next=True,
    )
    # Named KRISA caption styles: Cap-Jadual & Cap-Rajah
    _ensure(
        "Cap-Jadual",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        bold=True,
        italic=False,
        align="center",
        space_before_twips=240,
        space_after_twips=120,
        keep_next=True,
    )
    _ensure(
        "Cap-Rajah",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        bold=True,
        italic=False,
        align="center",
        space_before_twips=60,
        space_after_twips=240,
        keep_next=False,
    )
    # Explicitly configure TOC 1-4 and Table of Figures to Arial 12pt Black
    for lvl_idx, toc_name in enumerate(("TOC 1", "TOC 2", "TOC 3", "TOC 4"), start=1):
        _ensure(
            toc_name,
            font_name="Arial",
            size_pt=12.0,
            color_hex="000000",
            align="left",
            space_before_twips=60,
            space_after_twips=100,
            indent_left_twips=lvl_idx * 480,
            indent_hanging_twips=480,
        )
    _ensure(
        "Table of Figures",
        font_name="Arial",
        size_pt=12.0,
        color_hex="000000",
        align="left",
        space_before_twips=60,
        space_after_twips=100,
        indent_left_twips=480,
        indent_hanging_twips=480,
    )


def _install_deterministic_numbering(doc: Document) -> None:
    """Install clean native Word numbering definitions:
    numId=1 -> bullet (•), numId=2 -> decimal (1., 2., ...).
    """
    # Ensure numbering part exists in package
    numbering_el = doc.part.numbering_part.element
    for child in list(numbering_el):
        numbering_el.remove(child)

    # Abstract 0: Bullet list
    abs0 = etree.SubElement(numbering_el, _w("abstractNum"))
    abs0.set(_w("abstractNumId"), "0")
    lvl0 = etree.SubElement(abs0, _w("lvl"))
    lvl0.set(_w("ilvl"), "0")
    etree.SubElement(lvl0, _w("start")).set(_w("val"), "1")
    etree.SubElement(lvl0, _w("numFmt")).set(_w("val"), "bullet")
    etree.SubElement(lvl0, _w("lvlText")).set(_w("val"), "•")
    etree.SubElement(lvl0, _w("lvlJc")).set(_w("val"), "left")
    ppr0 = etree.SubElement(lvl0, _w("pPr"))
    ind0 = etree.SubElement(ppr0, _w("ind"))
    ind0.set(_w("left"), "360")
    ind0.set(_w("hanging"), "240")

    # Abstract 1: Decimal numbered list
    abs1 = etree.SubElement(numbering_el, _w("abstractNum"))
    abs1.set(_w("abstractNumId"), "1")
    lvl1 = etree.SubElement(abs1, _w("lvl"))
    lvl1.set(_w("ilvl"), "0")
    etree.SubElement(lvl1, _w("start")).set(_w("val"), "1")
    etree.SubElement(lvl1, _w("numFmt")).set(_w("val"), "decimal")
    etree.SubElement(lvl1, _w("lvlText")).set(_w("val"), "%1.")
    etree.SubElement(lvl1, _w("lvlJc")).set(_w("val"), "left")
    ppr1 = etree.SubElement(lvl1, _w("pPr"))
    ind1 = etree.SubElement(ppr1, _w("ind"))
    ind1.set(_w("left"), "360")
    ind1.set(_w("hanging"), "240")

    # Concrete numId=1 (bullet) and numId=2 (decimal)
    for nid, abs_id in (("1", "0"), ("2", "1")):
        num = etree.SubElement(numbering_el, _w("num"))
        num.set(_w("numId"), nid)
        etree.SubElement(num, _w("abstractNumId")).set(_w("val"), abs_id)


def _enable_update_fields(doc: Document) -> None:
    settings = doc.settings.element
    uf = settings.find(_w("updateFields"))
    if uf is None:
        uf = etree.SubElement(settings, _w("updateFields"))
    uf.set(_w("val"), "true")


def _configure_a4_portrait_sectpr(sectpr: etree._Element) -> None:
    for tag in ("pgSz", "pgMar", "pgNumType"):
        old = sectpr.find(_w(tag))
        if old is not None:
            sectpr.remove(old)
    pgsz = etree.SubElement(sectpr, _w("pgSz"))
    pgsz.set(_w("w"), "11906")
    pgsz.set(_w("h"), "16838")

    pgmar = etree.SubElement(sectpr, _w("pgMar"))
    pgmar.set(_w("top"), "1440")
    pgmar.set(_w("right"), "1440")
    pgmar.set(_w("bottom"), "1440")
    pgmar.set(_w("left"), "873")
    pgmar.set(_w("header"), "454")
    pgmar.set(_w("footer"), "113")
    pgmar.set(_w("gutter"), "454")

    pgnum = etree.SubElement(sectpr, _w("pgNumType"))
    pgnum.set(_w("fmt"), "decimal")
    pgnum.set(_w("start"), "1")


def _append_styled_p(body: etree._Element, text: str, style_id: str) -> None:
    p = etree.Element(_w("p"))
    ppr = etree.SubElement(p, _w("pPr"))
    ps = etree.SubElement(ppr, _w("pStyle"))
    ps.set(_w("val"), style_id)
    r = etree.SubElement(p, _w("r"))
    t = etree.SubElement(r, _w("t"))
    t.set(f"{{{XML_NS}}}space", "preserve")
    t.text = text
    sectpr = body.find(_w("sectPr"))
    if sectpr is not None:
        sectpr.addprevious(p)
    else:
        body.append(p)


def _add_page_number_field(p_el: etree._Element, prefix: str = "") -> None:
    if prefix:
        r0 = etree.SubElement(p_el, _w("r"))
        t0 = etree.SubElement(r0, _w("t"))
        t0.set(f"{{{XML_NS}}}space", "preserve")
        t0.text = prefix
    r1 = etree.SubElement(p_el, _w("r"))
    etree.SubElement(r1, _w("fldChar")).set(_w("fldCharType"), "begin")
    r2 = etree.SubElement(p_el, _w("r"))
    instr = etree.SubElement(r2, _w("instrText"))
    instr.set(f"{{{XML_NS}}}space", "preserve")
    instr.text = " PAGE "
    r3 = etree.SubElement(p_el, _w("r"))
    etree.SubElement(r3, _w("fldChar")).set(_w("fldCharType"), "separate")
    r4 = etree.SubElement(p_el, _w("r"))
    etree.SubElement(r4, _w("t")).text = "1"
    r5 = etree.SubElement(p_el, _w("r"))
    etree.SubElement(r5, _w("fldChar")).set(_w("fldCharType"), "end")


def _make_cell(
    text: str,
    width_dxa: int,
    style_id: str,
    *,
    grid_span: int = 1,
    v_merge: str | None = None,
    fill_hex: str | None = None,
    v_align: str = "top",
    p_align: str | None = None,
) -> etree._Element:
    tc = etree.Element(_w("tc"))
    tcpr = etree.SubElement(tc, _w("tcPr"))
    tcw = etree.SubElement(tcpr, _w("tcW"))
    tcw.set(_w("w"), str(width_dxa))
    tcw.set(_w("type"), "dxa")
    if grid_span > 1:
        gs = etree.SubElement(tcpr, _w("gridSpan"))
        gs.set(_w("val"), str(grid_span))
    if v_merge is not None:
        vm = etree.SubElement(tcpr, _w("vMerge"))
        if v_merge:
            vm.set(_w("val"), v_merge)
    if fill_hex:
        shd = etree.SubElement(tcpr, _w("shd"))
        shd.set(_w("val"), "clear")
        shd.set(_w("color"), "auto")
        shd.set(_w("fill"), fill_hex)
    va = etree.SubElement(tcpr, _w("vAlign"))
    va.set(_w("val"), v_align)

    lines = text.split("\n") if text else [""]
    for line in lines:
        p = etree.SubElement(tc, _w("p"))
        ppr = etree.SubElement(p, _w("pPr"))
        ps = etree.SubElement(ppr, _w("pStyle"))
        ps.set(_w("val"), style_id)
        if p_align:
            jc = etree.SubElement(ppr, _w("jc"))
            jc.set(_w("val"), p_align)
        if line:
            r = etree.SubElement(p, _w("r"))
            t = etree.SubElement(r, _w("t"))
            t.set(f"{{{XML_NS}}}space", "preserve")
            t.text = line
    return tc


def _make_row(
    cells: list[etree._Element],
    *,
    is_header: bool = False,
    cant_split: bool = True,
) -> etree._Element:
    tr = etree.Element(_w("tr"))
    trpr = etree.SubElement(tr, _w("trPr"))
    if is_header:
        etree.SubElement(trpr, _w("tblHeader"))
    if cant_split:
        etree.SubElement(trpr, _w("cantSplit"))
    for c in cells:
        tr.append(c)
    return tr


def _make_proto_table(
    col_widths: list[int],
    rows: list[etree._Element],
    *,
    cell_mar_lr: int = 108,
) -> etree._Element:
    tbl = etree.Element(_w("tbl"))
    tblpr = etree.SubElement(tbl, _w("tblPr"))
    tblw = etree.SubElement(tblpr, _w("tblW"))
    tblw.set(_w("w"), str(sum(col_widths)))
    tblw.set(_w("type"), "dxa")
    jc = etree.SubElement(tblpr, _w("jc"))
    jc.set(_w("val"), "center")

    borders = etree.SubElement(tblpr, _w("tblBorders"))
    for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
        b = etree.SubElement(borders, _w(side))
        b.set(_w("val"), "single")
        b.set(_w("sz"), "4")
        b.set(_w("space"), "0")
        b.set(_w("color"), BORDER_COLOR)

    cell_mar = etree.SubElement(tblpr, _w("tblCellMar"))
    for side, val in (("top", 72), ("bottom", 72), ("left", cell_mar_lr), ("right", cell_mar_lr)):
        m = etree.SubElement(cell_mar, _w(side))
        m.set(_w("w"), str(val))
        m.set(_w("type"), "dxa")

    tbl_grid = etree.SubElement(tbl, _w("tblGrid"))
    for w in col_widths:
        gc = etree.SubElement(tbl_grid, _w("gridCol"))
        gc.set(_w("w"), str(w))

    for r in rows:
        tbl.append(r)
    return tbl


def build_sample_master(output_path: Path) -> None:
    doc = Document()
    _add_custom_styles(doc)
    _install_deterministic_numbering(doc)
    _enable_update_fields(doc)

    section = doc.sections[0]
    _configure_a4_portrait_sectpr(section._sectPr)

    hdr_p = section.header.paragraphs[0]
    hdr_p.style = doc.styles["Jadual List"]
    hdr_p.text = "DOKUMEN SPESIFIKASI KRISA — SAMPEL TERBUKA (BUKAN SULIT)"

    ftr_p = section.footer.paragraphs[0]
    ftr_p.style = doc.styles["Jadual List"]
    ftr_p.alignment = WD_ALIGN_PARAGRAPH.RIGHT
    ftr_p.text = ""
    _add_page_number_field(ftr_p._p, prefix="krisa-docx-skill | Muka Surat ")

    body = doc.element.body
    for p in list(body.findall(_w("p"))):
        body.remove(p)

    _append_styled_p(body, "DOKUMEN KEJURUTERAAN SISTEM APLIKASI SEKTOR AWAM (KRISA)", "Heading1Center")
    _append_styled_p(body, "Templat Sampel Sintetik (Tanpa Data Sulit Agensi)", "Text1")
    _append_styled_p(
        body,
        "Seksyen ini adalah ruangan untuk penerangan modul yang akan digantikan secara automatik.",
        "Text1",
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def build_sample_prototypes(output_path: Path) -> None:
    doc = Document()
    _add_custom_styles(doc)
    body = doc.element.body
    for p in list(body.findall(_w("p"))):
        body.remove(p)

    def _insert_proto(marker: str, tbl: etree._Element) -> None:
        _append_styled_p(body, f"[PROTO:{marker}]", "Text1")
        sectpr = body.find(_w("sectPr"))
        if sectpr is not None:
            sectpr.addprevious(tbl)
        else:
            body.append(tbl)

    # 1. BRS Definisi Aktiviti Fungsi Bisnes (exact KRISA 4-col vertical form, #D9D9D9 / #F2F2F2)
    brs_w = [2242, 2242, 2278, 2255]
    brs_total = sum(brs_w)
    brs_rows: list[etree._Element] = [
        _make_row(
            [
                _make_cell(
                    "DEFINISI AKTIVITI FUNGSI BISNES",
                    brs_total,
                    "JadualHeaderDark",
                    grid_span=4,
                    fill_hex=BRS_HDR_FILL,
                    v_align="center",
                    p_align="center",
                )
            ],
            is_header=True,
        )
    ]
    for lbl in (
        "Rujukan Fungsi",
        "Nama Fungsi",
        "Rujukan Aktiviti",
        "Nama Aktiviti",
        "Keterangan Aktiviti",
        "Aktor",
        "Tanggungjawab",
    ):
        brs_rows.append(
            _make_row(
                [
                    _make_cell(lbl, brs_w[0], "JadualHeaderDark", fill_hex=BRS_LBL_FILL, v_align="top"),
                    _make_cell("-", sum(brs_w[1:]), "JadualList", grid_span=3, v_align="top"),
                ]
            )
        )
    brs_rows.append(
        _make_row(
            [
                _make_cell("Kekerapan", brs_w[0], "JadualHeaderDark", fill_hex=BRS_LBL_FILL, v_align="center"),
                _make_cell("-", brs_w[1], "JadualList", v_align="center", p_align="center"),
                _make_cell(
                    "Unit Kekerapan (Jam/Hari/Bulan)",
                    brs_w[2],
                    "JadualHeaderDark",
                    fill_hex=BRS_LBL_FILL,
                    v_align="center",
                ),
                _make_cell("-", brs_w[3], "JadualList", v_align="center", p_align="center"),
            ]
        )
    )
    brs_rows.append(
        _make_row(
            [
                _make_cell("Aktiviti Sebelum", brs_w[0], "JadualHeaderDark", fill_hex=BRS_LBL_FILL, v_align="top"),
                _make_cell("-", brs_w[1], "JadualList", v_align="top"),
                _make_cell(
                    "Aktiviti Selepas/Aktiviti Lain",
                    brs_w[2],
                    "JadualHeaderDark",
                    fill_hex=BRS_LBL_FILL,
                    v_align="top",
                ),
                _make_cell("-", brs_w[3], "JadualList", v_align="top"),
            ]
        )
    )
    for sec_lbl in (
        "Kaedah/Operasi (Bagaimana)",
        "Peraturan Bisnes",
        "Penggunaan Maklumat",
        "Polisi dan Dasar Berkaitan",
        "Kaedah Alternatif",
        "Ciri-ciri Kualiti (Keperluan Bukan Fungsian)",
        "Catatan Tambahan",
    ):
        brs_rows.append(
            _make_row(
                [
                    _make_cell(
                        sec_lbl,
                        brs_total,
                        "JadualHeaderDark",
                        grid_span=4,
                        fill_hex=BRS_HDR_FILL,
                        v_align="center",
                    )
                ]
            )
        )
        brs_rows.append(
            _make_row([_make_cell("-", brs_total, "JadualList", grid_span=4, v_align="top")])
        )
    _insert_proto("brs_activity", _make_proto_table(brs_w, brs_rows))

    # 2. SDS Jadual Pemadanan Aktor Dengan Fungsi Sistem (4-col, BIL. >= 720, #011893 navy header)
    act_w = [720, 2540, 2972, 2907]
    act_tbl = _make_proto_table(
        act_w,
        [
            _make_row(
                [
                    _make_cell("BIL.", act_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("ID FUNGSI SISTEM", act_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("NAMA TRANSAKSI", act_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("AKTOR SISTEM", act_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                ],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell(
                        "Submodul / Subfungsi",
                        sum(act_w),
                        "JadualHeaderDark",
                        grid_span=4,
                        fill_hex=DIVIDER_FILL,
                        v_align="center",
                    )
                ]
            ),
            _make_row(
                [
                    _make_cell("-", act_w[0], "JadualList", p_align="center"),
                    _make_cell("-", act_w[1], "JadualList"),
                    _make_cell("-", act_w[2], "JadualList"),
                    _make_cell("-", act_w[3], "JadualList"),
                ]
            ),
        ],
    )
    _insert_proto("sds_actor_mapping", act_tbl)

    # 3. SDS Definisi Aliran Data (exact 12-col Landscape grid <= 13504 twips, 65-twip h-padding; Row 1 cols 0,1,10,11 shaded #D9D9D9)
    dfd_w = [720, 1350, 1080, 1080, 1080, 1180, 1080, 1080, 1080, 1180, 1824, 790]
    dfd_tbl = _make_proto_table(
        dfd_w,
        [
            _make_row(
                [
                    _make_cell("Bil.", dfd_w[0], "JadualHeader", v_merge="restart", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Nama Aliran Data", dfd_w[1], "JadualHeader", v_merge="restart", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Sumber", sum(dfd_w[2:6]), "JadualHeader", grid_span=4, fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Destinasi", sum(dfd_w[6:10]), "JadualHeader", grid_span=4, fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Atribut", dfd_w[10], "JadualHeader", v_merge="restart", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("CRUD", dfd_w[11], "JadualHeader", v_merge="restart", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                ],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell("", dfd_w[0], "JadualHeaderDark", v_merge="", fill_hex=BRS_HDR_FILL, v_align="center"),
                    _make_cell("", dfd_w[1], "JadualHeaderDark", v_merge="", fill_hex=BRS_HDR_FILL, v_align="center"),
                    _make_cell("Entiti Luaran", dfd_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Fungsi Sistem", dfd_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Storan Data", dfd_w[4], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("ID/Nama", dfd_w[5], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Entiti Luaran", dfd_w[6], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Fungsi Sistem", dfd_w[7], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Storan Data", dfd_w[8], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("ID/Nama", dfd_w[9], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("", dfd_w[10], "JadualHeaderDark", v_merge="", fill_hex=BRS_HDR_FILL, v_align="center"),
                    _make_cell("", dfd_w[11], "JadualHeaderDark", v_merge="", fill_hex=BRS_HDR_FILL, v_align="center"),
                ],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell("-", dfd_w[i], "JadualList", p_align="center" if i in (0, 2, 3, 4, 6, 7, 8, 11) else "left")
                    for i in range(12)
                ]
            ),
        ],
        cell_mar_lr=65,
    )
    _insert_proto("sds_dfd", dfd_tbl)

    # 4. SDS Skema Logikal / Definisi Entiti (exact 6-col grid, #011893 navy headers)
    erd_w = [2950, 1779, 1799, 764, 2937, 3719]
    erd_tbl = _make_proto_table(
        erd_w,
        [
            _make_row(
                [
                    _make_cell("Nama Jadual", erd_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="left"),
                    _make_cell("-", sum(erd_w[1:]), "JadualList", grid_span=5, v_align="center"),
                ]
            ),
            _make_row(
                [
                    _make_cell("Keterangan Jadual", erd_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="left"),
                    _make_cell("-", sum(erd_w[1:]), "JadualList", grid_span=5, v_align="center"),
                ]
            ),
            _make_row(
                [_make_cell("Atribut", sum(erd_w), "JadualHeader", grid_span=6, fill_hex=NAVY_FILL, v_align="center", p_align="left")],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell("Nama", erd_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Pilihan (Y/T)", erd_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Format", erd_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Saiz", erd_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Tempat Perpuluhan", erd_w[4], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Keterangan", erd_w[5], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                ],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell("-", erd_w[0], "JadualList"),
                    _make_cell("-", erd_w[1], "JadualList", p_align="center"),
                    _make_cell("-", erd_w[2], "JadualList"),
                    _make_cell("-", erd_w[3], "JadualList", p_align="center"),
                    _make_cell("-", erd_w[4], "JadualList", p_align="center"),
                    _make_cell("-", erd_w[5], "JadualList"),
                ]
            ),
            _make_row(
                [
                    _make_cell(
                        "# – Pengenal Unik (UID) Primer\nU – Pengenal Unik (UID) Sekunder\nFK – Kekunci Asing",
                        sum(erd_w[:2]),
                        "JadualList",
                        grid_span=2,
                        fill_hex=FOOTER_FILL,
                    ),
                    _make_cell(
                        "* – Atribut Mandatori\n° – Atribut Pilihan",
                        sum(erd_w[2:]),
                        "JadualList",
                        grid_span=4,
                        fill_hex=FOOTER_FILL,
                    ),
                ]
            ),
        ],
    )
    _insert_proto("sds_erd", erd_tbl)

    # 5. SDS Jadual Pemetaan Data (exact 7-col grid, BIL. >= 720, total 13504)
    ui_w = [720, 1986, 1559, 2170, 3253, 954, 2862]
    ui_tbl = _make_proto_table(
        ui_w,
        [
            _make_row(
                [
                    _make_cell("Bil.", ui_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Nama Label", ui_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Jenis Objek", ui_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Nama Jadual", ui_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Nama Medan Data", ui_w[4], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("CRUD", ui_w[5], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    _make_cell("Catatan", ui_w[6], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                ],
                is_header=True,
            ),
            _make_row(
                [
                    _make_cell(
                        "Kumpulan Medan",
                        sum(ui_w),
                        "JadualHeaderDark",
                        grid_span=7,
                        fill_hex=DIVIDER_FILL,
                        v_align="center",
                    )
                ]
            ),
            _make_row(
                [
                    _make_cell("-", ui_w[i], "JadualList", p_align="center" if i in (0, 5) else "left")
                    for i in range(7)
                ]
            ),
        ],
    )
    _insert_proto("sds_ui_mapping", ui_tbl)

    # 6. SDS Senario Use Case (exact 3-col layout, #011893 navy labels & step header)
    uc_w = [4651, 4650, 4647]
    uc_rows: list[etree._Element] = []
    for lbl in ("Rujukan", "Fungsi", "Keterangan", "Pra Syarat", "Aktor"):
        uc_rows.append(
            _make_row(
                [
                    _make_cell(lbl, uc_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="left"),
                    _make_cell("-", uc_w[1] + uc_w[2], "JadualList", grid_span=2, v_align="top"),
                ]
            )
        )
    uc_rows.append(
        _make_row(
            [
                _make_cell("Input dan Proses", uc_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                _make_cell("Rujukan Reka Bentuk Antara Muka", uc_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                _make_cell("Keperluan Keterangan/Syarat/Kekangan", uc_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
            ],
            is_header=True,
        )
    )
    uc_rows.append(
        _make_row(
            [
                _make_cell("-", uc_w[0], "JadualList"),
                _make_cell("-", uc_w[1], "JadualList", p_align="center"),
                _make_cell("-", uc_w[2], "JadualList"),
            ]
        )
    )
    for lbl in ("Pasca Syarat", "Proses Alternatif"):
        uc_rows.append(
            _make_row(
                [
                    _make_cell(lbl, uc_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="left"),
                    _make_cell("-", uc_w[1] + uc_w[2], "JadualList", grid_span=2, v_align="top"),
                ]
            )
        )
    _insert_proto("sds_usecase", _make_proto_table(uc_w, uc_rows))

    # 7. Front Matter: BRS Kawalan Dokumen (exact 4-col headers)
    kd_w = [1269, 1410, 3700, 2638]
    _insert_proto(
        "kawalan_dokumen",
        _make_proto_table(
            kd_w,
            [
                _make_row(
                    [
                        _make_cell("No. Versi", kd_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Tarikh", kd_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Ringkasan Pindaan", kd_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Penyedia", kd_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", kd_w[0], "JadualList", p_align="center"),
                        _make_cell("-", kd_w[1], "JadualList", p_align="center"),
                        _make_cell("-", kd_w[2], "JadualList"),
                        _make_cell("-", kd_w[3], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 8. Front Matter: SDS REKOD PENGEMASKINIAN DOKUMEN (exact 5-col ALL-CAPS headers)
    rp_w = [937, 1493, 2208, 2963, 1522]
    _insert_proto(
        "rekod_pengemaskinian",
        _make_proto_table(
            rp_w,
            [
                _make_row(
                    [
                        _make_cell("VERSI", rp_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("TARIKH", rp_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("DIKEMAS KINI OLEH", rp_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("RINGKASAN PINDAAN", rp_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("SENARAI EDARAN", rp_w[4], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", rp_w[0], "JadualList", p_align="center"),
                        _make_cell("-", rp_w[1], "JadualList", p_align="center"),
                        _make_cell("-", rp_w[2], "JadualList"),
                        _make_cell("-", rp_w[3], "JadualList"),
                        _make_cell("-", rp_w[4], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 9. Front Matter: BRS Definisi dan Akronim (exact 3-col headers: Bil. | Akronim | Keterangan)
    def_w = [720, 1418, 6879]
    _insert_proto(
        "definisi_akronim",
        _make_proto_table(
            def_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", def_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Akronim", def_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan", def_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", def_w[0], "JadualList", p_align="center"),
                        _make_cell("-", def_w[1], "JadualList"),
                        _make_cell("-", def_w[2], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 10. Front Matter: BRS Penghargaan (exact 4-col headers: Bil | Nama | Jawatan | Agensi)
    png_w = [720, 3050, 2600, 2647]
    _insert_proto(
        "penghargaan",
        _make_proto_table(
            png_w,
            [
                _make_row(
                    [
                        _make_cell("Bil", png_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Nama", png_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Jawatan", png_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Agensi", png_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", png_w[0], "JadualList", p_align="center"),
                        _make_cell("-", png_w[1], "JadualList"),
                        _make_cell("-", png_w[2], "JadualList"),
                        _make_cell("-", png_w[3], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 11. BRS Keterangan Fungsi Bisnes (4-col)
    kf_w = [720, 1800, 2500, 3997]
    _insert_proto(
        "brs_keterangan_fungsi",
        _make_proto_table(
            kf_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", kf_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("ID Fungsi Bisnes", kf_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Nama Fungsi Bisnes", kf_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan Fungsi Bisnes", kf_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", kf_w[0], "JadualList", p_align="center"),
                        _make_cell("-", kf_w[1], "JadualList", p_align="center"),
                        _make_cell("-", kf_w[2], "JadualList"),
                        _make_cell("-", kf_w[3], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 12. BRS Senarai Pengguna (3-col)
    sp_w = [720, 3191, 5106]
    _insert_proto(
        "brs_senarai_pengguna",
        _make_proto_table(
            sp_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", sp_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Pengguna", sp_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan", sp_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", sp_w[0], "JadualList", p_align="center"),
                        _make_cell("-", sp_w[1], "JadualList"),
                        _make_cell("-", sp_w[2], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 13. SRS Jadual Notasi (3-col: Bil. | Notasi / Simbol | Keterangan)
    not_w = [720, 2600, 5697]
    _insert_proto(
        "srs_notasi",
        _make_proto_table(
            not_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", not_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Notasi / Simbol", not_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan", not_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", not_w[0], "JadualList", p_align="center"),
                        _make_cell("-", not_w[1], "JadualList"),
                        _make_cell("-", not_w[2], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 14. SRS Senarai Aktor Sistem (3-col: Bil. | Aktor Sistem | Keterangan)
    sa_w = [720, 2800, 5497]
    _insert_proto(
        "srs_senarai_aktor",
        _make_proto_table(
            sa_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", sa_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Aktor Sistem", sa_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan", sa_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", sa_w[0], "JadualList", p_align="center"),
                        _make_cell("-", sa_w[1], "JadualList"),
                        _make_cell("-", sa_w[2], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    # 15. SRS Keterangan Use Case (4-col: Bil. | ID Use Case | Nama Use Case | Keterangan)
    kuc_w = [720, 1750, 2650, 3897]
    _insert_proto(
        "srs_keterangan_usecase",
        _make_proto_table(
            kuc_w,
            [
                _make_row(
                    [
                        _make_cell("Bil.", kuc_w[0], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("ID Use Case", kuc_w[1], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Nama Use Case", kuc_w[2], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                        _make_cell("Keterangan", kuc_w[3], "JadualHeader", fill_hex=NAVY_FILL, v_align="center", p_align="center"),
                    ],
                    is_header=True,
                ),
                _make_row(
                    [
                        _make_cell("-", kuc_w[0], "JadualList", p_align="center"),
                        _make_cell("-", kuc_w[1], "JadualList", p_align="center"),
                        _make_cell("-", kuc_w[2], "JadualList"),
                        _make_cell("-", kuc_w[3], "JadualList"),
                    ]
                ),
            ],
        ),
    )

    output_path.parent.mkdir(parents=True, exist_ok=True)
    doc.save(str(output_path))


def build_sample_style_map(master_path: Path, output_path: Path) -> dict[str, str]:
    style_map = {
        "source_docx": master_path.name,
        "heading_1": "Heading1",
        "heading_1_center": "Heading1Center",
        "front_matter_heading": "FrontMatterHeading",
        "heading_2": "Heading2",
        "heading_3": "Heading3",
        "heading_4": "Heading4",
        "entity_heading": "Def-Entiti",
        "body_text": "Text1",
        "figure_image": "Gambar",
        "table_text": "JadualList",
        "table_header": "JadualHeader",
        "table_header_dark": "JadualHeaderDark",
        "caption_table": "Cap-Jadual",
        "caption_figure": "Cap-Rajah",
    }
    output_path.parent.mkdir(parents=True, exist_ok=True)
    output_path.write_text(
        json.dumps(style_map, indent=2, ensure_ascii=False) + "\n",
        encoding="utf-8",
    )
    return style_map


def build_all_samples(sample_dir: Path = DEFAULT_SAMPLE_DIR) -> dict[str, Path]:
    sample_dir = Path(sample_dir)
    master = sample_dir / "sample_master.docx"
    protos = sample_dir / "sample_prototypes.docx"
    smap = sample_dir / "sample_style_map.json"
    build_sample_master(master)
    build_sample_prototypes(protos)
    build_sample_style_map(master, smap)
    return {"master": master, "prototypes": protos, "style_map": smap}


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Generate synthetic KRISA sample master, prototypes, and style_map.json."
    )
    parser.add_argument(
        "--out-dir",
        default=str(DEFAULT_SAMPLE_DIR),
        help="Output directory for sample templates.",
    )
    args = parser.parse_args(argv)
    paths = build_all_samples(Path(args.out_dir))
    print(f"[OK] Generated sample templates in {args.out_dir}:")
    for k, p in paths.items():
        print(f"  - {k}: {p}")
    return 0


if __name__ == "__main__":
    sys.exit(main())
