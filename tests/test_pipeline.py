"""End-to-end and negative-gate tests for krisa-docx-skill (.docx visual fidelity + draw.io pipeline)."""

from __future__ import annotations

import copy
import json
import sys
import zipfile
from pathlib import Path

import pytest
from docx import Document
from lxml import etree

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = REPO_ROOT / "skills" / "krisa-docx"
SCRIPTS_DIR = SKILL_DIR / "scripts"
SAMPLE_MODULE = SKILL_DIR / "examples" / "sample_module.json"

if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from build_sample_templates import build_all_samples  # noqa: E402
from compile_docx import compile_krisa_docx  # noqa: E402
from export_drawio import export_drawio_to_pngs  # noqa: E402
from generate_drawio import generate_drawio_from_json  # noqa: E402
from inspect_styles import build_suggested_style_map, inspect_docx_styles  # noqa: E402
from qa_bm_dbp import lint_bm_dbp_data  # noqa: E402
from qa_docx import lint_docx  # noqa: E402
from qa_drawio import lint_drawio  # noqa: E402
from validate_json import validate_json_file, validate_krisa_data  # noqa: E402

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


@pytest.mark.parametrize(
    "doc_type,expected_sections,expected_seq_tables,expected_total_tables",
    [
        # brs: 4 SEQ body tables (Keterangan Fungsi + Senarai Pengguna + 2 Aktiviti) + 3 front-matter tables (Kawalan, Definisi, Penghargaan; Sumber Rujukan is a bullet list)
        ("brs", ["brs_activity"], 4, 7),
        # sds_sf_dfd_erd: 5 SEQ body tables + 1 Rekod Pengemaskinian table
        ("sds_sf_dfd_erd", ["sds_actor_mapping", "sds_dfd", "sds_erd"], 5, 6),
        # sds_ui: 2 SEQ body tables + 1 Rekod Pengemaskinian table
        ("sds_ui", ["sds_ui_mapping"], 2, 3),
        # sds_senario: 2 SEQ body tables + 1 Rekod Pengemaskinian table
        ("sds_senario", ["sds_usecase"], 2, 3),
        # full: 13 SEQ body tables (4 BRS + 9 SDS) + 3 front-matter tables (Rekod, Definisi, Penghargaan)
        (
            "full",
            [
                "brs_activity",
                "sds_actor_mapping",
                "sds_dfd",
                "sds_erd",
                "sds_ui_mapping",
                "sds_usecase",
            ],
            13,
            16,
        ),
    ],
)
def test_doc_types_compile_and_pass_qa(
    tmp_path: Path,
    doc_type: str,
    expected_sections: list[str],
    expected_seq_tables: int,
    expected_total_tables: int,
) -> None:
    """Verify every KRISA --doc-type mode compiles cleanly and passes all OOXML & visual QA gates."""
    assets = build_all_samples(tmp_path / "sample")

    insp = inspect_docx_styles(assets["master"])
    assert insp["direct_formatting_count"] == 0
    suggested = build_suggested_style_map(insp)
    for k, v in suggested.items():
        if k != "source_docx":
            assert v.lower() != "normal"

    val_report = validate_json_file(SAMPLE_MODULE, allow_missing_images=True)
    assert val_report["valid"], val_report["errors"]

    out_docx = tmp_path / f"compiled_{doc_type}.docx"
    summary = compile_krisa_docx(
        input_json=SAMPLE_MODULE,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=out_docx,
        doc_type=doc_type,
    )
    assert summary["compiled_sections"] == expected_sections
    assert summary["tables_emitted"] == expected_seq_tables
    assert summary["stripped_instruction_paragraphs"] == 1

    qa = lint_docx(out_docx)
    assert qa["passed"], qa["violations"]
    assert qa["violation_count"] == 0
    assert qa["tables_checked"] == expected_total_tables

    with zipfile.ZipFile(out_docx, "r") as zf:
        root = etree.fromstring(zf.read("word/document.xml"))
    seq_jadual = [
        (el.text or "").strip()
        for el in root.iter(f"{W}instrText")
        if "SEQ Jadual" in (el.text or "")
    ]
    assert len(seq_jadual) == expected_seq_tables

    all_text = "\n".join(
        "".join(t.text or "" for t in p.iter(f"{W}t")) for p in root.iter(f"{W}p")
    )
    assert "LAMPIRAN" in all_text
    if doc_type in ("brs", "full"):
        assert "1.2.2.1 PFD-TB-01-01" in all_text
        assert "ID Fungsi Bisnes" in all_text
    if doc_type in ("sds_sf_dfd_erd", "full"):
        assert "Entiti tbl_bilik" in all_text
        assert "ENTITI TBL_BILIK" not in all_text
        # Verify Portrait -> Landscape transition with continuous Arabic numbering
        sectprs = root.findall(f".//{W}sectPr")
        assert len(sectprs) == 3
        assert sectprs[2].find(f"{W}pgSz").get(f"{W}orient") == "landscape"
        assert sectprs[2].find(f"{W}pgNumType").get(f"{W}start") is None
    if doc_type == "sds_senario":
        assert "SENARAI RAJAH" not in all_text


def test_validator_catches_erd_prefix_crud_id_and_traceability() -> None:
    data = json.loads(SAMPLE_MODULE.read_text(encoding="utf-8"))
    broken = copy.deepcopy(data)

    broken["brs_activity"]["activities"][0]["rujukan_aktiviti"] = "BAD-ACT"
    broken["sds_dfd"]["diagrams"][0]["flows"][0]["crud"] = "INSERT"
    broken["sds_erd"]["entities"][0]["attributes"][0]["pilihan"] = "Y"
    broken["sds_ui_mapping"]["screens"][0]["groups"][0]["fields"][0]["nama_jadual"] = "tbl_ghost"
    broken["sds_usecase"]["use_cases"][0]["steps"][0]["rujukan_ui"] = "UI-TB-99"
    broken["brs_activity"]["diagram_path"] = "missing_diagram.png"

    report = validate_krisa_data(broken, allow_missing_images=False)
    assert not report["valid"]
    joined = "\n".join(report["errors"])
    assert "BAD-ACT" in joined
    assert "INSERT" in joined
    assert "ERD:PREFIX" in joined
    assert "tbl_ghost" in joined
    assert "UI-TB-99" in joined
    assert "missing_diagram.png" in joined


def test_compile_rejects_normal_style_map(tmp_path: Path) -> None:
    assets = build_all_samples(tmp_path / "sample")
    bad_map = json.loads(assets["style_map"].read_text(encoding="utf-8"))
    bad_map["body_text"] = "Normal"
    bad_map_path = tmp_path / "bad_style_map.json"
    bad_map_path.write_text(json.dumps(bad_map), encoding="utf-8")

    with pytest.raises(ValueError, match="MUST NEVER map to 'Normal'"):
        compile_krisa_docx(
            input_json=SAMPLE_MODULE,
            master_docx=assets["master"],
            prototypes_docx=assets["prototypes"],
            style_map_json=bad_map_path,
            output_docx=tmp_path / "out.docx",
        )


def test_qa_docx_catches_core_and_style_gates(tmp_path: Path) -> None:
    assets = build_all_samples(tmp_path / "sample")
    out_docx = tmp_path / "broken.docx"
    compile_krisa_docx(
        input_json=SAMPLE_MODULE,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=out_docx,
        doc_type="sds_senario",
    )

    doc = Document(str(out_docx))
    doc.add_paragraph("Fallback normal paragraph")
    p_todo = doc.add_paragraph("TODO: lengkapkan bahagian ini")
    p_todo.style = doc.styles["Text 1"]
    p_cap = doc.add_paragraph("Jadual 99: Kapsyen teks biasa tanpa medan SEQ")
    p_cap.style = doc.styles["Cap-Jadual"]
    p_unbold = doc.add_paragraph("Rujuk UI-TB-01 tanpa bold.")
    p_unbold.style = doc.styles["Text 1"]
    p_ent = doc.add_paragraph("ENTITI TBL_BILIK")
    p_ent.style = doc.styles["Heading 2"]
    p_rajah = doc.add_paragraph("SENARAI RAJAH")
    p_rajah.style = doc.styles["Heading 1"]

    first_tbl = doc.tables[0]._tbl
    first_tr = first_tbl.findall(f"{W}tr")[0]
    first_tc = first_tr.findall(f"{W}tc")[0]
    tcpr = first_tc.find(f"{W}tcPr")
    gs = etree.SubElement(tcpr, f"{W}gridSpan")
    gs.set(f"{W}val", "3")
    # Also blow out tblGrid width to trigger TABLE_WIDTH_OVERFLOW
    first_gc = first_tbl.find(f"{W}tblGrid/{W}gridCol")
    first_gc.set(f"{W}w", "25000")
    doc.save(str(out_docx))

    qa = lint_docx(out_docx)
    assert not qa["passed"]
    gates = {v["gate"] for v in qa["violations"]}
    assert {
        "ZERO_NORMAL_STYLE",
        "PLACEHOLDER_TEXT",
        "CAPTION_SEQ_FIELD",
        "TABLE_GRID_INTEGRITY",
        "TABLE_WIDTH_OVERFLOW",
        "BOLD_KRISA_ID",
        "ENTITY_CASING",
        "CONDITIONAL_SENARAI_RAJAH",
    }.issubset(gates)


def test_drawio_generate_and_qa_pass_and_negative_gates(tmp_path: Path) -> None:
    drawio_path = tmp_path / "sample_diagrams.drawio"
    summary = generate_drawio_from_json(SAMPLE_MODULE, drawio_path)
    # 1 BF Hierarchy + 1 PFD Swimlane + 1 SF Hierarchy + 2 DFD (Aras 0 & Aras 1) + 1 Use Case = 6 pages
    assert summary["page_count"] == 6
    assert [p["kind"] for p in summary["pages"]] == [
        "bf_hierarchy",
        "pfd_swimlane",
        "sf_hierarchy",
        "dfd",
        "dfd",
        "usecase",
    ]
    assert drawio_path.is_file()

    qa = lint_drawio(drawio_path, SAMPLE_MODULE)
    assert qa["passed"], qa["violations"]
    assert qa["violation_count"] == 0

    # Verify canonical actor name appears in DFD & UC pages (no 'E1'/'E2' prefix)
    xml_text = drawio_path.read_text(encoding="utf-8")
    assert "Pegawai Penyelaras Bilik" in xml_text
    assert "E1&lt;br&gt;" not in xml_text

    broken_path = tmp_path / "broken.drawio"
    root = etree.parse(str(drawio_path)).getroot()
    first_model = root.find("diagram/mxGraphModel")
    first_model.set("shadow", "1")
    first_edge = first_model.find("root/mxCell[@edge='1']")
    first_edge.set("target", "nonexistent_vertex")
    for rep in root.xpath(".//mxCell[contains(@style, 'krisaRepeatMarker=1')]"):
        rep.getparent().remove(rep)
        break
    # Move an external entity INSIDE the DFD boundary to trigger DFD_BOUNDARY
    bnd = root.xpath(".//mxCell[contains(@style, 'krisaDfdBoundary=1')]")[0]
    ext = root.xpath(".//mxCell[contains(@style, 'krisaNodeType=external_entity')]")[0]
    ext.set("parent", bnd.get("id"))
    extra_cell = etree.SubElement(
        first_model.find("root"),
        "mxCell",
        id="v_ghost",
        value="<b>SF-GHOST-99</b>",
        style="rounded=1;",
        vertex="1",
        parent="1",
    )
    etree.SubElement(extra_cell, "mxGeometry", x="0", y="0", width="10", height="10", **{"as": "geometry"})
    broken_path.write_bytes(etree.tostring(root, xml_declaration=True, encoding="UTF-8"))

    bad_qa = lint_drawio(broken_path, SAMPLE_MODULE)
    assert not bad_qa["passed"]
    gates = {v["gate"] for v in bad_qa["violations"]}
    assert {
        "NO_SHADOW",
        "ID_TRACEABILITY",
        "REPEAT_MARKER",
        "EDGE_INTEGRITY",
        "DFD_BOUNDARY",
    }.issubset(gates)


def test_export_drawio_fails_gracefully_without_cli(tmp_path: Path, monkeypatch: pytest.MonkeyPatch) -> None:
    drawio_path = tmp_path / "sample.drawio"
    generate_drawio_from_json(SAMPLE_MODULE, drawio_path)
    monkeypatch.setattr("export_drawio.detect_drawio_cli", lambda: None)
    res = export_drawio_to_pngs(drawio_path, tmp_path / "pngs")
    assert res["exported"] is False
    assert "Draw.io Desktop CLI not found" in res["error"]


def test_canonical_id_actor_and_erd_column_locks() -> None:
    data = json.loads(SAMPLE_MODULE.read_text(encoding="utf-8"))
    broken = copy.deepcopy(data)

    # 1. Conflicting name for same KRISA ID
    broken["sds_dfd"]["diagrams"][0]["dfd_name"] = "Nama Berbeza DFD-TB-00"
    # 2. Actor name drift (not in senarai_pengguna)
    broken["sds_usecase"]["use_cases"][1]["aktor"] = "Pegawai Penyelaras"
    # 3. UI column not in ERD
    broken["sds_ui_mapping"]["screens"][0]["groups"][0]["fields"][0]["nama_medan_data"] = "medan_hantu"
    # 4. DFD attribute not in ERD
    broken["sds_dfd"]["diagrams"][0]["flows"][0]["atribut"].append("atribut_hantu")

    report = validate_krisa_data(broken, allow_missing_images=True)
    assert not report["valid"]
    joined = "\n".join(report["errors"])
    assert "CANONICAL:ID_NAME" in joined
    assert "CANONICAL:ACTOR" in joined
    assert "medan_hantu" in joined
    assert "atribut_hantu" in joined


def test_bm_dbp_linter_catches_spelling_passive_and_leakage() -> None:
    sample = {
        "valid_prose": "Rekod pengemaskinian dokumen disimpan dan e-mel dihantar melalui antara muka pangkalan data.",
        "nama_jadual": "tbl_tempahan",
        "bad_spelling": "Sila kemaskini emel pada antaramuka pengkalan data dan muatnaik gambarajah.",
        "bad_passive": "Data akan di simpan dan di paparkan selepas di luluskan.",
        "bad_terms": "Klik tombol untuk unggah informasi ke dalam Dropdown atau Textbox.",
    }
    res = lint_bm_dbp_data(sample)
    assert not res["passed"]
    rules = {v["rule"] for v in res["violations"]}
    assert rules == {"DBP_SPELLING", "DBP_BROKEN_DI_PASSIVE", "DBP_TERM_LEAKAGE"}
    # Ensure valid 'pengemaskinian' was NOT flagged
    assert all(v["path"] != "valid_prose" for v in res["violations"])


def test_qa_docx_catches_table_centering_and_min_col_width(tmp_path: Path) -> None:
    assets = build_all_samples(tmp_path / "sample")
    out_docx = tmp_path / "bad_layout.docx"
    compile_krisa_docx(
        input_json=SAMPLE_MODULE,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=out_docx,
        doc_type="sds_sf_dfd_erd",
    )
    doc = Document(str(out_docx))
    # Break centering on first table and shrink BIL. col on Actor Mapping table
    tbl0 = doc.tables[0]._tbl
    jc = tbl0.find(f"{W}tblPr/{W}jc")
    if jc is not None:
        jc.getparent().remove(jc)
    actor_tbl = doc.tables[1]._tbl
    actor_tbl.find(f"{W}tblGrid/{W}gridCol").set(f"{W}w", "450")
    doc.save(str(out_docx))

    qa = lint_docx(out_docx)
    assert not qa["passed"]
    gates = {v["gate"] for v in qa["violations"]}
    assert {"TABLE_CENTERING", "TABLE_MIN_COL_WIDTH"}.issubset(gates)


def test_qa_drawio_catches_node_overlap_and_edge_stacking(tmp_path: Path) -> None:
    drawio_path = tmp_path / "clean.drawio"
    generate_drawio_from_json(SAMPLE_MODULE, drawio_path)
    assert lint_drawio(drawio_path, SAMPLE_MODULE)["passed"]

    broken_path = tmp_path / "geom_broken.drawio"
    root = etree.parse(str(drawio_path)).getroot()

    # 1. Inject NODE_OVERLAP on DFD-TB-00 by moving 2nd external entity onto 1st external entity
    dfd0 = root.xpath(".//diagram[@id='DFD-TB-00']")[0]
    exts = dfd0.xpath(".//mxCell[contains(@style, 'krisaNodeType=external_entity')]")
    g0 = exts[0].find("mxGeometry")
    g1 = exts[1].find("mxGeometry")
    g1.set("x", g0.get("x"))
    g1.set("y", g0.get("y"))

    # 2. Inject EDGE_STACKING on DFD-TB-01 by forcing two distinct edges onto identical vertical segment
    dfd1 = root.xpath(".//diagram[@id='DFD-TB-01']")[0]
    edges = dfd1.xpath(".//mxCell[@edge='1']")
    pts_a = edges[1].xpath(".//Array[@as='points']/mxPoint")
    pts_b = edges[2].xpath(".//Array[@as='points']/mxPoint")
    same_x = pts_a[0].get("x")
    pts_a[0].set("y", "100")
    pts_a[1].set("y", "240")
    pts_b[0].set("x", same_x)
    pts_b[1].set("x", same_x)
    pts_b[0].set("y", "120")
    pts_b[1].set("y", "260")

    broken_path.write_bytes(etree.tostring(root, xml_declaration=True, encoding="UTF-8"))
    bad_qa = lint_drawio(broken_path, SAMPLE_MODULE)
    assert not bad_qa["passed"]
    gates = {v["gate"] for v in bad_qa["violations"]}
    assert {"NODE_OVERLAP", "EDGE_STACKING"}.issubset(gates)


def test_run_krisa_end_to_end_and_graceful_cli_fallback(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify scripts/run_krisa.py runs full pipeline cleanly even without Draw.io CLI."""
    root_scripts = REPO_ROOT / "scripts"
    if str(root_scripts) not in sys.path:
        sys.path.insert(0, str(root_scripts))
    import run_krisa  # noqa: E402

    monkeypatch.setattr(run_krisa, "detect_drawio_cli", lambda: None)
    summary = run_krisa.run_krisa_pipeline(
        input_json=Path("examples/sample_module.json"),
        doc_type="full",
        out_dir=tmp_path / "e2e_no_cli",
    )
    assert Path(summary["output_docx"]).is_file()
    assert Path(summary["output_drawio"]).is_file()
    assert summary["pngs_exported"] == 0
    assert summary["qa_drawio_violations"] == 0
    assert summary["qa_docx_violations"] == 0
    assert summary["diagram_pages"] == 6


def test_nested_bracket_3_downward_dfd_flows_and_centered_image_caption_styles(
    tmp_path: Path,
) -> None:
    """Regression test: 3 downward DFD flows use nested-bracket channels + Gambar/Cap-Rajah/Cap-Jadual styles."""
    # 1. Build a 3-downward-flow DFD JSON and verify nested-bracket channel x ordering + 0 QA violations
    mini = {
        "module_meta": {"module_code": "NB", "module_name": "Ujian Nested"},
        "sds_dfd": {
            "diagrams": [
                {
                    "dfd_id": "DFD-NB-01",
                    "dfd_name": "Aliran Tiga Storan",
                    "dfd_level": "Aras 1",
                    "flows": [
                        {
                            "nama_aliran": "Simpan Rekod Pertama",
                            "sumber": {"type": "system_function", "id": "DFD-NB-01-01", "name": "Proses Utama"},
                            "destinasi": {"type": "data_store", "id": "DS-NB-01", "name": "tbl_satu"},
                            "atribut": ["id"],
                            "crud": "C",
                        },
                        {
                            "nama_aliran": "Simpan Rekod Kedua",
                            "sumber": {"type": "system_function", "id": "DFD-NB-01-01", "name": "Proses Utama"},
                            "destinasi": {"type": "data_store", "id": "DS-NB-02", "name": "tbl_dua"},
                            "atribut": ["id"],
                            "crud": "C",
                        },
                        {
                            "nama_aliran": "Simpan Rekod Ketiga",
                            "sumber": {"type": "system_function", "id": "DFD-NB-01-01", "name": "Proses Utama"},
                            "destinasi": {"type": "data_store", "id": "DS-NB-03", "name": "tbl_tiga"},
                            "atribut": ["id"],
                            "crud": "C",
                        },
                    ],
                }
            ]
        },
    }
    mini_json = tmp_path / "mini_dfd.json"
    mini_json.write_text(json.dumps(mini), encoding="utf-8")
    mini_drawio = tmp_path / "mini_dfd.drawio"
    generate_drawio_from_json(mini_json, mini_drawio)

    qa_d = lint_drawio(mini_drawio, mini_json)
    assert qa_d["passed"], qa_d["violations"]

    # Verify nested-bracket ordering: upper flow (exitY=0.20) gets largest chan_x, deeper flows step left
    root = etree.parse(str(mini_drawio)).getroot()
    edges = root.xpath(".//diagram[@id='DFD-NB-01']//mxCell[@edge='1']")
    assert len(edges) == 3
    chan_xs = [int(e.xpath(".//Array[@as='points']/mxPoint")[0].get("x")) for e in edges]
    assert chan_xs[0] > chan_xs[1] > chan_xs[2], f"Expected nested-bracket x descending, got {chan_xs}"

    # 2. Verify Gambar (centered), Cap-Rajah, Cap-Jadual, FrontMatterHeading, and 0 Aptos in compiled docx
    assets = build_all_samples(tmp_path / "sample")
    # Create a tiny valid 1x1 PNG to test real image embedding under BRS BF-* & PFD-*
    import base64

    png_bytes = base64.b64decode(
        "iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg=="
    )
    img_file = tmp_path / "dummy.png"
    img_file.write_bytes(png_bytes)
    manifest = {"BF-TB-01": str(img_file), "PFD-TB-01": str(img_file)}
    manifest_path = tmp_path / "manifest.json"
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    out_docx = tmp_path / "brs_with_imgs.docx"
    summary = compile_krisa_docx(
        input_json=SAMPLE_MODULE,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=out_docx,
        doc_type="brs",
        diagram_manifest_json=manifest_path,
    )
    # 2 BRS figures embedded (BF-TB-01 + PFD-TB-01)
    assert summary["figures_emitted"] == 2
    qa_w = lint_docx(out_docx)
    assert qa_w["passed"], qa_w["violations"]


def test_package_mode_outputs_exact_separate_brs_and_sds_tree(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """Verify --doc-type package emits exact 5 .docx + 2 scoped .drawio files with 0 QA violations."""
    root_scripts = REPO_ROOT / "scripts"
    if str(root_scripts) not in sys.path:
        sys.path.insert(0, str(root_scripts))
    import run_krisa  # noqa: E402

    monkeypatch.setattr(run_krisa, "detect_drawio_cli", lambda: None)

    # Custom synthetic module_id M06 + doc_naming to test YYYYMMDD / YYMMDD / MODUL 6 derivation
    data = json.loads(SAMPLE_MODULE.read_text(encoding="utf-8"))
    data["module_meta"]["module_id"] = "M06"
    mod_json = tmp_path / "m06_module.json"
    mod_json.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    out_dir = tmp_path / "pkg_out"
    summary = run_krisa.run_krisa_pipeline(
        input_json=mod_json,
        doc_type="package",
        out_dir=out_dir,
        sds_prefix="AGENSI_SISTEM_K_A",
        brs_prefix="AGENSI_SISTEM_K-A",
        jilid="2",
        date_str="2026-12-29",
        version_override="1.0",
    )

    expected_docx = [
        out_dir / "BRS" / "AGENSI_SISTEM_K-A_BRS_JILID 2_v1.0_MODUL 6_261229.docx",
        out_dir / "SRS" / "AGENSI_SISTEM_K_A_SRS_M06_v1.0.docx",
        out_dir / "SDS" / "01 20261229_CoverPage_M06.docx",
        out_dir / "SDS" / "02 20261229_AGENSI_SISTEM_K_A_SDS_M06_SF_DFD_ERD_v1.0.docx",
        out_dir / "SDS" / "03 20261229_AGENSI_SISTEM_K_A_SDS_M06_UI_Pemetaan_v1.0.docx",
        out_dir / "SDS" / "04 20261229_AGENSI_SISTEM_K_A_SDS_M06_Senario_v1.0.docx",
    ]
    expected_drawio = [
        out_dir / "BRS" / "M06 - Pengurusan Tempahan Bilik V1.0 20261229.drawio",
        out_dir / "SRS" / "20261229_SRS_M06_v1.0.drawio",
        out_dir / "SDS" / "20261229_DFD_M06_v1.0.drawio",
    ]

    assert len(summary["docx_files"]) == 6
    assert len(summary["drawio_files"]) == 3
    for p in expected_docx:
        assert p.is_file(), f"Missing expected DOCX: {p}"
        qa = lint_docx(p)
        assert qa["passed"], f"{p.name}: {qa['violations']}"

    for p, scope in zip(expected_drawio, ("brs", "srs", "sds")):
        assert p.is_file(), f"Missing expected DRAWIO: {p}"
        qa = lint_drawio(p, mod_json, scope=scope)
        assert qa["passed"], f"{p.name} ({scope}): {qa['violations']}"


def test_v111_terima_notifikasi_notch_and_tight_dfd_bounds(tmp_path: Path) -> None:
    """v1.1.1 regression: Terima Notifikasi V-notch arrow attachment & tight DFD-TB-00 bounds."""
    out_drawio = tmp_path / "v111_diagrams.drawio"
    generate_drawio_from_json(SAMPLE_MODULE, out_drawio)
    qa = lint_drawio(out_drawio, SAMPLE_MODULE)
    assert qa["passed"], qa["violations"]

    root = etree.parse(str(out_drawio)).getroot()

    # 1. Verify outgoing right-side edge from Terima Notifikasi (flipH=1) uses exitDx=14.8 & exitPerimeter=0
    pfd_diag = root.xpath(".//diagram[@id='PFD-TB-01']")[0]
    recv_cells = [
        c
        for c in pfd_diag.xpath(".//mxCell[@vertex='1']")
        if "ribbonSimple" in (c.get("style") or "") and "flipH=1" in (c.get("style") or "")
    ]
    assert len(recv_cells) >= 1, "Expected at least one Terima Notifikasi ribbon (flipH=1)"
    recv_ids = {c.get("id") for c in recv_cells}
    outgoing_from_recv = [
        e for e in pfd_diag.xpath(".//mxCell[@edge='1']") if e.get("source") in recv_ids
    ]
    assert len(outgoing_from_recv) >= 1, "Expected outgoing edge from Terima Notifikasi"
    for edge in outgoing_from_recv:
        st = edge.get("style") or ""
        assert "exitDx=14.8" in st, f"Missing exitDx=14.8 on Terima Notifikasi outgoing edge: {st}"
        assert "exitPerimeter=0" in st, f"Missing exitPerimeter=0 on Terima Notifikasi outgoing edge: {st}"

    # 2. Verify tight bottom bound on DFD-TB-00 (inner swimlane bottom margin <= 60px below lowest content)
    dfd0 = root.xpath(".//diagram[@id='DFD-TB-00']")[0]
    cells = {c.get("id"): c for c in dfd0.xpath(".//mxCell[@id]")}
    boundary = next(
        c for c in dfd0.xpath(".//mxCell[@vertex='1']") if "krisaDfdBoundary=1" in (c.get("style") or "")
    )
    b_geo = boundary.find("mxGeometry")
    b_h = float(b_geo.get("height", "0"))
    b_id = boundary.get("id")

    lowest_local_bottom = 0.0
    for c in dfd0.xpath(".//mxCell[@vertex='1']"):
        if c.get("parent") == b_id:
            g = c.find("mxGeometry")
            if g is not None:
                lowest_local_bottom = max(
                    lowest_local_bottom,
                    float(g.get("y", "0")) + float(g.get("height", "0")),
                )
    # Also consider external entities aligned beside the boundary
    outer_id = boundary.get("parent")
    b_y = float(b_geo.get("y", "0"))
    for c in dfd0.xpath(".//mxCell[@vertex='1']"):
        if c.get("parent") == outer_id and c.get("id") != b_id:
            g = c.find("mxGeometry")
            if g is not None:
                rel_bottom = float(g.get("y", "0")) + float(g.get("height", "0")) - b_y
                lowest_local_bottom = max(lowest_local_bottom, rel_bottom)

    bottom_margin = b_h - lowest_local_bottom
    assert 10.0 <= bottom_margin <= 60.0, (
        f"Expected tight DFD-TB-00 bottom margin in [10, 60]px, got {bottom_margin:.1f}px"
    )


def _make_synthetic_png(path: Path, width: int, height: int) -> None:
    """Write a minimal valid solid-white PNG with exact (width, height) dimensions."""
    import struct
    import zlib

    def _chunk(ctype: bytes, data: bytes) -> bytes:
        crc = zlib.crc32(ctype + data) & 0xFFFFFFFF
        return struct.pack(">I", len(data)) + ctype + data + struct.pack(">I", crc)

    ihdr = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    raw = b"".join(b"\x00" + (b"\xff\xff\xff" * width) for _ in range(height))
    png = (
        b"\x89PNG\r\n\x1a\n"
        + _chunk(b"IHDR", ihdr)
        + _chunk(b"IDAT", zlib.compress(raw))
        + _chunk(b"IEND", b"")
    )
    path.write_bytes(png)


def test_v112_image_natural_size_cap_and_qa_height_overflow_gate(tmp_path: Path) -> None:
    """v1.1.2: BF-TB-01 embeds <= 3.5in x 5.5in and qa_docx catches IMAGE_HEIGHT_OVERFLOW."""
    assets = build_all_samples(tmp_path / "sample")
    # Simulate a 2x-exported tall narrow BF-TB-01 PNG (496x876 px = 248x438 logical px)
    bf_png = tmp_path / "BF-TB-01.png"
    _make_synthetic_png(bf_png, 496, 876)
    manifest = {
        "BF-TB-01": {"path": str(bf_png), "export_scale": 2},
    }
    manifest_path = tmp_path / "diagram_manifest.json"
    manifest_path.write_text(json.dumps(manifest), encoding="utf-8")

    out_docx = tmp_path / "brs_bf_sized.docx"
    compile_krisa_docx(
        input_json=SAMPLE_MODULE,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=out_docx,
        doc_type="brs",
        diagram_manifest_json=manifest_path,
    )

    qa_ok = lint_docx(out_docx)
    assert qa_ok["passed"], qa_ok["violations"]

    wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
    with zipfile.ZipFile(out_docx, "r") as zf:
        doc_root = etree.fromstring(zf.read("word/document.xml"))
    extents = doc_root.findall(f".//{{{wp_ns}}}extent")
    assert len(extents) == 1
    w_in = int(extents[0].get("cx")) / 914400.0
    h_in = int(extents[0].get("cy")) / 914400.0
    assert w_in <= 3.5, f"Expected BF-TB-01 width <= 3.5 in, got {w_in:.2f} in"
    assert h_in <= 5.5, f"Expected BF-TB-01 height <= 5.5 in, got {h_in:.2f} in"

    # Negative test: intentionally blow up wp:extent height to 8.5 in -> qa_docx must fail
    tall_docx = tmp_path / "brs_tall_overflow.docx"
    with zipfile.ZipFile(out_docx, "r") as zin, zipfile.ZipFile(tall_docx, "w") as zout:
        for item in zin.infolist():
            raw = zin.read(item.filename)
            if item.filename == "word/document.xml":
                xml_root = etree.fromstring(raw)
                for ext in xml_root.findall(f".//{{{wp_ns}}}extent"):
                    ext.set("cy", str(int(8.5 * 914400)))
                raw = etree.tostring(xml_root, xml_declaration=True, encoding="UTF-8", standalone="yes")
            zout.writestr(item, raw)

    qa_fail = lint_docx(tall_docx)
    assert not qa_fail["passed"]
    gates = {v["gate"] for v in qa_fail["violations"]}
    assert "IMAGE_HEIGHT_OVERFLOW" in gates, qa_fail["violations"]


def test_v120_srs_mode_outputs_separate_deliverable_and_qa_gates(
    tmp_path: Path, monkeypatch: pytest.MonkeyPatch
) -> None:
    """v1.2.0: --doc-type srs emits SRS/{prefix}_SRS_{MXX}_v{ver}.docx + kamus data + 0 QA violations."""
    root_scripts = REPO_ROOT / "scripts"
    if str(root_scripts) not in sys.path:
        sys.path.insert(0, str(root_scripts))
    import run_krisa  # noqa: E402

    monkeypatch.setattr(run_krisa, "detect_drawio_cli", lambda: None)

    out_dir = tmp_path / "srs_only"
    summary = run_krisa.run_krisa_pipeline(
        input_json=SAMPLE_MODULE,
        doc_type="srs",
        out_dir=out_dir,
        srs_prefix="AGENSI_SISTEM_K_A",
        date_str="2026-12-29",
        version_override="1.2",
    )

    srs_docx = out_dir / "SRS" / "AGENSI_SISTEM_K_A_SRS_M01_v1.2.docx"
    srs_drawio = out_dir / "SRS" / "20261229_SRS_M01_v1.2.drawio"
    assert srs_docx.is_file()
    assert srs_drawio.is_file()
    assert not (out_dir / "BRS").exists()
    assert not (out_dir / "SDS").exists()
    assert len(summary["docx_files"]) == 1

    qa_w = lint_docx(srs_docx)
    assert qa_w["passed"], qa_w["violations"]
    qa_d = lint_drawio(srs_drawio, SAMPLE_MODULE, scope="srs")
    assert qa_d["passed"], qa_d["violations"]

    # Confirm all 6 SRS sections + Kamus Data entities exist in document.xml
    with zipfile.ZipFile(srs_docx, "r") as zf:
        doc_text = etree.tostring(etree.fromstring(zf.read("word/document.xml")), method="text", encoding="unicode")
    for expected_heading in (
        "1 TUJUAN MODUL",
        "2 PEMODELAN FUNGSI SISTEM",
        "3 SENARAI AKTOR SISTEM",
        "4 PEMODELAN USE CASE",
        "5 PEMODELAN MAKLUMAT",
        "Lampiran 1: ERD Modul",
        "Entiti tbl_bilik",
        "Entiti tbl_tempahan",
    ):
        assert expected_heading in doc_text, f"Missing SRS heading/entity: {expected_heading}"


def test_v121_srs_sf_spine_no_sds_leak_no_dup_erd_and_enriched_usecases(tmp_path: Path) -> None:
    """v1.2.1 regression: SF-* spine elbows, SRS revision wording, non-duplicated ERD, enriched UC fields."""
    # 1. Verify sub-module SF-* connectors have explicit spine/elbow routing and 0 QA violations
    srs_drawio = tmp_path / "srs_v121.drawio"
    generate_drawio_from_json(SAMPLE_MODULE, srs_drawio, scope="srs")
    qa_d = lint_drawio(srs_drawio, SAMPLE_MODULE, scope="srs")
    assert qa_d["passed"], qa_d["violations"]

    root = etree.parse(str(srs_drawio)).getroot()
    sub_diag = root.xpath(".//diagram[@id='SF-TB-01']")[0]
    spine_edges = [
        e for e in sub_diag.xpath(".//mxCell[@edge='1']")
        if "krisaSpineEdge=1" in (e.get("style") or "")
    ]
    assert len(spine_edges) == 2
    for se in spine_edges:
        pts = se.xpath(".//Array[@as='points']/mxPoint")
        assert len(pts) == 1, f"Expected 1 explicit elbow mxPoint on SF spine edge, got {len(pts)}"

    # 2. Compile SRS with ERD PNG + enriched srs_module.use_cases -> check no SDS leak, no dup ERD, enriched UC
    assets = build_all_samples(tmp_path / "sample")
    erd_png = tmp_path / "ERD_MODULE.png"
    _make_synthetic_png(erd_png, 800, 400)
    manifest_path = tmp_path / "srs_manifest.json"
    manifest_path.write_text(
        json.dumps({"ERD_MODULE": {"path": str(erd_png), "export_scale": 2}}),
        encoding="utf-8",
    )

    data = json.loads(SAMPLE_MODULE.read_text(encoding="utf-8"))
    data["srs_module"] = {
        "tujuan_modul": {
            "pengenalan": "Modul ini menguruskan permohonan dan kelulusan tempahan bilik.",
            "submodul": [
                {"sf_id": "SF-TB-01", "nama": "Submodul Permohonan Tempahan", "keterangan": "Urus permohonan."},
                {"sf_id": "SF-TB-02", "nama": "Submodul Kelulusan Tempahan", "keterangan": "Urus kelulusan."},
            ],
        },
        "use_cases": [
            {
                "rujukan": "UC-TB-01",
                "fungsi": "Mohon Tempahan Bilik Mesyuarat",
                "description": "Pemohon menghantar permohonan tempahan bilik baharu.",
                "preconditions": "Pemohon telah log masuk ke sistem.",
                "inputs": ["Bilik Mesyuarat", "Tarikh Tempahan", "Masa Mula", "Masa Tamat"],
                "main_flow": "Pemohon memilih slot tersedia dan menekan butang Hantar.",
                "alternative_flows": "Sistem memaparkan ralat sekiranya slot bertindih.",
                "postconditions": "Rekod tempahan disimpan dengan status MENUNGGU.",
            }
        ],
    }
    enriched_json = tmp_path / "enriched_srs.json"
    enriched_json.write_text(json.dumps(data, ensure_ascii=False), encoding="utf-8")

    val = validate_json_file(enriched_json, allow_missing_images=True)
    assert val["valid"], val["errors"]

    srs_docx = tmp_path / "srs_v121.docx"
    summary = compile_krisa_docx(
        input_json=enriched_json,
        master_docx=assets["master"],
        prototypes_docx=assets["prototypes"],
        style_map_json=assets["style_map"],
        output_docx=srs_docx,
        doc_type="srs",
        diagram_manifest_json=manifest_path,
    )
    assert summary["figures_emitted"] == 1, "ERD_MODULE must not be duplicated back-to-back in SRS"

    qa_w = lint_docx(srs_docx)
    assert qa_w["passed"], qa_w["violations"]

    with zipfile.ZipFile(srs_docx, "r") as zf:
        doc_xml = etree.fromstring(zf.read("word/document.xml"))
        doc_text = etree.tostring(doc_xml, method="text", encoding="unicode")
        wp_ns = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
        extents = doc_xml.findall(f".//{{{wp_ns}}}extent")
        assert len(extents) == 1, f"Expected 1 embedded ERD image (no duplicate), got {len(extents)}"

    assert "Spesifikasi Reka Bentuk Sistem" not in doc_text, "SDS wording leaked into SRS revision table"
    assert "Spesifikasi Keperluan Sistem" in doc_text
    assert "Pra Syarat:" in doc_text
    assert "Aliran Utama:" in doc_text
    assert "Pasca Syarat:" in doc_text




