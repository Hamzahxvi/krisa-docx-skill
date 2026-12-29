#!/usr/bin/env python3
"""Single-command KRISA deliverable package runner for BAs, SAs, and AI agents.

Default mode (`--doc-type package`) outputs official separate BRS and SDS deliverables
(never combining BRS, SDS, and SRS into one file) with configurable naming prefixes:
  - <out-dir>/BRS/{brs_prefix}_BRS_JILID {jilid}_v{ver}_MODUL {M_NUM}_{YYMMDD}.docx
  - <out-dir>/BRS/{MXX} - {Module Name} V{ver} {YYYYMMDD}.drawio
  - <out-dir>/SDS/01 {YYYYMMDD}_CoverPage_{MXX}.docx
  - <out-dir>/SDS/02 {YYYYMMDD}_{sds_prefix}_SDS_{MXX}_SF_DFD_ERD_v{ver}.docx
  - <out-dir>/SDS/03 {YYYYMMDD}_{sds_prefix}_SDS_{MXX}_UI_Pemetaan_v{ver}.docx
  - <out-dir>/SDS/04 {YYYYMMDD}_{sds_prefix}_SDS_{MXX}_Senario_v{ver}.docx
  - <out-dir>/SDS/{YYYYMMDD}_DFD_{MXX}_v{ver}.drawio
"""

from __future__ import annotations

import argparse
import datetime as dt
import json
import re
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = REPO_ROOT / "skills" / "krisa-docx"
SKILL_SCRIPTS = SKILL_DIR / "scripts"

if str(SKILL_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SKILL_SCRIPTS))

from build_sample_templates import DEFAULT_SAMPLE_DIR, build_all_samples  # noqa: E402
from compile_docx import compile_krisa_docx  # noqa: E402
from export_drawio import detect_drawio_cli, export_drawio_to_pngs  # noqa: E402
from generate_drawio import generate_drawio_from_json  # noqa: E402
from inspect_styles import build_suggested_style_map, inspect_docx_styles  # noqa: E402
from qa_docx import lint_docx  # noqa: E402
from qa_drawio import lint_drawio  # noqa: E402
from validate_json import validate_json_file  # noqa: E402

RUNNER_DOC_TYPES = (
    "package",
    "brs",
    "srs",
    "sds",
    "cover_page",
    "sds_sf_dfd_erd",
    "sds_ui",
    "sds_senario",
    "full",
)


def _resolve_input_path(raw: str) -> Path:
    p = Path(raw)
    if p.is_file():
        return p
    alt = SKILL_DIR / raw
    if alt.is_file():
        return alt
    raise FileNotFoundError(f"Module JSON not found: {raw} (also checked {alt})")


def _resolve_naming(
    data: dict[str, Any],
    *,
    sds_prefix: str | None = None,
    brs_prefix: str | None = None,
    srs_prefix: str | None = None,
    jilid: str | None = None,
    date_str: str | None = None,
    version_override: str | None = None,
) -> dict[str, str]:
    meta = data.get("module_meta") if isinstance(data.get("module_meta"), dict) else {}
    dn = data.get("doc_naming") if isinstance(data.get("doc_naming"), dict) else {}

    resolved_sds_prefix = sds_prefix or dn.get("sds_prefix") or "AGENSI_SISTEM_K_A"
    resolved_brs_prefix = brs_prefix or dn.get("brs_prefix") or resolved_sds_prefix
    resolved_srs_prefix = srs_prefix or dn.get("srs_prefix") or resolved_sds_prefix
    resolved_jilid = str(jilid if jilid is not None else dn.get("jilid", "1"))
    resolved_ver = str(version_override or dn.get("version") or meta.get("version") or "1.0")

    raw_date = date_str or dn.get("date") or meta.get("tarikh_dokumen") or meta.get("date")
    if raw_date:
        digits = re.sub(r"\D", "", str(raw_date))
        if len(digits) == 8:
            yyyymmdd = digits
        else:
            yyyymmdd = dt.date.today().strftime("%Y%m%d")
    else:
        yyyymmdd = dt.date.today().strftime("%Y%m%d")
    yymmdd = yyyymmdd[2:]

    # Derive MXX (zero-padded, e.g. M01, M06) and M_NUM (unpadded integer, e.g. 1, 6)
    mod_ref = str(meta.get("module_id") or meta.get("module_code") or "M01")
    m = re.search(r"(\d+)", mod_ref)
    m_num_int = int(m.group(1)) if m else 1
    m_num = str(m_num_int)
    mxx = f"M{m_num_int:02d}"
    mod_name = str(meta.get("module_name") or "Modul Sistem")

    return {
        "sds_prefix": resolved_sds_prefix,
        "brs_prefix": resolved_brs_prefix,
        "srs_prefix": resolved_srs_prefix,
        "jilid": resolved_jilid,
        "version": resolved_ver,
        "yyyymmdd": yyyymmdd,
        "yymmdd": yymmdd,
        "mxx": mxx,
        "m_num": m_num,
        "module_name": mod_name,
    }


def _generate_and_qa_drawio(
    *,
    input_json: Path,
    drawio_path: Path,
    scope: str,
    preview_dir: Path,
    cli: str | None,
) -> tuple[dict[str, Any], Path | None, int]:
    summary = generate_drawio_from_json(input_json, drawio_path, scope=scope)
    qa = lint_drawio(drawio_path, input_json, scope=scope)
    if not qa["passed"]:
        msg = "\n".join(
            f"  - [{v['gate']}] {v['location']}: {v['detail']}" for v in qa["violations"]
        )
        raise RuntimeError(
            f"Draw.io QA ({scope}) failed ({qa['violation_count']} violation(s)):\n{msg}"
        )
    manifest_path: Path | None = None
    pngs_exported = 0
    if cli:
        exp = export_drawio_to_pngs(drawio_path, preview_dir, cli_path=cli)
        if exp.get("exported"):
            manifest_path = Path(exp["manifest_path"])
            pngs_exported = len(exp["manifest"])
    return summary, manifest_path, pngs_exported


def _compile_and_qa_docx(
    *,
    input_json: Path,
    master_path: Path,
    protos_path: Path,
    style_map_path: Path,
    output_docx: Path,
    doc_type: str,
    manifest_path: Path | None,
    check_style_fidelity: bool,
) -> dict[str, Any]:
    summary = compile_krisa_docx(
        input_json=input_json,
        master_docx=master_path,
        prototypes_docx=protos_path,
        style_map_json=style_map_path,
        output_docx=output_docx,
        doc_type=doc_type,
        diagram_manifest_json=manifest_path,
    )
    qa = lint_docx(output_docx, check_style_fidelity=check_style_fidelity)
    if not qa["passed"]:
        msg = "\n".join(
            f"  - [{v['gate']}] {v['location']}: {v['detail']}" for v in qa["violations"]
        )
        raise RuntimeError(
            f"DOCX QA ({output_docx.name}) failed ({qa['violation_count']} violation(s)):\n{msg}"
        )
    return summary


def run_krisa_pipeline(
    *,
    input_json: Path,
    doc_type: str = "package",
    out_dir: Path,
    template_docx: Path | None = None,
    prototypes_docx: Path | None = None,
    sds_prefix: str | None = None,
    brs_prefix: str | None = None,
    srs_prefix: str | None = None,
    jilid: str | None = None,
    date_str: str | None = None,
    version_override: str | None = None,
    allow_missing_images: bool = True,
) -> dict[str, Any]:
    """Execute the full validated KRISA pipeline end-to-end."""
    if doc_type not in RUNNER_DOC_TYPES:
        raise ValueError(f"Invalid doc_type '{doc_type}'. Choose from {RUNNER_DOC_TYPES}.")

    input_json = _resolve_input_path(str(input_json))
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    data = json.loads(input_json.read_text(encoding="utf-8"))

    # 1. Auto-build default sample templates if missing
    sample_master = DEFAULT_SAMPLE_DIR / "sample_master.docx"
    sample_protos = DEFAULT_SAMPLE_DIR / "sample_prototypes.docx"
    sample_smap = DEFAULT_SAMPLE_DIR / "sample_style_map.json"
    if not (sample_master.is_file() and sample_protos.is_file() and sample_smap.is_file()):
        build_all_samples(DEFAULT_SAMPLE_DIR)

    master_path = Path(template_docx) if template_docx else sample_master
    protos_path = Path(prototypes_docx) if prototypes_docx else sample_protos
    check_style_fidelity = template_docx is None

    if template_docx:
        insp = inspect_docx_styles(master_path)
        smap_data = build_suggested_style_map(insp)
        style_map_path = out_dir / "_previews" / "custom_style_map.json"
        style_map_path.parent.mkdir(parents=True, exist_ok=True)
        style_map_path.write_text(
            json.dumps(smap_data, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
        )
    else:
        style_map_path = sample_smap

    # 2. Validate JSON (schema, canonical ID/actor/DB lock, DBP Bahasa Melayu)
    val_report = validate_json_file(input_json, allow_missing_images=allow_missing_images)
    if not val_report["valid"]:
        msg = "\n".join(f"  - {e}" for e in val_report["errors"])
        raise RuntimeError(f"JSON validation failed ({len(val_report['errors'])} error(s)):\n{msg}")

    naming = _resolve_naming(
        data,
        sds_prefix=sds_prefix,
        brs_prefix=brs_prefix,
        srs_prefix=srs_prefix,
        jilid=jilid,
        date_str=date_str,
        version_override=version_override,
    )

    cli = detect_drawio_cli()
    if not cli:
        print(
            "[INFO] Draw.io Desktop CLI not detected — skipping PNG export gracefully. "
            "Your editable .drawio files are still generated and QA-verified."
        )

    previews_root = out_dir / "_previews"
    brs_dir = out_dir / "BRS"
    srs_dir = out_dir / "SRS"
    sds_dir = out_dir / "SDS"

    docx_files: list[str] = []
    drawio_files: list[str] = []
    total_tables = 0
    total_figures = 0
    total_pngs = 0
    total_pages = 0

    # --- BRS Deliverable ---
    if doc_type in ("package", "brs") and "brs_activity" in data:
        brs_drawio = brs_dir / f"{naming['mxx']} - {naming['module_name']} V{naming['version']} {naming['yyyymmdd']}.drawio"
        brs_dsum, brs_manifest, brs_pngs = _generate_and_qa_drawio(
            input_json=input_json,
            drawio_path=brs_drawio,
            scope="brs",
            preview_dir=previews_root / "brs",
            cli=cli,
        )
        drawio_files.append(str(brs_drawio))
        total_pages += brs_dsum["page_count"]
        total_pngs += brs_pngs

        brs_docx = brs_dir / (
            f"{naming['brs_prefix']}_BRS_JILID {naming['jilid']}_v{naming['version']}_"
            f"MODUL {naming['m_num']}_{naming['yymmdd']}.docx"
        )
        csum = _compile_and_qa_docx(
            input_json=input_json,
            master_path=master_path,
            protos_path=protos_path,
            style_map_path=style_map_path,
            output_docx=brs_docx,
            doc_type="brs",
            manifest_path=brs_manifest,
            check_style_fidelity=check_style_fidelity,
        )
        docx_files.append(str(brs_docx))
        total_tables += csum["tables_emitted"]
        total_figures += csum["figures_emitted"]

    # --- SRS Deliverable (strictly separate SRS/ folder) ---
    if doc_type in ("package", "srs") and any(
        k in data for k in ("srs_module", "sds_actor_mapping", "sds_usecase", "sds_erd")
    ):
        srs_drawio = srs_dir / f"{naming['yyyymmdd']}_SRS_{naming['mxx']}_v{naming['version']}.drawio"
        srs_dsum, srs_manifest, srs_pngs = _generate_and_qa_drawio(
            input_json=input_json,
            drawio_path=srs_drawio,
            scope="srs",
            preview_dir=previews_root / "srs",
            cli=cli,
        )
        drawio_files.append(str(srs_drawio))
        total_pages += srs_dsum["page_count"]
        total_pngs += srs_pngs

        srs_docx = srs_dir / f"{naming['srs_prefix']}_SRS_{naming['mxx']}_v{naming['version']}.docx"
        csum = _compile_and_qa_docx(
            input_json=input_json,
            master_path=master_path,
            protos_path=protos_path,
            style_map_path=style_map_path,
            output_docx=srs_docx,
            doc_type="srs",
            manifest_path=srs_manifest,
            check_style_fidelity=check_style_fidelity,
        )
        docx_files.append(str(srs_docx))
        total_tables += csum["tables_emitted"]
        total_figures += csum["figures_emitted"]

    # --- SDS Deliverables (01–04 + scoped SDS .drawio) ---
    if doc_type in ("package", "sds"):
        sds_drawio = sds_dir / f"{naming['yyyymmdd']}_DFD_{naming['mxx']}_v{naming['version']}.drawio"
        sds_dsum, sds_manifest, sds_pngs = _generate_and_qa_drawio(
            input_json=input_json,
            drawio_path=sds_drawio,
            scope="sds",
            preview_dir=previews_root / "sds",
            cli=cli,
        )
        drawio_files.append(str(sds_drawio))
        total_pages += sds_dsum["page_count"]
        total_pngs += sds_pngs

        sds_plan = [
            (
                "cover_page",
                sds_dir / f"01 {naming['yyyymmdd']}_CoverPage_{naming['mxx']}.docx",
                None,
            ),
            (
                "sds_sf_dfd_erd",
                sds_dir / f"02 {naming['yyyymmdd']}_{naming['sds_prefix']}_SDS_{naming['mxx']}_SF_DFD_ERD_v{naming['version']}.docx",
                sds_manifest,
            ),
            (
                "sds_ui",
                sds_dir / f"03 {naming['yyyymmdd']}_{naming['sds_prefix']}_SDS_{naming['mxx']}_UI_Pemetaan_v{naming['version']}.docx",
                sds_manifest,
            ),
            (
                "sds_senario",
                sds_dir / f"04 {naming['yyyymmdd']}_{naming['sds_prefix']}_SDS_{naming['mxx']}_Senario_v{naming['version']}.docx",
                sds_manifest,
            ),
        ]
        for sub_type, target_docx, m_path in sds_plan:
            csum = _compile_and_qa_docx(
                input_json=input_json,
                master_path=master_path,
                protos_path=protos_path,
                style_map_path=style_map_path,
                output_docx=target_docx,
                doc_type=sub_type,
                manifest_path=m_path,
                check_style_fidelity=check_style_fidelity,
            )
            docx_files.append(str(target_docx))
            total_tables += csum["tables_emitted"]
            total_figures += csum["figures_emitted"]

    # --- Single-file individual modes (or deprecated legacy `full`) ---
    if doc_type in ("cover_page", "sds_sf_dfd_erd", "sds_ui", "sds_senario", "full"):
        if doc_type == "full":
            print(
                "[WARN] '--doc-type full' is deprecated. Official KRISA deliverables keep BRS and SDS separate; "
                "use '--doc-type package' (default) instead."
            )
        scope = "all" if doc_type == "full" else "sds"
        stem = input_json.stem
        drawio_path = out_dir / f"{stem}_diagrams.drawio"
        dsum, manifest_path, pngs = _generate_and_qa_drawio(
            input_json=input_json,
            drawio_path=drawio_path,
            scope=scope,
            preview_dir=previews_root / scope,
            cli=cli,
        )
        drawio_files.append(str(drawio_path))
        total_pages += dsum["page_count"]
        total_pngs += pngs

        docx_path = out_dir / f"{stem}_{doc_type}.docx"
        csum = _compile_and_qa_docx(
            input_json=input_json,
            master_path=master_path,
            protos_path=protos_path,
            style_map_path=style_map_path,
            output_docx=docx_path,
            doc_type=doc_type,
            manifest_path=manifest_path,
            check_style_fidelity=check_style_fidelity,
        )
        docx_files.append(str(docx_path))
        total_tables += csum["tables_emitted"]
        total_figures += csum["figures_emitted"]

    return {
        "input_json": str(input_json),
        "doc_type": doc_type,
        "naming": naming,
        "output_docx": docx_files[0] if len(docx_files) == 1 else docx_files,
        "output_drawio": drawio_files[0] if len(drawio_files) == 1 else drawio_files,
        "docx_files": docx_files,
        "drawio_files": drawio_files,
        "diagram_pages": total_pages,
        "pngs_exported": total_pngs,
        "tables_emitted": total_tables,
        "figures_emitted": total_figures,
        "qa_drawio_violations": 0,
        "qa_docx_violations": 0,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Single-command KRISA deliverable package runner (default: separate BRS/ and SDS/ folders)."
    )
    parser.add_argument("input_json", help="Path to KRISA module JSON (e.g. examples/sample_module.json).")
    parser.add_argument(
        "--doc-type",
        choices=RUNNER_DOC_TYPES,
        default="package",
        help="Deliverable mode: package (default: BRS + SRS + SDS 01-04), brs, srs, sds, cover_page, sds_sf_dfd_erd, sds_ui, sds_senario, or legacy full.",
    )
    parser.add_argument(
        "--out-dir",
        default="workspace/out",
        help="Output directory for BRS/, SRS/, and SDS/ deliverables.",
    )
    parser.add_argument("--template", help="Optional custom agency master .docx template.")
    parser.add_argument("--prototypes", help="Optional custom agency prototypes .docx file.")
    parser.add_argument("--sds-prefix", help="Override doc_naming.sds_prefix (e.g. AGENSI_SISTEM_K_A).")
    parser.add_argument("--brs-prefix", help="Override doc_naming.brs_prefix (defaults to sds_prefix).")
    parser.add_argument("--srs-prefix", help="Override doc_naming.srs_prefix (defaults to sds_prefix).")
    parser.add_argument("--jilid", help="Override doc_naming.jilid (default: 1).")
    parser.add_argument("--date", help="Override doc_naming.date (YYYY-MM-DD).")
    parser.add_argument("--version", help="Override doc_naming.version (e.g. 1.0).")
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON summary.")
    args = parser.parse_args(argv)

    try:
        summary = run_krisa_pipeline(
            input_json=Path(args.input_json),
            doc_type=args.doc_type,
            out_dir=Path(args.out_dir),
            template_docx=Path(args.template) if args.template else None,
            prototypes_docx=Path(args.prototypes) if args.prototypes else None,
            sds_prefix=args.sds_prefix,
            brs_prefix=args.brs_prefix,
            srs_prefix=args.srs_prefix,
            jilid=args.jilid,
            date_str=args.date,
            version_override=args.version,
        )
    except Exception as exc:  # noqa: BLE001
        print(f"[FAIL] {exc}", file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(summary, indent=2, ensure_ascii=False))
    else:
        print(f"[PASS] KRISA pipeline ({summary['doc_type']}) completed with 0 violations:")
        print("  Word Documents (.docx):")
        for f in summary["docx_files"]:
            print(f"    - {f}")
        print("  Draw.io Diagrams (.drawio):")
        for f in summary["drawio_files"]:
            print(f"    - {f}")
        print(
            f"  Totals: Tables={summary['tables_emitted']} | Figures={summary['figures_emitted']} "
            f"| Pages={summary['diagram_pages']} | Exported PNGs={summary['pngs_exported']}"
        )
        print("  Next step in Word: Press Ctrl+A then F9 to populate Kandungan, Senarai Rajah & Senarai Jadual.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
