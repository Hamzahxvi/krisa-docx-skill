#!/usr/bin/env python3
"""Single-command KRISA pipeline runner for Business Analysts, System Analysts, and AI agents.

Runs the full deterministic workflow in order:
  1. Auto-build synthetic sample templates if missing
  2. Validate JSON (schema, canonical ID/actor/DB column lock, DBP Bahasa Melayu)
  3. Generate multi-page .drawio diagrams + hard structural & geometric QA
  4. Export PNGs via Draw.io Desktop CLI (gracefully skipped if CLI is not installed)
  5. Compile KRISA .docx (embedding PNGs when available) + hard OOXML QA gate
"""

from __future__ import annotations

import argparse
import json
import sys
from pathlib import Path
from typing import Any

REPO_ROOT = Path(__file__).resolve().parent.parent
SKILL_DIR = REPO_ROOT / "skills" / "krisa-docx"
SKILL_SCRIPTS = SKILL_DIR / "scripts"

if str(SKILL_SCRIPTS) not in sys.path:
    sys.path.insert(0, str(SKILL_SCRIPTS))

from build_sample_templates import DEFAULT_SAMPLE_DIR, build_all_samples  # noqa: E402
from compile_docx import DOC_TYPES, compile_krisa_docx  # noqa: E402
from export_drawio import detect_drawio_cli, export_drawio_to_pngs  # noqa: E402
from generate_drawio import generate_drawio_from_json  # noqa: E402
from inspect_styles import build_suggested_style_map, inspect_docx_styles  # noqa: E402
from qa_docx import lint_docx  # noqa: E402
from qa_drawio import lint_drawio  # noqa: E402
from validate_json import validate_json_file  # noqa: E402


def _resolve_input_path(raw: str) -> Path:
    p = Path(raw)
    if p.is_file():
        return p
    alt = SKILL_DIR / raw
    if alt.is_file():
        return alt
    raise FileNotFoundError(f"Module JSON not found: {raw} (also checked {alt})")


def run_krisa_pipeline(
    *,
    input_json: Path,
    doc_type: str = "full",
    out_dir: Path,
    template_docx: Path | None = None,
    prototypes_docx: Path | None = None,
    allow_missing_images: bool = True,
) -> dict[str, Any]:
    """Execute the full validated KRISA .drawio + .docx pipeline end-to-end."""
    input_json = _resolve_input_path(str(input_json))
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)

    # 1. Auto-build default sample templates if missing
    sample_master = DEFAULT_SAMPLE_DIR / "sample_master.docx"
    sample_protos = DEFAULT_SAMPLE_DIR / "sample_prototypes.docx"
    sample_smap = DEFAULT_SAMPLE_DIR / "sample_style_map.json"
    if not (sample_master.is_file() and sample_protos.is_file() and sample_smap.is_file()):
        build_all_samples(DEFAULT_SAMPLE_DIR)

    master_path = Path(template_docx) if template_docx else sample_master
    protos_path = Path(prototypes_docx) if prototypes_docx else sample_protos

    if template_docx:
        insp = inspect_docx_styles(master_path)
        smap_data = build_suggested_style_map(insp)
        style_map_path = out_dir / "custom_style_map.json"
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

    # 3. Generate .drawio + hard structural & geometric QA
    stem = input_json.stem
    drawio_path = out_dir / f"{stem}_diagrams.drawio"
    drawio_summary = generate_drawio_from_json(input_json, drawio_path)
    drawio_qa = lint_drawio(drawio_path, input_json)
    if not drawio_qa["passed"]:
        msg = "\n".join(
            f"  - [{v['gate']}] {v['location']}: {v['detail']}" for v in drawio_qa["violations"]
        )
        raise RuntimeError(
            f"Draw.io QA failed ({drawio_qa['violation_count']} violation(s)):\n{msg}"
        )

    # 4. Export PNGs only if Draw.io Desktop CLI is available (graceful skip otherwise)
    manifest_path: Path | None = None
    pngs_exported = 0
    cli = detect_drawio_cli()
    if cli:
        png_dir = out_dir / "diagrams_png"
        exp = export_drawio_to_pngs(drawio_path, png_dir, cli_path=cli)
        if exp.get("exported"):
            manifest_path = Path(exp["manifest_path"])
            pngs_exported = len(exp["manifest"])
    else:
        print(
            "[INFO] Draw.io Desktop CLI not detected — skipping PNG export gracefully. "
            "Your editable .drawio file is still generated and QA-verified."
        )

    # 5. Compile .docx (embedding PNGs when available) + hard OOXML QA gate
    docx_path = out_dir / f"{stem}_{doc_type}.docx"
    compile_summary = compile_krisa_docx(
        input_json=input_json,
        master_docx=master_path,
        prototypes_docx=protos_path,
        style_map_json=style_map_path,
        output_docx=docx_path,
        doc_type=doc_type,
        diagram_manifest_json=manifest_path,
    )
    docx_qa = lint_docx(docx_path, check_style_fidelity=(template_docx is None))
    if not docx_qa["passed"]:
        msg = "\n".join(
            f"  - [{v['gate']}] {v['location']}: {v['detail']}" for v in docx_qa["violations"]
        )
        raise RuntimeError(
            f"DOCX QA failed ({docx_qa['violation_count']} violation(s)):\n{msg}"
        )

    return {
        "input_json": str(input_json),
        "doc_type": doc_type,
        "output_docx": str(docx_path),
        "output_drawio": str(drawio_path),
        "diagram_pages": drawio_summary["page_count"],
        "pngs_exported": pngs_exported,
        "tables_emitted": compile_summary["tables_emitted"],
        "figures_emitted": compile_summary["figures_emitted"],
        "qa_drawio_violations": drawio_qa["violation_count"],
        "qa_docx_violations": docx_qa["violation_count"],
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Single-command KRISA pipeline: validate -> draw.io -> QA -> PNG export -> compile .docx -> QA."
    )
    parser.add_argument("input_json", help="Path to KRISA module JSON (e.g. examples/sample_module.json).")
    parser.add_argument(
        "--doc-type",
        choices=DOC_TYPES,
        default="full",
        help="KRISA deliverable mode (default: full).",
    )
    parser.add_argument(
        "--out-dir",
        default="workspace/out",
        help="Output directory for generated .docx, .drawio, and optional PNGs.",
    )
    parser.add_argument(
        "--template",
        help="Optional custom agency master .docx template.",
    )
    parser.add_argument(
        "--prototypes",
        help="Optional custom agency prototypes .docx file.",
    )
    parser.add_argument("--json", action="store_true", help="Emit machine-readable JSON summary.")
    args = parser.parse_args(argv)

    try:
        summary = run_krisa_pipeline(
            input_json=Path(args.input_json),
            doc_type=args.doc_type,
            out_dir=Path(args.out_dir),
            template_docx=Path(args.template) if args.template else None,
            prototypes_docx=Path(args.prototypes) if args.prototypes else None,
        )
    except Exception as exc:  # noqa: BLE001
        print(f"[FAIL] {exc}", file=sys.stderr)
        return 1

    if args.json:
        print(json.dumps(summary, indent=2, ensure_ascii=False))
    else:
        print("[PASS] KRISA pipeline completed with 0 violations:")
        print(f"  - Word Document (.docx): {summary['output_docx']}")
        print(f"  - Draw.io File (.drawio): {summary['output_drawio']} ({summary['diagram_pages']} pages)")
        print(
            f"  - Tables: {summary['tables_emitted']} | Figures: {summary['figures_emitted']} "
            f"| Exported PNGs: {summary['pngs_exported']}"
        )
        print("  - Next step in Word: Press Ctrl+A then F9 to populate Kandungan, Senarai Rajah & Senarai Jadual.")
    return 0


if __name__ == "__main__":
    sys.exit(main())
