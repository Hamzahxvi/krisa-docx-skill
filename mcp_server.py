#!/usr/bin/env python3
"""Optional thin FastMCP / MCPServer wrapper exposing all KRISA .docx and draw.io pipeline scripts."""

from __future__ import annotations

import json
import sys
from pathlib import Path
from typing import Any

try:
    from mcp.server.mcpserver import MCPServer as FastMCP
except ImportError:
    from mcp.server.fastmcp import FastMCP  # type: ignore[no-redef]

SCRIPTS_DIR = Path(__file__).resolve().parent / "skills" / "krisa-docx" / "scripts"
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from compile_docx import compile_krisa_docx  # noqa: E402
from export_drawio import export_drawio_to_pngs  # noqa: E402
from generate_drawio import generate_drawio_from_json  # noqa: E402
from inspect_styles import build_suggested_style_map, inspect_docx_styles  # noqa: E402
from qa_bm_dbp import lint_bm_dbp_file  # noqa: E402
from qa_docx import lint_docx  # noqa: E402
from qa_drawio import lint_drawio  # noqa: E402
from validate_json import validate_json_file  # noqa: E402

mcp = FastMCP("krisa-docx")


@mcp.tool()
def inspect_styles(docx_path: str, write_map_path: str | None = None) -> dict[str, Any]:
    """Extract paragraph/table styles (ui_name -> w:styleId) and flag direct-formatting bloat."""
    inspection = inspect_docx_styles(Path(docx_path))
    style_map = build_suggested_style_map(inspection)
    if write_map_path:
        out = Path(write_map_path)
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(style_map, indent=2, ensure_ascii=False) + "\n", encoding="utf-8")
    return {"inspection": inspection, "suggested_style_map": style_map}


@mcp.tool()
def validate_json(
    input_path: str,
    section: str | None = None,
    allow_missing_images: bool = False,
    prefix_overrides: dict[str, str] | None = None,
) -> dict[str, Any]:
    """Validate KRISA JSON against schemas, ID regexes, ERD prefixes, CRUD enums, and traceability."""
    return validate_json_file(
        Path(input_path),
        section=section,
        allow_missing_images=allow_missing_images,
        prefix_overrides=prefix_overrides,
    )


@mcp.tool()
def generate_drawio(input_json: str, output_drawio: str, scope: str = "all") -> dict[str, Any]:
    """Generate deterministic multi-page KRISA .drawio XML (scope: brs, srs, sds, or all)."""
    return generate_drawio_from_json(Path(input_json), Path(output_drawio), scope=scope)


@mcp.tool()
def export_drawio(
    drawio_path: str,
    out_dir: str,
    cli_path: str | None = None,
    scale: int = 2,
    border: int = 10,
) -> dict[str, Any]:
    """Export every page of a KRISA .drawio file to PNGs and diagram_manifest.json."""
    return export_drawio_to_pngs(
        Path(drawio_path),
        Path(out_dir),
        cli_path=cli_path,
        scale=scale,
        border=border,
    )


@mcp.tool()
def qa_drawio(
    drawio_path: str, source_json_path: str | None = None, scope: str = "all"
) -> dict[str, Any]:
    """Run hard structural & geometric QA gates on a KRISA .drawio file (scope: brs, srs, sds, or all)."""
    return lint_drawio(
        Path(drawio_path),
        Path(source_json_path) if source_json_path else None,
        scope=scope,
    )


@mcp.tool()
def compile_docx(
    input_json: str,
    master_docx: str,
    prototypes_docx: str,
    style_map_json: str,
    output_docx: str,
    doc_type: str = "srs",
    diagram_manifest_json: str | None = None,
) -> dict[str, Any]:
    """Compile validated KRISA JSON into .docx (doc_type: brs, srs, cover_page, sds_sf_dfd_erd, sds_ui, sds_senario, full)."""
    return compile_krisa_docx(
        input_json=Path(input_json),
        master_docx=Path(master_docx),
        prototypes_docx=Path(prototypes_docx),
        style_map_json=Path(style_map_json),
        output_docx=Path(output_docx),
        doc_type=doc_type,
        diagram_manifest_json=Path(diagram_manifest_json) if diagram_manifest_json else None,
    )


@mcp.tool()
def qa_bm_dbp(input_path: str) -> dict[str, Any]:
    """Lint KRISA JSON for Bahasa Melayu DBP spelling, broken di- passives, and foreign UI terms."""
    return lint_bm_dbp_file(Path(input_path))


@mcp.tool()
def qa_docx(docx_path: str) -> dict[str, Any]:
    """Run hard post-build XML QA gates (Zero Normal, Placeholder, Table Grid, SEQ Captions)."""
    return lint_docx(Path(docx_path))


if __name__ == "__main__":
    mcp.run()
