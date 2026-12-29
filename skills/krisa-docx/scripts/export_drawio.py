#!/usr/bin/env python3
"""Export every <diagram> page of a KRISA .drawio file to crisp PNGs via Draw.io Desktop CLI
and emit diagram_manifest.json mapping each KRISA ID to its PNG path.
"""

from __future__ import annotations

import argparse
import json
import os
import shutil
import subprocess
import sys
from pathlib import Path
from typing import Any

from lxml import etree


def detect_drawio_cli() -> str | None:
    """Auto-detect Draw.io Desktop CLI on Windows, macOS, or Linux."""
    for name in ("draw.io", "drawio", "draw.io.exe"):
        found = shutil.which(name)
        if found:
            return found

    candidates = [
        Path(r"C:\Program Files\draw.io\draw.io.exe"),
        Path(r"C:\Program Files (x86)\draw.io\draw.io.exe"),
        Path(os.environ.get("LOCALAPPDATA", "")) / "Programs" / "draw.io" / "draw.io.exe",
        Path("/Applications/draw.io.app/Contents/MacOS/draw.io"),
        Path("/usr/bin/drawio"),
        Path("/snap/bin/drawio"),
    ]
    for cand in candidates:
        if cand.is_file():
            return str(cand)
    return None


def export_drawio_to_pngs(
    drawio_path: Path,
    out_dir: Path,
    *,
    cli_path: str | None = None,
    scale: int = 2,
    border: int = 4,
) -> dict[str, Any]:
    """Export all <diagram> pages to PNG and write diagram_manifest.json."""
    drawio_path = Path(drawio_path)
    out_dir = Path(out_dir)
    if not drawio_path.is_file():
        raise FileNotFoundError(f"Draw.io file not found: {drawio_path}")

    cli = cli_path or detect_drawio_cli()
    if not cli:
        return {
            "exported": False,
            "error": (
                "Draw.io Desktop CLI not found. Install draw.io Desktop "
                "(Windows: `winget install JGraph.Draw`, macOS: `brew install --cask drawio`, "
                "Linux: https://github.com/jgraph/drawio-desktop/releases) and ensure it is on PATH."
            ),
            "manifest": {},
        }

    root = etree.parse(str(drawio_path)).getroot()
    diagrams = root.findall("diagram")
    out_dir.mkdir(parents=True, exist_ok=True)
    manifest: dict[str, dict[str, Any]] = {}

    one_based = True
    for idx, diag in enumerate(diagrams):
        diag_id = diag.get("id") or f"page_{idx}"
        safe_name = "".join(c if c.isalnum() or c in ("-", "_") else "_" for c in diag_id)
        png_path = out_dir / f"{safe_name}.png"
        page_arg = str(idx + 1) if one_based else str(idx)
        cmd = [
            cli,
            "-x",
            "-f",
            "png",
            "-p",
            page_arg,
            "--scale",
            str(scale),
            "--border",
            str(border),
            "--crop",
            "-o",
            str(png_path),
            str(drawio_path),
        ]
        proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
        if (proc.returncode != 0 or not png_path.is_file()) and "--crop" in cmd:
            cmd = [c for c in cmd if c != "--crop"]
            proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
        if (proc.returncode != 0 or not png_path.is_file()) and idx == 0 and one_based:
            # Fallback for older draw.io Desktop (< v27.0.2) which used 0-based page indices
            one_based = False
            cmd[5] = "0"
            proc = subprocess.run(cmd, capture_output=True, text=True, check=False)
        if proc.returncode != 0 or not png_path.is_file():
            raise RuntimeError(
                f"draw.io CLI export failed for page {page_arg} ({diag_id}): "
                f"rc={proc.returncode}, stderr={proc.stderr.strip()}"
            )
        manifest[diag_id] = {
            "path": str(png_path.resolve()),
            "export_scale": scale,
        }

    manifest_path = out_dir / "diagram_manifest.json"
    manifest_path.write_text(
        json.dumps(manifest, indent=2, ensure_ascii=False) + "\n", encoding="utf-8"
    )
    return {
        "exported": True,
        "cli": cli,
        "export_scale": scale,
        "manifest_path": str(manifest_path),
        "manifest": manifest,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Export all pages of a KRISA .drawio file to PNGs and diagram_manifest.json."
    )
    parser.add_argument("--input", required=True, help="Path to .drawio XML file.")
    parser.add_argument("--out-dir", required=True, help="Directory for exported PNGs and manifest.")
    parser.add_argument("--cli", help="Optional explicit path to draw.io CLI executable.")
    parser.add_argument("--scale", type=int, default=2, help="Export scale factor (default: 2).")
    parser.add_argument("--border", type=int, default=4, help="Export border in px (default: 4).")
    parser.add_argument("--json", action="store_true", help="Emit JSON result.")
    args = parser.parse_args(argv)

    result = export_drawio_to_pngs(
        Path(args.input),
        Path(args.out_dir),
        cli_path=args.cli,
        scale=args.scale,
        border=args.border,
    )

    if args.json:
        print(json.dumps(result, indent=2, ensure_ascii=False))
    elif result["exported"]:
        print(
            f"[OK] Exported {len(result['manifest'])} PNG(s) using {result['cli']}. "
            f"Manifest: {result['manifest_path']}"
        )
    else:
        print(f"[SKIP/MISSING_CLI] {result['error']}", file=sys.stderr)

    return 0 if result["exported"] else 2


if __name__ == "__main__":
    sys.exit(main())
