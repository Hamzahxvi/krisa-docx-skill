#!/usr/bin/env python3
"""Inspect Word styles (ui_name -> w:styleId) and detect direct-formatting bloat."""

from __future__ import annotations

import argparse
import json
import sys
import zipfile
from pathlib import Path
from typing import Any

from lxml import etree

W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = f"{{{W_NS}}}"


def _attr(elem: etree._Element, name: str) -> str | None:
    return elem.get(f"{W}{name}")


def inspect_docx_styles(docx_path: Path) -> dict[str, Any]:
    """Parse word/styles.xml and word/document.xml from a .docx archive."""
    docx_path = Path(docx_path)
    if not docx_path.is_file():
        raise FileNotFoundError(f"DOCX file not found: {docx_path}")

    with zipfile.ZipFile(docx_path, "r") as zf:
        if "word/styles.xml" not in zf.namelist():
            raise ValueError(f"Missing word/styles.xml in {docx_path}")
        styles_root = etree.fromstring(zf.read("word/styles.xml"))
        doc_root = (
            etree.fromstring(zf.read("word/document.xml"))
            if "word/document.xml" in zf.namelist()
            else None
        )

    paragraph_styles: list[dict[str, str]] = []
    table_styles: list[dict[str, str]] = []

    for style_el in styles_root.findall(f"{W}style"):
        stype = _attr(style_el, "type") or ""
        style_id = _attr(style_el, "styleId") or ""
        name_el = style_el.find(f"{W}name")
        ui_name = _attr(name_el, "val") if name_el is not None else style_id
        entry = {"ui_name": ui_name or style_id, "style_id": style_id, "type": stype}
        if stype == "paragraph":
            paragraph_styles.append(entry)
        elif stype == "table":
            table_styles.append(entry)

    direct_formatting_warnings: list[dict[str, Any]] = []
    if doc_root is not None:
        for idx, p in enumerate(doc_root.iter(f"{W}p")):
            text = "".join(t.text or "" for t in p.iter(f"{W}t")).strip()
            if not text:
                continue
            reasons: list[str] = []
            ppr = p.find(f"{W}pPr")
            if ppr is not None and ppr.find(f"{W}spacing") is not None:
                reasons.append("inline w:spacing")
            for r in p.findall(f"{W}r"):
                rpr = r.find(f"{W}rPr")
                if rpr is None:
                    continue
                if rpr.find(f"{W}rFonts") is not None:
                    reasons.append("inline w:rFonts")
                if rpr.find(f"{W}sz") is not None or rpr.find(f"{W}szCs") is not None:
                    reasons.append("inline w:sz")
                if rpr.find(f"{W}color") is not None:
                    reasons.append("inline w:color")
            if reasons:
                unique_reasons = sorted(set(reasons))
                direct_formatting_warnings.append(
                    {
                        "paragraph_index": idx,
                        "snippet": text[:80],
                        "overrides": unique_reasons,
                    }
                )

    return {
        "source_docx": str(docx_path),
        "paragraph_styles": paragraph_styles,
        "table_styles": table_styles,
        "direct_formatting_count": len(direct_formatting_warnings),
        "direct_formatting_warnings": direct_formatting_warnings,
    }


def build_suggested_style_map(inspection: dict[str, Any]) -> dict[str, str]:
    """Heuristically map semantic KRISA roles to exact non-Normal w:styleId values."""
    p_styles = [
        s
        for s in inspection["paragraph_styles"]
        if s["style_id"].lower() != "normal"
    ]

    def find_match(candidates: list[str], fallback: str | None = None) -> str:
        # Exact match on style_id or ui_name (case-insensitive)
        for cand in candidates:
            cl = cand.lower()
            for s in p_styles:
                if s["style_id"].lower() == cl or s["ui_name"].lower() == cl:
                    return s["style_id"]
        # Substring match on ui_name or style_id
        for cand in candidates:
            cl = cand.lower()
            for s in p_styles:
                if cl in s["ui_name"].lower() or cl in s["style_id"].lower():
                    return s["style_id"]
        if fallback:
            return fallback
        if p_styles:
            return p_styles[0]["style_id"]
        raise ValueError("No non-Normal paragraph styles found in template.")

    h1 = find_match(["Heading 1", "Heading1", "Tajuk 1"])
    h1_center = find_match(
        ["Heading 1 Center", "Heading1Center", "Title", "Heading 1"], fallback=h1
    )
    h2 = find_match(["Heading 2", "Heading2", "Tajuk 2"], fallback=h1)
    h3 = find_match(["Heading 3", "Heading3", "Tajuk 3"], fallback=h2)
    body = find_match(
        ["Text 1", "Text1", "Body Text", "BodyText", "Teks 1", "List Paragraph"],
        fallback=h3,
    )
    table_text = find_match(
        ["Jadual List", "JadualList", "Table Text", "TableText", "Text 1"],
        fallback=body,
    )
    table_header = find_match(
        ["Jadual Header", "JadualHeader", "Table Header", "TableHeader", "Jadual List"],
        fallback=table_text,
    )
    caption_table = find_match(
        ["Caption", "Caption Jadual", "CaptionJadual", "Kapsyen"],
        fallback=table_text,
    )
    caption_figure = find_match(
        ["Caption Rajah", "CaptionRajah", "Caption", "Kapsyen"],
        fallback=caption_table,
    )

    return {
        "source_docx": Path(inspection["source_docx"]).name,
        "heading_1": h1,
        "heading_1_center": h1_center,
        "heading_2": h2,
        "heading_3": h3,
        "body_text": body,
        "table_text": table_text,
        "table_header": table_header,
        "caption_table": caption_table,
        "caption_figure": caption_figure,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Inspect Word styles (ui_name -> w:styleId) and flag direct-formatting bloat."
    )
    parser.add_argument("--docx", required=True, help="Path to target .docx template.")
    parser.add_argument(
        "--write-map",
        help="Optional output path to write suggested style_map.json.",
    )
    parser.add_argument(
        "--json",
        action="store_true",
        help="Emit machine-readable JSON to stdout.",
    )
    args = parser.parse_args(argv)

    result = inspect_docx_styles(Path(args.docx))
    style_map = build_suggested_style_map(result)

    if args.write_map:
        out_path = Path(args.write_map)
        out_path.parent.mkdir(parents=True, exist_ok=True)
        out_path.write_text(
            json.dumps(style_map, indent=2, ensure_ascii=False) + "\n",
            encoding="utf-8",
        )

    if args.json:
        payload = {"inspection": result, "suggested_style_map": style_map}
        print(json.dumps(payload, indent=2, ensure_ascii=False))
    else:
        print(f"Source DOCX: {result['source_docx']}")
        print("\nParagraph Styles (ui_name -> w:styleId):")
        for s in result["paragraph_styles"]:
            print(f"  - {s['ui_name']} -> {s['style_id']}")
        if result["table_styles"]:
            print("\nTable Styles (ui_name -> w:styleId):")
            for s in result["table_styles"]:
                print(f"  - {s['ui_name']} -> {s['style_id']}")
        if result["direct_formatting_count"] > 0:
            print(
                f"\n[WARN] Direct-formatting pollution detected on "
                f"{result['direct_formatting_count']} paragraph(s):"
            )
            for w in result["direct_formatting_warnings"][:15]:
                print(
                    f"  - p[{w['paragraph_index']}]: {', '.join(w['overrides'])} "
                    f"| \"{w['snippet']}\""
                )
        else:
            print("\n[OK] Zero direct-formatting overrides detected.")
        if args.write_map:
            print(f"\nWrote style_map.json to: {args.write_map}")

    return 0


if __name__ == "__main__":
    sys.exit(main())
