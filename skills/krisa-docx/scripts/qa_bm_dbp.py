#!/usr/bin/env python3
"""Bahasa Melayu Dewan Bahasa dan Pustaka (DBP) linter for KRISA JSON bundles.

Scans all Malay prose, captions, headings, and table cells (skipping SQL snake_case
table/column identifiers and KRISA codes) and flags:
  1. Non-DBP spelling (e.g. kemaskini -> kemas kini, emel -> e-mel, antaramuka -> antara muka)
  2. Broken 'di-' passive prefix (e.g. 'di simpan' -> 'disimpan')
  3. Indonesianisms & English UI control leakage (e.g. informasi, tombol, Dropdown, Textbox)
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

SKIP_KEYS = {
    "nama_jadual",
    "nama_medan_data",
    "nama",
    "format",
    "saiz",
    "tempat_perpuluhan",
    "atribut",
    "medan",
    "crud",
    "pilihan",
    "diagram_path",
    "screenshot_path",
    "source_docx",
    "tarikh",
    "tarikh_dokumen",
    "version",
    "versi",
    "no_versi",
    "module_code",
    "module_id",
    "sds_prefix",
    "brs_prefix",
    "jilid",
    "date",
    "type",
}

SNAKE_CASE_TOKEN_RE = re.compile(r"\b[a-z][a-z0-9]*(?:_[a-z0-9]+)+\b")
KRISA_ID_RE = re.compile(r"\b(?:BF|PFD|SF|DFD|DS|UI|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*\b")

# 1. Non-DBP Spelling rules: (regex, suggested replacement)
NON_DBP_SPELLING: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"\bkemaskini\b", re.IGNORECASE), "kemas kini"),
    (re.compile(r"\bmengemaskini\b", re.IGNORECASE), "mengemas kini"),
    (re.compile(r"\bdikemaskini\b", re.IGNORECASE), "dikemas kini"),
    (re.compile(r"\b(?:emel|email)\b", re.IGNORECASE), "e-mel"),
    (re.compile(r"\bantaramuka\b", re.IGNORECASE), "antara muka"),
    (re.compile(r"\bpengkalan\s+data\b", re.IGNORECASE), "pangkalan data"),
    (re.compile(r"\bgambarajah\b", re.IGNORECASE), "gambar rajah"),
    (re.compile(r"\bmuatnaik\b", re.IGNORECASE), "muat naik"),
    (re.compile(r"\bmuatturun\b", re.IGNORECASE), "muat turun"),
    (re.compile(r"\blogmasuk\b", re.IGNORECASE), "log masuk"),
    (re.compile(r"\blogkeluar\b", re.IGNORECASE), "log keluar"),
]

# 2. Broken 'di-' passive prefix (must be joined without space)
BROKEN_DI_PASSIVE_RE = re.compile(
    r"\bdi\s+(simpan|papar|paparkan|lulus|luluskan|hantar|rekod|rekodkan|semak|"
    r"kemas\s+kini|jana|pilih|muat\s+naik|muat\s+turun|sah|sahkan|batal|batalkan|"
    r"padam|padamkan|hapus|hapuskan|cipta|daftar|daftarkan)\b",
    re.IGNORECASE,
)

# 3. Indonesianisms & English UI leakage: (regex, DBP Malay replacement)
INDONESIAN_AND_ENGLISH_UI: list[tuple[re.Pattern[str], str]] = [
    (re.compile(r"\binformasi\b", re.IGNORECASE), "maklumat"),
    (re.compile(r"\bakun\b", re.IGNORECASE), "akaun"),
    (re.compile(r"\bunggah\b", re.IGNORECASE), "muat naik"),
    (re.compile(r"\bunduh\b", re.IGNORECASE), "muat turun"),
    (re.compile(r"\btombol\b", re.IGNORECASE), "butang"),
    (re.compile(r"\btabel\b", re.IGNORECASE), "jadual"),
    (re.compile(r"\bformulir\b", re.IGNORECASE), "borang"),
    (re.compile(r"\bkata\s+sandi\b", re.IGNORECASE), "kata laluan"),
    (re.compile(r"\btanggal\b", re.IGNORECASE), "tarikh"),
    (re.compile(r"\bberhasil\b", re.IGNORECASE), "berjaya"),
    (re.compile(r"\bkesalahan\b", re.IGNORECASE), "ralat"),
    (re.compile(r"\bvalidasi\b", re.IGNORECASE), "pengesahan"),
    (re.compile(r"\bfitur\b", re.IGNORECASE), "ciri"),
    (re.compile(r"\btampilan\b", re.IGNORECASE), "paparan"),
    # English UI control leakage
    (re.compile(r"\bDropdown\b", re.IGNORECASE), "Senarai Pilihan"),
    (re.compile(r"\bDatepicker\b", re.IGNORECASE), "Kotak Tarikh"),
    (re.compile(r"\bTimepicker\b", re.IGNORECASE), "Kotak Masa"),
    (re.compile(r"\bTextbox\b", re.IGNORECASE), "Kotak Teks"),
    (re.compile(r"\bTextarea\b", re.IGNORECASE), "Ruang Teks"),
    (re.compile(r"\bButton\b", re.IGNORECASE), "Butang"),
    (re.compile(r"\bCheckbox\b", re.IGNORECASE), "Kotak Semak"),
    (re.compile(r"\bRadio\s+Button\b", re.IGNORECASE), "Butang Radio"),
    (re.compile(r"\bSubmit\b", re.IGNORECASE), "Hantar"),
]


def _clean_for_dbp_scan(text: str) -> str:
    """Strip SQL snake_case identifiers and KRISA codes before scanning prose."""
    cleaned = KRISA_ID_RE.sub(" ", text)
    cleaned = SNAKE_CASE_TOKEN_RE.sub(" ", cleaned)
    return cleaned


def _scan_text(text: str, path: str, violations: list[dict[str, str]]) -> None:
    cleaned = _clean_for_dbp_scan(text)
    if not cleaned.strip():
        return

    for rx, replacement in NON_DBP_SPELLING:
        for m in rx.finditer(cleaned):
            violations.append(
                {
                    "rule": "DBP_SPELLING",
                    "path": path,
                    "found": m.group(0),
                    "suggestion": replacement,
                    "detail": f"Non-DBP spelling '{m.group(0)}' -> use '{replacement}'.",
                }
            )

    for m in BROKEN_DI_PASSIVE_RE.finditer(cleaned):
        verb = re.sub(r"\s+", " ", m.group(1))
        joined = f"di{verb.replace(' ', ' ')}" if " " in verb else f"di{verb}"
        violations.append(
            {
                "rule": "DBP_BROKEN_DI_PASSIVE",
                "path": path,
                "found": m.group(0),
                "suggestion": joined,
                "detail": f"Broken 'di-' passive prefix '{m.group(0)}' -> join as '{joined}'.",
            }
        )

    for rx, replacement in INDONESIAN_AND_ENGLISH_UI:
        for m in rx.finditer(cleaned):
            violations.append(
                {
                    "rule": "DBP_TERM_LEAKAGE",
                    "path": path,
                    "found": m.group(0),
                    "suggestion": replacement,
                    "detail": f"Non-standard/foreign term '{m.group(0)}' -> use '{replacement}'.",
                }
            )


def _walk_json(obj: Any, path: str, violations: list[dict[str, str]]) -> None:
    if isinstance(obj, dict):
        for k, v in obj.items():
            if k in SKIP_KEYS:
                continue
            child_path = f"{path}.{k}" if path else k
            _walk_json(v, child_path, violations)
    elif isinstance(obj, list):
        for idx, item in enumerate(obj):
            _walk_json(item, f"{path}[{idx}]", violations)
    elif isinstance(obj, str):
        _scan_text(obj, path, violations)


def lint_bm_dbp_data(data: dict[str, Any]) -> dict[str, Any]:
    """Scan a KRISA JSON object for DBP Bahasa Melayu violations."""
    violations: list[dict[str, str]] = []
    _walk_json(data, "", violations)
    return {
        "passed": len(violations) == 0,
        "violation_count": len(violations),
        "violations": violations,
    }


def lint_bm_dbp_file(input_path: Path) -> dict[str, Any]:
    data = json.loads(Path(input_path).read_text(encoding="utf-8"))
    report = lint_bm_dbp_data(data)
    report["input"] = str(input_path)
    return report


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Bahasa Melayu DBP linter for KRISA JSON bundles."
    )
    parser.add_argument("--input", required=True, help="Path to KRISA module JSON.")
    parser.add_argument("--json", action="store_true", help="Emit JSON report.")
    args = parser.parse_args(argv)

    report = lint_bm_dbp_file(Path(args.input))
    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        if report["passed"]:
            print(f"[PASS] {args.input} passed all Bahasa Melayu DBP checks (violations=0).")
        else:
            print(
                f"[FAIL] {args.input} failed Bahasa Melayu DBP checks with "
                f"{report['violation_count']} violation(s):"
            )
            for v in report["violations"]:
                print(f"  - [{v['rule']}] {v['path']}: {v['detail']}")

    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
