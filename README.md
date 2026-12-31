# krisa-docx-skill

Generate publication-ready Malaysian public-sector **KRISA** (*Kejuruteraan Sistem Aplikasi Sektor Awam*) **BRS**, **SRS**, and **SDS** Microsoft Word (`.docx`) documents and editable **`draw.io`** diagrams from a single structured file — with zero formatting drift, zero table clipping, and built-in Bahasa Melayu (DBP) quality checks.

Works out of the box with **Antigravity**, **OpenAI Codex**, and **Claude Code**.

---

## Use With AI in 1 Prompt

Choose either **Quick Mode** (if you already have meeting notes / BRD / Excel specs) or the **Structured Fill-in-the-Blank Template**, then paste into **Antigravity**, **Codex**, or **Claude Code**:

### Option A — Quick Mode (Short Prompt)

```text
Use https://github.com/Hamzahxvi/krisa-docx-skill (install via `npx skills add Hamzahxvi/krisa-docx-skill` or follow AGENTS.md).
Convert my attached workshop notes / BRD / Excel specs into a validated KRISA module JSON following Bahasa Melayu DBP rules and canonical naming, then run:
  python scripts/run_krisa.py workspace/<module>.json --out-dir workspace/out
Keep BRS and SDS (01–04) strictly separate (never combined in one file), fix any validation, DBP, diagram, or QA errors until 0 violations, and deliver the final BRS/ and SDS/ folders.
```

### Option B — Structured Template (Fill-in-the-Blank)

```text
Use https://github.com/Hamzahxvi/krisa-docx-skill (follow AGENTS.md).
Draft a validated KRISA module JSON in Bahasa Melayu (DBP) from the details below and run `python scripts/run_krisa.py` until 0 QA violations:

- Agency / System Prefix: [e.g., AGENSI_SISTEM_K_A]
- Jilid & Version: [e.g., Jilid 1, v1.0]
- Module Name & Code: [e.g., M02: Pengurusan Tuntutan Perjalanan (TP)]
- Deliverable Type: [package (default: separate BRS + SDS 01–04) / brs / sds]
- Actors: [e.g., Pemohon, Pegawai Penyemak, Pelulus Kewangan]
- Core Processes:
  1. [e.g., Hantar permohonan tuntutan & muat naik resit]
  2. [e.g., Semak kelayakan & luluskan bayaran]
- Database Tables:
  - [e.g., tbl_tuntutan: id, no_rujukan, jumlah_tuntutan, status_tuntutan]
  - [e.g., tbl_lampiran: id, id_tuntutan, nama_fail]
```

> **Install as an Agent Skill:**
> ```bash
> npx skills add Hamzahxvi/krisa-docx-skill
> ```

---

## What This Tool Does

| Capability | What It Produces | How It Helps BAs & SAs |
| --- | --- | --- |
| **KRISA Word Compiler** | Individual or combined BRS & SDS `.docx` files (`Kawalan Dokumen`, `Rekod Pengemaskinian`, `Definisi Aktiviti`, `Pemadanan Aktor`, `DFD`, `ERD`, `UI Pemetaan`, `Senario Use Case`) | Eliminates manual copy-paste formatting and guarantees every deliverable matches official KRISA tables and headings. |
| **Smart Page Orientation & Table Fit** | A4 Portrait for front matter, BRS, and Actor Mapping; automatic Landscape for wide DFD, ERD, UI, and Use Case tables, centered with word-boundary header wrapping | Stops wide 12-column DFD and 7-column UI tables from clipping off the right margin or breaking words mid-letter. |
| **Auto-Updating Word Fields** | Native Word `Kandungan`, `Senarai Rajah`, `Senarai Jadual`, `SEQ` table/figure captions, and Roman (`i, ii, iii`) to Arabic (`1, 2, 3`) page numbering | Press `Ctrl+A` then `F9` once in Word and every table of contents, list, and caption number updates automatically. |
| **Single-Source Draw.io Diagrams** | Multi-page editable `.drawio` file (`BF-` Hierarki, `PFD-` Swimlanes, `SF-` Hierarki, `DFD-` Aras 0 & 1, `UC-` Use Case) plus optional crisp PNG embedding | Diagrams and Word tables are generated from the exact same JSON — no more mismatched diagram labels and tables. |
| **Overlap-Free Diagram Guard** | Automated geometric check blocking overlapping boxes, crossed arrows/labels, boundary leaks, and missing 2nd+ occurrence repeat markers | Guarantees clean, presentation-ready diagrams before you even open Draw.io. |
| **Consistency & Traceability Lock** | Automated cross-checks on every KRISA ID (`BF`, `PFD`, `SF`, `DFD`, `DS`, `UI`, `UC`), canonical actor names, and ERD tables/columns | Catches title drift, actor drift (e.g., `Pegawai Penyelaras` vs `Pegawai Penyelaras Bilik`), and phantom UI-to-DB fields early. |
| **Bahasa Melayu (DBP) Checker** | Automated DBP spelling, passive `di-` prefix, Indonesianism, and English UI control linter | Catches `kemaskini`, `emel`, `di simpan`, `informasi`, `tombol`, or `Dropdown` before formal review sign-off. |
| **Client Template Ready** | Pluggable `--template <agency.docx>` option that reads your agency's Word styles automatically | Reuse the exact same workflow across different ministries and agencies without rewriting code. |

---

## End-to-End Pipeline

```text
  [1. Workshop Notes]        [2. Validate & DBP Check]       [3. Draw.io + Overlap QA]       [4. Word .docx + QA Gate]
  BA / SA or AI drafts  ──▶  Schemas, Canonical IDs,    ──▶  BF/PFD/SF/DFD/UC .drawio   ──▶  Portrait/Landscape .docx
  module.json                Actors, ERD cols & DBP BM       (+ optional PNG export)         with 0 QA violations
```

### Deliverable Modes (`--doc-type`)

> **Official Separation Rule:** BRS, SRS, and SDS (split into `01`–`04`) are **never** combined into one `.docx` file by default — each deliverable is generated in its own `BRS/`, `SRS/`, and `SDS/` folder. *(Note: `DRCF_{MXX}.xls` is an external review tracker spreadsheet outside the Word compiler scope.)*

| `--doc-type` | Deliverable Scope | Page Layout |
| --- | --- | --- |
| `package` *(default)* | Outputs separate `BRS/` (1 `.docx` + BRS `.drawio`), `SRS/` (1 `.docx` + SRS `.drawio`), and `SDS/` (`01` CoverPage, `02` SF/DFD/ERD, `03` UI Pemetaan, `04` Senario + SDS `.drawio`) | Portrait / Portrait → Landscape per doc |
| `brs` | `BRS/` folder only (`BRS .docx` + `BF-`/`PFD-` `.drawio`) | A4 Portrait |
| `srs` | `SRS/` folder only (`{srs_prefix}_SRS_{MXX}_v{ver}.docx` + `SF-`/`UC-`/`ERD` `.drawio`) | Portrait → Landscape |
| `sds` | `SDS/` folder only (`01`–`04` `.docx` + `SF-`/`DFD-`/`UC-` `.drawio`) | Portrait → Landscape |
| `cover_page` / `sds_sf_dfd_erd` / `sds_ui` / `sds_senario` | Single standalone SDS `.docx` | Matches section layout |

#### Default `package` Output Folder Structure

```text
workspace/out/
├── BRS/
│   ├── AGENSI_SISTEM_K-A_BRS_JILID 1_v1.0_MODUL 1_261229.docx
│   └── M01 - Pengurusan Tempahan Bilik V1.0 20261229.drawio
├── SRS/
│   ├── AGENSI_SISTEM_K_A_SRS_M01_v1.0.docx
│   └── 20261229_SRS_M01_v1.0.drawio
└── SDS/
    ├── 01 20261229_CoverPage_M01.docx
    ├── 02 20261229_AGENSI_SISTEM_K_A_SDS_M01_SF_DFD_ERD_v1.0.docx
    ├── 03 20261229_AGENSI_SISTEM_K_A_SDS_M01_UI_Pemetaan_v1.0.docx
    ├── 04 20261229_AGENSI_SISTEM_K_A_SDS_M01_Senario_v1.0.docx
    └── 20261229_DFD_M01_v1.0.drawio
```

---

## 1-Command Quick Start & Reuse Guide

Requires **Python 3.10+**. Draw.io Desktop CLI is **optional** — if it is not installed (for example, in a cloud Codex sandbox), PNG export is skipped gracefully while your editable `.drawio` and `.docx` files are still generated and QA-verified.

```bash
# 1. Clone and install dependencies
git clone https://github.com/Hamzahxvi/krisa-docx-skill.git
cd krisa-docx-skill
pip install -r requirements.txt

# 2. Generate the full separate BRS/ + SDS/ (01–04) sample package in one command
python scripts/run_krisa.py examples/sample_module.json --out-dir workspace/out
```

### Updating Auto-Numbered Fields in Microsoft Word

1. Open the generated `.docx` in Microsoft Word.
2. Press **`Ctrl+A`** (Select All), then press **`F9`** (Update Fields) — or click **Yes** if Word prompts to update fields on open.
3. `Kandungan`, `Senarai Rajah`, `Senarai Jadual`, and all `Jadual` / `Rajah` numbers populate instantly.

### Reusing for a New Project or Agency Template

1. Copy `skills/krisa-docx/examples/sample_module.json` to `workspace/my_module.json` and update it with your module's content (or let your AI agent draft it).
2. Run with your desired deliverable mode (and optional agency template):
   ```bash
   python scripts/run_krisa.py workspace/my_module.json \
     --doc-type sds_sf_dfd_erd \
     --out-dir workspace/my_project_out \
     --template skills/krisa-docx/assets/private/agency_master.docx
   ```
3. Keep all real agency templates inside `skills/krisa-docx/assets/private/` — it is strictly git-ignored.

---

## Example Output

A complete, pre-generated synthetic deliverable package is tracked directly in [`examples/output/`](examples/output/) so you can inspect the exact Word formatting, page orientation breaks, and Draw.io diagrams immediately without running anything:

- **[`examples/output/BRS/`](examples/output/BRS/)** — `AGENSI_SISTEM_BRS_JILID 1_v1.0_MODUL 1_261229.docx` + `M01 - Pengurusan Tempahan Bilik V1.0 20261229.drawio`
- **[`examples/output/SRS/`](examples/output/SRS/)** — `AGENSI_SISTEM_SRS_M01_v1.0.docx` + `20261229_SRS_M01_v1.0.drawio`
- **[`examples/output/SDS/`](examples/output/SDS/)** — `01` CoverPage, `02` SF/DFD/ERD, `03` UI Pemetaan, `04` Senario `.docx` + `20261229_DFD_M01_v1.0.drawio`

All files in [`examples/output/`](examples/output/) are compiled directly from the 100% synthetic `M01: Pengurusan Tempahan Bilik` fixture ([`skills/krisa-docx/examples/sample_module.json`](skills/krisa-docx/examples/sample_module.json)) with zero real agency or client data.

---

## Privacy & Sample Data Notice

All sample files in this repository use 100% synthetic, non-confidential data for a fictional **`Sistem Tempahan Bilik`** module. No real ministry, agency, client, or project data is included anywhere in this repository.

---

## License

All Rights Reserved — Copyright (c) 2026 Hamzahxvi. Use, copying, modification, or distribution requires explicit prior written approval from the copyright holder. See [LICENSE](LICENSE).
