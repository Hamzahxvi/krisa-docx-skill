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
  python scripts/run_krisa.py workspace/<module>.json --doc-type full --out-dir workspace/out
Fix any validation, DBP, diagram, or QA errors until there are 0 violations, and deliver the final .docx and .drawio files.
```

### Option B — Structured Template (Fill-in-the-Blank)

```text
Use https://github.com/Hamzahxvi/krisa-docx-skill (follow AGENTS.md).
Draft a validated KRISA module JSON in Bahasa Melayu (DBP) from the details below and run `python scripts/run_krisa.py` until 0 QA violations:

- Module Name & Code: [e.g., M02: Pengurusan Tuntutan Perjalanan (TP)]
- Deliverable Type: [full / brs / sds_sf_dfd_erd / sds_ui / sds_senario]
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

| `--doc-type` | Deliverable Scope | Page Layout |
| --- | --- | --- |
| `brs` | BRS — `Kawalan Dokumen`, `Definisi & Akronim`, `Sumber Rujukan`, `Penghargaan`, `Keterangan Fungsi Bisnes`, `Senarai Pengguna`, `Definisi Aktiviti` (`PFD-`) | A4 Portrait |
| `sds_sf_dfd_erd` | SDS — `Rekod Pengemaskinian`, `Pemadanan Aktor`, `DFD` (`Aras 0` & `Aras 1`), `Skema Logikal / Definisi Entiti` (`ERD`) | Portrait → Landscape |
| `sds_ui` | SDS — `Rekod Pengemaskinian`, `Reka Bentuk Antara Muka Pengguna & Jadual Pemetaan Data` (`UI-`) | Portrait Front Matter → Landscape |
| `sds_senario` | SDS — `Rekod Pengemaskinian`, `Senario Use Case` (`UC-`) *(omits `Senarai Rajah` when 0 figures)* | Portrait Front Matter → Landscape |
| `full` | Complete combined BRS + SDS package in one `.docx` | Portrait → Landscape |

---

## 1-Command Quick Start & Reuse Guide

Requires **Python 3.10+**. Draw.io Desktop CLI is **optional** — if it is not installed (for example, in a cloud Codex sandbox), PNG export is skipped gracefully while your editable `.drawio` and `.docx` files are still generated and QA-verified.

```bash
# 1. Clone and install dependencies
git clone https://github.com/Hamzahxvi/krisa-docx-skill.git
cd krisa-docx-skill
pip install -r requirements.txt

# 2. Generate a full sample KRISA .docx + .drawio in one command
python scripts/run_krisa.py examples/sample_module.json --doc-type full --out-dir workspace/out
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

## Privacy & Sample Data Notice

All sample files in this repository use 100% synthetic, non-confidential data for a fictional **`Sistem Tempahan Bilik`** module. No real ministry, agency, client, or project data is included anywhere in this repository.

---

## License

MIT License — Copyright (c) 2026 Hamzahxvi. See [LICENSE](LICENSE).
