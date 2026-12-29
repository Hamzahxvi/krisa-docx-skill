---
name: krisa-docx
description: Generate 100% consistent Malaysian public-sector KRISA documentation (BRS, SRS, SDS) in Microsoft Word (.docx) and deterministic draw.io diagrams from schema-validated JSON with mandatory QA gates.
---

# KRISA `.docx` & `draw.io` Documentation Skill

## Non-Negotiable Architecture Rule

- **NEVER** write `.docx` formatting, raw OOXML, `python-docx` layout code, or raw `.drawio` XML by hand.
- Your **ONLY** authoring job is producing strict, schema-validated JSON matching `references/*.schema.json`.
- All `.docx` assembly (`scripts/compile_docx.py`) and `.drawio` generation (`scripts/generate_drawio.py`) are deterministic compilers driven from the same single-source-of-truth JSON.

## Progressive Disclosure (Load Only What You Need)

Always read `references/krisa-conventions.md` first for ID prefixes, ERD prefix notation (`#*`, `U*`, `FK*`, `FK°`, `*`, `°`), and CRUD rules. Then load **only** the schema(s) required for the requested deliverable:

- Style mapping: `references/style_map.schema.json`
- BRS Definisi Aktiviti Fungsi Bisnes (4-col vertical form): `references/brs_activity.schema.json`
- SRS Spesifikasi Keperluan Sistem (optional enrichment): `references/srs_module.schema.json`
- SDS Pemadanan Aktor & Hierarki Fungsi (`SF-`): `references/sds_actor_mapping.schema.json`
- SDS Definisi Aliran Data (12-col DFD): `references/sds_dfd.schema.json`
- SDS Skema Logikal / Definisi Entiti (6-col ERD): `references/sds_erd.schema.json`
- SDS Jadual Pemetaan Data (7-col UI): `references/sds_ui_mapping.schema.json`
- SDS Senario Use Case (3-col Use Case): `references/sds_usecase.schema.json`
- Full synthetic example: `examples/sample_module.json`

## Primary 1-Command Workflow (Recommended)

**Deliverable Separation Rule:** NEVER combine BRS, SRS, and SDS into a single `.docx` file. Always default to `--doc-type package` (or separate `brs` / `srs` / `sds` runs) so BRS, SRS, and SDS (split into `01`–`04`) are emitted into their own `BRS/`, `SRS/`, and `SDS/` folders with scoped `.drawio` files.

After drafting your module JSON (`workspace/<module>.json`), run the single-command package runner:

```bash
python scripts/run_krisa.py workspace/<module>.json --out-dir workspace/out
```

Optional flags: `--doc-type package|brs|srs|sds|cover_page|sds_sf_dfd_erd|sds_ui|sds_senario`, `--sds-prefix <PREFIX>`, `--brs-prefix <PREFIX>`, `--srs-prefix <PREFIX>`, `--jilid <N>`, `--date YYYY-MM-DD`, `--version <VER>`, and `--template <path/to/agency_master.docx>`. Legacy `--doc-type full` is deprecated and opt-in only.

## Step-by-Step Pipeline (Manual / Granular Mode)

### Step 1: Inspect and Verify `style_map.json`
```bash
python skills/krisa-docx/scripts/inspect_styles.py \
  --docx <path/to/master.docx> \
  --write-map <path/to/style_map.json>
```

### Step 2: Draft Strict KRISA JSON
Author the module JSON conforming to the required `references/*.schema.json` files. Follow two mandatory authoring rules on the first pass:

- **Canonical Naming & Schema Lock:**
  - Every KRISA ID (`BF-*`, `PFD-*`, `SF-*`, `DFD-*`, `DS-*`, `UI-*`, `UC-*`) MUST have one exact canonical name everywhere it appears across headings, captions, DFD endpoints, and cross-references.
  - Every actor referenced in BRS Aktiviti, SDS Pemadanan Aktor, DFD External Entities, and SDS Use Case MUST exactly match a canonical actor defined in `front_matter.senarai_pengguna` (no partial drift such as `"Pegawai Penyelaras"` vs `"Pegawai Penyelaras Bilik"`).
  - Every `nama_jadual` / `nama_medan_data` in UI Pemetaan and every attribute in DFD `atribut` MUST exist in `sds_erd`.
- **Bahasa Melayu DBP Compliance (`scripts/qa_bm_dbp.py`):**
  - Use official DBP spelling: `kemas kini`, `mengemas kini`, `dikemas kini` (only `pengemaskinian` is joined), `e-mel`, `antara muka`, `pangkalan data`, `gambar rajah`, `muat naik`, `muat turun`, `log masuk`, `log keluar`.
  - Never split the passive `di-` prefix from its verb (`disimpan`, `dipaparkan`, `diluluskan`, `dihantar`, `direkodkan`, `disemak`, `dikemas kini`, `dijana`, `dipilih`, `disahkan`, `dibatalkan`, `dipadamkan`, `didaftarkan`).
  - Avoid Indonesianisms (`informasi` → `maklumat`, `akun` → `akaun`, `unggah` → `muat naik`, `unduh` → `muat turun`, `tombol` → `butang`, `tabel` → `jadual`, `formulir` → `borang`, `kata sandi` → `kata laluan`, `tanggal` → `tarikh`, `berhasil` → `berjaya`, `kesalahan` → `ralat`, `validasi` → `pengesahan`, `fitur` → `ciri`, `tampilan` → `paparan`) and English UI control terms (`Dropdown` → `Senarai Pilihan`, `Datepicker` → `Kotak Tarikh`, `Timepicker` → `Kotak Masa`, `Textbox` → `Kotak Teks`, `Textarea` → `Ruang Teks`, `Button` → `Butang`, `Checkbox` → `Kotak Semak`, `Radio Button` → `Butang Radio`, `Submit` → `Hantar`).

### Step 3: Validate JSON, Canonical Naming, DBP Bahasa Melayu & Cross-Doc Traceability
```bash
python skills/krisa-docx/scripts/validate_json.py \
  --input <path/to/module.json>
```

### Step 4: Generate, QA, and Export `draw.io` Diagrams (for SDS deliverables)
```bash
python skills/krisa-docx/scripts/generate_drawio.py \
  --input <path/to/module.json> \
  --output workspace/diagrams.drawio

python skills/krisa-docx/scripts/qa_drawio.py \
  --drawio workspace/diagrams.drawio \
  --source-json <path/to/module.json>

# Optional PNG export (requires Draw.io Desktop CLI)
python skills/krisa-docx/scripts/export_drawio.py \
  --input workspace/diagrams.drawio \
  --out-dir workspace/diagrams_png
```

### Step 5: Compile `.docx` (`--doc-type`) and Pass the Hard QA Gate
Choose `--doc-type brs | sds_sf_dfd_erd | sds_ui | sds_senario | full`:

```bash
python skills/krisa-docx/scripts/compile_docx.py \
  --input <path/to/module.json> \
  --master <path/to/master.docx> \
  --prototypes <path/to/prototypes.docx> \
  --style-map <path/to/style_map.json> \
  --doc-type sds_sf_dfd_erd \
  --output workspace/output.docx

python skills/krisa-docx/scripts/qa_docx.py \
  --docx workspace/output.docx
```

**HARD GATE:** Never deliver a `.docx` or `.drawio` file that fails `qa_docx.py` or `qa_drawio.py`.
