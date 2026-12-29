# KRISA Naming Conventions, Notation & CRUD Rules

Reference rules for Malaysian public-sector **KRISA** (*Kejuruteraan Sistem Aplikasi Sektor Awam*) deliverables (**BRS**, **SRS**, **SDS**).

## 1. Standard KRISA Identifier Prefixes

Default regex patterns enforced by `scripts/validate_json.py` (customizable via `module_meta.prefixes` or `--prefixes`):

| Prefix | Artifact Type | Default Regex | Example |
| --- | --- | --- | --- |
| `BF-` | Business Function (*Fungsi Bisnes*) | `^BF-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `BF-TB-01` |
| `PFD-` | BRS Activity / Process Flow Diagram | `^PFD-[A-Z0-9-]+-\d{2}$` | `PFD-TB-01-01` |
| `SF-` | System Function (*Fungsi Sistem*) | `^SF-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `SF-TB-01-01` |
| `DFD-` | Data Flow Diagram (*Gambar Rajah Aliran Data*) | `^DFD-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `DFD-TB-01` |
| `DS-` | Data Store (*Storan Data*) | `^DS-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `DS-TB-01` |
| `UC-` | Use Case (*Kes Guna*) | `^UC-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `UC-TB-01` |
| `UI-` | User Interface (*Antara Muka Pengguna*) | `^UI-[A-Z0-9]+(?:-[A-Z0-9]+)*$` | `UI-TB-01` |

## 2. Strict CRUD Enumeration

### SDS (DFD & UI Data Mapping)
`C`, `R`, `U`, `D`, `C/R`, `R/U`, `C/U`, `C/R/U`, `R/U/D`, `CRUD`, `-`

### BRS (`Penggunaan Maklumat`)
`(C)`, `(R)`, `(U)`, `(D)`, `(CR)`, `(RU)`, `(CU)`, `(CRU)`, `(RUD)`, `(CRUD)` with semicolon-delimited fields per entity.

## 3. KRISA ERD Attribute Prefix Notation

Every attribute `nama` in `sds_erd` MUST begin with a valid KRISA prefix that matches `pilihan` (`Y` = optional, `T` = mandatory):

| Prefix | Meaning | Required `Pilihan (Y/T)` |
| --- | --- | --- |
| `#*` | Primary Key (UID Primer, Mandatori) | `T` |
| `U*` | Unique Key (UID Sekunder, Mandatori) | `T` |
| `FK*` | Mandatory Foreign Key (Kekunci Asing Mandatori) | `T` |
| `FK°` | Optional Foreign Key (Kekunci Asing Pilihan) | `Y` |
| `*` | Mandatory Attribute (Atribut Mandatori) | `T` |
| `°` | Optional Attribute (Atribut Pilihan) | `Y` |

## 4. Document Modes (`--doc-type`)

`compile_docx.py` supports four official KRISA deliverable modes with numbered headings (`1`, `1.1`, `1.1.1`) and standard front-matter (`Keterangan Dokumen`, `Penafian`, `Rekod Pengemaskinian Dokumen`, `Kandungan`, `Senarai Rajah`, `Senarai Jadual`, and trailing `LAMPIRAN`):

- `brs` — BRS (`Definisi Aktiviti Fungsi Bisnes`)
- `sds_sf_dfd_erd` — SDS (`Pemadanan Aktor`, `Hierarki Fungsi`, `DFD`, `Skema Logikal / ERD`)
- `sds_ui` — SDS (`Jadual Pemetaan Data UI`)
- `sds_senario` — SDS (`Senario Use Case`)
- `full` — Combined bundle for all sections

## 5. Cross-Document & Diagram Traceability

1. **UI-to-ERD:** Every `nama_jadual` in `sds_ui_mapping` (excluding `-`/`N/A`) must exist in `sds_erd`.
2. **UC-to-UI:** Every `rujukan_ui` in `sds_usecase` (excluding `"Automasi Sistem"` and `"EXT:*"`) must exist in `sds_ui_mapping`.
3. **JSON-to-Draw.io:** Every `SF-`, `DFD-`, `DS-`, and `UC-` ID in the JSON must appear in the generated `.drawio` file (`scripts/qa_drawio.py`), with `shadow="0"` enforced on every `<mxGraphModel>` and repeat-marker lines on repeated Data Stores / External Entities.
