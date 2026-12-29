# Agent Bootstrap Instructions (`krisa-docx-skill`)

Follow these exact steps whenever a Business Analyst or System Analyst asks you to generate Malaysian public-sector **KRISA** documentation (BRS, SRS, SDS):

1. **Install dependencies (if needed):**
   ```bash
   pip install -r requirements.txt
   ```
2. **Read the skill contract:** Open `skills/krisa-docx/SKILL.md` and `skills/krisa-docx/references/krisa-conventions.md`, plus only the `skills/krisa-docx/references/*.schema.json` files needed for the requested deliverable.
3. **Never combine BRS, SDS, and SRS into one `.docx` file:** Always default to `--doc-type package` (which outputs separate `BRS/` and `SDS/` 01–04 files plus scoped BRS and SDS `.drawio` files), or run `--doc-type brs` / `--doc-type sds` individually. Any future SRS deliverable must also go into its own standalone `SRS/` folder and file.
4. **Never write raw `.docx` / OOXML / `.drawio` XML by hand:** Author **only** a strict JSON file (`workspace/<module>.json`) from the user's workshop notes, requirements, or database schema, following DBP Bahasa Melayu and canonical KRISA naming rules.
5. **Run the single-command deliverable package runner:**
   ```bash
   python scripts/run_krisa.py workspace/<module>.json --out-dir workspace/out
   ```
   Optional overrides: `--doc-type package|brs|sds`, `--sds-prefix <PREFIX>`, `--brs-prefix <PREFIX>`, `--jilid <N>`, `--date YYYY-MM-DD`, `--version <VER>`, and `--template <agency_master.docx>`.
6. **Resolve every error until 0 violations:** If `run_krisa.py` reports any JSON schema, canonical ID/actor, ERD column, DBP Bahasa Melayu, draw.io geometric overlap, or `.docx` QA violation, fix `workspace/<module>.json` and re-run until it exits `0`.
7. **Deliver outputs:** Return the paths to the QA-verified `BRS/` and `SDS/` `.docx` and `.drawio` files, and remind the user to press **`Ctrl+A` → `F9`** in Microsoft Word to populate `Kandungan`, `Senarai Rajah`, and `Senarai Jadual`.
