# Agent Bootstrap Instructions (`krisa-docx-skill`)

Follow these exact steps whenever a Business Analyst or System Analyst asks you to generate Malaysian public-sector **KRISA** documentation (BRS, SRS, SDS):

1. **Install dependencies (if needed):**
   ```bash
   pip install -r requirements.txt
   ```
2. **Read the skill contract:** Open `skills/krisa-docx/SKILL.md` and `skills/krisa-docx/references/krisa-conventions.md`, plus only the `skills/krisa-docx/references/*.schema.json` files needed for the requested deliverable.
3. **Never write raw `.docx` / OOXML / `.drawio` XML by hand:** Author **only** a strict JSON file (`workspace/<module>.json`) from the user's workshop notes, requirements, or database schema, following DBP Bahasa Melayu and canonical KRISA naming rules.
4. **Run the single-command pipeline:**
   ```bash
   python scripts/run_krisa.py workspace/<module>.json --doc-type full --out-dir workspace/out
   ```
   Choose `--doc-type` from `brs`, `sds_sf_dfd_erd`, `sds_ui`, `sds_senario`, or `full`. Pass `--template <agency_master.docx>` if the user supplied a custom agency Word template.
5. **Resolve every error until 0 violations:** If `run_krisa.py` reports any JSON schema, canonical ID/actor, ERD column, DBP Bahasa Melayu, draw.io geometric overlap, or `.docx` QA violation, fix `workspace/<module>.json` and re-run until it exits `0`.
6. **Deliver outputs:** Return the paths to the QA-verified `.docx` and `.drawio` files, and remind the user to press **`Ctrl+A` → `F9`** in Microsoft Word to populate `Kandungan`, `Senarai Rajah`, and `Senarai Jadual`.
