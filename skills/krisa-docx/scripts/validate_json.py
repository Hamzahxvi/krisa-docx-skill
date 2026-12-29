#!/usr/bin/env python3
"""Validate KRISA JSON against schemas, ID regexes, ERD prefixes, CRUD enums,
canonical ID->name/actor/DB locks, cross-doc traceability, and Bahasa Melayu DBP rules.
"""

from __future__ import annotations

import argparse
import json
import re
import sys
from pathlib import Path
from typing import Any

from jsonschema import Draft202012Validator

SCRIPTS_DIR = Path(__file__).resolve().parent
if str(SCRIPTS_DIR) not in sys.path:
    sys.path.insert(0, str(SCRIPTS_DIR))

from qa_bm_dbp import lint_bm_dbp_data  # noqa: E402

REFERENCES_DIR = SCRIPTS_DIR.parent / "references"

SCHEMA_FILES = {
    "style_map": "style_map.schema.json",
    "brs_activity": "brs_activity.schema.json",
    "srs_module": "srs_module.schema.json",
    "sds_actor_mapping": "sds_actor_mapping.schema.json",
    "sds_dfd": "sds_dfd.schema.json",
    "sds_erd": "sds_erd.schema.json",
    "sds_ui_mapping": "sds_ui_mapping.schema.json",
    "sds_usecase": "sds_usecase.schema.json",
}

DEFAULT_PREFIXES = {
    "BF": "BF-",
    "PFD": "PFD-",
    "SF": "SF-",
    "DFD": "DFD-",
    "DS": "DS-",
    "UC": "UC-",
    "UI": "UI-",
}

ALLOWED_CRUD = {
    "C",
    "R",
    "U",
    "D",
    "C/R",
    "R/U",
    "C/U",
    "C/R/U",
    "R/U/D",
    "CRUD",
    "-",
}

BRS_CRUD = {"C", "R", "U", "D", "CR", "RU", "CU", "CRU", "RUD", "CRUD"}

MANDATORY_ERD_PREFIXES = ("#* ", "U* ", "FK* ", "* ")
OPTIONAL_ERD_PREFIXES = ("FK° ", "° ")
ERD_PREFIX_STRIP_RE = re.compile(r"^(?:#\*|U\*|FK\*|FK°|\*|°)\s+")
KRISA_ID_LINE_RE = re.compile(r"^((?:BF|PFD|SF|DFD|DS|UI|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*)$")


def _load_schema(key: str) -> dict[str, Any]:
    schema_path = REFERENCES_DIR / SCHEMA_FILES[key]
    return json.loads(schema_path.read_text(encoding="utf-8"))


def _make_id_regex(prefix: str) -> re.Pattern[str]:
    return re.compile(rf"^{re.escape(prefix)}[A-Z0-9]+(?:-[A-Z0-9]+)*$")


def _make_pfd_activity_regex(prefix: str) -> re.Pattern[str]:
    return re.compile(rf"^{re.escape(prefix)}[A-Z0-9-]+-\d{{2}}$")


def _validate_schema(key: str, data: dict[str, Any], errors: list[str]) -> None:
    validator = Draft202012Validator(_load_schema(key))
    for err in sorted(validator.iter_errors(data), key=lambda e: list(e.path)):
        path = ".".join(str(p) for p in err.path) or "<root>"
        errors.append(f"[SCHEMA:{key}] {path}: {err.message}")


def _resolve_image_exists(raw_path: str, base_dir: Path) -> bool:
    p = Path(raw_path)
    return p.is_file() or (base_dir / p).is_file()


def _check_canonical_id_names(bundle: dict[str, Any], errors: list[str]) -> dict[str, str]:
    """Build {krisa_id: canonical_name} and flag any conflicting name for the same ID."""
    registry: dict[str, tuple[str, str]] = {}

    def _register(kid: str, name: str, loc: str) -> None:
        kid = (kid or "").strip()
        name = (name or "").strip()
        if not kid or not name:
            return
        if kid in registry:
            prev_name, prev_loc = registry[kid]
            if prev_name != name:
                errors.append(
                    f"[CANONICAL:ID_NAME] Conflicting name for '{kid}': "
                    f"'{prev_name}' ({prev_loc}) vs '{name}' ({loc})."
                )
        else:
            registry[kid] = (name, loc)

    if isinstance(bundle.get("brs_activity"), dict):
        brs = bundle["brs_activity"]
        _register(brs.get("bf_id", ""), brs.get("bf_name", ""), "brs_activity.bf_id")
        for idx, act in enumerate(brs.get("activities", [])):
            _register(
                act.get("rujukan_fungsi", ""),
                act.get("nama_fungsi", ""),
                f"brs_activity.activities[{idx}].rujukan_fungsi",
            )
            _register(
                act.get("rujukan_aktiviti", ""),
                act.get("nama_aktiviti", ""),
                f"brs_activity.activities[{idx}].rujukan_aktiviti",
            )
        # Check cross-references in aktiviti_sebelum / aktiviti_selepas (code on line i, name on line i+1)
        for idx, act in enumerate(brs.get("activities", [])):
            for field in ("aktiviti_sebelum", "aktiviti_selepas"):
                lines = [ln.strip() for ln in (act.get(field) or "").split("\n") if ln.strip()]
                i = 0
                while i + 1 < len(lines):
                    if KRISA_ID_LINE_RE.match(lines[i]) and lines[i + 1].lower() != "atau":
                        _register(lines[i], lines[i + 1], f"brs_activity.activities[{idx}].{field}")
                        i += 2
                    else:
                        i += 1

    if isinstance(bundle.get("sds_actor_mapping"), dict):
        am = bundle["sds_actor_mapping"]
        _register(am.get("root_sf_id", ""), am.get("root_name", ""), "sds_actor_mapping.root_sf_id")
        for g_idx, grp in enumerate(am.get("groups", [])):
            _register(
                grp.get("group_sf_id", ""),
                grp.get("group_title", ""),
                f"sds_actor_mapping.groups[{g_idx}].group_sf_id",
            )
            for r_idx, row in enumerate(grp.get("rows", [])):
                _register(
                    row.get("sf_id", ""),
                    row.get("nama_transaksi", ""),
                    f"sds_actor_mapping.groups[{g_idx}].rows[{r_idx}].sf_id",
                )

    if isinstance(bundle.get("sds_dfd"), dict):
        for d_idx, diag in enumerate(bundle["sds_dfd"].get("diagrams", [])):
            _register(
                diag.get("dfd_id", ""),
                diag.get("dfd_name", ""),
                f"sds_dfd.diagrams[{d_idx}].dfd_id",
            )
            for f_idx, fl in enumerate(diag.get("flows", [])):
                for side in ("sumber", "destinasi"):
                    ep = fl.get(side, {})
                    if ep.get("type") in ("system_function", "data_store"):
                        _register(
                            ep.get("id", ""),
                            ep.get("name", ""),
                            f"sds_dfd.diagrams[{d_idx}].flows[{f_idx}].{side}",
                        )

    if isinstance(bundle.get("sds_ui_mapping"), dict):
        for s_idx, scr in enumerate(bundle["sds_ui_mapping"].get("screens", [])):
            _register(
                scr.get("ui_id", ""),
                scr.get("nama_skrin", ""),
                f"sds_ui_mapping.screens[{s_idx}].ui_id",
            )

    if isinstance(bundle.get("sds_usecase"), dict):
        for u_idx, uc in enumerate(bundle["sds_usecase"].get("use_cases", [])):
            _register(
                uc.get("rujukan", ""),
                uc.get("fungsi", ""),
                f"sds_usecase.use_cases[{u_idx}].rujukan",
            )

    return {k: v[0] for k, v in registry.items()}


def _check_canonical_actors(bundle: dict[str, Any], errors: list[str]) -> None:
    """Validate that every referenced actor matches a canonical actor in actors / senarai_pengguna."""
    canonical_actors: set[str] = set()
    if isinstance(bundle.get("actors"), list):
        for a in bundle["actors"]:
            if isinstance(a, str) and a.strip():
                canonical_actors.add(a.strip())
    fm = bundle.get("front_matter")
    if isinstance(fm, dict) and isinstance(fm.get("senarai_pengguna"), list):
        for u in fm["senarai_pengguna"]:
            if isinstance(u, dict) and u.get("pengguna"):
                canonical_actors.add(u["pengguna"].strip())

    if not canonical_actors:
        return

    def _assert_actor(name: str, loc: str) -> None:
        cleaned = (name or "").strip()
        if cleaned and cleaned not in canonical_actors:
            errors.append(
                f"[CANONICAL:ACTOR] {loc} actor '{cleaned}' not in canonical actor list "
                f"{sorted(canonical_actors)}."
            )

    if isinstance(bundle.get("brs_activity"), dict):
        for idx, act in enumerate(bundle["brs_activity"].get("activities", [])):
            _assert_actor(act.get("aktor", ""), f"brs_activity.activities[{idx}].aktor")

    if isinstance(bundle.get("sds_actor_mapping"), dict):
        for g_idx, grp in enumerate(bundle["sds_actor_mapping"].get("groups", [])):
            for r_idx, row in enumerate(grp.get("rows", [])):
                _assert_actor(
                    row.get("aktor_sistem", ""),
                    f"sds_actor_mapping.groups[{g_idx}].rows[{r_idx}].aktor_sistem",
                )

    if isinstance(bundle.get("sds_dfd"), dict):
        for d_idx, diag in enumerate(bundle["sds_dfd"].get("diagrams", [])):
            for f_idx, fl in enumerate(diag.get("flows", [])):
                for side in ("sumber", "destinasi"):
                    ep = fl.get(side, {})
                    if ep.get("type") == "external_entity":
                        _assert_actor(
                            ep.get("name", ""),
                            f"sds_dfd.diagrams[{d_idx}].flows[{f_idx}].{side}.name",
                        )

    if isinstance(bundle.get("sds_usecase"), dict):
        for u_idx, uc in enumerate(bundle["sds_usecase"].get("use_cases", [])):
            _assert_actor(uc.get("aktor", ""), f"sds_usecase.use_cases[{u_idx}].aktor")


def validate_krisa_data(
    data: dict[str, Any],
    *,
    section: str | None = None,
    base_dir: Path | None = None,
    allow_missing_images: bool = False,
    prefix_overrides: dict[str, str] | None = None,
    check_dbp: bool = True,
) -> dict[str, Any]:
    """Validate a standalone section or full KRISA module bundle."""
    errors: list[str] = []
    warnings: list[str] = []
    base = base_dir or Path.cwd()

    prefixes = dict(DEFAULT_PREFIXES)
    if isinstance(data.get("module_meta"), dict) and isinstance(
        data["module_meta"].get("prefixes"), dict
    ):
        prefixes.update(data["module_meta"]["prefixes"])
    if prefix_overrides:
        prefixes.update(prefix_overrides)

    regexes = {k: _make_id_regex(v) for k, v in prefixes.items()}
    pfd_act_re = _make_pfd_activity_regex(prefixes["PFD"])

    if section:
        if section not in SCHEMA_FILES:
            errors.append(f"Unknown section '{section}'. Valid: {sorted(SCHEMA_FILES)}")
            return {"valid": False, "errors": errors, "warnings": warnings}
        _validate_schema(section, data, errors)
        bundle = {section: data}
    else:
        bundle = data
        present_sections = [k for k in SCHEMA_FILES if k != "style_map" and k in bundle]
        if not present_sections:
            errors.append(
                "Input JSON contains none of the recognized KRISA section keys: "
                "brs_activity, sds_actor_mapping, sds_dfd, sds_erd, sds_ui_mapping, sds_usecase."
            )
            return {"valid": False, "errors": errors, "warnings": warnings}
        for sec in present_sections:
            _validate_schema(sec, bundle[sec], errors)

    # 1. BRS Activity checks
    if "brs_activity" in bundle and isinstance(bundle["brs_activity"], dict):
        brs = bundle["brs_activity"]
        bf_id = brs.get("bf_id", "")
        if bf_id and not regexes["BF"].match(bf_id):
            errors.append(f"[ID:brs_activity] Invalid BF ID '{bf_id}' (expected prefix '{prefixes['BF']}').")
        for idx, act in enumerate(brs.get("activities", [])):
            rf = act.get("rujukan_fungsi", "")
            ra = act.get("rujukan_aktiviti", "")
            if rf and not (regexes["PFD"].match(rf) or regexes["BF"].match(rf)):
                errors.append(
                    f"[ID:brs_activity] activities[{idx}].rujukan_fungsi '{rf}' "
                    f"must match '{prefixes['PFD']}' or '{prefixes['BF']}'."
                )
            if ra and not pfd_act_re.match(ra):
                errors.append(
                    f"[ID:brs_activity] activities[{idx}].rujukan_aktiviti '{ra}' "
                    f"must match '{prefixes['PFD']}<CODE>-NN'."
                )
            for p_idx, pm in enumerate(act.get("penggunaan_maklumat", [])):
                if pm.get("crud") not in BRS_CRUD:
                    errors.append(
                        f"[CRUD:brs_activity] activities[{idx}].penggunaan_maklumat[{p_idx}].crud "
                        f"'{pm.get('crud')}' not in {sorted(BRS_CRUD)}."
                    )
        if not allow_missing_images and brs.get("diagram_path"):
            if not _resolve_image_exists(brs["diagram_path"], base):
                errors.append(f"[IMAGE:brs_activity] Missing diagram_path: {brs['diagram_path']}")

    # 2. SDS Actor Mapping & SF Hierarchy checks
    if "sds_actor_mapping" in bundle and isinstance(bundle["sds_actor_mapping"], dict):
        am = bundle["sds_actor_mapping"]
        root_sf = am.get("root_sf_id", "")
        if root_sf and not regexes["SF"].match(root_sf):
            errors.append(f"[ID:sds_actor_mapping] Invalid root_sf_id '{root_sf}'.")
        for g_idx, grp in enumerate(am.get("groups", [])):
            gsf = grp.get("group_sf_id", "")
            if gsf and not regexes["SF"].match(gsf):
                errors.append(f"[ID:sds_actor_mapping] groups[{g_idx}].group_sf_id '{gsf}' invalid.")
            for r_idx, row in enumerate(grp.get("rows", [])):
                sf_id = row.get("sf_id", "")
                if sf_id and not regexes["SF"].match(sf_id):
                    errors.append(
                        f"[ID:sds_actor_mapping] groups[{g_idx}].rows[{r_idx}].sf_id '{sf_id}' invalid."
                    )
        if not allow_missing_images and am.get("diagram_path"):
            if not _resolve_image_exists(am["diagram_path"], base):
                errors.append(f"[IMAGE:sds_actor_mapping] Missing diagram_path: {am['diagram_path']}")

    # 3. SDS ERD checks & column map extraction
    erd_columns_by_table: dict[str, set[str]] = {}
    all_erd_columns: set[str] = set()
    if "sds_erd" in bundle and isinstance(bundle["sds_erd"], dict):
        erd = bundle["sds_erd"]
        for e_idx, ent in enumerate(erd.get("entities", [])):
            tname = ent.get("nama_jadual", "")
            cols: set[str] = set()
            for a_idx, attr in enumerate(ent.get("attributes", [])):
                aname = attr.get("nama", "")
                pilihan = attr.get("pilihan", "")
                is_opt = aname.startswith(OPTIONAL_ERD_PREFIXES)
                is_mand = aname.startswith(MANDATORY_ERD_PREFIXES)
                if is_mand and pilihan != "T":
                    errors.append(
                        f"[ERD:PREFIX] entities[{e_idx}].attributes[{a_idx}] '{aname}' "
                        f"is mandatory (*) so pilihan must be 'T' (got '{pilihan}')."
                    )
                elif is_opt and pilihan != "Y":
                    errors.append(
                        f"[ERD:PREFIX] entities[{e_idx}].attributes[{a_idx}] '{aname}' "
                        f"is optional (°) so pilihan must be 'Y' (got '{pilihan}')."
                    )
                elif not (is_mand or is_opt):
                    errors.append(
                        f"[ERD:PREFIX] entities[{e_idx}].attributes[{a_idx}] '{aname}' "
                        f"must begin with a KRISA prefix followed by space (#* , U* , FK* , FK° , * , ° )."
                    )
                bare_col = ERD_PREFIX_STRIP_RE.sub("", aname).strip()
                if bare_col:
                    cols.add(bare_col)
                    all_erd_columns.add(bare_col)
            if tname:
                erd_columns_by_table[tname] = cols
        if not allow_missing_images and erd.get("diagram_path"):
            if not _resolve_image_exists(erd["diagram_path"], base):
                errors.append(f"[IMAGE:sds_erd] Missing diagram_path: {erd['diagram_path']}")

    # 4. SDS DFD checks + DFD Atribut -> ERD column check
    if "sds_dfd" in bundle and isinstance(bundle["sds_dfd"], dict):
        dfd = bundle["sds_dfd"]
        for d_idx, diag in enumerate(dfd.get("diagrams", [])):
            dfd_id = diag.get("dfd_id", "")
            if dfd_id and not regexes["DFD"].match(dfd_id):
                errors.append(
                    f"[ID:sds_dfd] diagrams[{d_idx}].dfd_id '{dfd_id}' "
                    f"(expected prefix '{prefixes['DFD']}')."
                )
            if not allow_missing_images and diag.get("diagram_path"):
                if not _resolve_image_exists(diag["diagram_path"], base):
                    errors.append(
                        f"[IMAGE:sds_dfd] diagrams[{d_idx}] missing diagram_path: {diag['diagram_path']}"
                    )
            for f_idx, flow in enumerate(diag.get("flows", [])):
                crud = flow.get("crud", "")
                if crud not in ALLOWED_CRUD:
                    errors.append(
                        f"[CRUD:sds_dfd] diagrams[{d_idx}].flows[{f_idx}].crud '{crud}' "
                        f"not in {sorted(ALLOWED_CRUD)}."
                    )
                if "sds_erd" in bundle:
                    for attr_name in flow.get("atribut", []):
                        if attr_name not in {"-", "N/A"} and attr_name not in all_erd_columns:
                            errors.append(
                                f"[TRACEABILITY:DFD->ERD] diagrams[{d_idx}].flows[{f_idx}] "
                                f"attribute '{attr_name}' does not exist in any sds_erd entity."
                            )
                for side in ("sumber", "destinasi"):
                    ep = flow.get(side, {})
                    ep_type = ep.get("type")
                    ep_id = ep.get("id", "")
                    if ep_type == "data_store" and ep_id and not regexes["DS"].match(ep_id):
                        errors.append(
                            f"[ID:sds_dfd] diagrams[{d_idx}].flows[{f_idx}].{side}.id '{ep_id}' "
                            f"(expected prefix '{prefixes['DS']}')."
                        )
                    if ep_type == "system_function" and ep_id and not (
                        regexes["DFD"].match(ep_id) or regexes["SF"].match(ep_id)
                    ):
                        errors.append(
                            f"[ID:sds_dfd] diagrams[{d_idx}].flows[{f_idx}].{side}.id '{ep_id}' "
                            f"(expected prefix '{prefixes['DFD']}' or '{prefixes['SF']}')."
                        )

    # 5. SDS UI Mapping checks & UI -> ERD table + column traceability
    ui_ids: set[str] = set()
    if "sds_ui_mapping" in bundle and isinstance(bundle["sds_ui_mapping"], dict):
        ui_sec = bundle["sds_ui_mapping"]
        for s_idx, scr in enumerate(ui_sec.get("screens", [])):
            uid = scr.get("ui_id", "")
            if uid:
                ui_ids.add(uid)
                if not regexes["UI"].match(uid):
                    errors.append(
                        f"[ID:sds_ui_mapping] screens[{s_idx}].ui_id '{uid}' "
                        f"(expected prefix '{prefixes['UI']}')."
                    )
            if not allow_missing_images and scr.get("screenshot_path"):
                if not _resolve_image_exists(scr["screenshot_path"], base):
                    errors.append(
                        f"[IMAGE:sds_ui_mapping] screens[{s_idx}] missing screenshot_path: "
                        f"{scr['screenshot_path']}"
                    )
            for g_idx, grp in enumerate(scr.get("groups", [])):
                for f_idx, fld in enumerate(grp.get("fields", [])):
                    crud = fld.get("crud", "")
                    if crud not in ALLOWED_CRUD:
                        errors.append(
                            f"[CRUD:sds_ui_mapping] screens[{s_idx}].groups[{g_idx}].fields[{f_idx}].crud "
                            f"'{crud}' not in {sorted(ALLOWED_CRUD)}."
                        )
                    tname = fld.get("nama_jadual", "")
                    cname = fld.get("nama_medan_data", "")
                    if "sds_erd" in bundle and tname and tname not in {"-", "N/A"}:
                        if tname not in erd_columns_by_table:
                            errors.append(
                                f"[TRACEABILITY:UI->ERD] screens[{s_idx}] ({uid}) field '{fld.get('nama_label')}' "
                                f"references table '{tname}' which is not defined in sds_erd."
                            )
                        elif cname and cname not in {"-", "N/A"} and cname not in erd_columns_by_table[tname]:
                            errors.append(
                                f"[TRACEABILITY:UI->ERD] screens[{s_idx}] ({uid}) field '{fld.get('nama_label')}' "
                                f"references column '{tname}.{cname}' which is not defined in sds_erd."
                            )

    # 6. SDS Use Case checks & UC -> UI traceability
    if "sds_usecase" in bundle and isinstance(bundle["sds_usecase"], dict):
        uc_sec = bundle["sds_usecase"]
        for u_idx, uc in enumerate(uc_sec.get("use_cases", [])):
            uc_id = uc.get("rujukan", "")
            if uc_id and not regexes["UC"].match(uc_id):
                errors.append(
                    f"[ID:sds_usecase] use_cases[{u_idx}].rujukan '{uc_id}' "
                    f"(expected prefix '{prefixes['UC']}')."
                )
            for st_idx, st in enumerate(uc.get("steps", [])):
                ref = st.get("rujukan_ui", "")
                if ref == "Automasi Sistem" or ref.startswith("EXT:"):
                    continue
                if not regexes["UI"].match(ref):
                    errors.append(
                        f"[ID:sds_usecase] use_cases[{u_idx}].steps[{st_idx}].rujukan_ui '{ref}' "
                        f"(expected prefix '{prefixes['UI']}', 'Automasi Sistem', or 'EXT:...')."
                    )
                elif "sds_ui_mapping" in bundle and ref not in ui_ids:
                    errors.append(
                        f"[TRACEABILITY:UC->UI] use_cases[{u_idx}].steps[{st_idx}].rujukan_ui "
                        f"references '{ref}' which is not defined in sds_ui_mapping."
                    )
        if not allow_missing_images and uc_sec.get("diagram_path"):
            if not _resolve_image_exists(uc_sec["diagram_path"], base):
                errors.append(f"[IMAGE:sds_usecase] Missing diagram_path: {uc_sec['diagram_path']}")

    # 7. Canonical ID->Name & Canonical Actor Locks
    canonical_registry = _check_canonical_id_names(bundle, errors)
    _check_canonical_actors(bundle, errors)

    # 7b. SRS Module validation (if srs_module block is present)
    if section is None and isinstance(data.get("srs_module"), dict):
        srs_mod = data["srs_module"]
        _validate_schema("srs_module", srs_mod, errors)
        sf_re = _make_id_regex(prefixes["SF"])
        known_sf_groups = {
            g.get("group_sf_id")
            for g in (data.get("sds_actor_mapping") or {}).get("groups", [])
            if g.get("group_sf_id")
        }
        for s_idx, sm in enumerate((srs_mod.get("tujuan_modul") or {}).get("submodul", [])):
            sid = sm.get("sf_id", "")
            if sid and not sf_re.match(sid):
                errors.append(
                    f"[ID:SF] srs_module.tujuan_modul.submodul[{s_idx}].sf_id '{sid}' "
                    f"does not match '{prefixes['SF']}*'."
                )
            if known_sf_groups and sid and sid not in known_sf_groups:
                errors.append(
                    f"[TRACE:SRS->SF] srs_module.tujuan_modul.submodul[{s_idx}].sf_id '{sid}' "
                    f"not found in sds_actor_mapping groups {sorted(known_sf_groups)}."
                )
        if not allow_missing_images and srs_mod.get("erd_diagram_path"):
            if not _resolve_image_exists(srs_mod["erd_diagram_path"], base_dir):
                errors.append(
                    f"[IMG:srs_module] erd_diagram_path '{srs_mod['erd_diagram_path']}' not found on disk."
                )

    # 7c. Entity-to-table parity: every DFD data_store name must exist in sds_erd entities
    if section is None and isinstance(data.get("sds_dfd"), dict) and isinstance(data.get("sds_erd"), dict):
        erd_tables = {e.get("nama_jadual") for e in data["sds_erd"].get("entities", []) if e.get("nama_jadual")}
        for d_idx, diag in enumerate(data["sds_dfd"].get("diagrams", [])):
            for f_idx, fl in enumerate(diag.get("flows", [])):
                for side in ("sumber", "destinasi"):
                    ep = fl.get(side) or {}
                    if ep.get("type") == "data_store" and ep.get("name") and erd_tables:
                        if ep["name"] not in erd_tables:
                            errors.append(
                                f"[TRACE:DFD->ERD] sds_dfd.diagrams[{d_idx}].flows[{f_idx}].{side}.name "
                                f"'{ep['name']}' not found in sds_erd.entities ({sorted(erd_tables)})."
                            )

    # 8. Bahasa Melayu DBP Linter Hook
    if check_dbp and section != "style_map":
        dbp_report = lint_bm_dbp_data(data)
        for v in dbp_report["violations"]:
            errors.append(f"[{v['rule']}] {v['path']}: {v['detail']}")

    return {
        "valid": len(errors) == 0,
        "errors": errors,
        "warnings": warnings,
        "canonical_ids": canonical_registry,
    }


def validate_json_file(
    input_path: Path,
    *,
    section: str | None = None,
    allow_missing_images: bool = False,
    prefix_overrides: dict[str, str] | None = None,
    check_dbp: bool = True,
) -> dict[str, Any]:
    input_path = Path(input_path)
    data = json.loads(input_path.read_text(encoding="utf-8"))
    return validate_krisa_data(
        data,
        section=section,
        base_dir=input_path.parent,
        allow_missing_images=allow_missing_images,
        prefix_overrides=prefix_overrides,
        check_dbp=check_dbp,
    )


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Validate KRISA JSON against schemas, IDs, canonical naming, ERD columns, traceability, and DBP BM."
    )
    parser.add_argument("--input", required=True, help="Path to KRISA JSON file.")
    parser.add_argument(
        "--section",
        choices=sorted(SCHEMA_FILES),
        help="Validate a standalone section JSON instead of a full module bundle.",
    )
    parser.add_argument(
        "--allow-missing-images",
        action="store_true",
        help="Skip disk existence checks for diagram_path and screenshot_path.",
    )
    parser.add_argument(
        "--skip-dbp",
        action="store_true",
        help="Skip Bahasa Melayu DBP linter checks.",
    )
    parser.add_argument(
        "--prefixes",
        help='Optional JSON object overriding ID prefixes, e.g. \'{"BF":"FB-"}\'.',
    )
    parser.add_argument("--json", action="store_true", help="Output JSON report.")
    args = parser.parse_args(argv)

    overrides = json.loads(args.prefixes) if args.prefixes else None
    report = validate_json_file(
        Path(args.input),
        section=args.section,
        allow_missing_images=args.allow_missing_images,
        prefix_overrides=overrides,
        check_dbp=not args.skip_dbp,
    )

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        if report["valid"]:
            print(
                f"[PASS] {args.input} passed all KRISA schema, canonical naming, "
                f"ERD column, traceability, and DBP BM checks."
            )
        else:
            print(f"[FAIL] {args.input} failed with {len(report['errors'])} error(s):")
            for err in report["errors"]:
                print(f"  - {err}")

    return 0 if report["valid"] else 1


if __name__ == "__main__":
    sys.exit(main())
