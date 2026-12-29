#!/usr/bin/env python3
"""Hard structural & geometric QA linter for generated KRISA BRS & SDS .drawio XML files.

Structural gates:
  - NO_SHADOW: every <mxGraphModel> must have shadow="0"
  - ID_TRACEABILITY: bidirectional BF/PFD/SF/DFD/DS/UC IDs match source JSON
  - REPEAT_MARKER: 2nd+ occurrences only on DFD Data Stores & External Entities
  - DFD_BOUNDARY: External Entities outside DFD swimlane; Processes & Data Stores inside
  - USECASE_STRAIGHT_ASSOC: Actor-to-UC associations must be straight lines
  - EDGE_INTEGRITY: zero dangling source/target references

Geometric gates (absolute coordinates):
  - NODE_OVERLAP: >= 14px clearance between non-ancestor leaf vertices
  - PARENT_OVERFLOW: child vertices stay >= 10px inside parent container content area
  - EDGE_NODE_COLLISION: edge polyline segments never intersect third-party nodes
  - EDGE_STACKING: no collinear overlapping segments (< 6px apart) between distinct edges
  - LABEL_COLLISION: estimated edge label boxes never overlap nodes or other edge labels
"""

from __future__ import annotations

import argparse
import html
import json
import math
import re
import sys
from pathlib import Path
from typing import Any

from lxml import etree

ID_TOKEN_RE = re.compile(r"\b(?:BF|PFD|SF|DFD|DS|UC)-[A-Z0-9]+(?:-[A-Z0-9]+)*\b")


def _strip_tags(val: str) -> str:
    return re.sub(r"<[^>]+>", " ", html.unescape(val or ""))


def _parse_style(style: str) -> dict[str, str]:
    out: dict[str, str] = {}
    for part in (style or "").split(";"):
        part = part.strip()
        if not part:
            continue
        if "=" in part:
            k, v = part.split("=", 1)
            out[k.strip()] = v.strip()
        else:
            out[part] = "1"
    return out


def _collect_expected_ids(data: dict[str, Any], *, scope: str = "all") -> set[str]:
    expected: set[str] = set()
    meta = data.get("module_meta") if isinstance(data.get("module_meta"), dict) else {}
    if scope in ("brs", "all") and "brs_activity" in data:
        brs = data["brs_activity"]
        if brs.get("bf_id"):
            expected.add(brs["bf_id"])
        for act in brs.get("activities", []):
            if act.get("rujukan_fungsi"):
                expected.add(act["rujukan_fungsi"])
            if act.get("rujukan_aktiviti"):
                expected.add(act["rujukan_aktiviti"])
    if scope in ("sds", "srs", "all"):
        if "sds_actor_mapping" in data:
            am = data["sds_actor_mapping"]
            if am.get("root_sf_id"):
                expected.add(am["root_sf_id"])
            for grp in am.get("groups", []):
                if grp.get("group_sf_id"):
                    expected.add(grp["group_sf_id"])
                for row in grp.get("rows", []):
                    if row.get("sf_id"):
                        expected.add(row["sf_id"])
        if scope in ("sds", "all") and "sds_dfd" in data:
            for diag in data["sds_dfd"].get("diagrams", []):
                if diag.get("dfd_id"):
                    expected.add(diag["dfd_id"])
                for fl in diag.get("flows", []):
                    for side in ("sumber", "destinasi"):
                        ep = fl.get(side, {})
                        ep_id = ep.get("id", "")
                        if ep_id and ID_TOKEN_RE.fullmatch(ep_id):
                            expected.add(ep_id)
        if "sds_usecase" in data:
            mod_code = meta.get("module_code")
            if mod_code:
                expected.add(f"UC-{mod_code}")
            for uc in data["sds_usecase"].get("use_cases", []):
                if uc.get("rujukan"):
                    expected.add(uc["rujukan"])
    return expected


def _box_overlaps(
    a: tuple[float, float, float, float],
    b: tuple[float, float, float, float],
    pad: float = 0.0,
) -> bool:
    ax, ay, aw, ah = a
    bx, by, bw, bh = b
    return not (
        ax + aw + pad <= bx
        or bx + bw + pad <= ax
        or ay + ah + pad <= by
        or by + bh + pad <= ay
    )


def _segment_intersects_box(
    p1: tuple[float, float],
    p2: tuple[float, float],
    box: tuple[float, float, float, float],
    shrink: float = 1.0,
) -> bool:
    """Exact Liang-Barsky segment vs axis-aligned bounding box test."""
    bx, by, bw, bh = box
    xmin = bx + shrink
    ymin = by + shrink
    xmax = bx + bw - shrink
    ymax = by + bh - shrink
    if xmin >= xmax or ymin >= ymax:
        return False

    x1, y1 = p1
    x2, y2 = p2
    dx = x2 - x1
    dy = y2 - y1

    t0, t1 = 0.0, 1.0
    for p, q in (
        (-dx, x1 - xmin),
        (dx, xmax - x1),
        (-dy, y1 - ymin),
        (dy, ymax - y1),
    ):
        if abs(p) < 1e-9:
            if q < 0:
                return False
        else:
            t = q / p
            if p < 0:
                if t > t1:
                    return False
                if t > t0:
                    t0 = t
            else:
                if t < t0:
                    return False
                if t < t1:
                    t1 = t
    return t0 <= t1


def _port_point(
    box: tuple[float, float, float, float],
    other_pt: tuple[float, float],
    px_str: str | None,
    py_str: str | None,
    *,
    dx_str: str | None = None,
    dy_str: str | None = None,
    flip_h: bool = False,
) -> tuple[float, float]:
    bx, by, bw, bh = box
    cx, cy = bx + bw / 2.0, by + bh / 2.0
    dx_off = float(dx_str) if dx_str is not None else 0.0
    dy_off = float(dy_str) if dy_str is not None else 0.0
    if px_str is not None and py_str is not None:
        lx = float(px_str) * bw + dx_off
        ly = float(py_str) * bh + dy_off
        abs_x = (bx + (bw - lx)) if flip_h else (bx + lx)
        return (abs_x, by + ly)
    ox, oy = other_pt
    dx, dy = ox - cx, oy - cy
    if py_str is not None and px_str is None:
        py = by + float(py_str) * bh + dy_off
        px = (bx + bw) if dx >= 0 else bx
        return (px, py)
    if px_str is not None and py_str is None:
        lx = float(px_str) * bw + dx_off
        px = (bx + (bw - lx)) if flip_h else (bx + lx)
        py = (by + bh) if dy >= 0 else by
        return (px, py)
    if abs(dx) >= abs(dy):
        return ((bx + bw) if dx >= 0 else bx, cy)
    return (cx, (by + bh) if dy >= 0 else by)


def _estimate_label_box(
    text: str,
    center: tuple[float, float],
    label_width: float = 240.0,
    offset: tuple[float, float] = (0.0, 0.0),
) -> tuple[float, float, float, float]:
    raw = html.unescape(text or "").replace("<br>", "\n").replace("<br/>", "\n")
    raw = re.sub(r"<[^>]+>", "", raw).strip()
    if not raw:
        return (center[0], center[1], 0.0, 0.0)

    max_chars_per_line = max(10, int(label_width / 6.5))
    wrapped_lines: list[str] = []
    for para in raw.split("\n"):
        words = para.split()
        if not words:
            continue
        cur = words[0]
        for w in words[1:]:
            if len(cur) + 1 + len(w) <= max_chars_per_line:
                cur += " " + w
            else:
                wrapped_lines.append(cur)
                cur = w
        wrapped_lines.append(cur)

    if not wrapped_lines:
        return (center[0], center[1], 0.0, 0.0)

    est_w = min(label_width, max(len(ln) for ln in wrapped_lines) * 6.5 + 8.0)
    est_h = len(wrapped_lines) * 16.0 + 4.0
    cx = center[0] + offset[0]
    cy = center[1] + offset[1]
    return (cx - est_w / 2.0, cy - est_h / 2.0, est_w, est_h)


def _check_page_geometry(
    p_idx: int,
    diag_id: str,
    cells: list[etree._Element],
    violations: list[dict[str, str]],
) -> None:
    """Run all 5 geometric overlap & routing checks on a single diagram page."""
    cell_map: dict[str, etree._Element] = {c.get("id"): c for c in cells if c.get("id")}
    style_map: dict[str, dict[str, str]] = {
        cid: _parse_style(c.get("style") or "") for cid, c in cell_map.items()
    }

    # Resolve absolute (x, y, w, h) for every vertex
    abs_box: dict[str, tuple[float, float, float, float]] = {}

    def _resolve_abs(cid: str) -> tuple[float, float, float, float] | None:
        if cid in abs_box:
            return abs_box[cid]
        c = cell_map.get(cid)
        if c is None or c.get("vertex") != "1":
            return None
        geom = c.find("mxGeometry")
        if geom is None or geom.get("relative") == "1":
            return None
        x = float(geom.get("x") or "0")
        y = float(geom.get("y") or "0")
        w = float(geom.get("width") or "0")
        h = float(geom.get("height") or "0")
        parent = c.get("parent")
        if parent and parent not in ("0", "1") and parent in cell_map:
            pbox = _resolve_abs(parent)
            if pbox is not None:
                x += pbox[0]
                y += pbox[1]
        abs_box[cid] = (x, y, w, h)
        return abs_box[cid]

    for cid in cell_map:
        _resolve_abs(cid)

    # Ancestor helper
    def _ancestors(cid: str) -> set[str]:
        anc: set[str] = set()
        cur = cell_map.get(cid)
        while cur is not None:
            p = cur.get("parent")
            if not p or p in ("0", "1") or p in anc:
                break
            anc.add(p)
            cur = cell_map.get(p)
        return anc

    def _is_container(cid: str) -> bool:
        st = style_map.get(cid, {})
        if st.get("krisaNodeType") in ("process", "data_store", "external_entity"):
            return False
        if "swimlane" in st or st.get("shape") == "swimlane":
            return True
        if st.get("rounded") == "0" and not _strip_tags(cell_map[cid].get("value") or "").strip():
            return True
        return False

    def _is_internal_subcell(cid: str) -> bool:
        st = style_map.get(cid, {})
        if st.get("krisaRepeatMarker") == "1" or "edgeLabel" in st:
            return True
        p = cell_map[cid].get("parent")
        if p and p in style_map:
            pst = style_map[p]
            # Children of a DS group or Process body text or stackLayout lanes
            if "group" in pst or pst.get("krisaNodeType") == "data_store":
                return True
            if pst.get("krisaNodeType") == "process" and "text" in st:
                return True
        return False

    leaf_nodes = [
        cid
        for cid in abs_box
        if not _is_container(cid) and not _is_internal_subcell(cid)
    ]

    # 1. NODE_OVERLAP (>= 14px clearance between non-ancestor leaf vertices)
    for i in range(len(leaf_nodes)):
        c1 = leaf_nodes[i]
        anc1 = _ancestors(c1)
        for j in range(i + 1, len(leaf_nodes)):
            c2 = leaf_nodes[j]
            if c1 in _ancestors(c2) or c2 in anc1:
                continue
            if _box_overlaps(abs_box[c1], abs_box[c2], pad=13.5):
                violations.append(
                    {
                        "gate": "NODE_OVERLAP",
                        "location": f"diagram[{p_idx}] ({diag_id}) '{c1}' vs '{c2}'",
                        "detail": (
                            f"Nodes '{c1}' {abs_box[c1]} and '{c2}' {abs_box[c2]} "
                            f"violate >= 14px clearance."
                        ),
                    }
                )

    # 2. PARENT_OVERFLOW (>= 10px inner margin inside container content area)
    for cid in leaf_nodes:
        p = cell_map[cid].get("parent")
        if not p or p in ("0", "1") or p not in abs_box:
            continue
        if not _is_container(p):
            continue
        px, py, pw, ph = abs_box[p]
        pst = style_map[p]
        start_sz = float(pst.get("startSize") or "0")
        is_horiz_lane = pst.get("horizontal") == "0"
        cx, cy, cw, ch = abs_box[cid]
        margin = 9.5

        min_x = px + (start_sz if is_horiz_lane else 0.0) + margin
        min_y = py + (0.0 if is_horiz_lane else start_sz) + margin
        max_x = px + pw - margin
        max_y = py + ph - margin

        if cx < min_x or cy < min_y or (cx + cw) > max_x or (cy + ch) > max_y:
            violations.append(
                {
                    "gate": "PARENT_OVERFLOW",
                    "location": f"diagram[{p_idx}] ({diag_id}) '{cid}' inside '{p}'",
                    "detail": (
                        f"Child '{cid}' {abs_box[cid]} extends outside parent '{p}' "
                        f"content bounds ({min_x:.1f},{min_y:.1f})-({max_x:.1f},{max_y:.1f})."
                    ),
                }
            )

    # Map edgeLabel child cells by parent edge ID
    edge_labels_by_edge: dict[str, list[etree._Element]] = {}
    for c in cells:
        st = _parse_style(c.get("style") or "")
        if "edgeLabel" in st and c.get("parent"):
            edge_labels_by_edge.setdefault(c.get("parent"), []).append(c)

    # Compute polylines for all edges
    all_segments: list[dict[str, Any]] = []
    label_boxes: list[tuple[str, str, tuple[float, float, float, float]]] = []

    def _point_along_polyline(poly: list[tuple[float, float]], rel_x: float) -> tuple[float, float]:
        """Resolve draw.io relative position rel_x in [-1, 1] along polyline (0.0 = midpoint)."""
        frac = max(0.0, min(1.0, (rel_x + 1.0) / 2.0))
        seg_lens = [math.hypot(poly[i + 1][0] - poly[i][0], poly[i + 1][1] - poly[i][1]) for i in range(len(poly) - 1)]
        total_len = sum(seg_lens)
        if total_len <= 1e-6:
            return poly[0]
        target_d = frac * total_len
        acc = 0.0
        for i, sl in enumerate(seg_lens):
            if acc + sl >= target_d or i == len(seg_lens) - 1:
                t = (target_d - acc) / sl if sl > 1e-6 else 0.0
                return (
                    poly[i][0] + t * (poly[i + 1][0] - poly[i][0]),
                    poly[i][1] + t * (poly[i + 1][1] - poly[i][1]),
                )
            acc += sl
        return poly[-1]

    for c in cells:
        if c.get("edge") != "1":
            continue
        eid = c.get("id") or ""
        src = c.get("source")
        tgt = c.get("target")
        if not src or not tgt or src not in abs_box or tgt not in abs_box:
            continue

        est = style_map.get(eid, {})
        eparent = c.get("parent")
        ep_ox, ep_oy = (0.0, 0.0)
        if eparent and eparent not in ("0", "1") and eparent in abs_box:
            ep_ox, ep_oy = abs_box[eparent][0], abs_box[eparent][1]

        geom = c.find("mxGeometry")
        waypoints: list[tuple[float, float]] = []
        if geom is not None:
            arr = geom.find("Array[@as='points']")
            if arr is not None:
                for pt in arr.findall("mxPoint"):
                    waypoints.append(
                        (ep_ox + float(pt.get("x") or "0"), ep_oy + float(pt.get("y") or "0"))
                    )

        sbox = abs_box[src]
        tbox = abs_box[tgt]
        sc = (sbox[0] + sbox[2] / 2.0, sbox[1] + sbox[3] / 2.0)
        tc = (tbox[0] + tbox[2] / 2.0, tbox[1] + tbox[3] / 2.0)

        src_flip_h = style_map.get(src, {}).get("flipH") == "1"
        tgt_flip_h = style_map.get(tgt, {}).get("flipH") == "1"
        p_start = _port_point(
            sbox,
            waypoints[0] if waypoints else tc,
            est.get("exitX"),
            est.get("exitY"),
            dx_str=est.get("exitDx"),
            dy_str=est.get("exitDy"),
            flip_h=src_flip_h,
        )
        p_end = _port_point(
            tbox,
            waypoints[-1] if waypoints else sc,
            est.get("entryX"),
            est.get("entryY"),
            dx_str=est.get("entryDx"),
            dy_str=est.get("entryDy"),
            flip_h=tgt_flip_h,
        )

        if waypoints:
            poly = [p_start] + waypoints + [p_end]
        elif est.get("edgeStyle") == "orthogonalEdgeStyle":
            if abs(p_start[0] - p_end[0]) < 1.0 or abs(p_start[1] - p_end[1]) < 1.0:
                poly = [p_start, p_end]
            elif est.get("exitY") == "1" and est.get("entryX") == "0":
                # KRISA side-tree L-connector
                poly = [p_start, (p_start[0], p_end[1]), p_end]
            elif est.get("exitY") == "1" and est.get("entryY") == "0":
                mid_y = (p_start[1] + p_end[1]) / 2.0
                poly = [p_start, (p_start[0], mid_y), (p_end[0], mid_y), p_end]
            else:
                mid_x = (p_start[0] + p_end[0]) / 2.0
                poly = [p_start, (mid_x, p_start[1]), (mid_x, p_end[1]), p_end]
        else:
            poly = [p_start, p_end]

        src_anc = _ancestors(src)
        tgt_anc = _ancestors(tgt)
        is_tree_trunk = est.get("endArrow") == "none" and (
            est.get("edgeStyle") == "orthogonalEdgeStyle" or est.get("krisaSpineEdge") == "1"
        )

        # 3. EDGE_NODE_COLLISION against third-party leaf nodes
        longest_seg: tuple[tuple[float, float], tuple[float, float]] = (poly[0], poly[-1])
        longest_len = -1.0

        for k in range(len(poly) - 1):
            a, b = poly[k], poly[k + 1]
            seg_len = math.hypot(b[0] - a[0], b[1] - a[1])
            if seg_len > longest_len:
                longest_len = seg_len
                longest_seg = (a, b)

            all_segments.append(
                {
                    "edge_id": eid,
                    "source": src,
                    "is_tree_trunk": is_tree_trunk,
                    "a": a,
                    "b": b,
                }
            )

            for nid in leaf_nodes:
                if nid in (src, tgt) or nid in src_anc or nid in tgt_anc:
                    continue
                if src in _ancestors(nid) or tgt in _ancestors(nid):
                    continue
                if _segment_intersects_box(a, b, abs_box[nid], shrink=1.0):
                    violations.append(
                        {
                            "gate": "EDGE_NODE_COLLISION",
                            "location": f"diagram[{p_idx}] ({diag_id}) edge '{eid}' -> node '{nid}'",
                            "detail": (
                                f"Edge '{eid}' segment {a}->{b} intersects third-party node '{nid}' {abs_box[nid]}."
                            ),
                        }
                    )

        # Verify sub-module SF-* spine edges stay on a clean monotonic spine without self-looping jogs
        if est.get("krisaSpineEdge") == "1":
            if len(poly) != 3:
                violations.append(
                    {
                        "gate": "SF_SPINE_ROUTING",
                        "location": f"diagram[{p_idx}] ({diag_id}) edge '{eid}'",
                        "detail": (
                            f"SF spine edge '{eid}' must have exactly 1 explicit elbow waypoint "
                            f"(3 polyline vertices; got {len(poly)})."
                        ),
                    }
                )
            else:
                p0, p1, p2 = poly
                if not (
                    abs(p0[0] - p1[0]) < 1.5
                    and p1[1] > p0[1]
                    and abs(p1[1] - p2[1]) < 1.5
                    and p2[0] > p1[0]
                ):
                    violations.append(
                        {
                            "gate": "SF_SPINE_ROUTING",
                            "location": f"diagram[{p_idx}] ({diag_id}) edge '{eid}'",
                            "detail": (
                                f"SF spine edge '{eid}' polyline {poly} is not a clean monotonic "
                                f"vertical-down then horizontal-right elbow."
                            ),
                        }
                    )

        # Collect label boxes for LABEL_COLLISION & EDGE_LABEL_CROSSING
        lw = float(est.get("labelWidth") or "240")
        mid_pt = (
            (longest_seg[0][0] + longest_seg[1][0]) / 2.0,
            (longest_seg[0][1] + longest_seg[1][1]) / 2.0,
        )
        edge_val = (c.get("value") or "").strip()
        if edge_val:
            lbox = _estimate_label_box(edge_val, mid_pt, label_width=lw)
            if lbox[2] > 0 and lbox[3] > 0:
                label_boxes.append((eid, eid, lbox))
        for el_cell in edge_labels_by_edge.get(eid, []):
            el_val = (el_cell.get("value") or "").strip()
            if not el_val:
                continue
            off = (0.0, 0.0)
            rel_x_val: float | None = None
            el_geom = el_cell.find("mxGeometry")
            if el_geom is not None:
                if el_geom.get("x") is not None:
                    rel_x_val = float(el_geom.get("x"))
                off_pt = el_geom.find("mxPoint[@as='offset']")
                if off_pt is not None:
                    off = (float(off_pt.get("x") or "0"), float(off_pt.get("y") or "0"))
            anchor_pt = _point_along_polyline(poly, rel_x_val) if rel_x_val is not None else mid_pt
            lbox = _estimate_label_box(el_val, anchor_pt, label_width=lw, offset=off)
            if lbox[2] > 0 and lbox[3] > 0:
                label_boxes.append((el_cell.get("id") or eid, eid, lbox))

    # 4. EDGE_STACKING (collinear overlapping segments < 6px apart between distinct edges)
    for i in range(len(all_segments)):
        s1 = all_segments[i]
        x1a, y1a = s1["a"]
        x1b, y1b = s1["b"]
        horiz1 = abs(y1a - y1b) < 1.0 and abs(x1a - x1b) > 8.0
        vert1 = abs(x1a - x1b) < 1.0 and abs(y1a - y1b) > 8.0
        if not (horiz1 or vert1):
            continue
        for j in range(i + 1, len(all_segments)):
            s2 = all_segments[j]
            if s1["edge_id"] == s2["edge_id"]:
                continue
            # Allow intentional shared hierarchy tree-trunk from same parent node
            if s1["is_tree_trunk"] and s2["is_tree_trunk"] and s1["source"] == s2["source"]:
                continue
            x2a, y2a = s2["a"]
            x2b, y2b = s2["b"]
            if horiz1 and abs(y2a - y2b) < 1.0 and abs(x2a - x2b) > 8.0:
                if abs(y1a - y2a) < 6.0:
                    ov = min(max(x1a, x1b), max(x2a, x2b)) - max(min(x1a, x1b), min(x2a, x2b))
                    if ov > 10.0:
                        violations.append(
                            {
                                "gate": "EDGE_STACKING",
                                "location": f"diagram[{p_idx}] ({diag_id}) '{s1['edge_id']}' vs '{s2['edge_id']}'",
                                "detail": (
                                    f"Horizontal segments stack within {abs(y1a - y2a):.1f}px "
                                    f"(overlap {ov:.1f}px)."
                                ),
                            }
                        )
            elif vert1 and abs(x2a - x2b) < 1.0 and abs(y2a - y2b) > 8.0:
                if abs(x1a - x2a) < 6.0:
                    ov = min(max(y1a, y1b), max(y2a, y2b)) - max(min(y1a, y1b), min(y2a, y2b))
                    if ov > 10.0:
                        violations.append(
                            {
                                "gate": "EDGE_STACKING",
                                "location": f"diagram[{p_idx}] ({diag_id}) '{s1['edge_id']}' vs '{s2['edge_id']}'",
                                "detail": (
                                    f"Vertical segments stack within {abs(x1a - x2a):.1f}px "
                                    f"(overlap {ov:.1f}px)."
                                ),
                            }
                        )

    # 5. LABEL_COLLISION (label vs leaf node, label vs label, label vs other edges, label vs DFD boundary border)
    dfd_boundary_borders: list[tuple[tuple[float, float], tuple[float, float]]] = []
    for cid, st in style_map.items():
        if st.get("krisaDfdBoundary") == "1" and cid in abs_box:
            bx, by, bw, bh = abs_box[cid]
            dfd_boundary_borders.extend(
                [
                    ((bx, by), (bx + bw, by)),
                    ((bx, by + bh), (bx + bw, by + bh)),
                    ((bx, by), (bx, by + bh)),
                    ((bx + bw, by), (bx + bw, by + bh)),
                ]
            )

    for idx, (lid, owner_eid, lbox) in enumerate(label_boxes):
        for nid in leaf_nodes:
            if _box_overlaps(lbox, abs_box[nid], pad=0.0):
                violations.append(
                    {
                        "gate": "LABEL_COLLISION",
                        "location": f"diagram[{p_idx}] ({diag_id}) label '{lid}' vs node '{nid}'",
                        "detail": f"Edge label '{lid}' {lbox} overlaps node '{nid}' {abs_box[nid]}.",
                    }
                )
        for j in range(idx + 1, len(label_boxes)):
            lid2, _oeid2, lbox2 = label_boxes[j]
            if _box_overlaps(lbox, lbox2, pad=0.0):
                violations.append(
                    {
                        "gate": "LABEL_COLLISION",
                        "location": f"diagram[{p_idx}] ({diag_id}) label '{lid}' vs label '{lid2}'",
                        "detail": f"Edge label '{lid}' {lbox} overlaps edge label '{lid2}' {lbox2}.",
                    }
                )
        # Other edge polyline intersecting this edge label (EDGE_LABEL_CROSSING)
        for seg in all_segments:
            if seg["edge_id"] == owner_eid:
                continue
            if _segment_intersects_box(seg["a"], seg["b"], lbox, shrink=0.0):
                violations.append(
                    {
                        "gate": "EDGE_LABEL_CROSSING",
                        "location": f"diagram[{p_idx}] ({diag_id}) edge '{seg['edge_id']}' x label '{lid}'",
                        "detail": f"Edge '{seg['edge_id']}' crosses through label '{lid}' {lbox}.",
                    }
                )
        # Edge label overlapping DFD-* swimlane border line
        for b1, b2 in dfd_boundary_borders:
            if _segment_intersects_box(b1, b2, lbox, shrink=0.0):
                violations.append(
                    {
                        "gate": "LABEL_COLLISION",
                        "location": f"diagram[{p_idx}] ({diag_id}) label '{lid}' x DFD boundary",
                        "detail": f"Edge label '{lid}' {lbox} sits on top of the DFD swimlane border {b1}->{b2}.",
                    }
                )


def lint_drawio(
    drawio_path: Path,
    source_json_path: Path | None = None,
    *,
    scope: str = "all",
) -> dict[str, Any]:
    """Run all structural and geometric KRISA draw.io QA gates (scoped to brs, srs, sds, or all)."""
    if scope not in ("brs", "sds", "srs", "all"):
        raise ValueError(f"Invalid scope '{scope}'. Choose from ('brs', 'sds', 'srs', 'all').")
    drawio_path = Path(drawio_path)
    if not drawio_path.is_file():
        raise FileNotFoundError(f"Draw.io file not found: {drawio_path}")

    root = etree.parse(str(drawio_path)).getroot()
    diagrams = root.findall("diagram")
    violations: list[dict[str, str]] = []
    found_ids: set[str] = set()

    for p_idx, diag in enumerate(diagrams):
        diag_id = diag.get("id") or f"page_{p_idx}"
        model = diag.find("mxGraphModel")
        if model is None:
            violations.append(
                {
                    "gate": "NO_SHADOW",
                    "location": f"diagram[{p_idx}] ({diag_id})",
                    "detail": "Missing <mxGraphModel> element (compressed diagram XML is not allowed).",
                }
            )
            continue

        if model.get("shadow") != "0":
            violations.append(
                {
                    "gate": "NO_SHADOW",
                    "location": f"diagram[{p_idx}] ({diag_id})",
                    "detail": f'<mxGraphModel> must have shadow="0" (got {model.get("shadow")!r}).',
                }
            )

        graph_root = model.find("root")
        if graph_root is None:
            continue

        cells = graph_root.findall("mxCell")
        vertex_ids = {c.get("id") for c in cells if c.get("vertex") == "1" and c.get("id")}
        repeat_parents = {
            c.get("parent")
            for c in cells
            if "krisaRepeatMarker=1" in (c.get("style") or "")
        }
        boundary_ids = {
            c.get("id")
            for c in cells
            if "krisaDfdBoundary=1" in (c.get("style") or "") and c.get("id")
        }

        for tok in ID_TOKEN_RE.findall(diag_id + " " + (diag.get("name") or "")):
            found_ids.add(tok)

        ds_instances: dict[str, list[str]] = {}
        ext_instances: dict[str, list[str]] = {}

        for cell in cells:
            cid = cell.get("id") or ""
            style = cell.get("style") or ""
            parent = cell.get("parent") or ""
            val_text = _strip_tags(cell.get("value") or "")
            for tok in ID_TOKEN_RE.findall(val_text):
                found_ids.add(tok)

            if cell.get("edge") == "1":
                src = cell.get("source")
                tgt = cell.get("target")
                if not src or src not in vertex_ids:
                    violations.append(
                        {
                            "gate": "EDGE_INTEGRITY",
                            "location": f"diagram[{p_idx}] ({diag_id}) edge '{cid}'",
                            "detail": f"Dangling or missing edge source '{src}'.",
                        }
                    )
                if not tgt or tgt not in vertex_ids:
                    violations.append(
                        {
                            "gate": "EDGE_INTEGRITY",
                            "location": f"diagram[{p_idx}] ({diag_id}) edge '{cid}'",
                            "detail": f"Dangling or missing edge target '{tgt}'.",
                        }
                    )
                if "krisaUcAssoc=1" in style and "orthogonalEdgeStyle" in style:
                    violations.append(
                        {
                            "gate": "USECASE_STRAIGHT_ASSOC",
                            "location": f"diagram[{p_idx}] ({diag_id}) edge '{cid}'",
                            "detail": "Use Case actor association edge must be straight (not orthogonalEdgeStyle).",
                        }
                    )

            if boundary_ids:
                if "krisaNodeType=external_entity" in style and parent in boundary_ids:
                    violations.append(
                        {
                            "gate": "DFD_BOUNDARY",
                            "location": f"diagram[{p_idx}] ({diag_id}) cell '{cid}'",
                            "detail": "External Entity must be placed OUTSIDE the DFD system boundary swimlane.",
                        }
                    )
                if (
                    "krisaNodeType=data_store" in style or "krisaNodeType=process" in style
                ) and parent not in boundary_ids:
                    violations.append(
                        {
                            "gate": "DFD_BOUNDARY",
                            "location": f"diagram[{p_idx}] ({diag_id}) cell '{cid}'",
                            "detail": "DFD Process and Data Store must be placed INSIDE the DFD system boundary swimlane.",
                        }
                    )

            if "krisaNodeType=data_store" in style:
                m = re.search(r"krisaEntity=([^;]+)", style)
                ent_key = m.group(1) if m else cid
                ds_instances.setdefault(ent_key, []).append(cid)
            elif "krisaNodeType=external_entity" in style:
                m = re.search(r"krisaEntity=([^;]+)", style)
                ent_key = m.group(1) if m else cid
                ext_instances.setdefault(ent_key, []).append(cid)

        for ent_kind, inst_map in (("data_store", ds_instances), ("external_entity", ext_instances)):
            for ent_key, cids in inst_map.items():
                if len(cids) > 1:
                    if cids[0] in repeat_parents:
                        violations.append(
                            {
                                "gate": "REPEAT_MARKER",
                                "location": f"diagram[{p_idx}] ({diag_id}) cell '{cids[0]}'",
                                "detail": (
                                    f"First occurrence of {ent_kind} '{ent_key}' must NOT have a repeat-marker line."
                                ),
                            }
                        )
                    for inst_cid in cids[1:]:
                        if inst_cid not in repeat_parents:
                            violations.append(
                                {
                                    "gate": "REPEAT_MARKER",
                                    "location": f"diagram[{p_idx}] ({diag_id}) cell '{inst_cid}'",
                                    "detail": (
                                        f"2nd+ occurrence of {ent_kind} '{ent_key}' is missing its KRISA repeat-marker line."
                                    ),
                                }
                            )

        # Geometric Overlap & Layout Gates (5 checks)
        _check_page_geometry(p_idx, diag_id, cells, violations)

    if source_json_path is not None:
        data = json.loads(Path(source_json_path).read_text(encoding="utf-8"))
        expected_ids = _collect_expected_ids(data, scope=scope)
        for mid in sorted(expected_ids - found_ids):
            violations.append(
                {
                    "gate": "ID_TRACEABILITY",
                    "location": str(drawio_path.name),
                    "detail": f"KRISA ID '{mid}' from JSON is missing in .drawio pages.",
                }
            )
        for eid in sorted(found_ids - expected_ids):
            violations.append(
                {
                    "gate": "ID_TRACEABILITY",
                    "location": str(drawio_path.name),
                    "detail": f"Unexpected KRISA ID '{eid}' in .drawio not present in source JSON.",
                }
            )

    return {
        "drawio": str(drawio_path),
        "passed": len(violations) == 0,
        "page_count": len(diagrams),
        "violation_count": len(violations),
        "violations": violations,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Hard structural & geometric QA linter for KRISA BRS & SDS .drawio XML files."
    )
    parser.add_argument("--drawio", required=True, help="Path to .drawio XML file.")
    parser.add_argument(
        "--source-json",
        help="Optional source KRISA JSON to verify bidirectional BF/PFD/SF/DFD/DS/UC traceability.",
    )
    parser.add_argument(
        "--scope",
        choices=("brs", "sds", "srs", "all"),
        default="all",
        help="ID traceability scope: 'brs' (BF/PFD), 'sds' (SF/DFD/DS/UC), 'srs' (SF/UC), or 'all' (default).",
    )
    parser.add_argument("--json", action="store_true", help="Emit JSON report.")
    args = parser.parse_args(argv)

    report = lint_drawio(
        Path(args.drawio),
        Path(args.source_json) if args.source_json else None,
        scope=args.scope,
    )

    if args.json:
        print(json.dumps(report, indent=2, ensure_ascii=False))
    else:
        if report["passed"]:
            print(
                f"[PASS] {report['drawio']} passed all structural & geometric draw.io QA gates "
                f"(pages={report['page_count']}, violations=0)."
            )
        else:
            print(
                f"[FAIL] {report['drawio']} failed draw.io QA with {report['violation_count']} violation(s):"
            )
            for v in report["violations"]:
                print(f"  - [{v['gate']}] {v['location']}: {v['detail']}")

    return 0 if report["passed"] else 1


if __name__ == "__main__":
    sys.exit(main())
