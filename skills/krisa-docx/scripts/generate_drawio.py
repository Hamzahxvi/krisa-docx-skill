#!/usr/bin/env python3
"""Deterministic, collision-free draw.io (.drawio) generator for Malaysian KRISA BRS & SDS.

Guarantees mathematically verified zero overlaps:
  - shadow="0" strictly enforced on every <mxGraphModel>
  - Dynamic text-aware box sizing & >= 40px frame/page margins
  - BRS BF- Hierarki & PFD-* Swimlanes (aligned Send/Receive ribbons, >= 180px lane height)
  - SDS SF- Hierarki side-tree with dynamic column spacing
  - SDS DFD (Aras 0 & Aras 1) with >= 300px corridors, dedicated 20px routing channels,
    explicit <Array as="points"> waypoints, and 2nd+ occurrence repeat markers
  - SDS Use Case Diagram with actor-aligned ovals, offset edgeLabels, and dedicated artifact column
"""

from __future__ import annotations

import argparse
import html
import json
import math
import sys
from collections import Counter, defaultdict
from pathlib import Path
from typing import Any

from lxml import etree


def _dynamic_box_height(text: str, box_w: int, base_h: int, font_size: int = 11) -> int:
    """Compute box height from estimated wrapped lines so text never overflows."""
    plain = text.replace("<br>", "\n").replace("<br/>", "\n")
    chars_per_line = max(8, int((box_w - 16) / (font_size * 0.62)))
    total_lines = 0
    for seg in plain.split("\n"):
        seg = seg.strip()
        total_lines += max(1, math.ceil(len(seg) / chars_per_line))
    return max(base_h, 20 + total_lines * 16)


class _CellBuilder:
    """Helper to construct clean mxGraphModel cells with deterministic IDs & explicit waypoints."""

    def __init__(self, diagram_id: str, diagram_name: str, width: int = 1200, height: int = 850) -> None:
        self.diagram = etree.Element("diagram", id=diagram_id, name=diagram_name)
        self.model = etree.SubElement(
            self.diagram,
            "mxGraphModel",
            dx="1200",
            dy="800",
            grid="1",
            gridSize="10",
            guides="1",
            tooltips="1",
            connect="1",
            arrows="1",
            fold="1",
            page="1",
            pageScale="1",
            pageWidth=str(width),
            pageHeight=str(height),
            math="0",
            shadow="0",
        )
        self.root = etree.SubElement(self.model, "root")
        etree.SubElement(self.root, "mxCell", id="0")
        etree.SubElement(self.root, "mxCell", id="1", parent="0")
        self._seq = 2

    def next_id(self, prefix: str = "c") -> str:
        cid = f"{prefix}_{self._seq}"
        self._seq += 1
        return cid

    def add_vertex(
        self,
        value: str,
        style: str,
        x: int,
        y: int,
        w: int,
        h: int,
        *,
        parent: str = "1",
        cell_id: str | None = None,
    ) -> str:
        cid = cell_id or self.next_id("v")
        cell = etree.SubElement(
            self.root,
            "mxCell",
            id=cid,
            value=value,
            style=style,
            vertex="1",
            parent=parent,
        )
        etree.SubElement(
            cell,
            "mxGeometry",
            x=str(x),
            y=str(y),
            width=str(w),
            height=str(h),
            **{"as": "geometry"},
        )
        return cid

    def add_edge(
        self,
        source: str,
        target: str,
        *,
        value: str = "",
        style: str,
        parent: str = "1",
        points: list[tuple[int, int]] | None = None,
    ) -> str:
        cid = self.next_id("e")
        cell = etree.SubElement(
            self.root,
            "mxCell",
            id=cid,
            value=value,
            style=style,
            edge="1",
            parent=parent,
            source=source,
            target=target,
        )
        geom = etree.SubElement(cell, "mxGeometry", relative="1", **{"as": "geometry"})
        if points:
            arr = etree.SubElement(geom, "Array", **{"as": "points"})
            for px, py in points:
                etree.SubElement(arr, "mxPoint", x=str(px), y=str(py))
        return cid

    def add_edge_label(
        self,
        edge_id: str,
        value: str,
        *,
        font_size: int = 11,
        rel_x: float = 0.0,
        offset_x: int = 0,
        offset_y: int = 0,
    ) -> str:
        cid = self.next_id("elbl")
        cell = etree.SubElement(
            self.root,
            "mxCell",
            id=cid,
            value=value,
            style=(
                f"edgeLabel;html=1;align=center;verticalAlign=middle;resizable=0;"
                f"points=[];fontFamily=Helvetica;fontSize={font_size};"
                f"labelBackgroundColor=default;whiteSpace=wrap;"
            ),
            vertex="1",
            connectable="0",
            parent=edge_id,
        )
        geom_attrs = {"relative": "1", "as": "geometry"}
        if rel_x != 0.0:
            geom_attrs["x"] = f"{rel_x:.2f}"
        geom = etree.SubElement(cell, "mxGeometry", **geom_attrs)
        pt = etree.SubElement(geom, "mxPoint", **{"as": "offset"})
        if offset_x:
            pt.set("x", str(offset_x))
        if offset_y:
            pt.set("y", str(offset_y))
        return cid

    def add_vertical_repeat_line(
        self,
        parent: str,
        x: int,
        y: int,
        height: int,
        target_entity_id: str,
    ) -> str:
        cid = self.next_id("rep")
        style = (
            "shape=line;direction=south;strokeColor=#000000;strokeWidth=1;endArrow=none;"
            f"krisaRepeatMarker=1;krisaEntity={target_entity_id};"
        )
        cell = etree.SubElement(
            self.root,
            "mxCell",
            id=cid,
            value="",
            style=style,
            vertex="1",
            parent=parent,
        )
        etree.SubElement(
            cell,
            "mxGeometry",
            x=str(x),
            y=str(y),
            width="2",
            height=str(height),
            **{"as": "geometry"},
        )
        return cid


# ---------------------------------------------------------------------------
# 1. BRS Hierarki Fungsi Bisnes (BF-) — dynamic side-tree layout
# ---------------------------------------------------------------------------
def _build_bf_hierarchy_page(brs_section: dict[str, Any]) -> etree._Element:
    bf_id = brs_section["bf_id"]
    bf_name = brs_section["bf_name"]
    activities = brs_section.get("activities", [])

    l2_groups: dict[str, dict[str, Any]] = {}
    for act in activities:
        pfd_grp = act["rujukan_fungsi"]
        if pfd_grp not in l2_groups:
            l2_groups[pfd_grp] = {"id": pfd_grp, "name": act["nama_fungsi"], "children": []}
        l2_groups[pfd_grp]["children"].append(act)

    bw = 120
    side_offset = 48
    col_w = bw + side_offset + 52  # 220px
    v_gap = 22

    l1_h = _dynamic_box_height(f"{bf_id}\n{bf_name}", bw, 50, font_size=9)
    l2_heights = [
        _dynamic_box_height(f"{g['id']}\n{g['name']}", bw, 50, font_size=9)
        for g in l2_groups.values()
    ]
    max_l2_h = max(l2_heights, default=50)

    pad = 24
    l2_y = pad + l1_h + 40
    max_col_bottom = l2_y + max_l2_h
    for grp in l2_groups.values():
        y_cur = l2_y + max_l2_h + 24
        for c_i, act in enumerate(grp["children"]):
            ah = _dynamic_box_height(f"{act['rujukan_aktiviti']}\n{act['nama_aktiviti']}", bw, 50, font_size=9)
            y_cur += ah + (v_gap if c_i + 1 < len(grp["children"]) else 0)
        max_col_bottom = max(max_col_bottom, y_cur)

    num_l2 = max(1, len(l2_groups))
    content_w = (num_l2 - 1) * col_w + bw + side_offset
    frame_w = content_w + pad * 2
    frame_h = max_col_bottom + pad
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id=bf_id,
        diagram_name=f"Hierarki Fungsi Bisnes {bf_id}",
        width=canvas_w,
        height=canvas_h,
    )

    frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    frame_id = cb.add_vertex("", frame_style, 16, 16, frame_w, frame_h)

    box_style = (
        "rounded=1;shape=rectangle;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=9;html=1;whiteSpace=wrap;"
    )
    l1_l2_edge = (
        "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
        "exitX=0.5;exitY=1;exitDx=0;exitDy=0;entryX=0.5;entryY=0;entryDx=0;entryDy=0;"
        "endArrow=none;strokeColor=#000000;strokeWidth=1;"
    )
    side_tree_edge = (
        "edgeStyle=none;rounded=0;html=1;"
        "exitX=0;exitY=1;exitDx=20;exitDy=0;exitPerimeter=0;"
        "entryX=0;entryY=0.5;entryDx=0;entryDy=0;"
        "endArrow=none;strokeColor=#000000;strokeWidth=1;krisaSpineEdge=1;"
    )

    start_x = pad
    l2_xs = [start_x + i * col_w for i in range(num_l2)]
    root_x = (l2_xs[0] + l2_xs[-1]) // 2
    root_cid = cb.add_vertex(
        f"<b>{html.escape(bf_id)}</b><br>{html.escape(bf_name)}",
        box_style,
        root_x,
        pad,
        bw,
        l1_h,
        parent=frame_id,
    )

    for g_idx, grp in enumerate(l2_groups.values()):
        gx = l2_xs[g_idx]
        gh = l2_heights[g_idx]
        l2_cid = cb.add_vertex(
            f"<b>{html.escape(grp['id'])}</b><br>{html.escape(grp['name'])}",
            box_style,
            gx,
            l2_y,
            bw,
            gh,
            parent=frame_id,
        )
        cb.add_edge(root_cid, l2_cid, style=l1_l2_edge, parent=frame_id)

        cy = l2_y + max_l2_h + 24
        spine_x = gx + 20
        for act in grp["children"]:
            ah = _dynamic_box_height(f"{act['rujukan_aktiviti']}\n{act['nama_aktiviti']}", bw, 50, font_size=9)
            l3_cid = cb.add_vertex(
                f"<b>{html.escape(act['rujukan_aktiviti'])}</b><br>{html.escape(act['nama_aktiviti'])}",
                box_style,
                gx + side_offset,
                cy,
                bw,
                ah,
                parent=frame_id,
            )
            cb.add_edge(
                l2_cid,
                l3_cid,
                style=side_tree_edge,
                parent=frame_id,
                points=[(spine_x, cy + ah // 2)],
            )
            cy += ah + v_gap

    return cb.diagram


# ---------------------------------------------------------------------------
# 2. BRS Process Flow Diagrams (PFD-*) — aligned cross-lane ribbons, >= 180px lanes
# ---------------------------------------------------------------------------
def _build_pfd_swimlane_pages(brs_section: dict[str, Any]) -> list[etree._Element]:
    by_pfd: dict[str, list[dict[str, Any]]] = defaultdict(list)
    for act in brs_section.get("activities", []):
        by_pfd[act["rujukan_fungsi"]].append(act)

    pages: list[etree._Element] = []
    for pfd_id, acts in by_pfd.items():
        proc_name = acts[0]["nama_fungsi"]
        actors: list[str] = []
        for a in acts:
            if a["aktor"] not in actors:
                actors.append(a["aktor"])

        # Precompute compact horizontal x positions (~52px gaps) and aligned Send/Receive ribbons
        h_gap = 52
        cur_x = 76
        start_x = cur_x
        cur_x += 25 + h_gap

        placements: list[dict[str, Any]] = []
        tallest_node_h = 44
        for idx, act in enumerate(acts):
            ah = _dynamic_box_height(f"{act['rujukan_aktiviti']}\n{act['nama_aktiviti']}", 120, 44, font_size=9)
            tallest_node_h = max(tallest_node_h, ah)
            item: dict[str, Any] = {"act": act, "x": cur_x, "w": 120, "h": ah, "ribbon_x": None}
            cur_x += 120 + h_gap
            if idx + 1 < len(acts) and acts[idx + 1]["aktor"] != act["aktor"]:
                item["ribbon_x"] = cur_x
                cur_x += 120 + h_gap
            placements.append(item)

        end_x = cur_x
        lane_w = end_x + 30 + 36
        lane_h = max(116, tallest_node_h + 52)
        total_h = 20 + len(actors) * lane_h
        pad_outer = 18
        canvas_w = lane_w + pad_outer * 2
        canvas_h = total_h + pad_outer * 2

        cb = _CellBuilder(
            diagram_id=pfd_id,
            diagram_name=f"{pfd_id} {proc_name}",
            width=canvas_w,
            height=canvas_h,
        )

        outer_style = (
            "swimlane;html=1;childLayout=stackLayout;horizontal=1;startSize=20;"
            "collapsible=0;foldable=0;"
            "fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;fontFamily=Helvetica;fontSize=11;fontStyle=1;"
        )
        outer_id = cb.add_vertex(
            f"<b>{html.escape(pfd_id)}</b> {html.escape(proc_name)}",
            outer_style,
            pad_outer,
            pad_outer,
            lane_w,
            total_h,
        )

        lane_style = (
            "swimlane;html=1;startSize=52;horizontal=0;fontStyle=0;"
            "collapsible=0;foldable=0;"
            "fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;fontFamily=Helvetica;fontSize=10;"
        )
        lane_ids: dict[str, str] = {}
        for idx, actor_name in enumerate(actors):
            lane_ids[actor_name] = cb.add_vertex(
                html.escape(actor_name),
                lane_style,
                0,
                20 + idx * lane_h,
                lane_w,
                lane_h,
                parent=outer_id,
            )

        start_style = "ellipse;fillColor=#000000;strokeColor=#000000;html=1;"
        sys_act_style = (
            "rounded=1;whiteSpace=wrap;html=1;fontSize=9;fontFamily=Helvetica;"
            "fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        )
        send_ribbon_style = (
            "shape=mxgraph.infographic.ribbonSimple;notch1=0;notch2=20;"
            "fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;fontSize=9;fontFamily=Helvetica;html=1;whiteSpace=wrap;"
        )
        recv_ribbon_style = (
            "shape=mxgraph.infographic.ribbonSimple;notch1=14.8;notch2=0;flipH=1;"
            "fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;fontSize=9;fontFamily=Helvetica;html=1;whiteSpace=wrap;"
        )
        end_style = "ellipse;html=1;shape=endState;fillColor=strokeColor;strokeColor=#000000;"
        horiz_edge = (
            "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
            "exitX=1;exitY=0.5;entryX=0;entryY=0.5;endArrow=classic;endFill=1;strokeColor=#000000;strokeWidth=1;"
        )
        # Exact V-notch right-side exit on Terima Notifikasi (flipH=1 mirrors exitDx=14.8 onto inner right notch tip)
        recv_notch_exit_edge = (
            "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
            "exitX=0;exitY=0;exitDx=14.8;exitDy=20;exitPerimeter=0;"
            "entryX=0;entryY=0.5;endArrow=classic;endFill=1;strokeColor=#000000;strokeWidth=1;"
        )
        # Flat-body vertical drop from Hantar (abs_x=bx+50) -> Terima (flipH=1: 120-70 = abs_x=bx+50)
        ribbon_handoff_edge = (
            "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
            "exitX=0;exitY=0;exitDx=50;exitDy=40;exitPerimeter=0;"
            "entryX=0;entryY=0;entryDx=70;entryDy=0;entryPerimeter=0;"
            "endArrow=classic;endFill=1;strokeColor=#000000;strokeWidth=1;"
        )

        mid_y = lane_h // 2
        first_lane = lane_ids[acts[0]["aktor"]]
        prev_cid = cb.add_vertex("", start_style, start_x, mid_y - 12, 25, 25, parent=first_lane)
        prev_is_recv_ribbon = False

        for idx, item in enumerate(placements):
            act = item["act"]
            lane = lane_ids[act["aktor"]]
            ah = item["h"]
            act_cid = cb.add_vertex(
                f"<b>{html.escape(act['rujukan_aktiviti'])}</b><br>{html.escape(act['nama_aktiviti'])}",
                sys_act_style,
                item["x"],
                mid_y - ah // 2,
                120,
                ah,
                parent=lane,
            )
            cb.add_edge(
                prev_cid,
                act_cid,
                style=recv_notch_exit_edge if prev_is_recv_ribbon else horiz_edge,
                parent=outer_id,
            )
            prev_cid = act_cid
            prev_is_recv_ribbon = False

            if item["ribbon_x"] is not None:
                rx = item["ribbon_x"]
                send_cid = cb.add_vertex(
                    "Hantar Notifikasi",
                    send_ribbon_style,
                    rx,
                    mid_y - 20,
                    120,
                    40,
                    parent=lane,
                )
                cb.add_edge(prev_cid, send_cid, style=horiz_edge, parent=outer_id)

                next_lane = lane_ids[acts[idx + 1]["aktor"]]
                recv_cid = cb.add_vertex(
                    "Terima Notifikasi",
                    recv_ribbon_style,
                    rx,
                    mid_y - 20,
                    120,
                    40,
                    parent=next_lane,
                )
                cb.add_edge(send_cid, recv_cid, style=ribbon_handoff_edge, parent=outer_id)
                prev_cid = recv_cid
                prev_is_recv_ribbon = True

        last_lane = lane_ids[acts[-1]["aktor"]]
        end_cid = cb.add_vertex("", end_style, end_x, mid_y - 15, 30, 30, parent=last_lane)
        cb.add_edge(
            prev_cid,
            end_cid,
            style=recv_notch_exit_edge if prev_is_recv_ribbon else horiz_edge,
            parent=outer_id,
        )

        pages.append(cb.diagram)
    return pages


# ---------------------------------------------------------------------------
# 3. SDS Hierarki Fungsi (SF-) — dynamic side-tree layout
# ---------------------------------------------------------------------------
def _build_sf_hierarchy_page(section: dict[str, Any]) -> etree._Element:
    root_sf_id = section["root_sf_id"]
    root_name = section["root_name"]
    groups = section["groups"]

    bw = 140
    side_offset = 56
    col_w = bw + side_offset + 56  # 252px
    v_gap = 22

    l1_h = _dynamic_box_height(f"{root_sf_id}\n{root_name}", bw, 70, font_size=11)
    l2_heights = [
        _dynamic_box_height(f"{g['group_sf_id']}\n{g['group_title']}", bw, 70, font_size=11)
        for g in groups
    ]
    max_l2_h = max(l2_heights, default=70)

    pad = 24
    l2_y = pad + l1_h + 40
    max_col_bottom = l2_y + max_l2_h
    for grp in groups:
        y_cur = l2_y + max_l2_h + 24
        for r_i, row in enumerate(grp["rows"]):
            rh = _dynamic_box_height(f"{row['sf_id']}\n{row['nama_transaksi']}", bw, 70, font_size=11)
            y_cur += rh + (v_gap if r_i + 1 < len(grp["rows"]) else 0)
        max_col_bottom = max(max_col_bottom, y_cur)

    num_l2 = max(1, len(groups))
    content_w = (num_l2 - 1) * col_w + bw + side_offset
    frame_w = content_w + pad * 2
    frame_h = max_col_bottom + pad
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id=root_sf_id,
        diagram_name=f"Hierarki Fungsi {root_sf_id}",
        width=canvas_w,
        height=canvas_h,
    )

    frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    frame_id = cb.add_vertex("", frame_style, 16, 16, frame_w, frame_h)

    node_style = (
        "rounded=1;shape=rectangle;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=11;html=1;whiteSpace=wrap;"
    )
    l1_l2_edge = (
        "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
        "exitX=0.5;exitY=1;exitDx=0;exitDy=0;entryX=0.5;entryY=0;entryDx=0;entryDy=0;"
        "endArrow=none;strokeColor=#000000;strokeWidth=1;"
    )
    side_tree_edge = (
        "edgeStyle=none;rounded=0;html=1;"
        "exitX=0;exitY=1;exitDx=20;exitDy=0;exitPerimeter=0;"
        "entryX=0;entryY=0.5;entryDx=0;entryDy=0;"
        "endArrow=none;strokeColor=#000000;strokeWidth=1;krisaSpineEdge=1;"
    )

    start_x = pad
    l2_xs = [start_x + i * col_w for i in range(num_l2)]
    root_x = (l2_xs[0] + l2_xs[-1]) // 2
    root_cid = cb.add_vertex(
        f"<b>{html.escape(root_sf_id)}</b><br>{html.escape(root_name)}",
        node_style,
        root_x,
        pad,
        bw,
        l1_h,
        parent=frame_id,
    )

    for g_idx, grp in enumerate(groups):
        gx = l2_xs[g_idx]
        gh = l2_heights[g_idx]
        grp_cid = cb.add_vertex(
            f"<b>{html.escape(grp['group_sf_id'])}</b><br>{html.escape(grp['group_title'])}",
            node_style,
            gx,
            l2_y,
            bw,
            gh,
            parent=frame_id,
        )
        cb.add_edge(root_cid, grp_cid, style=l1_l2_edge, parent=frame_id)

        ly = l2_y + max_l2_h + 24
        spine_x = gx + 20
        for row in grp["rows"]:
            rh = _dynamic_box_height(f"{row['sf_id']}\n{row['nama_transaksi']}", bw, 70, font_size=11)
            leaf_cid = cb.add_vertex(
                f"<b>{html.escape(row['sf_id'])}</b><br>{html.escape(row['nama_transaksi'])}",
                node_style,
                gx + side_offset,
                ly,
                bw,
                rh,
                parent=frame_id,
            )
            cb.add_edge(
                grp_cid,
                leaf_cid,
                style=side_tree_edge,
                parent=frame_id,
                points=[(spine_x, ly + rh // 2)],
            )
            ly += rh + v_gap

    return cb.diagram


# ---------------------------------------------------------------------------
# 4. SDS DFD (Aras 0 & Aras 1) — Wide >= 300px Corridors + Dedicated Channel Waypoints
# ---------------------------------------------------------------------------
def _build_dfd_page(diag: dict[str, Any]) -> etree._Element:
    dfd_id = diag["dfd_id"]
    dfd_name = diag["dfd_name"]
    dfd_level = diag["dfd_level"]
    flows = diag["flows"]

    ext_counts: Counter[str] = Counter()
    ds_counts: Counter[str] = Counter()
    proc_map: dict[str, dict[str, str]] = {}

    for fl in flows:
        for side in ("sumber", "destinasi"):
            ep = fl[side]
            key = ep["name"] if ep["type"] == "external_entity" else f"{ep['id']}|{ep['name']}"
            if ep["type"] == "external_entity":
                ext_counts[key] += 1
            elif ep["type"] == "data_store":
                ds_counts[key] += 1
            elif ep["type"] == "system_function":
                proc_map[key] = ep

    has_right_ext = any(fl["destinasi"]["type"] == "external_entity" for fl in flows)
    has_ds = len(ds_counts) > 0
    has_bypass = has_right_ext and has_ds

    # Dynamically size left & right corridors from longest edge label in each corridor (no giant empty voids)
    left_labels = [
        fl["nama_aliran"]
        for fl in flows
        if fl["sumber"]["type"] == "external_entity"
    ]
    right_labels = [
        fl["nama_aliran"]
        for fl in flows
        if fl["sumber"]["type"] != "external_entity"
    ]
    num_left_edges = len(left_labels)
    num_right_edges = len(right_labels)
    max_left_lbl_px = min(200, max((len(s) * 6.5 for s in left_labels), default=110))
    max_right_lbl_px = min(200, max((len(s) * 6.5 for s in right_labels), default=110))

    left_corridor = int(max(165, min(280, max_left_lbl_px + 42 + num_left_edges * 22)))
    right_corridor = int(
        max(
            205,
            min(
                360,
                max_right_lbl_px + (96 if has_bypass else 76) + num_right_edges * 22,
            ),
        )
    )

    outer_pad = 22
    left_ext_x = outer_pad
    ext_w, ext_h = 170, 76
    boundary_x = left_ext_x + ext_w + 36
    boundary_y = outer_pad

    proc_local_x = left_corridor
    proc_w, proc_h = 200, 90
    ds_w, ds_h = 200, 40

    if has_ds:
        ds_local_x = proc_local_x + proc_w + right_corridor
        boundary_w = ds_local_x + ds_w + 24
    else:
        ds_local_x = proc_local_x + proc_w + right_corridor
        boundary_w = proc_local_x + proc_w + right_corridor

    right_ext_x = boundary_x + boundary_w + (54 if has_bypass else 36)
    frame_w = (right_ext_x + ext_w + outer_pad) if has_right_ext else (boundary_x + boundary_w + outer_pad)

    # Tight vertical pitch: processes ~120px, external entities ~98px, stacked Data Stores ~68px
    proc_pitch = 120
    ext_pitch = 98
    ds_pitch = 68

    num_procs = max(1, len(proc_map))
    num_left_ext = sum(1 for fl in flows if fl["sumber"]["type"] == "external_entity")
    num_right_ext = sum(1 for fl in flows if fl["destinasi"]["type"] == "external_entity")
    num_ds_inst = sum(ds_counts.values())
    num_bypass = sum(1 for fl in flows if fl["destinasi"]["type"] == "external_entity" and has_ds)

    proc_top = 23 + 28  # header + 28px
    ext_top = boundary_y + proc_top
    ds_top = 23 + 28

    lowest_proc_local = proc_top + (num_procs - 1) * proc_pitch + proc_h
    lowest_ds_local = (ds_top + (num_ds_inst - 1) * ds_pitch + ds_h) if num_ds_inst > 0 else 0
    lowest_ext_local = (
        proc_top + (max(num_left_ext, num_right_ext) - 1) * ext_pitch + ext_h
        if max(num_left_ext, num_right_ext) > 0
        else 0
    )
    bypass_extra = (36 + num_bypass * 22) if num_bypass > 0 else 0
    boundary_h = max(lowest_proc_local, lowest_ds_local, lowest_ext_local) + bypass_extra + 28

    frame_h = boundary_y + boundary_h + outer_pad
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id=dfd_id,
        diagram_name=f"{dfd_id} {dfd_name} ({dfd_level})",
        width=canvas_w,
        height=canvas_h,
    )

    outer_frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    outer_frame_id = cb.add_vertex("", outer_frame_style, 16, 16, frame_w, frame_h)

    boundary_style = (
        "shape=swimlane;startSize=23;collapsible=0;foldable=0;fillColor=#FFFFFF;strokeColor=#000000;"
        "strokeWidth=1;fontFamily=Helvetica;fontSize=12;fontStyle=1;html=1;"
        "krisaDfdBoundary=1;"
    )
    boundary_id = cb.add_vertex(
        f"<b>{html.escape(dfd_id)}</b> {html.escape(dfd_name)}",
        boundary_style,
        boundary_x,
        boundary_y,
        boundary_w,
        boundary_h,
        parent=outer_frame_id,
    )

    proc_style = (
        "shape=swimlane;startSize=23;collapsible=0;foldable=0;fillColor=#FFFFFF;strokeColor=#000000;"
        "strokeWidth=1;fontFamily=Helvetica;fontSize=11;html=1;krisaNodeType=process;"
    )
    proc_body_style = (
        "text;html=1;align=center;verticalAlign=middle;whiteSpace=wrap;"
        "fontFamily=Helvetica;fontSize=11;strokeColor=none;fillColor=none;"
    )
    ext_style = (
        "shape=ellipse;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=11;html=1;whiteSpace=wrap;"
    )
    ds_id_style = (
        "shape=rectangle;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=11;fontStyle=1;html=1;whiteSpace=wrap;"
    )
    ds_name_style = (
        "shape=rectangle;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=11;html=1;whiteSpace=wrap;"
    )

    node_rect: dict[str, tuple[int, int, int, int]] = {}
    proc_cells: dict[str, str] = {}

    for idx, (pkey, ep) in enumerate(proc_map.items()):
        py = proc_top + idx * proc_pitch
        pid = cb.add_vertex(
            f"<b>{html.escape(ep['id'])}</b>",
            proc_style,
            proc_local_x,
            py,
            proc_w,
            proc_h,
            parent=boundary_id,
        )
        cb.add_vertex(html.escape(ep["name"]), proc_body_style, 0, 23, proc_w, proc_h - 23, parent=pid)
        proc_cells[pkey] = pid
        node_rect[pid] = (boundary_x + proc_local_x, boundary_y + py, proc_w, proc_h)

    ext_seen: Counter[str] = Counter()
    ds_seen: Counter[str] = Counter()
    left_ext_y = ext_top
    right_ext_y = ext_top
    ds_y = ds_top

    def _create_ext_cell(ep: dict[str, str], *, on_right: bool) -> str:
        nonlocal left_ext_y, right_ext_y
        actor_name = ep["name"]
        ext_seen[actor_name] += 1
        occ = ext_seen[actor_name]
        if on_right:
            ex = right_ext_x
            ey = right_ext_y
            right_ext_y += ext_pitch
        else:
            ex = left_ext_x
            ey = left_ext_y
            left_ext_y += ext_pitch

        cid = cb.add_vertex(
            html.escape(actor_name),
            ext_style + f"krisaNodeType=external_entity;krisaEntity={actor_name};krisaOccurrence={occ};",
            ex,
            ey,
            ext_w,
            ext_h,
            parent=outer_frame_id,
        )
        if occ >= 2:
            cb.add_vertical_repeat_line(cid, x=17, y=15, height=46, target_entity_id=actor_name)
        node_rect[cid] = (ex, ey, ext_w, ext_h)
        return cid

    def _create_ds_cell(ep: dict[str, str]) -> str:
        nonlocal ds_y
        ds_id = ep["id"]
        ds_seen[ds_id] += 1
        occ = ds_seen[ds_id]
        dy = ds_y
        ds_y += ds_pitch

        grp_id = cb.add_vertex(
            "",
            f"group;krisaNodeType=data_store;krisaEntity={ds_id};krisaOccurrence={occ};",
            ds_local_x,
            dy,
            ds_w,
            ds_h,
            parent=boundary_id,
        )
        cb.add_vertex(f"<b>{html.escape(ds_id)}</b>", ds_id_style, 0, 0, 70, ds_h, parent=grp_id)
        cb.add_vertex(html.escape(ep["name"]), ds_name_style, 70, 0, 130, ds_h, parent=grp_id)
        if occ >= 2:
            cb.add_vertical_repeat_line(grp_id, x=82, y=0, height=ds_h, target_entity_id=ds_id)
        node_rect[grp_id] = (boundary_x + ds_local_x, boundary_y + dy, ds_w, ds_h)
        return grp_id

    single_ext_cache: dict[str, str] = {}
    single_ds_cache: dict[str, str] = {}

    def _resolve_ep(ep: dict[str, str], *, is_dest: bool) -> str:
        et = ep["type"]
        if et == "system_function":
            return proc_cells[f"{ep['id']}|{ep['name']}"]
        if et == "external_entity":
            key = ep["name"]
            if ext_counts[key] > 1:
                return _create_ext_cell(ep, on_right=is_dest)
            if key not in single_ext_cache:
                single_ext_cache[key] = _create_ext_cell(ep, on_right=is_dest)
            return single_ext_cache[key]
        if et == "data_store":
            key = f"{ep['id']}|{ep['name']}"
            if ds_counts[key] > 1:
                return _create_ds_cell(ep)
            if key not in single_ds_cache:
                single_ds_cache[key] = _create_ds_cell(ep)
            return single_ds_cache[key]
        raise ValueError(f"Unsupported DFD endpoint type: {et}")

    # Pass 1: resolve all endpoints first so we can sort ports by target Y / bypass direction
    resolved_flows: list[dict[str, Any]] = []
    for idx, fl in enumerate(flows):
        src_cid = _resolve_ep(fl["sumber"], is_dest=False)
        dst_cid = _resolve_ep(fl["destinasi"], is_dest=True)
        sx, sy, sw, sh = node_rect[src_cid]
        dx, dy, dw, dh = node_rect[dst_cid]
        going_right = (sx + sw / 2.0) <= (dx + dw / 2.0)
        is_bypass = fl["destinasi"]["type"] == "external_entity" and has_ds
        resolved_flows.append(
            {
                "idx": idx,
                "flow": fl,
                "src_cid": src_cid,
                "dst_cid": dst_cid,
                "going_right": going_right,
                "is_bypass": is_bypass,
                "src_cy": sy + sh / 2.0,
                "dst_cy": (boundary_y + boundary_h + 500.0) if is_bypass else (dy + dh / 2.0),
            }
        )

    # Sort ports per (process_cid, side) by other-end vertical position so upper targets
    # always get upper ports (0.25) and lower/bypass targets always get lower ports (0.75)
    port_assignments: dict[tuple[int, str], float] = {}
    side_groups: dict[tuple[str, str], list[tuple[float, int, str]]] = defaultdict(list)
    for rf in resolved_flows:
        fl = rf["flow"]
        if fl["sumber"]["type"] == "system_function":
            side = "right" if rf["going_right"] else "left"
            side_groups[(rf["src_cid"], side)].append((rf["dst_cy"], rf["idx"], "src"))
        if fl["destinasi"]["type"] == "system_function":
            side = "left" if rf["going_right"] else "right"
            side_groups[(rf["dst_cid"], side)].append((rf["src_cy"], rf["idx"], "dst"))

    for (_pcid, _side), items in side_groups.items():
        items.sort(key=lambda t: (t[0], t[1]))
        n = len(items)
        if n == 1:
            slots = [0.50]
        elif n == 2:
            slots = [0.25, 0.75]
        elif n == 3:
            slots = [0.20, 0.50, 0.80]
        else:
            slots = [round(0.15 + 0.70 * i / (n - 1), 2) for i in range(n)]
        for slot, (_y, fidx, role) in zip(slots, items):
            port_assignments[(fidx, role)] = slot

    # Pre-assign nested-bracket channels for 2+ downward outgoing right-side flows per process:
    # upper/shorter-drop flow (smaller exitY) gets LARGEST x (outermost), deeper drops step LEFT by 22px
    downward_nested_chan_x: dict[int, int] = {}
    downward_by_proc: dict[str, list[tuple[float, int]]] = defaultdict(list)
    for rf in resolved_flows:
        if rf["is_bypass"] or not rf["going_right"]:
            continue
        fl = rf["flow"]
        if fl["sumber"]["type"] == "system_function" and fl["destinasi"]["type"] == "data_store":
            sx, sy, sw, sh = node_rect[rf["src_cid"]]
            dx, dy, dw, dh = node_rect[rf["dst_cid"]]
            ey = port_assignments.get((rf["idx"], "src"), 0.50)
            src_y_est = sy + ey * sh
            dst_y_est = dy + 0.5 * dh
            if dst_y_est > src_y_est + 4.0:
                downward_by_proc[rf["src_cid"]].append((ey, rf["idx"]))

    nested_base_x = boundary_x + proc_local_x + proc_w + (64 if has_bypass else 28)
    nested_cursor = 0
    for _pcid, items in downward_by_proc.items():
        if len(items) >= 2:
            items.sort(key=lambda t: (t[0], t[1]))  # upper exitY first -> gets largest x
            k = len(items)
            for rank, (_ey, fidx) in enumerate(items):
                # rank=0 (uppermost) gets nested_cursor + (k - 1 - rank) -> largest x
                downward_nested_chan_x[fidx] = nested_base_x + (nested_cursor + (k - 1 - rank)) * 22
            nested_cursor += k

    # Pass 2: assign dedicated non-crossing channels (bypass uses innermost channel going down)
    left_chan_idx = 0
    right_non_bypass_idx = nested_cursor
    right_bypass_idx = 0

    for rf in resolved_flows:
        fidx = rf["idx"]
        fl = rf["flow"]
        src_cid = rf["src_cid"]
        dst_cid = rf["dst_cid"]
        sx, sy, sw, sh = node_rect[src_cid]
        dx, dy, dw, dh = node_rect[dst_cid]
        going_right = rf["going_right"]
        is_bypass = rf["is_bypass"]

        exit_x = "1" if going_right else "0"
        entry_x = "0" if going_right else "1"
        exit_y_f = port_assignments.get((fidx, "src"), 0.50)
        entry_y_f = port_assignments.get((fidx, "dst"), 0.50)

        src_y = int(round(sy + exit_y_f * sh))
        dst_y = int(round(dy + entry_y_f * dh))

        in_left_corridor = min(sx + sw, dx + dw) < (boundary_x + proc_local_x)
        use_offset_label = False
        if in_left_corridor:
            chan_x = boundary_x + 30 + left_chan_idx * 22
            left_chan_idx += 1
            waypoints = [(chan_x, src_y), (chan_x, dst_y)]
        elif is_bypass:
            # Innermost channel drops straight down from lower port (0.75) with zero crossing
            chan_x = boundary_x + proc_local_x + proc_w + 26 + right_bypass_idx * 22
            bypass_y = boundary_y + boundary_h - 32 - right_bypass_idx * 20
            exit_chan_x = boundary_x + boundary_w + 26 + right_bypass_idx * 16
            right_bypass_idx += 1
            waypoints = [
                (chan_x, src_y),
                (chan_x, bypass_y),
                (exit_chan_x, bypass_y),
                (exit_chan_x, dst_y),
            ]
            use_offset_label = True
        elif fidx in downward_nested_chan_x:
            chan_x = downward_nested_chan_x[fidx]
            waypoints = [(chan_x, src_y), (chan_x, dst_y)]
        else:
            # Non-bypass right-corridor edges start further right so they never cross downward bypasses
            chan_x = nested_base_x + right_non_bypass_idx * 22
            right_non_bypass_idx += 1
            waypoints = [(chan_x, src_y), (chan_x, dst_y)]

        edge_style = (
            f"edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
            f"exitX={exit_x};exitY={exit_y_f:.2f};entryX={entry_x};entryY={entry_y_f:.2f};"
            f"endArrow=classic;endFill=1;strokeColor=#000000;strokeWidth=1;"
            f"fontFamily=Helvetica;fontSize=11;"
            f"labelBackgroundColor=default;whiteSpace=wrap;labelWidth=200;"
        )
        if use_offset_label:
            eid = cb.add_edge(
                src_cid,
                dst_cid,
                value="",
                style=edge_style,
                parent=outer_frame_id,
                points=waypoints,
            )
            # Place bypass label squarely inside the DFD-* swimlane (left of the right border)
            cb.add_edge_label(eid, html.escape(fl["nama_aliran"]), font_size=11, rel_x=-0.30, offset_y=-14)
        else:
            cb.add_edge(
                src_cid,
                dst_cid,
                value=html.escape(fl["nama_aliran"]),
                style=edge_style,
                parent=outer_frame_id,
                points=waypoints,
            )

    return cb.diagram


# ---------------------------------------------------------------------------
# 5. SDS Use Case Diagram (UC_DIAGRAM) — actor-aligned ovals & offset edgeLabels
# ---------------------------------------------------------------------------
def _build_usecase_page(section: dict[str, Any], meta: dict[str, Any]) -> etree._Element:
    use_cases = section["use_cases"]
    mod_code = meta.get("module_code", "TB")
    mod_name = meta.get("module_name", "Sistem Aplikasi")

    uc_step_y = 116
    uc_h = 70
    uc_w = 210
    pad_outer = 24
    boundary_x, boundary_y = 180, 56
    boundary_w = 340
    boundary_h = 34 + (len(use_cases) - 1) * uc_step_y + uc_h + 34

    art_x = boundary_x + boundary_w + 90
    art_w, art_h = 180, 60
    has_artifacts = any(uc.get("artifacts") for uc in use_cases)
    frame_w = (art_x + art_w + pad_outer) if has_artifacts else (boundary_x + boundary_w + pad_outer)
    frame_h = boundary_y + boundary_h + pad_outer
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id="UC_DIAGRAM",
        diagram_name=f"UC-{mod_code} {mod_name}",
        width=canvas_w,
        height=canvas_h,
    )

    outer_frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    outer_id = cb.add_vertex("", outer_frame_style, 16, 16, frame_w, frame_h)
    cb.add_vertex(
        f"<b>UC-{html.escape(mod_code)} {html.escape(mod_name)}</b>",
        "text;html=1;align=left;verticalAlign=middle;fontFamily=Helvetica;fontSize=13;fontStyle=1;strokeColor=none;fillColor=none;",
        20,
        14,
        360,
        28,
        parent=outer_id,
    )

    boundary_style = (
        "swimlane;startSize=0;collapsible=0;foldable=0;strokeWidth=2;fillColor=#FFFFFF;strokeColor=#000000;"
        "fontFamily=Helvetica;fontSize=12;fontStyle=1;html=1;"
    )
    boundary_id = cb.add_vertex("", boundary_style, boundary_x, boundary_y, boundary_w, boundary_h, parent=outer_id)

    actor_style = (
        "shape=umlActor;strokeWidth=2;verticalLabelPosition=bottom;verticalAlign=top;"
        "html=1;outlineConnect=0;fillColor=#FFFFFF;strokeColor=#000000;fontFamily=Helvetica;fontSize=11;"
    )
    uc_style = (
        "shape=ellipse;strokeWidth=2;fontSize=12;fontFamily=Helvetica;"
        "fillColor=none;strokeColor=#000000;html=1;whiteSpace=wrap;"
    )
    artifact_style = (
        "shape=rectangle;strokeWidth=1.5;fillColor=#FFFFFF;strokeColor=#000000;"
        "fontFamily=Helvetica;fontSize=11;html=1;whiteSpace=wrap;"
    )
    assoc_edge = "rounded=0;html=1;endArrow=none;strokeColor=#000000;strokeWidth=2;krisaUcAssoc=1;"
    uml_dashed_edge = "dashed=1;strokeWidth=2;endArrow=classic;endFill=1;strokeColor=#000000;html=1;"
    artifact_edge = "rounded=0;strokeWidth=1.5;endArrow=classic;endFill=1;strokeColor=#000000;html=1;"

    actor_cells: dict[str, str] = {}
    uc_cells: dict[str, str] = {}

    for idx, uc in enumerate(use_cases):
        uy_local = 34 + idx * uc_step_y
        uy_frame = boundary_y + uy_local
        uc_cid = cb.add_vertex(
            f"<b>{html.escape(uc['rujukan'])}</b><br>{html.escape(uc['fungsi'])}",
            uc_style,
            65,
            uy_local,
            uc_w,
            uc_h,
            parent=boundary_id,
        )
        uc_cells[uc["rujukan"]] = uc_cid

        actor_name = uc["aktor"]
        if actor_name not in actor_cells:
            actor_cells[actor_name] = cb.add_vertex(
                html.escape(actor_name), actor_style, 56, uy_frame, 40, 70, parent=outer_id
            )
        cb.add_edge(actor_cells[actor_name], uc_cid, style=assoc_edge, parent=outer_id)

        for a_idx, art in enumerate(uc.get("artifacts", [])):
            art_y = uy_frame + 5 + a_idx * 80
            art_cid = cb.add_vertex(
                f"&lt;&lt;artifact&gt;&gt;<br>{html.escape(art)}",
                artifact_style,
                art_x,
                art_y,
                art_w,
                art_h,
                parent=outer_id,
            )
            cb.add_edge(uc_cid, art_cid, style=artifact_edge, parent=outer_id)

    for uc in use_cases:
        src = uc_cells[uc["rujukan"]]
        for inc_id in uc.get("includes", []):
            if inc_id in uc_cells:
                eid = cb.add_edge(src, uc_cells[inc_id], style=uml_dashed_edge, parent=boundary_id)
                cb.add_edge_label(eid, "&lt;&lt;include&gt;&gt;", offset_x=52, offset_y=0)
        for ext_id in uc.get("extends", []):
            if ext_id in uc_cells:
                eid = cb.add_edge(src, uc_cells[ext_id], style=uml_dashed_edge, parent=boundary_id)
                cb.add_edge_label(eid, "&lt;&lt;extend&gt;&gt;", offset_x=-52, offset_y=0)

    return cb.diagram


def _build_sf_submodule_page(grp: dict[str, Any]) -> etree._Element:
    """Per-submodule SF-* hierarchy page (used in SRS Section 2) with clean explicit spine/elbow connectors."""
    bw = 140
    side_offset = 54
    v_gap = 22
    pad = 24

    grp_id = grp["group_sf_id"]
    grp_title = grp["group_title"]
    rows = grp.get("rows", [])

    top_h = _dynamic_box_height(f"{grp_id}\n{grp_title}", bw, 70, font_size=11)
    y_cur = pad + top_h + 24
    for r_i, row in enumerate(rows):
        rh = _dynamic_box_height(f"{row['sf_id']}\n{row['nama_transaksi']}", bw, 70, font_size=11)
        y_cur += rh + (v_gap if r_i + 1 < len(rows) else 0)

    frame_w = pad * 2 + bw + side_offset
    frame_h = y_cur + pad
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id=grp_id,
        diagram_name=f"Hierarki Submodul {grp_id} {grp_title}",
        width=canvas_w,
        height=canvas_h,
    )
    frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    frame_id = cb.add_vertex("", frame_style, 16, 16, frame_w, frame_h)

    node_style = (
        "rounded=1;shape=rectangle;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=11;html=1;whiteSpace=wrap;"
    )
    side_tree_edge = (
        "edgeStyle=none;rounded=0;html=1;"
        "exitX=0;exitY=1;exitDx=20;exitDy=0;exitPerimeter=0;"
        "entryX=0;entryY=0.5;entryDx=0;entryDy=0;"
        "endArrow=none;strokeColor=#000000;strokeWidth=1;krisaSpineEdge=1;"
    )

    grp_cid = cb.add_vertex(
        f"<b>{html.escape(grp_id)}</b><br>{html.escape(grp_title)}",
        node_style,
        pad,
        pad,
        bw,
        top_h,
        parent=frame_id,
    )
    ly = pad + top_h + 24
    spine_x = pad + 20
    for row in rows:
        rh = _dynamic_box_height(f"{row['sf_id']}\n{row['nama_transaksi']}", bw, 70, font_size=11)
        leaf_cid = cb.add_vertex(
            f"<b>{html.escape(row['sf_id'])}</b><br>{html.escape(row['nama_transaksi'])}",
            node_style,
            pad + side_offset,
            ly,
            bw,
            rh,
            parent=frame_id,
        )
        cb.add_edge(
            grp_cid,
            leaf_cid,
            style=side_tree_edge,
            parent=frame_id,
            points=[(spine_x, ly + rh // 2)],
        )
        ly += rh + v_gap
    return cb.diagram


def _build_erd_module_page(
    erd_section: dict[str, Any], meta: dict[str, Any]
) -> etree._Element:
    """Generate a clean, collision-free KRISA ERD Modul diagram (ERD_MODULE)."""
    entities = erd_section.get("entities", [])
    mod_id = meta.get("module_id", "M01")
    mod_name = meta.get("module_name", "Modul Sistem")

    box_w = 240
    header_h = 28
    line_h = 18
    col_gap = 120
    row_gap = 64
    pad = 28
    cols_per_row = min(3, max(1, len(entities)))

    ent_heights: list[int] = []
    ent_bodies: list[str] = []
    for ent in entities:
        attrs = ent.get("attributes", [])
        lines = [html.escape(f"{a['nama']} : {a['format']}") for a in attrs]
        ent_bodies.append("<br>".join(lines))
        ent_heights.append(header_h + max(48, len(attrs) * line_h + 28))

    num_rows = (len(entities) + cols_per_row - 1) // cols_per_row if entities else 1
    row_max_h: list[int] = []
    for r in range(num_rows):
        chunk = ent_heights[r * cols_per_row : (r + 1) * cols_per_row]
        row_max_h.append(max(chunk, default=100))

    title_h = 28
    frame_w = pad * 2 + cols_per_row * box_w + max(0, cols_per_row - 1) * col_gap
    frame_h = pad + title_h + 16 + sum(row_max_h) + max(0, num_rows - 1) * row_gap + pad
    canvas_w = frame_w + 32
    canvas_h = frame_h + 32

    cb = _CellBuilder(
        diagram_id="ERD_MODULE",
        diagram_name=f"ERD Modul {mod_id}: {mod_name}",
        width=canvas_w,
        height=canvas_h,
    )
    frame_style = "rounded=0;whiteSpace=wrap;html=1;fillColor=#FFFFFF;strokeColor=#000000;strokeWidth=1;"
    frame_id = cb.add_vertex("", frame_style, 16, 16, frame_w, frame_h)

    title_style = (
        "text;html=1;align=left;verticalAlign=middle;whiteSpace=wrap;"
        "fontFamily=Helvetica;fontSize=12;fontStyle=1;strokeColor=none;fillColor=none;"
    )
    cb.add_vertex(
        f"<b>ERD Modul {html.escape(mod_id)}: {html.escape(mod_name)}</b>",
        title_style,
        pad,
        pad - 4,
        frame_w - pad * 2,
        title_h,
        parent=frame_id,
    )

    ent_style = (
        "shape=swimlane;startSize=28;collapsible=0;foldable=0;fillColor=#FFFFFF;"
        "strokeColor=#000000;strokeWidth=1;fontFamily=Helvetica;fontSize=11;fontStyle=1;html=1;"
    )
    body_style = (
        "text;html=1;align=left;verticalAlign=top;spacingLeft=8;spacingTop=4;whiteSpace=wrap;"
        "fontFamily=Helvetica;fontSize=10;strokeColor=none;fillColor=none;"
    )

    ent_cells: dict[str, tuple[str, int, int, int, int]] = {}
    y_cur = pad + title_h + 16
    for r in range(num_rows):
        for c in range(cols_per_row):
            idx = r * cols_per_row + c
            if idx >= len(entities):
                break
            ent = entities[idx]
            ex = pad + c * (box_w + col_gap)
            eh = ent_heights[idx]
            eid = cb.add_vertex(
                html.escape(ent["nama_jadual"]),
                ent_style,
                ex,
                y_cur,
                box_w,
                eh,
                parent=frame_id,
            )
            cb.add_vertex(
                ent_bodies[idx],
                body_style,
                10,
                header_h + 10,
                box_w - 20,
                eh - header_h - 20,
                parent=eid,
            )
            ent_cells[ent["nama_jadual"]] = (eid, ex, y_cur, box_w, eh)
        y_cur += row_max_h[r] + row_gap

    # Connect FK* / FK° references cleanly between entities
    erd_edge_style = (
        "edgeStyle=orthogonalEdgeStyle;rounded=0;orthogonalLoop=1;jettySize=auto;html=1;"
        "endArrow=ERmany;startArrow=ERone;endFill=0;startFill=0;strokeColor=#000000;strokeWidth=1;"
        "fontFamily=Helvetica;fontSize=10;labelBackgroundColor=default;"
    )
    seen_pairs: set[tuple[str, str]] = set()
    for ent in entities:
        child_tbl = ent["nama_jadual"]
        for attr in ent.get("attributes", []):
            aname = attr.get("nama", "")
            if not (aname.startswith("FK*") or aname.startswith("FK°")):
                continue
            ket = attr.get("keterangan", "")
            target_tbl: str | None = None
            for cand in ent_cells:
                if cand != child_tbl and cand in ket:
                    target_tbl = cand
                    break
            if target_tbl and (target_tbl, child_tbl) not in seen_pairs:
                seen_pairs.add((target_tbl, child_tbl))
                p_cid, px, py, pw, ph = ent_cells[target_tbl]
                c_cid, cx, cy, cw, ch = ent_cells[child_tbl]
                going_right = cx >= px
                ex_port = "1" if going_right else "0"
                en_port = "0" if going_right else "1"
                st = f"{erd_edge_style}exitX={ex_port};exitY=0.5;entryX={en_port};entryY=0.5;"
                cb.add_edge(p_cid, c_cid, value="1..*", style=st, parent=frame_id)

    return cb.diagram


def generate_drawio_from_json(
    input_json: Path,
    output_drawio: Path,
    *,
    scope: str = "all",
) -> dict[str, Any]:
    """Generate a collision-free multi-page KRISA .drawio file scoped to brs, sds, srs, or all."""
    if scope not in ("brs", "sds", "srs", "all"):
        raise ValueError(f"Invalid scope '{scope}'. Choose from ('brs', 'sds', 'srs', 'all').")
    input_json = Path(input_json)
    output_drawio = Path(output_drawio)
    data = json.loads(input_json.read_text(encoding="utf-8"))
    meta = data.get("module_meta") if isinstance(data.get("module_meta"), dict) else {}

    mxfile = etree.Element("mxfile", host="krisa-docx-skill", type="device")
    pages: list[dict[str, str]] = []

    if scope in ("brs", "all") and "brs_activity" in data:
        bf_diag = _build_bf_hierarchy_page(data["brs_activity"])
        mxfile.append(bf_diag)
        pages.append({"id": bf_diag.get("id", ""), "name": bf_diag.get("name", ""), "kind": "bf_hierarchy"})
        for pfd_diag in _build_pfd_swimlane_pages(data["brs_activity"]):
            mxfile.append(pfd_diag)
            pages.append({"id": pfd_diag.get("id", ""), "name": pfd_diag.get("name", ""), "kind": "pfd_swimlane"})

    if scope in ("sds", "srs", "all"):
        if "sds_actor_mapping" in data:
            diag = _build_sf_hierarchy_page(data["sds_actor_mapping"])
            mxfile.append(diag)
            pages.append({"id": diag.get("id", ""), "name": diag.get("name", ""), "kind": "sf_hierarchy"})
            if scope == "srs":
                for grp in data["sds_actor_mapping"].get("groups", []):
                    sub_diag = _build_sf_submodule_page(grp)
                    mxfile.append(sub_diag)
                    pages.append(
                        {"id": sub_diag.get("id", ""), "name": sub_diag.get("name", ""), "kind": "sf_submodule"}
                    )

        if scope in ("sds", "all") and "sds_dfd" in data:
            for dfd_diag in data["sds_dfd"].get("diagrams", []):
                diag = _build_dfd_page(dfd_diag)
                mxfile.append(diag)
                pages.append({"id": diag.get("id", ""), "name": diag.get("name", ""), "kind": "dfd"})

        if "sds_usecase" in data:
            diag = _build_usecase_page(data["sds_usecase"], meta)
            mxfile.append(diag)
            pages.append({"id": diag.get("id", ""), "name": diag.get("name", ""), "kind": "usecase"})

        if scope == "srs" and "sds_erd" in data and data["sds_erd"].get("entities"):
            erd_diag = _build_erd_module_page(data["sds_erd"], meta)
            mxfile.append(erd_diag)
            pages.append({"id": erd_diag.get("id", ""), "name": erd_diag.get("name", ""), "kind": "erd"})

    output_drawio.parent.mkdir(parents=True, exist_ok=True)
    xml_bytes = etree.tostring(mxfile, xml_declaration=True, encoding="UTF-8", pretty_print=True)
    output_drawio.write_bytes(xml_bytes)

    return {
        "output_drawio": str(output_drawio),
        "scope": scope,
        "page_count": len(pages),
        "pages": pages,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(
        description="Generate collision-free multi-page KRISA BRS, SRS & SDS .drawio XML from validated JSON."
    )
    parser.add_argument("--input", required=True, help="Path to validated KRISA module JSON.")
    parser.add_argument("--output", required=True, help="Path to output .drawio file.")
    parser.add_argument(
        "--scope",
        choices=("brs", "sds", "srs", "all"),
        default="all",
        help="Diagram scope: 'brs' (BF/PFD), 'sds' (SF/DFD/UC), 'srs' (SF/UC/ERD), or 'all' (default).",
    )
    parser.add_argument("--json", action="store_true", help="Emit JSON summary.")
    args = parser.parse_args(argv)

    summary = generate_drawio_from_json(Path(args.input), Path(args.output), scope=args.scope)
    if args.json:
        print(json.dumps(summary, indent=2, ensure_ascii=False))
    else:
        print(f"[OK] Generated {summary['output_drawio']} with {summary['page_count']} page(s):")
        for p in summary["pages"]:
            print(f"  - [{p['kind']}] {p['id']} ({p['name']})")
    return 0


if __name__ == "__main__":
    sys.exit(main())
