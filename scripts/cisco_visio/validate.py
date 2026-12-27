"""Post-render OOXML defect validator for Visio (.vsdx) diagrams (cv-06).

Inspects any .vsdx file in pure Python stdlib (no Desktop Visio / COM required) and reports
layout and integrity findings next to shape counts:

  - OUT_OF_BOUNDS            Shape or connector extends past the page canvas
  - UNGLUED_CONNECTOR        1-D connector BeginX or EndX not glued to an existing shape
  - OVERLAP                  Overlapping devices, rack items, labels, notes, or panels
  - CONNECTOR_LABEL_COLLISION Connector text overlapping another connector label, icon, or label
  - CONNECTOR_OCCLUSION      Straight/diagonal connector passing through a third-party device icon
  - TEXT_OVERFLOW            Text box or label height too small for its wrapped text
  - LOW_CONTRAST_TEXT        WCAG contrast ratio < 3.0 between text color and solid fill
  - FALLBACK_SHAPE           Device or rack item rendered without a stencil Master (rectangle fallback)

CLI usage:
    python -m cisco_visio.validate path\\to\\diagram.vsdx
    python -m cisco_visio.validate path\\to\\diagram.vsdx --strict
    python -m cisco_visio.validate path\\to\\diagram.vsdx --json
"""
import argparse
import json
import math
import os
import re
import sys
import zipfile
from xml.etree import ElementTree as ET

VNS = "http://schemas.microsoft.com/office/visio/2012/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
V = lambda tag: f"{{{VNS}}}{tag}"
R = lambda attr: f"{{{RNS}}}{attr}"

# Standard Visio 24-color palette indices (for legacy index-based FillForegnd / Char.Color)
VISIO_PALETTE = {
    "0": (0, 0, 0),
    "1": (255, 255, 255),
    "2": (255, 0, 0),
    "3": (0, 255, 0),
    "4": (0, 0, 255),
    "5": (255, 255, 0),
    "6": (255, 0, 255),
    "7": (0, 255, 255),
    "8": (128, 0, 0),
    "9": (0, 128, 0),
    "10": (0, 0, 128),
    "11": (128, 128, 0),
    "12": (128, 0, 128),
    "13": (0, 128, 128),
    "14": (192, 192, 192),
    "15": (128, 128, 128),
}


def _fval(el, cell_name: str, default=None):
    for c in el.findall(V("Cell")):
        if c.attrib.get("N") == cell_name:
            v = c.attrib.get("V")
            if v is not None and v != "":
                try:
                    return float(v)
                except ValueError:
                    return default
    return default


def _cinfo(el, cell_name: str):
    """Return (V, F) tuple for a direct child <Cell N=cell_name>, or (None, None)."""
    for c in el.findall(V("Cell")):
        if c.attrib.get("N") == cell_name:
            return c.attrib.get("V"), c.attrib.get("F")
    return None, None


def _section_cell(el, sec_name: str, cell_name: str, row_name: str = None, row_ix: str = None):
    """Return (V, F) for a cell inside a <Section N=sec_name>."""
    for sec in el.findall(V("Section")):
        if sec.attrib.get("N") != sec_name:
            continue
        for row in sec.findall(V("Row")):
            if row_name is not None and row.attrib.get("N") != row_name:
                continue
            if row_ix is not None and row.attrib.get("IX") != row_ix:
                continue
            for c in row.findall(V("Cell")):
                if c.attrib.get("N") == cell_name:
                    return c.attrib.get("V"), c.attrib.get("F")
    return None, None


def _shape_text(el) -> str:
    txt = el.find(V("Text"))
    if txt is None:
        return ""
    return "".join(txt.itertext()).strip()


def _parse_rgb(v: str, f: str = None):
    """Parse hex '#RRGGBB', 'RGB(r,g,b)', 'THEMEGUARD(RGB(r,g,b))', or Visio palette index."""
    for s in (v, f):
        if not s:
            continue
        s = str(s).strip()
        m = re.search(r"#([0-9A-Fa-f]{6})", s)
        if m:
            h = m.group(1)
            return int(h[0:2], 16), int(h[2:4], 16), int(h[4:6], 16)
        m = re.search(r"RGB\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)\s*\)", s, re.IGNORECASE)
        if m:
            return int(m.group(1)), int(m.group(2)), int(m.group(3))
        if s in VISIO_PALETTE:
            return VISIO_PALETTE[s]
    return None


def _rel_luminance(rgb) -> float:
    def ch(c):
        x = c / 255.0
        return x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4
    return 0.2126 * ch(rgb[0]) + 0.7152 * ch(rgb[1]) + 0.0722 * ch(rgb[2])


def _contrast_ratio(rgb1, rgb2) -> float:
    l1, l2 = _rel_luminance(rgb1), _rel_luminance(rgb2)
    hi, lo = max(l1, l2), min(l1, l2)
    return (hi + 0.05) / (lo + 0.05)


def _classify(name: str, is_1d: bool, has_master: bool) -> str:
    n = (name or "").lower()
    if n.startswith("group_"):
        return "group"
    if n.startswith("textbox_tier_"):
        return "tier_band"
    if n.startswith("note_leader") or (n.startswith("note_") and n.endswith("_leader")):
        return "note_leader"
    if n.startswith("note_"):
        return "note_box"
    if n.startswith("fhrp_ring"):
        return "fhrp_ring"
    if n.startswith("fhrp_"):
        return "fhrp_lbl"
    if n.startswith("legend_header") or n.startswith("legend_line_") or n.startswith("legend_lbl_"):
        return "panel_child"
    if n in ("footer_doc", "footer_project"):
        return "panel_child"
    if n in ("title_box", "branch_info", "legend_bg", "footer_bg") or n.startswith("textbox_"):
        return "panel"
    if n.startswith("rackitem_"):
        return "rack_item"
    if n.startswith("racklbl_"):
        return "rack_lbl"
    if n.startswith("rack_"):
        return "rack_frame"
    if n.startswith("label_"):
        return "label"
    if n.startswith("node_"):
        return "node"
    if n.startswith("conn_") or n.startswith("connector_") or is_1d:
        return "connector"
    return "other"


def _box_intersection(a, b):
    """Return (ix, iy) overlap widths in inches between boxes (l, b, r, t), or (0, 0)."""
    ix = min(a[2], b[2]) - max(a[0], b[0])
    iy = min(a[3], b[3]) - max(a[1], b[1])
    if ix > 0 and iy > 0:
        return ix, iy
    return 0.0, 0.0


def _segment_intersects_box(x1, y1, x2, y2, box, margin=0.08) -> bool:
    """Liang-Barsky line segment vs shrunk AABB intersection check."""
    l, b, r, t = box[0] + margin, box[1] + margin, box[2] - margin, box[3] - margin
    if l >= r or b >= t:
        return False
    dx, dy = x2 - x1, y2 - y1
    p = (-dx, dx, -dy, dy)
    q = (x1 - l, r - x1, y1 - b, t - y1)
    u1, u2 = 0.0, 1.0
    for pi, qi in zip(p, q):
        if abs(pi) < 1e-12:
            if qi < 0:
                return False
        else:
            u = qi / pi
            if pi < 0:
                u1 = max(u1, u)
            else:
                u2 = min(u2, u)
            if u1 > u2:
                return False
    return True


def _estimate_text_box(text: str, font_pt: float, box_w: float = None, is_mono: bool = False):
    """Estimate (width_in, height_in) needed to render text at font_pt."""
    if not text:
        return 0.0, 0.0
    char_w = (font_pt * (0.60 if is_mono else 0.50)) / 72.0
    line_h = (font_pt * 1.22) / 72.0
    raw_lines = text.splitlines() or [""]
    if box_w is not None and box_w > 0.05:
        usable_w = max(0.05, box_w - 0.06)
        max_chars = max(1, int(usable_w / max(char_w, 1e-4)))
        total_lines = 0
        for ln in raw_lines:
            if not ln:
                total_lines += 1
            else:
                total_lines += max(1, math.ceil(len(ln) / max_chars))
        return box_w, total_lines * line_h
    max_len = max((len(ln) for ln in raw_lines), default=0)
    return max_len * char_w + 0.04, len(raw_lines) * line_h + 0.02


def _extract_page_shapes(page_root, connects_by_sheet):
    """Extract normalized shape records in page coordinates (unwrapping class group_* wrappers)."""
    records = []
    all_ids = set()

    def walk(shapes_parent, offset_x=0.0, offset_y=0.0, parent_group=None):
        if shapes_parent is None:
            return
        for sh in shapes_parent.findall(V("Shape")):
            sid = sh.attrib.get("ID", "")
            if sid:
                all_ids.add(sid)
            name = sh.attrib.get("Name") or sh.attrib.get("NameU") or f"Sheet.{sid}"
            master = sh.attrib.get("Master")
            bx = _fval(sh, "BeginX")
            by = _fval(sh, "BeginY")
            ex = _fval(sh, "EndX")
            ey = _fval(sh, "EndY")
            is_1d = (bx is not None and by is not None and ex is not None and ey is not None)

            px = _fval(sh, "PinX")
            py = _fval(sh, "PinY")
            w = _fval(sh, "Width")
            h = _fval(sh, "Height")
            lpx = _fval(sh, "LocPinX")
            lpy = _fval(sh, "LocPinY")

            role = _classify(name, is_1d, master is not None)

            # Unwrap class group_* wrappers into page coordinates so every child is checked
            if role == "group" and sh.find(V("Shapes")) is not None:
                gx = offset_x + (px or 0.0) - (lpx if lpx is not None else (w or 0.0) * 0.5)
                gy = offset_y + (py or 0.0) - (lpy if lpy is not None else (h or 0.0) * 0.5)
                walk(sh.find(V("Shapes")), gx, gy, parent_group=name)
                continue

            # Compute page-space geometry
            box = None
            endpoints = None
            if is_1d:
                pbx, pby = offset_x + bx, offset_y + by
                pex, pey = offset_x + ex, offset_y + ey
                endpoints = (pbx, pby, pex, pey)
                box = (min(pbx, pex), min(pby, pey), max(pbx, pex), max(pby, pey))
            elif px is not None and py is not None and w is not None and h is not None:
                aw, ah = abs(w), abs(h)
                lx = lpx if lpx is not None else aw * 0.5
                ly = lpy if lpy is not None else ah * 0.5
                gpx, gpy = offset_x + px, offset_y + py
                left = gpx - lx
                bottom = gpy - ly
                box = (left, bottom, left + aw, bottom + ah)

            # Font size (in pt), text, colors, fill pattern
            cs_v, _ = _section_cell(sh, "Character", "Size", row_ix="0")
            if cs_v is None:
                cs_v, _ = _section_cell(sh, "Character", "Size")
            font_pt = float(cs_v) * 72.0 if cs_v is not None else (5.0 if role == "connector" else 9.0)

            cc_v, cc_f = _section_cell(sh, "Character", "Color", row_ix="0")
            if cc_v is None and cc_f is None:
                cc_v, cc_f = _section_cell(sh, "Character", "Color")
            font_rgb = _parse_rgb(cc_v, cc_f)

            fp_v, _ = _cinfo(sh, "FillPattern")
            fill_pattern = fp_v if fp_v is not None else "1"
            ff_v, ff_f = _cinfo(sh, "FillForegnd")
            fill_rgb = _parse_rgb(ff_v, ff_f)

            # Font name hint for monospace detection
            cf_v, _ = _section_cell(sh, "Character", "Font", row_ix="0")
            ha_v, _ = _section_cell(sh, "Paragraph", "HorzAlign", row_ix="0")
            if ha_v is None:
                ha_v, _ = _section_cell(sh, "Paragraph", "HorzAlign")
            va_v, _ = _cinfo(sh, "VerticalAlign")
            text = _shape_text(sh)

            # For transparent outside labels (label_*), tighten box to actual text ink bounds
            # so empty padding inside fixed 1.3 in transparent boxes does not cause false overlaps.
            if role == "label" and box is not None and text and str(fill_pattern) == "0":
                l, b, rt, t = box
                tw, th = _estimate_text_box(text, font_pt)
                tw = min(tw, rt - l)
                th = min(th, t - b)
                if ha_v == "0":      # left-aligned
                    nl, nrt = l, l + tw
                elif ha_v == "2":    # right-aligned
                    nl, nrt = rt - tw, rt
                else:                # centered
                    mid = (l + rt) * 0.5
                    nl, nrt = mid - tw * 0.5, mid + tw * 0.5
                if va_v == "0":      # top-aligned
                    nb, nt = t - th, t
                elif va_v == "2":    # bottom-aligned
                    nb, nt = b, b + th
                else:                # middle
                    midy = (b + t) * 0.5
                    nb, nt = midy - th * 0.5, midy + th * 0.5
                box = (nl, nb, nrt, nt)

            # Connector extras: label position, route style, glue formulas
            lbl_box = None
            route_style = None
            begin_f = end_f = None
            if role == "connector" and endpoints is not None:
                _, begin_f = _cinfo(sh, "BeginX")
                _, end_f = _cinfo(sh, "EndX")
                rs_v, _ = _cinfo(sh, "ShapeRouteStyle")
                route_style = rs_v
                if text:
                    tx_v, _ = _section_cell(sh, "Control", "X", row_name="TextPosition")
                    ty_v, _ = _section_cell(sh, "Control", "Y", row_name="TextPosition")
                    pbx, pby, pex, pey = endpoints
                    if tx_v is not None and ty_v is not None:
                        try:
                            cx = pbx + float(tx_v)
                            cy = pby + float(ty_v)
                        except ValueError:
                            cx, cy = (pbx + pex) * 0.5, (pby + pey) * 0.5
                    else:
                        cx, cy = (pbx + pex) * 0.5, (pby + pey) * 0.5
                    lw, lh = _estimate_text_box(text, font_pt)
                    lbl_box = (cx - lw * 0.5, cy - lh * 0.5, cx + lw * 0.5, cy + lh * 0.5)

            records.append({
                "id": sid,
                "name": name,
                "role": role,
                "master": master,
                "box": box,
                "endpoints": endpoints,
                "text": text,
                "font_pt": font_pt,
                "font_id": cf_v,
                "font_rgb": font_rgb,
                "fill_pattern": fill_pattern,
                "fill_rgb": fill_rgb,
                "lbl_box": lbl_box,
                "route_style": route_style,
                "begin_f": begin_f or "",
                "end_f": end_f or "",
                "connects": connects_by_sheet.get(sid, {}),
                "parent_group": parent_group,
            })

    walk(page_root.find(V("Shapes")))
    return records, all_ids


def _validate_page(page_name: str, pg_w: float, pg_h: float, page_root, *,
                   check_fallbacks: bool = True) -> dict:
    # Build connects map: FromSheet -> {FromCell: ToSheet}
    connects_by_sheet = {}
    conns_el = page_root.find(V("Connects"))
    if conns_el is not None:
        for c in conns_el.findall(V("Connect")):
            fs = c.attrib.get("FromSheet", "")
            fc = c.attrib.get("FromCell", "")
            ts = c.attrib.get("ToSheet", "")
            if fs and fc:
                connects_by_sheet.setdefault(fs, {})[fc] = ts

    records, all_ids = _extract_page_shapes(page_root, connects_by_sheet)
    findings = []

    def add(code, severity, shapes, message, detail=None):
        f = {"page": page_name, "code": code, "severity": severity, "shapes": list(shapes), "message": message}
        if detail:
            f["detail"] = detail
        findings.append(f)

    # Index shapes by role
    by_id = {r["id"]: r for r in records}
    nodes = [r for r in records if r["role"] == "node" and r["box"]]
    labels = [r for r in records if r["role"] == "label" and r["box"]]
    connectors = [r for r in records if r["role"] == "connector"]
    notes = [r for r in records if r["role"] == "note_box" and r["box"]]
    panels = [r for r in records if r["role"] == "panel" and r["box"]]
    rack_items = [r for r in records if r["role"] == "rack_item" and r["box"]]
    rack_frames = [r for r in records if r["role"] == "rack_frame" and r["box"]]
    fhrp_lbls = [r for r in records if r["role"] == "fhrp_lbl" and r["box"]]

    # 1. OUT_OF_BOUNDS
    oob_tol = 0.06
    for r in nodes + labels + notes + panels + rack_items + fhrp_lbls:
        l, b, rt, t = r["box"]
        if l < -oob_tol or b < -oob_tol or rt > pg_w + oob_tol or t > pg_h + oob_tol:
            add(
                "OUT_OF_BOUNDS", "error", [r["name"]],
                f"{r['name']} extends outside page ({pg_w:g}x{pg_h:g} in)",
                {"box": [round(x, 3) for x in r["box"]]},
            )
    for r in connectors:
        if r["endpoints"]:
            x1, y1, x2, y2 = r["endpoints"]
            if (min(x1, x2) < -oob_tol or max(x1, x2) > pg_w + oob_tol
                    or min(y1, y2) < -oob_tol or max(y1, y2) > pg_h + oob_tol):
                add("OUT_OF_BOUNDS", "error", [r["name"]],
                    f"Connector {r['name']} has endpoint outside page bounds")

    # 2. UNGLUED_CONNECTOR
    sheet_ref_re = re.compile(r"Sheet\.(\d+)!", re.IGNORECASE)
    conn_endpoints_ids = {}   # conn_id -> (from_sheet_id_or_None, to_sheet_id_or_None)
    for r in connectors:
        cmap = r["connects"]
        beg_to = cmap.get("BeginX") or cmap.get("BeginY")
        end_to = cmap.get("EndX") or cmap.get("EndY")
        if not beg_to:
            m = sheet_ref_re.search(r["begin_f"])
            if m:
                beg_to = m.group(1)
        if not end_to:
            m = sheet_ref_re.search(r["end_f"])
            if m:
                end_to = m.group(1)
        conn_endpoints_ids[r["id"]] = (beg_to, end_to)

        missing = []
        if not beg_to or beg_to not in all_ids:
            missing.append("BeginX")
        if not end_to or end_to not in all_ids:
            missing.append("EndX")
        if missing:
            add("UNGLUED_CONNECTOR", "error", [r["name"]],
                f"Connector {r['name']} is unglued on {', '.join(missing)}")

    # 3. OVERLAP (pairwise on foreground shapes)
    ov_tol = 0.03

    # 3a. Node <-> Node (error)
    for i in range(len(nodes)):
        for j in range(i + 1, len(nodes)):
            ix, iy = _box_intersection(nodes[i]["box"], nodes[j]["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "error", [nodes[i]["name"], nodes[j]["name"]],
                    f"Devices overlap: {nodes[i]['name']} and {nodes[j]['name']} ({ix:.2f}x{iy:.2f} in)")

    # 3b. Rack item <-> Rack item (error — catches U collisions post-render)
    for i in range(len(rack_items)):
        for j in range(i + 1, len(rack_items)):
            ix, iy = _box_intersection(rack_items[i]["box"], rack_items[j]["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "error", [rack_items[i]["name"], rack_items[j]["name"]],
                    f"Rack items overlap: {rack_items[i]['name']} and {rack_items[j]['name']} ({ix:.2f}x{iy:.2f} in)")

    # 3c. Label <-> Node, Label <-> Label
    for lb in labels:
        for nd in nodes:
            ix, iy = _box_intersection(lb["box"], nd["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [lb["name"], nd["name"]],
                    f"Label {lb['name']} overlaps device {nd['name']} ({ix:.2f}x{iy:.2f} in)")
    for i in range(len(labels)):
        for j in range(i + 1, len(labels)):
            ix, iy = _box_intersection(labels[i]["box"], labels[j]["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [labels[i]["name"], labels[j]["name"]],
                    f"Labels overlap: {labels[i]['name']} and {labels[j]['name']} ({ix:.2f}x{iy:.2f} in)")

    # 3d. Note box <-> Node / Label / Panel / Note box
    for i in range(len(notes)):
        for target in nodes + labels + panels:
            ix, iy = _box_intersection(notes[i]["box"], target["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [notes[i]["name"], target["name"]],
                    f"Note {notes[i]['name']} overlaps {target['name']} ({ix:.2f}x{iy:.2f} in)")
        for j in range(i + 1, len(notes)):
            ix, iy = _box_intersection(notes[i]["box"], notes[j]["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [notes[i]["name"], notes[j]["name"]],
                    f"Notes overlap: {notes[i]['name']} and {notes[j]['name']} ({ix:.2f}x{iy:.2f} in)")

    # 3e. Panel <-> Panel & Panel <-> Node / Label
    for i in range(len(panels)):
        for j in range(i + 1, len(panels)):
            ix, iy = _box_intersection(panels[i]["box"], panels[j]["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [panels[i]["name"], panels[j]["name"]],
                    f"Panels overlap: {panels[i]['name']} and {panels[j]['name']} ({ix:.2f}x{iy:.2f} in)")
        for target in nodes + labels:
            ix, iy = _box_intersection(panels[i]["box"], target["box"])
            if ix >= ov_tol and iy >= ov_tol:
                add("OVERLAP", "warning", [panels[i]["name"], target["name"]],
                    f"Panel {panels[i]['name']} overlaps {target['name']} ({ix:.2f}x{iy:.2f} in)")

    # 4. CONNECTOR_LABEL_COLLISION
    cl_tol = 0.04
    labeled_conns = [c for c in connectors if c["lbl_box"] is not None]
    for i in range(len(labeled_conns)):
        c1 = labeled_conns[i]
        for j in range(i + 1, len(labeled_conns)):
            c2 = labeled_conns[j]
            ix, iy = _box_intersection(c1["lbl_box"], c2["lbl_box"])
            if ix >= cl_tol and iy >= cl_tol:
                add("CONNECTOR_LABEL_COLLISION", "warning", [c1["name"], c2["name"]],
                    f"Connector labels collide: {c1['name']} and {c2['name']} ({ix:.2f}x{iy:.2f} in)")
        for target in nodes + labels:
            ix, iy = _box_intersection(c1["lbl_box"], target["box"])
            if ix >= cl_tol and iy >= cl_tol:
                add("CONNECTOR_LABEL_COLLISION", "warning", [c1["name"], target["name"]],
                    f"Connector label {c1['name']} overlaps {target['name']} ({ix:.2f}x{iy:.2f} in)")

    # 5. CONNECTOR_OCCLUSION (straight/diagonal connector passing through a third-party node)
    for c in connectors:
        if not c["endpoints"]:
            continue
        # Only check straight/diagonal connectors (ShapeRouteStyle == "2") where segment is exact
        if c["route_style"] != "2":
            continue
        x1, y1, x2, y2 = c["endpoints"]
        beg_id, end_id = conn_endpoints_ids.get(c["id"], (None, None))
        for nd in nodes:
            if nd["id"] in (beg_id, end_id):
                continue
            if _segment_intersects_box(x1, y1, x2, y2, nd["box"], margin=0.08):
                add("CONNECTOR_OCCLUSION", "warning", [c["name"], nd["name"]],
                    f"Connector {c['name']} passes through device {nd['name']}")

    # 6. TEXT_OVERFLOW (panels, title_box, notes, footer_doc)
    for r in panels + notes + [x for x in records if x["role"] == "panel_child" and x["name"] in ("footer_doc", "footer_project")]:
        if not r["text"] or not r["box"]:
            continue
        bw = r["box"][2] - r["box"][0]
        bh = r["box"][3] - r["box"][1]
        if bw <= 0.05 or bh <= 0.05:
            continue
        # Zone labels and compact single-line boxes get slight padding tolerance
        is_mono = (r["name"].startswith("textbox_") and not r["name"].startswith("textbox_zone"))
        _, need_h = _estimate_text_box(r["text"], r["font_pt"], box_w=bw, is_mono=is_mono)
        if need_h > bh * 1.18:
            add("TEXT_OVERFLOW", "warning", [r["name"]],
                f"Text in {r['name']} needs ~{need_h:.2f} in height (box is {bh:.2f} in)")

    # 7. LOW_CONTRAST_TEXT
    for r in records:
        if not r["text"] or r["role"] in ("connector", "tier_band", "fhrp_ring", "rack_frame"):
            continue
        if str(r["fill_pattern"]) == "0" or r["fill_rgb"] is None:
            continue
        fg = r["font_rgb"] if r["font_rgb"] is not None else (0, 0, 0)
        ratio = _contrast_ratio(fg, r["fill_rgb"])
        if ratio < 3.0:
            add("LOW_CONTRAST_TEXT", "warning", [r["name"]],
                f"Low text contrast ({ratio:.2f}:1) on {r['name']}")

    # 8. FALLBACK_SHAPE (nodes / rackitems without a stencil Master — informational warning)
    if check_fallbacks:
        for r in nodes:
            if not r["master"]:
                add("FALLBACK_SHAPE", "warning", [r["name"]],
                    f"Device {r['name']} uses a rectangle fallback (no stencil master)")

    return {
        "page": page_name,
        "width": pg_w,
        "height": pg_h,
        "counts": {
            "shapes": len(records),
            "nodes": len(nodes),
            "connectors": len(connectors),
            "rack_items": len(rack_items),
        },
        "findings": findings,
    }


def validate_vsdx(vsdx_path: str, *, check_fallbacks: bool = True) -> dict:
    """Validate every page in a .vsdx file. Returns a structured report dict."""
    if not os.path.exists(vsdx_path):
        raise FileNotFoundError(f"VSDX not found: {vsdx_path}")

    pages_out = []
    with zipfile.ZipFile(vsdx_path, "r") as zf:
        pages_root = ET.fromstring(zf.read("visio/pages/pages.xml"))
        prels_root = ET.fromstring(zf.read("visio/pages/_rels/pages.xml.rels"))
        rid_map = {rel.attrib["Id"]: rel.attrib["Target"] for rel in prels_root}

        for pg_el in pages_root.findall(V("Page")):
            pg_name = pg_el.attrib.get("Name") or pg_el.attrib.get("NameU") or f"Page-{pg_el.attrib.get('ID', '?')}"
            psheet = pg_el.find(V("PageSheet"))
            pg_w = _fval(psheet, "PageWidth", 17.0) if psheet is not None else 17.0
            pg_h = _fval(psheet, "PageHeight", 11.0) if psheet is not None else 11.0
            rel_el = pg_el.find(V("Rel"))
            if rel_el is None:
                continue
            tgt = rid_map.get(rel_el.attrib.get(R("id")))
            if not tgt:
                continue
            page_path = f"visio/pages/{tgt.lstrip('/')}" if not tgt.startswith("visio/") else tgt
            if page_path not in zf.namelist():
                continue
            page_root = ET.fromstring(zf.read(page_path))
            pages_out.append(_validate_page(pg_name, pg_w, pg_h, page_root, check_fallbacks=check_fallbacks))

    all_findings = [f for p in pages_out for f in p["findings"]]
    errors = sum(1 for f in all_findings if f["severity"] == "error")
    warnings = sum(1 for f in all_findings if f["severity"] == "warning")
    return {
        "file": os.path.abspath(vsdx_path),
        "pages": pages_out,
        "summary": {
            "pages": len(pages_out),
            "errors": errors,
            "warnings": warnings,
            "ok": errors == 0 and warnings == 0,
        },
    }


def print_report(report: dict, *, max_per_page: int = 12) -> None:
    """Print a concise validation summary suitable for placing next to shape-count output."""
    s = report["summary"]
    if s["errors"] == 0 and s["warnings"] == 0:
        print(f"Validation ({s['pages']} page(s)): OK (0 errors, 0 warnings)")
        return
    print(f"Validation ({s['pages']} page(s)): {s['errors']} error(s), {s['warnings']} warning(s)")
    for pg in report["pages"]:
        fs = pg["findings"]
        if not fs:
            continue
        shown = fs[:max_per_page]
        for f in shown:
            tag = "ERROR" if f["severity"] == "error" else "WARN "
            print(f"  [{pg['page']}] {tag} {f['code']}: {f['message']}")
        if len(fs) > max_per_page:
            print(f"  [{pg['page']}] ... and {len(fs) - max_per_page} more finding(s)")


def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="cisco_visio.validate",
        description="Post-render OOXML defect validator for Visio (.vsdx) diagrams (cv-06).",
    )
    p.add_argument("vsdx", help="Path to .vsdx file to validate")
    p.add_argument("--json", action="store_true", help="Print full structured JSON report")
    p.add_argument("--strict", action="store_true", help="Exit non-zero on warnings as well as errors")
    p.add_argument("--no-fallbacks", action="store_true", help="Do not flag rectangle fallback nodes")
    p.add_argument("--max-per-page", type=int, default=20, help="Max findings printed per page (default: 20)")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    report = validate_vsdx(args.vsdx, check_fallbacks=not args.no_fallbacks)
    if args.json:
        print(json.dumps(report, indent=2))
    else:
        print_report(report, max_per_page=args.max_per_page)
    s = report["summary"]
    if s["errors"] > 0 or (args.strict and s["warnings"] > 0):
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
