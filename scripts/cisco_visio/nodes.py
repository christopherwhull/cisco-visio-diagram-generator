"""Nodes (device icons), their name labels, shape data and alt text, switch PoE budgets and
FHRP rings. Ported from CiscoVisioDiagram.ps1 (row layout ... FHRP section)."""
import re

from .spec import get, has, title_case
from .styles import TIER_FILL, themeguard, to_vis_bgr

VIS_SECTION_PROP = 243


def ps_str(v) -> str:
    """Render a JSON value the way PowerShell string interpolation does."""
    if v is None:
        return ""
    if isinstance(v, bool):
        return "True" if v else "False"
    if isinstance(v, float):
        return str(int(v)) if v.is_integer() else repr(v)
    return str(v)


def safe_id(node_id) -> str:
    return str(node_id).replace("-", "_")


def page_point(shape, dx="", dy="") -> tuple:
    """Formulas (x, y) for a link end at a device's pin plus an offset such as "+0.30 in".
    LOCTOPAR keeps them right when the device is inside a group, where PinX/PinY are group coordinates.
    The last argument only names the link itself; any of its cells that no end depends on will do."""
    p = f"LOCTOPAR(PNT({shape}!LocPinX{dx},{shape}!LocPinY{dy}),{shape}!Width,LineWeight)"
    return f"PNTX({p})", f"PNTY({p})"


def device_rows(ps) -> list:
    """diagram.groupRows: [(group name, [node ids])] for devices of one tier standing in one horizontal row
    (centres within 0.1 in of the next), numbered top to bottom per tier. Single devices are left out."""
    if not get(ps.get("diagram") or {}, "groupRows"):
        return []
    tiers = {}
    for n in ps.get("nodes") or []:
        tiers.setdefault(str(get(n, "tier", "default")).lower(), []).append((float(n["y"]) + float(n["height"]) / 2.0, n["id"]))
    out = []
    for tier, devs in tiers.items():
        rows, last = [], None
        for y, nid in sorted(devs, key=lambda d: d[0]):
            if last is None or y - last > 0.1:
                rows.append([])
            rows[-1].append(nid)
            last = y
        out += [(f"group_row_{safe_id(tier)}_{i}", r) for i, r in enumerate(rows, start=1) if len(r) > 1]
    return out


def set_shape_data(shape, fields):
    """Add Prop rows (Shape Data) for every non-empty field; update in place if the row exists."""
    for key, val in fields.items():
        if val == "":
            continue
        # Visio Prop row names cannot contain spaces: the row name drops them, the Label keeps the field name
        pn = str(key).replace(" ", "")
        formula = '"' + str(val).replace('"', "'") + '"'
        try:
            shape.AddNamedRow(VIS_SECTION_PROP, pn, 0)
            shape.CellsU(f"Prop.{pn}").FormulaU = formula
            shape.CellsU(f"Prop.{pn}.Label").FormulaU = f'"{key}"'
        except Exception:  # noqa: BLE001 - row may already exist
            try:
                shape.CellsU(f"Prop.{pn}").FormulaU = formula
            except Exception:  # noqa: BLE001
                pass


def _label_shape(page, node_id):
    try:
        return page.Shapes.ItemU(f"label_{safe_id(node_id)}")
    except Exception:  # noqa: BLE001
        return None


def add_node_label_line(page, shape_map, node_id, line):
    """Append a line to a node's name label (its label_ shape, grown by one line, or its own text)."""
    lbl = _label_shape(page, node_id)
    if lbl is not None:
        line_h = float(lbl.CellsU("Char.Size").Result("in")) * 1.25
        lbl.Text = f"{lbl.Text}\n{line}"
        lbl.CellsU("Height").FormulaU = f"{ps_str(round(lbl.CellsU('Height').Result('in') + line_h, 3))} in"
    elif node_id in shape_map:
        shape_map[node_id].Text = f"{shape_map[node_id].Text}\n{line}"


TIER_ORDER = ("wan", "dmz", "core", "distribution", "access", "datacenter", "management")


def tier_layout(ctx):
    """Nodes with "tier" but no "y" are centred in one horizontal band per tier used on the page
    (diagram.tierOrder, else TIER_ORDER; unknown tiers last), filling contentStartY .. contentEndY
    (default 0.8 in to just above the footer). A tier-placed node with no "x" and no "row" joins
    the row layout as row "tier:<tier>", spreading it across its band."""
    ps, dg = ctx.ps, ctx.dg
    nodes = [n for n in ps.get("nodes") or [] if get(n, "tier") and not has(n, "y")]
    if not nodes:
        return
    order = [str(t).lower() for t in dg["tierOrder"]] if has(dg, "tierOrder") else list(TIER_ORDER)
    tiers = [str(n["tier"]).lower() for n in nodes]
    used = [t for t in order if t in tiers]
    for t in tiers:
        if t not in used:
            used.append(t)
    y_top = float(dg["contentStartY"]) if has(dg, "contentStartY") else 0.8
    if has(dg, "contentEndY"):
        y_bot = float(dg["contentEndY"])
    elif ctx.shown("footer"):
        y_bot = ctx.height - ctx.ly("footer", "bottomMargin", 0.20) - ctx.ly("footer", "height", 1.10) - 0.2
    else:
        y_bot = ctx.height - 0.4
    band_h = (y_bot - y_top) / len(used)
    for n in nodes:
        t = str(n["tier"]).lower()
        n["y"] = round(y_top + band_h * (used.index(t) + 0.5) - n["height"] / 2, 3)
        if not has(n, "x") and not has(n, "row"):
            n["row"] = f"tier:{t}"
    print(f"  [{ctx.name}] Tier layout: {len(nodes)} node(s) in {len(used)} band(s) ({', '.join(used)})")


def row_layout(ps, page_width):
    """Nodes with "row" but no "x" get evenly spaced X positions across the content area."""
    dg = ps.get("diagram") or {}
    start = get(dg, "contentStartX", 0.4)
    end = get(dg, "contentEndX", page_width * 0.65)
    groups = {}
    for n in ps.get("nodes") or []:
        if has(n, "row") and not has(n, "x"):
            groups.setdefault(str(n["row"]), []).append(n)
    for members in groups.values():
        step = (end - start) / (len(members) + 1)
        for i, n in enumerate(members):
            n["x"] = round(start + step * (i + 1) - n["width"] / 2, 3)


def _label_color(raw):
    m = re.match(r"^#([0-9A-Fa-f]{6})$", str(raw))
    if m:
        return to_vis_bgr(raw)
    if raw == "black":
        return "RGB(0,0,0)"
    if raw == "auto":
        return None
    return "RGB(255,255,255)"


def place_nodes(page, ctx, session):
    ps, pg_w, pg_h = ctx.ps, ctx.width, ctx.height
    tier_layout(ctx)
    row_layout(ps, pg_w)
    nodes = ps.get("nodes") or []
    print(f"  [{ctx.name}] Placing {len(nodes)} nodes...")
    shape_map = {}
    for node in nodes:
        nx, ny, nw, nh = node["x"], node["y"], node["width"], node["height"]
        master = session.find_master(get(node, "master"))
        cx = nx + nw / 2
        if master is not None:
            cy = pg_h - ny - nh / 2
            shape = page.Drop(master, cx, cy)
            shape.CellsU("Width").FormulaU = f"{ps_str(nw)} in"
            shape.CellsU("Height").FormulaU = f"{ps_str(nh)} in"
        else:
            print(f"WARNING:   Master '{get(node, 'master')}' not found - using rectangle for '{node.get('id')}'")
            shape = page.DrawRectangle(nx, pg_h - ny, nx + nw, pg_h - ny - nh)
            tier = str(get(node, "tier", "default")).lower()
            shape.CellsU("FillForegnd").FormulaU = themeguard(TIER_FILL.get(tier, TIER_FILL["default"]))

        shape.Name = f"node_{safe_id(node['id'])}"
        node_label = ps_str(get(node, "label", ""))
        if has(node, "poeW") and float(node["poeW"] or 0) > 0:
            node_label += f"\n{ps_str(node['poeW'])}W PoE"
        shape.Text = node_label
        font_size = ps_str(get(node, "fontSize", 9))
        shape.CellsU("Char.Size").FormulaU = f"{font_size} pt"

        # labelSide: outer (default: left on the left half of the page, else right) | left | right | below | above | inside
        side = str(get(node, "labelSide", "outer")).lower()
        if get(node, "labelInside"):
            side = "inside"
        if side == "outer":
            side = "left" if cx < pg_w / 2 else "right"
        inside = side == "inside"

        vis_rgb = _label_color(get(node, "labelColor", "#FFFFFF" if inside else "#000000"))
        if vis_rgb:
            shape.CellsU("Char.Color").FormulaU = vis_rgb

        if not inside:
            # Separate label shape that follows the node via formulas; ObjType 4 keeps
            # connectors from routing around it.
            sn = shape.Name
            lines = len(node_label.split("\n"))
            lbl_h = round(lines * float(font_size) * 1.25 / 72 + 0.04, 3)
            lbl = page.DrawRectangle(0, 0, 1, lbl_h)
            lbl.Name = f"label_{safe_id(node['id'])}"
            lbl.CellsU("FillPattern").FormulaU = "0"
            lbl.CellsU("LinePattern").FormulaU = "0"
            lbl.CellsU("ObjType").FormulaU = "4"
            lbl.CellsU("Height").FormulaU = f"{ps_str(lbl_h)} in"
            if side in ("below", "above"):
                lbl.CellsU("Width").FormulaU = f"MAX({sn}!Width*1.6,1.3 in)"
                lbl.CellsU("PinX").FormulaU = f"{sn}!PinX"
                lbl.CellsU("PinY").FormulaU = (f"{sn}!PinY-{sn}!Height*0.5-0.02 in-Height*0.5" if side == "below"
                                               else f"{sn}!PinY+{sn}!Height*0.5+0.02 in+Height*0.5")
                lbl.CellsU("Para.HorzAlign").FormulaU = "1"
            else:
                left = side == "left"
                lbl.CellsU("Width").FormulaU = "1.3 in"
                lbl.CellsU("PinX").FormulaU = (f"{sn}!PinX-{sn}!Width*0.5-0.05 in-Width*0.5" if left
                                               else f"{sn}!PinX+{sn}!Width*0.5+0.05 in+Width*0.5")
                lbl.CellsU("PinY").FormulaU = f"{sn}!PinY+{sn}!Height*0.5-Height*0.5"
                lbl.CellsU("Para.HorzAlign").FormulaU = "2" if left else "0"
            for m in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
                lbl.CellsU(m).FormulaU = "0 pt"
            lbl.CellsU("VerticalAlign").FormulaU = "0"
            lbl.Text = node_label
            lbl.CellsU("Char.Size").FormulaU = f"{font_size} pt"
            if vis_rgb:
                lbl.CellsU("Char.Color").FormulaU = vis_rgb
            shape.Text = ""
        else:
            for cell, f in (("TxtPinX", "Width*0.5"), ("TxtPinY", "Height*0.5"), ("TxtLocPinX", "TxtWidth*0.5"),
                            ("TxtLocPinY", "TxtHeight*0.5"), ("TxtWidth", "Width*0.85"),
                            ("TxtHeight", "Height*0.85"), ("VerticalAlign", "1")):
                shape.CellsU(cell).FormulaU = f

        label_lines = node_label.split("\n")
        hostname = label_lines[0]
        ip = ps_str(node["ip"]) if has(node, "ip") else (label_lines[1] if len(label_lines) > 1 else "")
        set_shape_data(shape, {
            "NodeID": ps_str(node["id"]),
            "Hostname": hostname,
            "IPAddress": ip,
            "Master": ps_str(node.get("master")) if has(node, "master") else "",
            "Tier": ps_str(node.get("tier")) if has(node, "tier") else "",
            "Model": ps_str(node.get("model")) if has(node, "model") else "",
            "PoeW": f"{ps_str(node['poeW'])}W" if has(node, "poeW") else "",
            "PosX": f"{ps_str(nx)} in",
            "PosY": f"{ps_str(ny)} in",
            "Width": f"{ps_str(nw)} in",
            "Height": f"{ps_str(nh)} in",
        })
        # Optional per-node "data" object: any field name/value becomes shape data (Room, Rack, U Position, ...)
        extra = get(node, "data") or {}
        set_shape_data(shape, {str(k): ps_str(v) for k, v in extra.items()})

        alt = [f"Hostname: {hostname}"]
        if ip:
            alt.append(f"IP: {ip}")
        for key, lab in (("master", "Type"), ("tier", "Tier"), ("model", "Model")):
            if get(node, key):
                alt.append(f"{lab}: {ps_str(node[key])}")
        if has(node, "poeW") and float(node["poeW"] or 0) > 0:
            alt.append(f"PoE: {ps_str(node['poeW'])}W")
        alt_text = ", ".join(alt)
        try:
            shape.AlternativeText = alt_text
        except Exception:  # noqa: BLE001
            pass
        try:
            shape.CellsU("Comment").FormulaU = '"' + alt_text.replace('"', "'") + '"'
        except Exception:  # noqa: BLE001
            pass

        shape_map[node["id"]] = shape
        print(f"    Placed: {node['id']}")
    return shape_map


def add_poe_budgets(page, ctx, shape_map):
    """Sum of downstream poeW per switch, appended to the switch's name label."""
    poe = {n["id"]: float(n["poeW"]) for n in ctx.ps.get("nodes") or []
           if has(n, "poeW") and float(n["poeW"] or 0) > 0}
    totals = {}
    for c in ctx.ps.get("connectors") or []:
        if c.get("to") in poe:
            totals[c["from"]] = totals.get(c["from"], 0.0) + poe[c["to"]]
    for sw, total in totals.items():
        if total > 0 and sw in shape_map:
            add_node_label_line(page, shape_map, sw, f"PoE {total:.1f}W")
    print(f"  [{ctx.name}] Added PoE budgets to switch labels.")


def add_fhrp_rings(page, ctx, shape_map):
    if not has(ctx.ps, "fhrp"):
        return
    for f_idx, fg in enumerate(ctx.ps["fhrp"] or [], start=1):
        proto = str(get(fg, "protocol", "HSRP")).upper()
        members = [m for m in (fg.get("members") or []) if get(m, "node")]
        for m in members:
            if m["node"] not in shape_map:
                print(f"WARNING:   FHRP: unknown node '{m['node']}' - skipping member")
        known = [m for m in members if m["node"] in shape_map]
        if not known:
            continue

        for m in known:
            if get(m, "role"):
                line = f"{proto} {title_case(str(m['role']))}"
                if has(m, "priority") and ps_str(m["priority"]):
                    line += f" ({ps_str(m['priority'])})"
                add_node_label_line(page, shape_map, m["node"], line)

        L = B = float("inf")
        R = T = float("-inf")
        for m in known:
            shps = [shape_map[m["node"]]]
            lbl = _label_shape(page, m["node"])
            if lbl is not None:
                shps.append(lbl)
            for s in shps:
                px, py = s.CellsU("PinX").Result("in"), s.CellsU("PinY").Result("in")
                hw, hh = s.CellsU("Width").Result("in") / 2, s.CellsU("Height").Result("in") / 2
                L, R = min(L, px - hw), max(R, px + hw)
                B, T = min(B, py - hh), max(T, py + hh)
        pad = float(get(fg, "padding", 0.08))
        L, R, B, T = L - pad, R + pad, B - pad, T + pad
        ring_hex = get(fg, "color", "#2E75B6")

        ring = page.DrawRectangle(L, T, R, B)
        ring.Name = f"fhrp_ring_{f_idx}"
        for cell, f in (("ObjType", "4"), ("FillPattern", "0"), ("LinePattern", "2"), ("LineWeight", "1.25 pt"),
                        ("LineColor", themeguard(ring_hex)), ("Rounding", "0.15 in")):
            ring.CellsU(cell).FormulaU = f

        groups = [g for g in (fg.get("groups") or []) if g]
        if get(fg, "label"):
            caption = str(fg["label"])
        elif len(groups) == 1:
            caption = f"{proto} {ps_str(groups[0].get('id'))}" + (f" · VIP {groups[0]['vip']}" if get(groups[0], "vip") else "")
        elif len(groups) > 1:
            ids = ", ".join(ps_str(g.get("id")) for g in groups[:3])
            caption = f"{proto} groups {ids}" + (f" +{len(groups) - 3}" if len(groups) > 3 else "")
        else:
            caption = proto
        cap_fs = float(get(fg, "fontSize", 7))
        cap_h = round(cap_fs * 1.25 / 72 + 0.04, 3)
        cap_w = 2.6
        cx = (L + R) / 2
        cap_top = T + 0.02 + cap_h if get(fg, "captionPos") == "top" else B - 0.02
        cap = page.DrawRectangle(cx - cap_w / 2, cap_top, cx + cap_w / 2, cap_top - cap_h)
        cap.Name = f"fhrp_caption_{f_idx}"
        for cell, f in (("ObjType", "4"), ("FillPattern", "0"), ("LinePattern", "0"), ("LeftMargin", "0 pt"),
                        ("RightMargin", "0 pt"), ("TopMargin", "0 pt"), ("BottomMargin", "0 pt")):
            cap.CellsU(cell).FormulaU = f
        cap.Text = caption
        for cell, f in (("Char.Size", f"{ps_str(cap_fs)} pt"), ("Char.Style", "1"), ("Char.Color", themeguard(ring_hex)),
                        ("Para.HorzAlign", "1"), ("VerticalAlign", "1")):
            cap.CellsU(cell).FormulaU = f
        print(f"  [{ctx.name}] FHRP ring {f_idx}: {caption} ({', '.join(m['node'] for m in known)})")
