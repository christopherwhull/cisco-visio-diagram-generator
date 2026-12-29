"""Dynamic connectors between nodes: glue, fromSide, link / TLOC styles, labels, labelPos,
shape data and alt text. Ported from CiscoVisioDiagram.ps1 (Draw connectors)."""
from .nodes import ps_str, set_shape_data
from .spec import get, has
from .styles import LINK_STYLE, TLOC_STYLE, to_vis_bgr


def _val(c, key):
    return ps_str(c[key]) if get(c, key) not in (None, "") else ""


def build_conn_label(c, horizontal=False) -> str:
    """Routed/WAN: "port ip" per end; other types keep port and IP/mode on separate lines.
    Horizontal links put A and Z side by side; bandwidth goes between (stacked) or last."""
    lt = str(get(c, "linkType", "")).lower()

    def end(port_key, ip_key):
        port, ip = _val(c, port_key), _val(c, ip_key)
        if lt in ("routed", "wan") and port and ip:
            return [f"{port} {ip}"]
        return [x for x in (port, ip) if x]

    a, z = end("aPort", "aIp"), end("zPort", "zIp")
    bw = _val(c, "bandwidth")
    if a or z:
        if horizontal:
            a_w = max((len(x) for x in a), default=0)
            rows = [f"{(a[i] if i < len(a) else '').ljust(a_w)}     {z[i] if i < len(z) else ''}"
                    for i in range(max(len(a), len(z)))]
            if bw:
                rows.append(bw)
            return "\n".join(rows)
        return "\n".join(a + [bw] + z)
    if get(c, "label"):
        return f"{c['label']}\n{bw}" if bw else str(c["label"])
    return bw


def visible_label_pos(pos, begin, end, from_box, to_box) -> float:
    """Map a 0-1 position on the part of a diagonal link between the two device frames to a fraction
    of its full length (ends sit at the device centres). Boxes are (cx, cy, width, height)."""
    def exit_at(p, q, box):
        ts = [1.0]
        for i in (0, 1):
            d = q[i] - p[i]
            if abs(d) > 1e-9:
                edge = box[i] + (box[i + 2] / 2.0 if d > 0 else -box[i + 2] / 2.0)
                ts.append(max(0.0, (edge - p[i]) / d))
        return min(ts)

    t0, t1 = exit_at(begin, end, from_box), 1.0 - exit_at(end, begin, to_box)
    return round(t0 + pos * (t1 - t0), 4) if t1 > t0 else pos


def zone_entries(ps, boxes) -> list:
    """diagram.linkEntry "zone": where each connector attaches, as (begin, end, side) with begin/end the
    (dx, dy) offsets from the device centres (y up), or None to keep the default attachment.
    Links between tiers, or between a Cloud and another device, use top/bottom; links inside a tier use
    the sides (top/bottom if one device is directly above the other). Links sharing an edge are spread
    over its middle half, ordered by direction so they don't cross. Right-angle links get (None, None,
    side): they stay glued, because Visio re-routes them badly from fixed points, and ShapeRouteStyle
    picks the edge (3 = top/bottom, 4 = sides; WalkPreference has no effect). boxes: id -> (cx, cy, w, h)."""
    conns = ps.get("connectors") or []
    out = [None] * len(conns)
    if str(get(ps.get("diagram") or {}, "linkEntry", "center")).lower() != "zone":
        return out
    nodes = {n.get("id"): n for n in ps.get("nodes") or []}

    def tier(n):
        return str(get(n, "tier", "default")).lower()

    def cloud(n):
        return str(get(n, "master", "")).lower() == "cloud"

    edges, side_of = {}, {}   # (node, edge) -> [(slope, connector index, 0 begin / 1 end)]
    for i, c in enumerate(conns):
        a, z = c.get("from"), c.get("to")
        if a not in boxes or z not in boxes or a == z:
            continue
        A, Z = boxes[a], boxes[z]
        dx, dy = Z[0] - A[0], Z[1] - A[1]
        hgap = abs(dx) - (A[2] + Z[2]) / 2.0
        vgap = abs(dy) - (A[3] + Z[3]) / 2.0
        cross = tier(nodes[a]) != tier(nodes[z]) or cloud(nodes[a]) != cloud(nodes[z])
        if vgap > 0 and (cross or hgap <= 0):
            side = False
            ends = (("top", "bottom") if dy > 0 else ("bottom", "top"))
            slope = dx / abs(dy)
        elif hgap > 0:
            side = True
            ends = (("right", "left") if dx > 0 else ("left", "right"))
            slope = dy / abs(dx)
        else:
            continue   # overlapping devices
        if not get(c, "diagonal"):
            out[i] = (None, None, side)
            continue
        side_of[i] = side
        if not get(c, "fromSide"):
            edges.setdefault((a, ends[0]), []).append((round(slope, 4), i, 0))
        edges.setdefault((z, ends[1]), []).append((round(-slope, 4), i, 1))

    pts = {}
    for (nid, edge), links in edges.items():
        _, _, w, h = boxes[nid]
        side = edge in ("left", "right")
        step = min(0.2, (h if side else w) * 0.5 / max(len(links) - 1, 1))
        links.sort(key=lambda k: (k[0], k[1]))
        for k, (_, i, end) in enumerate(links):
            off = (k - (len(links) - 1) / 2.0) * step
            pts[i, end] = {"top": (off, h / 2.0), "bottom": (off, -h / 2.0),
                           "right": (w / 2.0, off), "left": (-w / 2.0, off)}[edge]

    for i, side in side_of.items():
        c = conns[i]
        A, Z = boxes[c["from"]], boxes[c["to"]]
        e = pts[i, 1]
        b0 = pts.get((i, 0))
        # Carry the line on a little behind the icon, so it still meets outlines set in from the frame
        bx, by = b0 or (0.0, 0.0)
        ux, uy = Z[0] + e[0] - A[0] - bx, Z[1] + e[1] - A[1] - by
        ln = (ux * ux + uy * uy) ** 0.5 or 1.0
        la, lz = 0.25 * min(A[2], A[3]) / ln, 0.25 * min(Z[2], Z[3]) / ln
        e = (e[0] + ux * lz, e[1] + uy * lz)
        if b0:
            b0 = (bx - ux * la, by - uy * la)
        out[i] = (tuple(round(v, 4) for v in b0) if b0 else None, tuple(round(v, 4) for v in e), side)
    return out


def draw_connectors(page, ctx, app, shape_map):
    conns = ctx.ps.get("connectors") or []
    print(f"  [{ctx.name}] Drawing {len(conns)} connectors...")
    tool = app.ConnectorToolDataObject
    idx = 1
    entries = zone_entries(ctx.ps, {k: tuple(s.CellsU(x).Result("in") for x in ("PinX", "PinY", "Width", "Height"))
                                    for k, s in shape_map.items()})
    for c, entry in zip(conns, entries):
        if c.get("from") not in shape_map:
            print(f"WARNING: Unknown node '{c.get('from')}' - skipping")
            continue
        if c.get("to") not in shape_map:
            print(f"WARNING: Unknown node '{c.get('to')}' - skipping")
            continue
        fs, ts = shape_map[c["from"]], shape_map[c["to"]]
        con = page.Drop(tool, 0, 0)
        con.Name = f"connector_{idx:03d}"
        idx += 1
        con.CellsU("BeginX").GlueTo(fs.CellsU("PinX"))
        con.CellsU("BeginY").GlueTo(fs.CellsU("PinY"))
        con.CellsU("EndX").GlueTo(ts.CellsU("PinX"))
        con.CellsU("EndY").GlueTo(ts.CellsU("PinY"))

        fn = fs.Name
        side = get(c, "fromSide", "")
        if side == "left":
            con.CellsU("BeginX").FormulaU = f"{fn}!PinX - 0.30 in"
            con.CellsU("BeginY").FormulaU = f"{fn}!PinY - {fn}!Height*0.5"
        elif side == "right":
            con.CellsU("BeginX").FormulaU = f"{fn}!PinX + 0.30 in"
            con.CellsU("BeginY").FormulaU = f"{fn}!PinY - {fn}!Height*0.5"
        elif side == "middle":
            con.CellsU("BeginX").FormulaU = f"{fn}!PinX"
            con.CellsU("BeginY").FormulaU = f"{fn}!PinY"
        elif side == "center":
            con.CellsU("BeginY").FormulaU = f"{fn}!PinY - {fn}!Height*0.5"

        if get(c, "diagonal"):
            # Aim at the device centres. The connector sits behind the icons, so the line meets each
            # icon's visible outline (Visio's own glue stops at frame corners, short of round icons).
            # An explicit fromSide keeps its A-end attachment.
            tn = ts.Name
            if not side:
                con.CellsU("BeginX").FormulaU = f"{fn}!PinX"
                con.CellsU("BeginY").FormulaU = f"{fn}!PinY"
            con.CellsU("EndX").FormulaU = f"{tn}!PinX"
            con.CellsU("EndY").FormulaU = f"{tn}!PinY"
            try:
                con.CellsU("ShapeRouteStyle").FormulaU = "2"
            except Exception:  # noqa: BLE001
                pass
        if entry and not entry[1]:
            con.CellsU("ShapeRouteStyle").FormulaU = "4" if entry[2] else "3"
        elif entry:
            for (x, y), pt, name in ((("BeginX", "BeginY"), entry[0], fn), (("EndX", "EndY"), entry[1], ts.Name)):
                if pt:
                    con.CellsU(x).FormulaU = f"{name}!PinX + {ps_str(pt[0])} in"
                    con.CellsU(y).FormulaU = f"{name}!PinY + {ps_str(pt[1])} in"
        con.SendToBack()

        lt = str(get(c, "linkType", "default")).lower()
        ls = LINK_STYLE.get(lt, LINK_STYLE["default"])
        color = to_vis_bgr(ls["color"])
        if get(c, "tloc"):
            tk = str(c["tloc"]).lower()
            color = to_vis_bgr(TLOC_STYLE[tk]["hex"] if tk in TLOC_STYLE else "#808080")
        if get(c, "color"):
            color = to_vis_bgr(c["color"])
        con.CellsU("LineColor").FormulaU = f"THEMEGUARD({color})"
        con.CellsU("LineWeight").FormulaU = ls["weight"]
        if ls.get("pattern"):
            con.CellsU("LinePattern").FormulaU = ls["pattern"]
        elif ls["dash"]:
            con.CellsU("LinePattern").FormulaU = "2"

        horiz = abs(con.CellsU("BeginY").Result("in") - con.CellsU("EndY").Result("in")) < 0.05
        if get(c, "labelStack"):
            horiz = False
        label = build_conn_label(c, horiz)
        if label:
            con.Text = label
            con.CellsU("Char.Size").FormulaU = f"{ps_str(ctx.st('connector', 'labelFontSize', 5))} pt"

        # labelPos: 0-1 along the connector, via the TextPosition control (TxtPinX is bound to it);
        # normalised against Width's sign so it always counts from the left/top end
        if get(c, "diagonal"):
            def res(s, *cells):
                return [s.CellsU(x).Result("in") for x in cells]
            bx, by, ex, ey = res(con, "BeginX", "BeginY", "EndX", "EndY")
            pos = float(c["labelPos"]) if has(c, "labelPos") else 0.5
            if ex < bx:
                pos = 1 - pos
            box = ("PinX", "PinY", "Width", "Height")
            pos = visible_label_pos(pos, (bx, by), (ex, ey), res(fs, *box), res(ts, *box))
            if abs(ex - bx) > 0.05:
                con.CellsU("Controls.TextPosition.X").FormulaU = f"Width*{ps_str(pos)}"
            if abs(ey - by) > 0.05:
                con.CellsU("Controls.TextPosition.Y").FormulaU = f"Height*{ps_str(pos)}"
        elif has(c, "labelPos"):
            pos = float(c["labelPos"])
            try:
                if con.CellsU("Width").Result("in") < 0:
                    pos = 1 - pos
                con.CellsU("Controls.TextPosition.X").FormulaU = f"Width*{ps_str(pos)}"
            except Exception:  # noqa: BLE001
                pass

        set_shape_data(con, {
            "LinkType": lt,
            "FromNode": ps_str(c["from"]),
            "ToNode": ps_str(c["to"]),
            "APort": ps_str(c.get("aPort")) if has(c, "aPort") else "",
            "ZPort": ps_str(c.get("zPort")) if has(c, "zPort") else "",
            "AIP": ps_str(c.get("aIp")) if has(c, "aIp") else "",
            "ZIP": ps_str(c.get("zIp")) if has(c, "zIp") else "",
            "VLAN": ps_str(c.get("vlan")) if has(c, "vlan") else "",
            "Bandwidth": ps_str(c.get("bandwidth")) if has(c, "bandwidth") else "",
            "TLOC": ps_str(c.get("tloc")) if has(c, "tloc") else "",
            "Label": label or (ps_str(c.get("label")) if has(c, "label") else ""),
        })

        alt = [f"{c['from']} to {c['to']}", f"Type: {lt}"]
        for key, lab in (("aPort", "A-Port"), ("aIp", "A-IP"), ("zPort", "Z-Port"), ("zIp", "Z-IP"), ("bandwidth", "Bandwidth")):
            if _val(c, key):
                alt.append(f"{lab}: {_val(c, key)}")
        if label:
            alt.append(f"Label: {label}")
        try:
            con.AlternativeText = ", ".join(alt)
        except Exception:  # noqa: BLE001
            pass
        print(f"    Connected: {c['from']} -> {c['to']}")
