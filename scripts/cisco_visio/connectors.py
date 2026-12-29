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


def draw_connectors(page, ctx, app, shape_map):
    conns = ctx.ps.get("connectors") or []
    print(f"  [{ctx.name}] Drawing {len(conns)} connectors...")
    tool = app.ConnectorToolDataObject
    idx = 1
    for c in conns:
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
