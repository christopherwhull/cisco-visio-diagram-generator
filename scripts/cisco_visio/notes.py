"""Node notes: a callout box with a dashed leader line glued to the node, for config snippets or
comments ("notes" on a node). Mirrors the Node notes section of CiscoVisioDiagram.ps1."""
from .nodes import ps_str, safe_id, set_shape_data
from .spec import get, has
from .styles import themeguard


def _bounds(page, shape_map, node_id):
    """Union box (L, R, B, T) of the node icon and its outside label shape."""
    shps = [shape_map[node_id]]
    try:
        shps.append(page.Shapes.ItemU(f"label_{safe_id(node_id)}"))
    except Exception:  # noqa: BLE001
        pass
    L = B = float("inf")
    R = T = float("-inf")
    for s in shps:
        px, py = s.CellsU("PinX").Result("in"), s.CellsU("PinY").Result("in")
        hw, hh = s.CellsU("Width").Result("in") / 2, s.CellsU("Height").Result("in") / 2
        L, R, B, T = min(L, px - hw), max(R, px + hw), min(B, py - hh), max(T, py + hh)
    return L, R, B, T


def add_node_notes(page, ctx, app, shape_map):
    nodes = [n for n in ctx.ps.get("nodes") or [] if get(n, "notes") and n.get("id") in shape_map]
    if not nodes:
        return
    tool = app.ConnectorToolDataObject
    font_id = None
    try:
        font_id = page.Document.Fonts.Item("Consolas").ID
    except Exception:  # noqa: BLE001
        print("WARNING:   Font 'Consolas' not available - notes keep the default font")
    for n in nodes:
        raw = n["notes"]
        text = "\n".join(ps_str(x) for x in raw) if isinstance(raw, list) else ps_str(raw)
        fs = float(get(n, "notesFontSize", 6))
        w = float(get(n, "notesWidth", 1.8))
        h = round(len(text.split("\n")) * fs * 1.25 / 72 + 0.08, 3)
        side = str(get(n, "notesSide", "below")).lower()
        gap = 0.2
        L, R, B, T = _bounds(page, shape_map, n["id"])
        cx = (L + R) / 2
        if side == "above":
            left, top = cx - w / 2, T + gap + h
        elif side == "left":
            left, top = L - gap - w, T
        elif side == "right":
            left, top = R + gap, T
        else:
            left, top = cx - w / 2, B - gap
        off = get(n, "notesOffset")
        if isinstance(off, list) and len(off) == 2:
            left, top = left + float(off[0]), top - float(off[1])   # dy is downward, like y
        if left < 0 or left + w > ctx.width or top - h < 0 or top > ctx.height:
            print(f"WARNING:   [{ctx.name}] notes for '{n['id']}' run off the page - set notesSide or notesOffset")

        sid = safe_id(n["id"])
        box = page.DrawRectangle(left, top, left + w, top - h)
        box.Name = f"note_{sid}"
        box.Text = text
        for cell, f in (("FillForegnd", themeguard("#FFF9DB")), ("LineColor", themeguard("#BF9000")),
                        ("LineWeight", "0.5 pt"), ("Char.Size", f"{ps_str(fs)} pt"), ("Para.HorzAlign", "0"),
                        ("VerticalAlign", "1"), ("LeftMargin", "3 pt"), ("RightMargin", "3 pt"),
                        ("TopMargin", "2 pt"), ("BottomMargin", "2 pt"), ("ObjType", "4")):
            box.CellsU(cell).FormulaU = f
        if font_id is not None:
            box.CellsU("Char.Font").FormulaU = str(font_id)

        lead = page.Drop(tool, 0, 0)
        lead.Name = f"note_{sid}_leader"
        # Box end by formula: Visio won't glue to an ObjType 4 shape, and the formula still follows the box
        lead.CellsU("BeginX").FormulaU = f"{box.Name}!PinX"
        lead.CellsU("BeginY").FormulaU = f"{box.Name}!PinY"
        lead.CellsU("EndX").GlueTo(shape_map[n["id"]].CellsU("PinX"))
        lead.CellsU("EndY").GlueTo(shape_map[n["id"]].CellsU("PinY"))
        for cell, f in (("ShapeRouteStyle", "2"), ("LineColor", themeguard("#BF9000")),
                        ("LineWeight", "0.5 pt"), ("LinePattern", "2")):
            lead.CellsU(cell).FormulaU = f
        lead.SendToBack()

        set_shape_data(shape_map[n["id"]], {"Notes": text.replace("\n", " | ")})
        print(f"    Note: {n['id']} ({side})")
