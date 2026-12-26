"""Auto connection legend (right panel). Ported from New-CiscoVisioDiagram.ps1 (Auto legend)."""
from .nodes import ps_str
from .spec import get, has
from .styles import LINK_STYLE, TLOC_STYLE, themeguard

DEFAULT_ROWS = [
    ("wan", "WAN Uplink", "#C00000", "2 pt", False),
    ("routed", "Routed L3", "#003087", "2 pt", False),
    ("trunk", "802.1Q Trunk", "#E07000", "1.5 pt", False),
    ("access", "Access Port", "#808080", "1 pt", False),
    ("wireless", "Wireless/CAPWAP", "#00B0F0", "1 pt", False),
    ("management", "Management", "#7030A0", "0.75 pt", True),
    ("portchannel", "Port-Channel", "#C55A11", "1.5 pt", False),
]


def _row(t, name, color, weight, dash, pattern=None):
    return {"type": t, "name": name, "color": color, "weight": weight, "dash": dash, "pattern": pattern}


def legend_rows(ps):
    dg = ps.get("diagram") or {}
    rows = [_row(*r) for r in DEFAULT_ROWS]
    used, tlocs = set(), {}
    for c in ps.get("connectors") or []:
        t = str(c["linkType"]).lower() if get(c, "linkType") else "default"
        if get(c, "tloc"):
            tlocs[str(c["tloc"]).lower()] = t
        else:
            used.add(t)
    if get(dg, "legendUsedOnly"):
        rows = [r for r in rows if r["type"] in used]
    if "ha" in used:
        rows.append(_row("ha", "HA / Failover", "#00A651", "1.5 pt", True))
    for tk, t in tlocs.items():
        w = LINK_STYLE[t]["weight"] if t in LINK_STYLE else "2 pt"
        if tk in TLOC_STYLE:
            rows.append(_row(f"tloc:{tk}", f"Underlay: {TLOC_STYLE[tk]['name']} ({tk})", TLOC_STYLE[tk]["hex"], w, False))
        else:
            rows.append(_row(f"tloc:{tk}", f"Underlay: {tk}", "#808080", w, False))
    if "overlay" in used:
        rows.append(_row("overlay", "Overlay IPsec tunnel", "#008B8B", "1.5 pt", True, "2"))
    if "control" in used:
        rows.append(_row("control", "Control plane (DTLS/TLS)", "#7F7F7F", "1 pt", True, "3"))
    if has(dg, "legendEntries"):
        rows = [_row(None, le.get("name"), le.get("color"), get(le, "weight", "1 pt"), bool(get(le, "dash", False)),
                     ps_str(le["pattern"]) if has(le, "pattern") else None)
                for le in dg["legendEntries"] or []]
    return rows


def add_legend(page, ctx):
    if not ctx.shown("legend"):
        return
    rows = legend_rows(ctx.ps)
    dg, pg_w, pg_h = ctx.dg, ctx.width, ctx.height
    xr = ctx.ly("legend", "xFromRight", 0.15)
    y_top = float(dg["legendYTop"]) if has(dg, "legendYTop") else ctx.ly("legend", "yFromTop", 4.40)
    w = ctx.ly("legend", "width", 2.70)
    h = ctx.ly("legend", "height", 1.20)
    pad = 0.08
    row_h = ctx.ly("legend", "rowHeight", 0.115)
    need = pad + 0.12 + 0.06 + len(rows) * row_h + pad
    if h < need:
        h = round(need, 3)
    if ctx.shown("footer"):
        max_top = pg_h - ctx.ly("footer", "bottomMargin", 0.20) - ctx.ly("footer", "height", 1.10) - h - 0.05
        if y_top > max_top:
            y_top = max_top
    x = pg_w - w - xr
    sw_w = ctx.ly("legend", "swatchWidth", 0.22)
    bg = ctx.st("legend", "bgColor", "#FAFAFA")
    border = ctx.st("legend", "borderColor", "#AAAAAA")
    fs = f"{ps_str(ctx.st('legend', 'fontSize', 6))} pt"

    b = page.DrawRectangle(x, pg_h - y_top, x + w, pg_h - y_top - h)
    b.Name = "legend_bg"
    b.Text = ""
    b.CellsU("FillForegnd").FormulaU = themeguard(bg)
    b.CellsU("LineColor").FormulaU = themeguard(border)

    hdr = page.DrawRectangle(x + pad, pg_h - y_top - pad, x + w - pad, pg_h - y_top - pad - 0.12)
    hdr.Name = "legend_header"
    for m in ("LeftMargin", "RightMargin", "TopMargin", "BottomMargin"):
        hdr.CellsU(m).FormulaU = "0 pt"   # default 4pt margins exceed this 0.12in box
    hdr.Text = "CONNECTION LEGEND"
    for cell, f in (("FillForegnd", themeguard(bg)), ("LineColor", themeguard(bg)), ("Char.Size", fs),
                    ("Char.Style", "17"), ("Para.HorzAlign", "0"), ("VerticalAlign", "0")):
        hdr.CellsU(cell).FormulaU = f

    for i, r in enumerate(rows):
        row_top = y_top + pad + 0.12 + 0.06 + i * row_h
        line_y = pg_h - row_top - row_h / 2
        ln = page.DrawLine(x + pad, line_y, x + pad + sw_w, line_y)
        ln.Name = f"legend_line_{i}"
        ln.CellsU("LineColor").FormulaU = themeguard(r["color"])
        ln.CellsU("LineWeight").FormulaU = r["weight"]
        if r["pattern"]:
            ln.CellsU("LinePattern").FormulaU = r["pattern"]
        elif r["dash"]:
            ln.CellsU("LinePattern").FormulaU = "2"
        for cell in ("BeginArrow", "EndArrow"):
            try:
                ln.CellsU(cell).FormulaU = "0"
            except Exception:  # noqa: BLE001
                pass
        lb = page.DrawRectangle(x + pad + sw_w + 0.06, pg_h - row_top, x + w - pad, pg_h - row_top - row_h)
        lb.Name = f"legend_lbl_{i}"
        lb.Text = r["name"]
        for cell, f in (("FillForegnd", themeguard(bg)), ("LineColor", themeguard(bg)), ("Char.Size", fs),
                        ("Para.HorzAlign", "0"), ("VerticalAlign", "1")):
            lb.CellsU(cell).FormulaU = f
    print(f"  [{ctx.name}] Added legend.")
