"""Rack elevation pages ("type": "rack"). Ported from CiscoVisioDiagram.ps1 (Add-RackPage,
Set-RackShapeData, Add-RackText).

Cisco product masters are drawn at real size (19 in wide, 1.75 in per RU) with Height guarded to
Width; each item is scaled to the rack width and bottom-aligned on its lowest U. F5 masters are
1-D smart shapes: the Begin-End line is stretched and Height scaled in proportion. Frame, rails,
U numbers, labels and generic items are plain shapes.
"""
import math
import re
from datetime import datetime

from .nodes import ps_str
from .spec import get, has, title_case
from .styles import themeguard

GENERIC_STYLE = {
    "patch-panel":   {"fill": "#262626", "text": "#FFFFFF", "name": "Patch panel"},
    "fiber-panel":   {"fill": "#1F4E79", "text": "#FFFFFF", "name": "Fiber panel"},
    "cable-manager": {"fill": "#595959", "text": "#FFFFFF", "name": "Cable manager"},
    "blank":         {"fill": "#D0D0D0", "text": "#595959", "name": "Blank"},
    "shelf":         {"fill": "#BFBFBF", "text": "#262626", "name": "Shelf"},
    "pdu":           {"fill": "#7F6000", "text": "#FFFFFF", "name": "PDU"},
    "ups":           {"fill": "#375623", "text": "#FFFFFF", "name": "UPS"},
    "generic":       {"fill": "#A6A6A6", "text": "#000000", "name": "Equipment"},
}

# Same formats as the PowerShell script's $rackDateFormats (invariant culture)
DATE_FORMATS = ["%Y-%m-%d", "%Y/%m/%d", "%Y-%m-%dT%H:%M:%S", "%Y-%m-%d %H:%M:%S", "%Y%m%d",
                "%m/%d/%Y", "%m/%d/%y", "%d-%b-%Y", "%d %b %Y", "%b %d, %Y", "%B %d, %Y",
                "%m/%d/%Y %H:%M", "%m/%d/%Y %I:%M %p"]


def parse_date(val):
    for f in DATE_FORMATS:
        try:
            return datetime.strptime(val.strip(), f)
        except ValueError:
            pass
    return None


def _q(s):
    return '"' + str(s).replace('"', '""') + '"'


def set_rack_shape_data(sh, fields, types, pg_name, who):
    """Shape data rows: dates (name mentions date/expir, or dataTypes "date") as Visio dates,
    "number" as numbers, the rest as text. Existing rows are reused. Returns warning count."""
    bad = 0
    for name, raw in fields.items():
        val = ps_str(raw).strip()
        row = re.sub(r"[^A-Za-z0-9_]", "", name)
        if not row:
            continue
        if row[0].isdigit():
            row = f"F{row}"
        tp = get(types, name)
        kind = str(tp).lower() if tp else ("date" if re.search(r"(?i)date|expir", name) else "string")
        if not sh.CellExistsU(f"Prop.{row}", 0):
            sh.AddNamedRow(243, row, 0)
            sh.CellsU(f"Prop.{row}.Label").FormulaU = _q(name)
        formula, t = '""', 0
        if kind == "date":
            t = 5
            if val:
                dt = parse_date(val)
                if dt:
                    formula = f"DATE({dt.year},{dt.month},{dt.day})"
                else:
                    print(f"WARNING:   [{pg_name}] {who} '{name}' = '{val}' is not a date (use yyyy-mm-dd) - stored as text")
                    bad += 1
                    t, formula = 0, _q(val)
        elif kind == "number" and val:
            try:
                formula, t = ps_str(float(val)), 2
            except ValueError:
                formula = _q(val)
        elif val:
            formula = _q(val)
        try:
            sh.CellsU(f"Prop.{row}.Type").FormulaU = str(t)
        except Exception:  # noqa: BLE001
            pass
        try:
            sh.CellsU(f"Prop.{row}.Value").FormulaU = formula
        except Exception as e:  # noqa: BLE001
            print(f"WARNING:   [{pg_name}] {who} '{name}': {e}")
            bad += 1
    return bad


def add_rack_text(page, name, l, t, r, b, text, pt, color, h_align, bold):
    s = page.DrawRectangle(l, t, r, b)
    s.Name = name
    s.Text = text
    for cell, f in (("LinePattern", "0"), ("FillPattern", "0"), ("Char.Size", f"{ps_str(pt)} pt"),
                    ("Char.Color", themeguard(color)), ("Char.Style", "1" if bold else "0"),
                    ("Para.HorzAlign", str(h_align)), ("VerticalAlign", "1"), ("TopMargin", "0 pt"),
                    ("BottomMargin", "0 pt"), ("LeftMargin", "0 pt"), ("RightMargin", "0 pt"), ("ObjType", "4")):
        s.CellsU(cell).FormulaU = f


def page_racks(ps, all_pages):
    """racks[], or another page's racks via "racksFrom": "<pageName>"."""
    if has(ps, "racks"):
        return list(ps["racks"] or [])
    if has(ps, "racksFrom"):
        for p in all_pages:
            if get(get(p, "diagram"), "pageName") == ps["racksFrom"] and has(p, "racks"):
                return list(p["racks"] or [])
        print(f"WARNING: racksFrom '{ps['racksFrom']}': no page with that pageName and racks[]")
    return []


def rack_members(names) -> list:
    """[(rack id, [shape names])] for each rack drawn on a page, from the shapes' names. Longer ids are
    matched first, so rack "a" does not take the shapes of rack "a_1"."""
    left, found = list(names), {}
    order = [m.group(1) for m in (re.match(r"rack_(.+)_frame$", n) for n in left) if m]
    for rid in sorted(order, key=len, reverse=True):
        pre = (f"rack_{rid}_", f"rackitem_{rid}_", f"rackLabel_{rid}_")
        found[rid] = [n for n in left if n.startswith(pre)]
        taken = set(found[rid])
        left = [n for n in left if n not in taken]
    return [(rid, found[rid]) for rid in order]


def _int(v):
    return int(round(float(v)))


def add_rack_page(page, ctx, racks, session):
    """Draw every rack on the page. Returns the number of rack items placed."""
    ps, dg, pg_w, pg_h, pg_name = ctx.ps, ctx.dg, ctx.width, ctx.height, ctx.name
    find = session.find_master
    u_in = 1.75
    rail_w = float(get(dg, "rackRailIn", 0.16))
    cap_h = 0.10
    lbl_gap = 0.08
    lbl_w = float(get(dg, "rackLabelWidthIn", 2.2))
    gap_x = float(get(dg, "rackGapIn", 0.35))
    font_pt = float(get(dg, "rackFontSize", 6))
    page_face = str(get(ps, "face", "front")).lower()

    top_in = float(get(dg, "rackTopIn", 1.0))
    bot_in = float(get(dg, "rackBottomIn", 1.85 if ctx.shown("footer") else 0.6))
    max_u = max(_int(get(r, "uHeight", 42)) for r in racks)
    scale = (pg_h - top_in - bot_in - 2 * cap_h) / (max_u * u_in)
    if all(not has(r, "x") for r in racks):
        n = len(racks)
        start_x = float(get(dg, "rackStartX", 0.4))
        fixed_w = n * (2 * rail_w + lbl_gap + lbl_w) + (n - 1) * gap_x
        w_scale = (pg_w - 0.15 - start_x - fixed_w) / (19 * n)
        if w_scale > 0:
            scale = min(scale, w_scale)
    if has(dg, "rackScale"):
        scale = min(scale, float(dg["rackScale"]))
    scale = math.floor(scale * 10000) / 10000
    inner_w = 19 * scale
    u_h = u_in * scale
    floor_y = bot_in + cap_h
    print(f"  [{pg_name}] Rack scale {ps_str(scale)} ({ps_str(round(u_h, 3))} in per RU), {len(racks)} rack(s)")

    d_types = get(ps, "dataTypes", get(dg, "dataTypes"))
    label_fields = list(get(ps, "rackLabelFields", get(dg, "rackLabelFields", [])) or [])

    placed = 0
    next_x = float(get(dg, "rackStartX", 0.4))
    for rack in racks:
        rid = re.sub(r"[^A-Za-z0-9]", "_", ps_str(get(rack, "id", f"rack{placed}")))
        r_name = ps_str(get(rack, "name", rid))
        units = _int(get(rack, "uHeight", 42))
        face = str(get(rack, "face", page_face)).lower()
        fl = float(get(rack, "x", next_x))
        il = fl + rail_w
        ir = il + inner_w
        fr = ir + rail_w
        ib = floor_y
        it = ib + units * u_h
        next_x = fr + lbl_gap + lbl_w + gap_x
        if fr + lbl_gap + lbl_w > pg_w - 0.1:
            print(f"WARNING:   [{pg_name}] Rack '{r_name}' (with labels) runs past the right page edge")

        frame = page.DrawRectangle(fl, it + cap_h, fr, ib - cap_h)
        frame.Name = f"rack_{rid}_frame"
        frame.CellsU("FillForegnd").FormulaU = themeguard("#404040")
        frame.CellsU("LineColor").FormulaU = themeguard("#1A1A1A")
        frame.CellsU("ObjType").FormulaU = "4"
        opening = page.DrawRectangle(il, it, ir, ib)
        opening.Name = f"rack_{rid}_opening"
        opening.CellsU("FillForegnd").FormulaU = themeguard("#FFFFFF")
        opening.CellsU("LinePattern").FormulaU = "0"
        opening.CellsU("ObjType").FormulaU = "4"

        num_pt = min(5, max(3.5, round(u_h * 72 * 0.6, 1)))
        num_step = 1 if u_h >= 0.09 else 5
        for u in range(1, units + 1):
            yb = ib + (u - 1) * u_h
            if u > 1:
                ln = page.DrawLine(il, yb, ir, yb)
                ln.Name = f"rack_{rid}_u{u}"
                ln.CellsU("LineColor").FormulaU = themeguard("#E3E3E3")
                ln.CellsU("LineWeight").FormulaU = "0.25 pt"
                ln.CellsU("ObjType").FormulaU = "4"
            if u % num_step == 0 or u == 1:
                add_rack_text(page, f"rack_{rid}_n{u}", fl, yb + u_h, il, yb, str(u), num_pt, "#FFFFFF", 1, False)

        add_rack_text(page, f"rack_{rid}_name", fl, it + cap_h + 0.30, fr + lbl_gap + lbl_w, it + cap_h + 0.04,
                      r_name, 9, "#000000", 0, True)

        occupied = {}
        warnings = 0
        items = list(get(rack, "items", []) or [])
        for ix, item in enumerate(items):
            if not has(item, "u"):
                print(f"WARNING:   [{pg_name}] {r_name} item {ix} has no 'u' - skipped")
                warnings += 1
                continue
            u = _int(item["u"])
            label = ps_str(get(item, "label", ""))
            detail = ps_str(get(item, "detail", ""))
            typ = ps_str(get(item, "type", "")).lower()
            m_name = ps_str(get(item, "master", ""))
            ru = _int(item["ru"]) if has(item, "ru") else 0
            iname = f"rackitem_{rid}_{ix}"
            model = ps_str(get(item, "model", ""))
            model_text = ""
            if not m_name and not typ and model:
                # CSV "Model": try "<Model> Front", then "<Model>"; else a labelled block
                for cand in (f"{model} Front", model):
                    if find(cand) is not None:
                        m_name = cand
                        break
                if not m_name:
                    typ, model_text = "generic", model
                    print(f"  [{pg_name}] {r_name} '{label}': no master for model '{model}' - drawn as a block (set Master)")
            if not detail and model:
                detail = model

            master, show_back = None, False
            if m_name:
                master = find(m_name)
                rear_given = ps_str(get(item, "masterRear", ""))
                if master is None:
                    print(f"WARNING:   [{pg_name}] Master '{m_name}' not found - drawing a placeholder for '{label}'")
                    warnings += 1
                elif face == "rear" and not rear_given and master.Shapes.Item(1).CellExistsU("User.ShowBack", 0):
                    show_back = True   # F5 smart shapes carry their own rear view
                elif face == "rear":
                    rear_name = rear_given
                    if not rear_name and re.search(r"(?i) Front$", m_name):
                        rear_name = re.sub(r"(?i) Front$", " Rear", m_name)
                    rear_master = find(rear_name) if rear_name else None
                    if rear_master is not None:
                        master, m_name = rear_master, rear_name
                    elif rear_name:
                        print(f"WARNING:   [{pg_name}] No rear view '{rear_name}' for '{label}' - using the front view (set masterRear)")
                        warnings += 1
                    else:
                        print(f"WARNING:   [{pg_name}] '{m_name}' has no rear view (name doesn't end in ' Front') - using it as is; set masterRear if a rear master exists")
                        warnings += 1

            yb = ib + (u - 1) * u_h
            if master is not None:
                # 16 in or wider is a 19-in chassis and fills the rack; narrower desktop chassis
                # keep their true width, centred
                real_w = 19.0
                try:
                    real_w = float(master.Shapes.Item(1).CellsU("Width").ResultIU)
                except Exception:  # noqa: BLE001
                    pass
                if real_w <= 0:
                    real_w = 19.0
                full_width = real_w >= 16
                target_w = inner_w if full_width else real_w * scale
                sh = page.Drop(master, il + inner_w / 2, yb + 0.5)
                if show_back:
                    sh.CellsU("User.ShowBack").FormulaU = "1"
                ru_given = ru > 0
                is_1d = bool(sh.OneD)
                if is_1d:
                    # F5 1-D smart shape: stretch the Begin-End line to the rack width, scale Height
                    # by the same factor unless guarded (never change the aspect ratio), align on U
                    full_width, target_w = True, inner_w
                    bl, bb, br, bt = sh.BoundingBox(1)
                    ratio = (bt - bb) / (br - bl) if br - bl > 0 else u_in / 19
                    nat_ru = ratio * 19 / u_in
                    if not ru_given:
                        ru = max(1, int(round(nat_ru)))
                    w0, h0 = sh.CellsU("Width").ResultIU, sh.CellsU("Height").ResultIU
                    sh.CellsU("BeginX").FormulaU = ps_str(il)
                    sh.CellsU("EndX").FormulaU = ps_str(il + inner_w)
                    sh.CellsU("BeginY").FormulaU = ps_str(yb)
                    sh.CellsU("EndY").FormulaU = ps_str(yb)
                    if w0 > 0 and not re.search(r"(?i)GUARD", sh.CellsU("Height").FormulaU):
                        try:
                            sh.CellsU("Height").FormulaU = ps_str(h0 * inner_w / w0)
                        except Exception:  # noqa: BLE001
                            pass
                    bl, bb, br, bt = sh.BoundingBox(1)
                    dx, dy = il - bl, yb - bb
                    sh.CellsU("BeginX").FormulaU = ps_str(il + dx)
                    sh.CellsU("EndX").FormulaU = ps_str(il + inner_w + dx)
                    sh.CellsU("BeginY").FormulaU = ps_str(yb + dy)
                    sh.CellsU("EndY").FormulaU = ps_str(yb + dy)
                    drawn_ru = (bt - bb) / u_h
                else:
                    ratio = sh.CellsU("Height").ResultIU / sh.CellsU("Width").ResultIU
                    nat_ru = ratio * (19 if full_width else real_w) / u_in
                    if not ru_given:
                        ru = max(1, int(round(nat_ru)))
                    sh.CellsU("Width").FormulaU = ps_str(target_w)
                    try:
                        sh.CellsU("Height").FormulaU = ps_str(target_w * ratio)   # guarded = follows width
                    except Exception:  # noqa: BLE001
                        pass
                    drawn_ru = sh.CellsU("Height").ResultIU / u_h
                if ru_given and abs(drawn_ru - ru) > 0.3:
                    print(f"WARNING:   [{pg_name}] '{m_name}' is drawn {drawn_ru:,.1f} RU tall but placed as {ru} RU (e.g. antennas or modules) - check U{u}")
                    warnings += 1
                elif not ru_given and abs(nat_ru - round(nat_ru)) > 0.15:
                    print(f"WARNING:   [{pg_name}] '{m_name}' is drawn {nat_ru:,.1f} RU tall, so U{u}-U{u + ru - 1} ({ru} RU) is reserved - set 'ru' if the chassis is shorter")
                    warnings += 1
                if not is_1d:
                    sh.CellsU("PinX").FormulaU = ps_str(il + (inner_w - target_w) / 2 + sh.CellsU("LocPinX").ResultIU)
                    sh.CellsU("PinY").FormulaU = ps_str(yb + sh.CellsU("LocPinY").ResultIU)
                sh.Name = iname
            else:
                if ru <= 0:
                    ru = 1
                st = GENERIC_STYLE.get(typ, GENERIC_STYLE["generic"])
                inner = ps_str(get(item, "text", m_name or model_text or st["name"]))
                sh = page.DrawRectangle(il + 0.01, yb + ru * u_h - 0.006, ir - 0.01, yb + 0.006)
                sh.Name = iname
                sh.Text = inner
                sh.CellsU("FillForegnd").FormulaU = themeguard(st["fill"])
                sh.CellsU("LineColor").FormulaU = themeguard("#1A1A1A")
                sh.CellsU("LineWeight").FormulaU = "0.25 pt"
                sh.CellsU("Char.Size").FormulaU = f"{ps_str(min(font_pt, max(4, round(u_h * 72 * 0.55, 1))))} pt"
                sh.CellsU("Char.Color").FormulaU = themeguard(st["text"])
                sh.CellsU("TopMargin").FormulaU = "0 pt"
                sh.CellsU("BottomMargin").FormulaU = "0 pt"
                if m_name:
                    sh.CellsU("LineColor").FormulaU = themeguard("#C00000")
                    sh.CellsU("LineWeight").FormulaU = "1 pt"

            # Shape data: position first, then the item's data fields (CSV or spec)
            fields = {"Rack": r_name, "U Position": str(u), "Rack Units": str(ru if ru > 0 else 1), "Face": face}
            if label:
                fields["Label"] = label
            for k, v in (get(item, "data") or {}).items():
                fields[k] = v
            types = {"U Position": "number", "Rack Units": "number"}
            types.update(d_types or {})
            warnings += set_rack_shape_data(sh, fields, types, pg_name, f"{r_name} '{label or iname}'")
            for lf in label_fields:
                if str(lf) in fields and ps_str(fields[str(lf)]).strip():
                    detail = f"{detail}  {ps_str(fields[str(lf)])}".strip()
            placed += 1

            top = u + ru - 1
            if u < 1 or top > units:
                print(f"WARNING:   [{pg_name}] {r_name} '{label}' U{u}-U{top} is outside the {units}U rack")
                warnings += 1
            for k in range(u, top + 1):
                if k in occupied:
                    print(f"WARNING:   [{pg_name}] {r_name} U{k} is used by both '{occupied[k]}' and '{label or m_name}'")
                    warnings += 1
                else:
                    occupied[k] = label or m_name or typ

            if label or detail:
                if detail and ru >= 2:
                    txt = f"{label}\n{detail}"
                elif detail:
                    txt = f"{label}   {detail}".strip()
                else:
                    txt = label
                l_pt = float(get(item, "fontSize", font_pt))
                l_h = max(ru * u_h, 0.16)
                cy = yb + ru * u_h / 2
                add_rack_text(page, f"rackLabel_{rid}_{ix}", fr + lbl_gap, cy + l_h / 2, fr + lbl_gap + lbl_w,
                              cy - l_h / 2, txt, l_pt, "#000000", 0, False)

        used = sum(1 for k in occupied if 1 <= k <= units)
        summary = f"{units}U  |  {used} U used  |  {units - used} U free  |  {title_case(face)} view"
        add_rack_text(page, f"rack_{rid}_summary", fl, ib - cap_h - 0.04, fr + lbl_gap + lbl_w, ib - cap_h - 0.24,
                      summary, 6, "#404040", 0, False)
        print(f"  [{pg_name}] Rack '{r_name}': {len(items)} items, {used}/{units} U used, {warnings} warning(s)")
    return placed
