"""Page framework shared by every page type: size, print setup, title box, text boxes,
branch-info box, footer and final z-order. Ported from CiscoVisioDiagram.ps1."""
import os
import re
from datetime import datetime

from .nodes import device_rows, safe_id
from .spec import get, has, title_case, camel_to_label
from .styles import themeguard


class PageContext:
    """One page spec plus the layout / style / show lookups (Get-LyVal, Get-StVal, Get-ShowVal)."""

    def __init__(self, ps):
        self.ps = ps
        dg = ps.get("diagram") or {}
        self.dg = dg
        self.is_rack = str(get(ps, "type", "")).lower() == "rack"
        self.width = float(get(dg, "pageWidthIn", 11))
        self.height = float(get(dg, "pageHeightIn", 8.5))
        self.name = str(get(dg, "pageName", "Network"))
        self.title = str(get(dg, "title", "Cisco Diagram"))
        self.layout = dg.get("layout") if has(dg, "layout") else None
        self.style = dg.get("style") if has(dg, "style") else None
        self.show = dg.get("show") if has(dg, "show") else None

    def ly(self, section, key, default):
        sec = get(self.layout, section)
        if has(sec, key):
            return float(sec[key])
        return default

    def st(self, section, key, default):
        sec = get(self.style, section)
        if has(sec, key):
            return sec[key]
        return default

    def shown(self, key):
        if has(self.show, key):
            return bool(self.show[key])
        if self.is_rack and key == "legend":
            return False   # no links on a rack page
        return True


def setup_page(page, ctx: PageContext):
    sheet = page.PageSheet
    sheet.CellsU("PageWidth").FormulaU = f"{ctx.width:g}"
    sheet.CellsU("PageHeight").FormulaU = f"{ctx.height:g}"
    # Print setup - default: tabloid (5), landscape (2), fit 1x1
    paper, orient, fit_x, fit_y = 5, 2, 1, 1
    psu = get(ctx.dg, "printSetup")
    if psu:
        if has(psu, "paperKind"):
            paper = int(psu["paperKind"])
        if has(psu, "landscape"):
            orient = 2 if psu["landscape"] else 1
        if has(psu, "fitPagesX"):
            fit_x = int(psu["fitPagesX"])
        if has(psu, "fitPagesY"):
            fit_y = int(psu["fitPagesY"])
        if has(psu, "scalePct"):
            fit_x = fit_y = 0
    try:
        sheet.CellsU("PaperKind").FormulaU = str(paper)
        sheet.CellsU("PrintPageOrientation").FormulaU = str(orient)
        sheet.CellsU("PagesX").FormulaU = str(fit_x)
        sheet.CellsU("PagesY").FormulaU = str(fit_y)
        if fit_x > 0 or fit_y > 0:
            sheet.CellsU("OnPage").FormulaU = "TRUE"
    except Exception as e:  # noqa: BLE001 - COM errors vary by Visio build
        print(f"WARNING: Print setup skipped on {ctx.name}: {e}")


def add_title_box(page, ctx: PageContext):
    if not ctx.shown("titleBox"):
        return
    x = ctx.ly("titleBox", "x", 0.4)
    y_from = ctx.ly("titleBox", "yFromTop", 0.1)
    w = ctx.ly("titleBox", "width", 5.1)
    h = ctx.ly("titleBox", "height", 0.4)
    s = page.DrawRectangle(x, ctx.height - y_from, x + w, ctx.height - y_from - h)
    s.Text = ctx.title
    s.Name = "diagram_title"
    s.CellsU("LineColor").FormulaU = themeguard(ctx.st("titleBox", "lineColor", "#FFFFFF"))
    s.CellsU("FillForegnd").FormulaU = themeguard(ctx.st("titleBox", "fillColor", "#FFFFFF"))
    s.CellsU("Char.Size").FormulaU = f"{ctx.st('titleBox', 'fontSize', 14)} pt"
    s.CellsU("Char.Style").FormulaU = "17"
    s.CellsU("Para.HorzAlign").FormulaU = "0"
    s.CellsU("VerticalAlign").FormulaU = "0"
    s.SendToBack()


def build_vlan_ssid_content(ps) -> str:
    lines = []
    vlans = ps.get("vlans") or []
    if vlans:
        # FHRP column: map each VLAN to its HSRP/VRRP/GLBP group ("vlan", else vip = gw, else id)
        fhrp_by_vlan, fhrp_proto = {}, None
        for fg in ps.get("fhrp") or []:
            proto = str(get(fg, "protocol", "HSRP")).upper()
            fhrp_proto = proto if fhrp_proto in (None, proto) else "FHRP"
            for g in [g for g in (fg.get("groups") or []) if g]:
                v_match = None
                if has(g, "vlan") and str(g["vlan"]):
                    v_match = next((v for v in vlans if str(v.get("id")) == str(g["vlan"])), None)
                if not v_match and get(g, "vip"):
                    v_match = next((v for v in vlans if get(v, "gw") == g["vip"]), None)
                if not v_match:
                    v_match = next((v for v in vlans if str(v.get("id")) == str(g.get("id"))), None)
                if v_match:
                    cell = str(g.get("id"))
                    if get(g, "name"):
                        cell += f" {g['name']}"
                    fhrp_by_vlan[str(v_match.get("id"))] = cell
        has_fhrp = bool(fhrp_by_vlan)
        lines.append("VLAN TABLE")
        if has_fhrp:
            lines.append(f"VLAN  Name        Subnet           GW           {fhrp_proto}")
            lines.append("----  ----------  ---------------  -----------  ------------")
        else:
            lines.append("VLAN  Name        Subnet           GW")
            lines.append("----  ----------  ---------------  ----------")
        for v in vlans:
            vid = str(v.get("id")).ljust(5)
            name = str(v.get("name", "")).ljust(11)
            fh = fhrp_by_vlan.get(str(v.get("id")), "") if has_fhrp else ""
            if get(v, "gw"):
                sub = str(v.get("subnet", "")).ljust(16)
                gw = str(v["gw"]).ljust(12) if has_fhrp else str(v["gw"])
                lines.append(f"{vid} {name} {sub} {gw} {fh}".rstrip())
            else:
                lines.append(f"{vid} {name} {v.get('subnet', '')}")
    ssids = ps.get("ssids") or []
    if ssids:
        if lines:
            lines.append("")
        lines.append("SSID MAP")
        lines.append("SSID             VLAN  Security    Band")
        lines.append("---------------  ----  ----------  ----")
        for s in ssids:
            lines.append(f"{str(s.get('name', '')).ljust(16)} {str(s.get('vlan', '')).ljust(5)} "
                         f"{str(s.get('security', '')).ljust(11)} {s.get('band', '')}")
    return "\n".join(lines)


def add_text_boxes(page, ctx: PageContext, doc):
    boxes = ctx.ps.get("textBoxes") or []
    if not has(ctx.ps, "textBoxes"):
        return
    print(f"  [{ctx.name}] Rendering {len(boxes)} text boxes...")
    for tb in boxes:
        x, y, w, h = float(tb["x"]), float(tb["y"]), float(tb["width"]), float(tb["height"])
        s = page.DrawRectangle(x, ctx.height - y, x + w, ctx.height - y - h)
        s.Name = "textbox_" + re.sub(r"[^A-Za-z0-9]", "_", str(tb.get("id", "")))
        content = ""
        if get(tb, "generateFrom") == "vlans-ssids":
            content = build_vlan_ssid_content(ctx.ps)
        elif get(tb, "content"):
            content = tb["content"]
        s.Text = content
        s.CellsU("FillForegnd").FormulaU = themeguard(get(tb, "bgColor", "#F7F7F7"))
        s.CellsU("LineColor").FormulaU = themeguard("#CCCCCC")
        s.CellsU("Char.Size").FormulaU = f"{get(tb, 'fontSize', 8)} pt"
        if get(tb, "bold"):
            s.CellsU("Char.Style").FormulaU = "17"
        if get(tb, "fontName"):
            try:
                s.CellsU("Char.Font").FormulaU = str(doc.Fonts.Item(str(tb["fontName"])).ID)
            except Exception:  # noqa: BLE001
                print(f"WARNING: Font '{tb['fontName']}' not available - keeping default")
        s.CellsU("Para.HorzAlign").FormulaU = {"center": "1", "right": "2"}.get(get(tb, "align", "left"), "0")
        s.CellsU("VerticalAlign").FormulaU = {"middle": "1", "bottom": "2"}.get(get(tb, "verticalAlign", "top"), "0")
        s.SendToBack()
        print(f"    Text box: {tb.get('id')}")


def add_info_box(page, ctx: PageContext, site):
    info = ctx.ps["branchInfo"] if has(ctx.ps, "branchInfo") else site
    if not info or not ctx.shown("infoBox"):
        return
    w = ctx.ly("infoBox", "width", 2.70)
    h = ctx.ly("infoBox", "height", 1.40)
    xr = ctx.ly("infoBox", "xFromRight", 0.15)
    yt = ctx.ly("infoBox", "yFromTop", 0.25)
    s = page.DrawRectangle(ctx.width - w - xr, ctx.height - yt, ctx.width - xr, ctx.height - yt - h)
    s.Name = "branch_info"
    s.Text = "\n".join(f"{title_case(k)}: {v}" for k, v in info.items())
    s.CellsU("FillForegnd").FormulaU = themeguard(ctx.st("infoBox", "fillColor", "#EBF3FB"))
    s.CellsU("LineColor").FormulaU = themeguard(ctx.st("infoBox", "lineColor", "#7BAFD4"))
    s.CellsU("Char.Size").FormulaU = f"{ctx.st('infoBox', 'fontSize', 6)} pt"
    s.CellsU("Para.HorzAlign").FormulaU = "0"
    s.CellsU("VerticalAlign").FormulaU = "0"
    s.SendToBack()
    print(f"  [{ctx.name}] Added branch-info box.")


def public_path(path: str, public_user: str) -> str:
    """Hide the real profile folder: C:\\Users\\<real>\\... -> C:\\Users\\<public_user>\\..."""
    profile = os.environ.get("USERPROFILE", "")
    user = os.environ.get("USERNAME", "")
    if profile:
        path = re.sub("^" + re.escape(profile), lambda _m: f"C:\\Users\\{public_user}", path, flags=re.IGNORECASE)
    if user:
        path = re.sub(re.escape(user), lambda _m: public_user, path, flags=re.IGNORECASE)
    return path


def add_footer(page, ctx: PageContext, project, output_path, started, public_user=None):
    if not ctx.shown("footer"):
        return
    fh = ctx.ly("footer", "height", 1.10)
    bot = ctx.ly("footer", "bottomMargin", 0.20)
    side = ctx.ly("footer", "sideMargin", 0.15)
    top_v, bot_v = bot + fh, bot
    left, right = side, ctx.width - side
    mid = left + (right - left) * ctx.ly("footer", "splitRatio", 0.50)
    bg = ctx.st("footer", "bgColor", "#F2F2F2")
    rt = ctx.st("footer", "rightFillColor", "#EBF3FB")
    fs = ctx.st("footer", "fontSize", 6)

    b = page.DrawRectangle(left, top_v, right, bot_v)
    b.Name = "footer_bg"
    b.Text = ""
    b.CellsU("FillForegnd").FormulaU = themeguard(bg)
    b.CellsU("LineColor").FormulaU = themeguard("#AAAAAA")
    b.SendToBack()

    d = page.DrawRectangle(left + 0.08, top_v - 0.06, mid - 0.05, bot_v + 0.06)
    d.Name = "footer_doc"
    shown_path = public_path(output_path, public_user) if public_user else output_path
    d.Text = (f"Document: {ctx.title}\nFile: {os.path.basename(output_path)}\nPath: {shown_path}\n"
              + created_line(started))
    for cell, val in (("FillForegnd", themeguard(bg)), ("LineColor", themeguard(bg)), ("Char.Size", f"{fs} pt"),
                      ("Para.HorzAlign", "0"), ("VerticalAlign", "0")):
        d.CellsU(cell).FormulaU = val

    if project:
        p = page.DrawRectangle(mid + 0.05, top_v - 0.06, right - 0.08, bot_v + 0.06)
        p.Name = "footer_project"
        p.Text = "\n".join(["PROJECT"] + [f"{camel_to_label(k)}: {v}" for k, v in project.items()])
        for cell, val in (("FillForegnd", themeguard(rt)), ("LineColor", themeguard(bg)), ("Char.Size", f"{fs} pt"),
                          ("Para.HorzAlign", "0"), ("VerticalAlign", "0")):
            p.CellsU(cell).FormulaU = val
    print(f"  [{ctx.name}] Added doc footer.")


def created_line(started) -> str:
    """Last footer line. Draw time runs from the start of the script; it leaves out the export and save."""
    now = datetime.now()
    return f"Created: {now:%Y-%m-%d %H:%M:%S}  |  Draw time: {round((now - started).total_seconds(), 1)}s"


def refresh_footers(doc, started):
    """Once every page is drawn, put the final draw time in each footer (it was first written mid-page)."""
    def find(shapes):
        for i in range(1, shapes.Count + 1):
            s = shapes.Item(i)
            if s.Name == "footer_doc":
                return s
            hit = find(s.Shapes) if s.Name.startswith("group_Footer") else None
            if hit is not None:
                return hit
        return None

    line = created_line(started)
    for i in range(1, doc.Pages.Count + 1):
        box = find(doc.Pages.Item(i).Shapes)
        if box is not None:
            box.Text = re.sub(r"Created: [^\r\n]*$", line, box.Text)


def final_z_order(page):
    """Table boxes behind devices, links and labels; tier bands behind everything."""
    names = [page.Shapes.Item(i).Name for i in range(1, page.Shapes.Count + 1)]
    boxes = [n for n in names if re.match(r"^(textbox_|legend_bg$|branch_info$|footer_bg$)", n) and not n.startswith("textbox_tier_")]
    tiers = [n for n in names if n.startswith("textbox_tier_")]
    for n in boxes:
        page.Shapes.ItemU(n).SendToBack()
    for n in tiers:
        page.Shapes.ItemU(n).SendToBack()


# Non-connector classes that become one group each, in the same order as the PowerShell script.
# Each device is grouped with its own label and note instead (group_devices).
GROUP_CLASSES = [
    ("Zones",   r"^textbox_tier_"),
    ("Tables",  r"^(textbox_|branch_info$)"),
    ("FHRP",    r"^fhrp_"),
    ("Legend",  r"^legend_"),
    ("Footer",  r"^footer_"),
]


def _group(page, app, shapes, name):
    win = app.ActiveWindow
    win.DeselectAll()
    for s in shapes:
        win.Select(s, 2)  # visSelect = add
    grp = win.Selection.Group()
    win.DeselectAll()
    grp.Name = name
    return grp


def group_devices(page, app):
    """Group each device icon with its name label and its note box and leader, as group_device_<id>.

    Labels and leaders are placed by formula from the icon (or note box). Visio overwrites or misplaces
    those while grouping, so labels are fixed in place first and the formulas are put back afterwards:
    icon and label then share the group's coordinates, so the same formulas hold. Links to the device
    use page_point(), which works from outside the group.
    """
    by_name = {page.Shapes.Item(i).Name: page.Shapes.Item(i) for i in range(1, page.Shapes.Count + 1)}
    done = 0
    app.AlertResponse = 2
    try:
        for name, icon in by_name.items():
            if not name.startswith("node_"):
                continue
            sid = name[5:]
            label, note, leader = (by_name.get(n) for n in (f"label_{sid}", f"note_{sid}", f"note_{sid}_leader"))
            members = [s for s in (icon, label, note, leader) if s is not None]
            if len(members) < 2:
                continue
            keep = [(s, c, s.CellsU(c).FormulaU) for s, cells in ((label, ("PinX", "PinY", "Width", "Height")),
                                                                  (leader, ("BeginX", "BeginY")))
                    if s is not None for c in cells]
            for s, c, _ in keep:
                if s is label:
                    s.CellsU(c).ResultIU = s.CellsU(c).ResultIU
            try:
                # ObjType 4 = connectors route around the icon, not the group; 8 = holds placeable shapes, without which
                # glued links stop following the group once the file is reopened
                _group(page, app, members, f"group_device_{sid}").CellsU("ObjType").FormulaU = "12"
                done += 1
            except Exception as exc:  # noqa: BLE001
                print(f"WARNING: [{page.Name}] Could not group device {sid}: {exc}")
            finally:
                for s, c, f in keep:
                    s.CellsU(c).FormulaU = f
        if done:
            print(f"  [{page.Name}] Grouped {done} device(s) with their labels and notes")
    finally:
        app.AlertResponse = 0


def group_rows(page, app, ps):
    """diagram.groupRows: put each row of same-tier devices in one group_row_<tier>_<n> group."""
    app.AlertResponse = 2
    try:
        for name, ids in device_rows(ps):
            by_name = {page.Shapes.Item(i).Name: page.Shapes.Item(i) for i in range(1, page.Shapes.Count + 1)}
            shapes = [by_name.get(f"group_device_{safe_id(n)}") or by_name.get(f"node_{safe_id(n)}") for n in ids]
            shapes = [s for s in shapes if s is not None]
            if len(shapes) < 2:
                continue
            try:
                _group(page, app, shapes, name).CellsU("ObjType").FormulaU = "12"   # as in group_devices
                print(f"  [{page.Name}] Grouped row {name} ({len(shapes)} devices)")
            except Exception as exc:  # noqa: BLE001
                print(f"WARNING: [{page.Name}] Could not group row {name}: {exc}")
    finally:
        app.AlertResponse = 0


def group_racks(page, app):
    """Group each rack's shell, equipment and labels as group_rack_<id>. LockAspect keeps faceplates from
    being stretched when the group is resized."""
    from .racks import rack_members
    by_name = {page.Shapes.Item(i).Name: page.Shapes.Item(i) for i in range(1, page.Shapes.Count + 1)}
    app.AlertResponse = 2
    try:
        for rid, names in rack_members(by_name):
            try:
                grp = _group(page, app, [by_name[n] for n in names], f"group_rack_{rid}")
                grp.CellsU("ObjType").FormulaU = "12"   # as in group_devices
                grp.CellsU("LockAspect").FormulaU = "1"
                # 1-D faceplates (F5) follow the group's width only; tie Height to Width. Set after
                # grouping, because Group() replaces the formula with a fixed height.
                for i in range(1, grp.Shapes.Count + 1):
                    sh = grp.Shapes.Item(i)
                    if sh.OneD and sh.Name.startswith("rackitem_") and "GUARD" not in sh.CellsU("Height").FormulaU.upper():
                        sh.CellsU("Height").FormulaU = f"Width*{sh.CellsU('Height').ResultIU / sh.CellsU('Width').ResultIU}"
                print(f"  [{page.Name}] Grouped rack {rid} ({len(names)} shapes)")
            except Exception as exc:  # noqa: BLE001
                print(f"WARNING: [{page.Name}] Could not group rack {rid}: {exc}")
    finally:
        app.AlertResponse = 0


def group_by_class(page, app):
    """Group non-connector shapes by class so each class moves as one object.

    Connectors stay ungrouped so their glue and routing survive. Alerts are suppressed while
    grouping so a Visio dialog cannot stop the build. Each group that fails is skipped with a warning.
    """
    app.AlertResponse = 2
    try:
        for cls, pattern in GROUP_CLASSES:
            ids = [page.Shapes.Item(i).ID for i in range(1, page.Shapes.Count + 1)
                   if re.search(pattern, page.Shapes.Item(i).Name)]
            if len(ids) < 2:
                continue
            try:
                _group(page, app, [page.Shapes.ItemFromID(sid) for sid in ids], f"group_{cls}")
                print(f"  [{page.Name}] Grouped {len(ids)} {cls} shape(s)")
            except Exception as exc:
                print(f"WARNING: [{page.Name}] Could not group {cls}: {exc}")
        # Keep table boxes / tier bands at the back after grouping
        for gn in ("group_Tables", "group_Zones"):
            try:
                page.Shapes.ItemU(gn).SendToBack()
            except Exception:
                pass
    finally:
        app.AlertResponse = 0
