"""Build reusable Visio resource stencil (.vssx) files containing grouped & locked rack masters.

Generates:
  1. Rack-Frames.vssx      — 12U, 24U, 42U, 45U, 48U EIA-310 rack cabinets (1:10 scale = 1.9 in
                             inner width, 0.175 in/U, matching Cisco product stencil drop scale).
  2. Rack-Components.vssx  — 19-in generic rack hardware (patch panels, fiber panels, cable
                             managers, blanks, shelves, PDUs, UPSs, generic 1U/2U blocks).
  3. Custom spec stencils  — via --from-spec <rack-spec.json>, packages every populated rack
                             (frame + rails + Cisco/F5 faceplates + labels + summary) as a
                             grouped & locked drag-and-drop Visio Master.

Every master is a single Visio Group with:
  - Outer Group locked against ungrouping, resizing, distortion, rotation, and text edits
    (LockGroup=1, LockWidth=1, LockHeight=1, LockAspect=1, LockRotate=1, LockTextEdit=1,
    SelectMode=0, ObjType=4) while still movable/positionable on a page (LockMoveX/Y=0).
  - Every sub-shape inside the group fully locked (LockMoveX/Y, LockWidth/Height, LockDelete,
    LockRotate, LockFormat, LockTextEdit, LockSelect=1) so rails, U numbers, or faceplates
    cannot be shifted or broken apart accidentally.

Usage:
    python -m cisco_visio.build_stencils --out-dir ..\\resources --install-my-shapes
    python -m cisco_visio.build_stencils --from-spec ..\\samples\\Rack-Elevation.json --output ..\\resources\\Sample-Racks.vssx
"""
import argparse
import os
import re
import shutil
import sys

import pythoncom
from win32com.client import dynamic

from .nodes import ps_str, set_shape_data
from .rack_csv import import_all
from .racks import GENERIC_STYLE, add_rack_page, add_rack_text, page_racks
from .pages import PageContext
from .session import VisioSession, builtin_stencil_path, resolve_stencils
from .spec import Spec, get, has
from .styles import themeguard

VIS_ADD_STENCIL = 128          # visAddStencil (0x80)
VIS_MS_DEFAULT = 0             # visMSDefault
VIS_SELECT = 2                 # visSelect

# 1:10 scale matches Cisco product stencils dropped onto an unscaled Visio page (19 in -> 1.90 in)
SCALE_1_10 = 0.10
U_IN = 1.75
INNER_W = 19.0 * SCALE_1_10    # 1.90 in
U_H = U_IN * SCALE_1_10        # 0.175 in
RAIL_W = 0.16
CAP_H = 0.10

RACK_FRAME_SIZES = [12, 24, 42, 45, 48]

RACK_COMPONENTS = [
    {"name": "Patch Panel 1U (24-port Cat6)", "type": "patch-panel",   "ru": 1, "text": "24-port Cat6 Patch Panel"},
    {"name": "Patch Panel 2U (48-port Cat6)", "type": "patch-panel",   "ru": 2, "text": "48-port Cat6 Patch Panel"},
    {"name": "Fiber Panel 1U (OM4)",          "type": "fiber-panel",   "ru": 1, "text": "12-strand OM4 Fiber Panel"},
    {"name": "Cable Manager 1U",              "type": "cable-manager", "ru": 1, "text": "Cable Manager 1U"},
    {"name": "Cable Manager 2U",              "type": "cable-manager", "ru": 2, "text": "Cable Manager 2U"},
    {"name": "Blank Panel 1U",                "type": "blank",         "ru": 1, "text": "Blank 1U"},
    {"name": "Blank Panel 2U",                "type": "blank",         "ru": 2, "text": "Blank 2U"},
    {"name": "Rack Shelf 1U",                 "type": "shelf",         "ru": 1, "text": "Equipment Shelf 1U"},
    {"name": "PDU 1U (Switched)",             "type": "pdu",           "ru": 1, "text": "Switched PDU 1U"},
    {"name": "UPS 2U (3 kVA)",                "type": "ups",           "ru": 2, "text": "UPS 3 kVA (2U)"},
    {"name": "UPS 2U (1.5 kVA)",              "type": "ups",           "ru": 2, "text": "UPS 1.5 kVA (2U)"},
    {"name": "Generic Equipment 1U",          "type": "generic",       "ru": 1, "text": "Equipment 1U"},
    {"name": "Generic Equipment 2U",          "type": "generic",       "ru": 2, "text": "Equipment 2U"},
]


def _set_cell(shape, cell: str, formula: str):
    try:
        shape.CellsU(cell).FormulaU = formula
    except Exception:  # noqa: BLE001
        pass


def lock_subshapes_recursive(group_shape):
    """Lock every sub-shape inside a group against accidental move, resize, edit, or delete."""
    for i in range(1, group_shape.Shapes.Count + 1):
        sub = group_shape.Shapes.Item(i)
        for cell in (
            "LockMoveX", "LockMoveY", "LockWidth", "LockHeight", "LockAspect",
            "LockRotate", "LockDelete", "LockFormat", "LockTextEdit", "LockVtxEdit",
            "LockBegin", "LockEnd", "LockSelect",
        ):
            _set_cell(sub, cell, "1")
        if sub.Shapes.Count > 0:
            _set_cell(sub, "LockGroup", "1")
            lock_subshapes_recursive(sub)


def lock_group_outer(group_shape, *, lock_move: bool = False):
    """Lock a grouped rack/component master against ungrouping, stretching, rotation, and text edits."""
    for cell in ("LockGroup", "LockWidth", "LockHeight", "LockAspect", "LockRotate", "LockTextEdit", "LockVtxEdit"):
        _set_cell(group_shape, cell, "1")
    if lock_move:
        _set_cell(group_shape, "LockMoveX", "1")
        _set_cell(group_shape, "LockMoveY", "1")
    _set_cell(group_shape, "SelectMode", "0")   # Select group only (never sub-shapes)
    _set_cell(group_shape, "ObjType", "4")      # Do not route connectors around rack frames
    lock_subshapes_recursive(group_shape)


def _group_all_on_sheet(app, sheet, group_name: str, *, lock_move: bool = False):
    """Group every top-level shape on a Master edit sheet (or page) and apply Protection locks."""
    cnt = sheet.Shapes.Count
    if cnt == 0:
        return None
    if cnt == 1:
        grp = sheet.Shapes.Item(1)
        grp.Name = group_name
        lock_group_outer(grp, lock_move=lock_move)
        return grp

    # CreateSelection(visSelTypeAll=1, visSelModeSkipSuper=256) works cleanly on Master edit sheets & pages
    sel = sheet.CreateSelection(1, 256)
    grp = sel.Group()
    grp.Name = group_name
    lock_group_outer(grp, lock_move=lock_move)
    return grp


def _build_rack_frame_master(app, stencil, units: int, lock_move: bool = False):
    """Add one grouped & locked EIA-310 rack frame master (e.g. '42U Rack') to the stencil."""
    m = stencil.Masters.Add()
    m.Name = f"{units}U Rack"
    m.Prompt = f"{units}U EIA-310 19-inch rack cabinet (1:10 scale, grouped & locked)"
    m.IconSize = 1   # visIconSizeNormal

    me = m.Open()
    try:
        fl = 0.0
        il = fl + RAIL_W
        ir = il + INNER_W
        fr = ir + RAIL_W
        ib = CAP_H
        it = ib + units * U_H

        frame = me.DrawRectangle(fl, it + CAP_H, fr, 0.0)
        frame.Name = f"rack_{units}u_frame"
        _set_cell(frame, "FillForegnd", themeguard("#404040"))
        _set_cell(frame, "LineColor", themeguard("#1A1A1A"))
        _set_cell(frame, "LineWeight", "0.5 pt")

        opening = me.DrawRectangle(il, it, ir, ib)
        opening.Name = f"rack_{units}u_opening"
        _set_cell(opening, "FillForegnd", themeguard("#FFFFFF"))
        _set_cell(opening, "LinePattern", "0")

        num_pt = min(5.0, max(3.5, round(U_H * 72 * 0.6, 1)))
        for u in range(1, units + 1):
            yb = ib + (u - 1) * U_H
            if u > 1:
                ln = me.DrawLine(il, yb, ir, yb)
                ln.Name = f"rack_{units}u_line_{u}"
                _set_cell(ln, "LineColor", themeguard("#E3E3E3"))
                _set_cell(ln, "LineWeight", "0.25 pt")
            add_rack_text(me, f"rack_{units}u_num_{u}", fl, yb + U_H, il, yb, str(u), num_pt, "#FFFFFF", 1, False)

        # Left/right mounting rail inner dividers for crisp visual framing
        for side_tag, x_pos in (("lrail", il), ("rrail", ir)):
            rl = me.DrawLine(x_pos, ib, x_pos, it)
            rl.Name = f"rack_{units}u_{side_tag}"
            _set_cell(rl, "LineColor", themeguard("#262626"))
            _set_cell(rl, "LineWeight", "0.25 pt")

        grp = _group_all_on_sheet(app, me, f"rack_{units}u", lock_move=lock_move)
        if grp is not None:
            set_shape_data(grp, {
                "RackUnits": str(units),
                "RackWidthIn": "19",
                "Scale": "1:10",
                "Standard": "EIA-310",
                "RackName": f"{units}U Rack",
                "Room": "",
                "Location": "",
            })
    finally:
        me.Close()
    print(f"  + Master: {m.Name}")


def _build_component_master(app, stencil, comp: dict, lock_move: bool = False):
    """Add one grouped & locked 19-inch generic rack component master to the stencil."""
    name = comp["name"]
    typ = comp["type"]
    ru = comp["ru"]
    text = comp["text"]
    st = GENERIC_STYLE.get(typ, GENERIC_STYLE["generic"])

    m = stencil.Masters.Add()
    m.Name = name
    m.Prompt = f"{ru}U {st['name']} (19-inch 1:10 scale, grouped & locked)"
    m.IconSize = 1

    me = m.Open()
    try:
        h = ru * U_H
        w = INNER_W
        ear_w = 0.08

        # Main chassis body
        body = me.DrawRectangle(0.0, h, w, 0.0)
        body.Name = "chassis_body"
        body.Text = text
        _set_cell(body, "FillForegnd", themeguard(st["fill"]))
        _set_cell(body, "LineColor", themeguard("#1A1A1A"))
        _set_cell(body, "LineWeight", "0.35 pt")
        _set_cell(body, "Char.Size", f"{min(6.0, max(4.5, round(U_H * 72 * 0.48, 1)))} pt")
        _set_cell(body, "Char.Color", themeguard(st["text"]))
        _set_cell(body, "Para.HorzAlign", "1")
        _set_cell(body, "VerticalAlign", "1")
        for mcell in ("TopMargin", "BottomMargin", "LeftMargin", "RightMargin"):
            _set_cell(body, mcell, "0 pt")

        # Left and right rack-ear screw accents so every component is visibly a 2+ shape group
        for tag, x0 in (("ear_left", 0.0), ("ear_right", w - ear_w)):
            ear = me.DrawRectangle(x0, h, x0 + ear_w, 0.0)
            ear.Name = tag
            _set_cell(ear, "FillForegnd", themeguard("#333333"))
            _set_cell(ear, "LineColor", themeguard("#1A1A1A"))
            _set_cell(ear, "LineWeight", "0.25 pt")

        grp = _group_all_on_sheet(app, me, re.sub(r"[^A-Za-z0-9_]", "_", name.lower()), lock_move=lock_move)
        if grp is not None:
            set_shape_data(grp, {
                "Category": st["name"],
                "RackUnits": str(ru),
                "Model": text,
                "Scale": "1:10",
            })
    finally:
        me.Close()
    print(f"  + Master: {m.Name}")


def build_library_stencils(out_dir: str, install_dir: str = None, lock_move: bool = False):
    """Build Rack-Frames.vssx and Rack-Components.vssx via Visio COM."""
    os.makedirs(out_dir, exist_ok=True)
    frames_path = os.path.abspath(os.path.join(out_dir, "Rack-Frames.vssx"))
    comps_path = os.path.abspath(os.path.join(out_dir, "Rack-Components.vssx"))

    pythoncom.CoInitialize()
    app = dynamic.Dispatch("Visio.InvisibleApp")
    app.AlertResponse = 2
    try:
        # 1. Rack-Frames.vssx
        print(f"Building {frames_path} ...")
        st_frames = app.Documents.AddEx("", VIS_MS_DEFAULT, VIS_ADD_STENCIL)
        try:
            st_frames.Title = "Cisco-Visio Rack Frames (Grouped & Locked)"
            for units in RACK_FRAME_SIZES:
                _build_rack_frame_master(app, st_frames, units, lock_move=lock_move)
            st_frames.SaveAs(frames_path)
        finally:
            st_frames.Close()

        # 2. Rack-Components.vssx
        print(f"Building {comps_path} ...")
        st_comps = app.Documents.AddEx("", VIS_MS_DEFAULT, VIS_ADD_STENCIL)
        try:
            st_comps.Title = "Cisco-Visio Rack Components (Grouped & Locked)"
            for comp in RACK_COMPONENTS:
                _build_component_master(app, st_comps, comp, lock_move=lock_move)
            st_comps.SaveAs(comps_path)
        finally:
            st_comps.Close()
    finally:
        app.Quit()

    outputs = [frames_path, comps_path]
    if install_dir:
        os.makedirs(install_dir, exist_ok=True)
        for src in outputs:
            dst = os.path.join(install_dir, os.path.basename(src))
            shutil.copy2(src, dst)
            print(f"Installed -> {dst}")
    return outputs


class _HeadlessStencilSession:
    """Lightweight InvisibleApp stencil loader for build_stencil_from_spec (no visible window)."""

    def __init__(self):
        pythoncom.CoInitialize()
        self.app = dynamic.Dispatch("Visio.InvisibleApp")
        self.app.AlertResponse = 2
        self.docs = self.app.Documents
        self.stencils = []
        self.master_index = {}

    def load_stencils(self, paths):
        print("Loading stencils (headless Visio)...", flush=True)
        for p in paths:
            if not p or not os.path.exists(p):
                print(f"WARNING: Stencil not found: {p}", flush=True)
                continue
            st = self.docs.OpenEx(os.path.abspath(p), 2)   # visOpenRO (no visOpenDocked in InvisibleApp)
            self.stencils.append(st)
            cnt = st.Masters.Count
            print(f"  {os.path.basename(p)}: {cnt} masters", flush=True)
            for i in range(1, cnt + 1):
                m = st.Masters.Item(i)
                for nm in (m.Name, getattr(m, "NameU", "")):
                    if nm and nm.lower() not in self.master_index:
                        self.master_index[nm.lower()] = m

    def find_master(self, name):
        if not name:
            return None
        return self.master_index.get(str(name).strip().lower())

    def close(self):
        self.master_index = {}
        for st in self.stencils:
            try:
                st.Close()
            except Exception:  # noqa: BLE001
                pass
        self.stencils = []
        try:
            self.app.Quit()
        except Exception:  # noqa: BLE001
            pass


def build_stencil_from_spec(spec_path: str, output_path: str, install_dir: str = None, lock_move: bool = False):
    """Render every rack in a rack JSON spec (Front & Rear) as a grouped & locked Master in a .vssx stencil."""
    out_abs = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(out_abs), exist_ok=True)

    spec = Spec(spec_path)
    import_all(spec)
    stencil_paths = [builtin_stencil_path()] + resolve_stencils(spec.stencils)

    session = _HeadlessStencilSession()
    stencil_doc = None
    work_doc = None
    try:
        session.load_stencils(stencil_paths)
        app = session.app
        app.AlertResponse = 2

        stencil_doc = app.Documents.AddEx("", VIS_MS_DEFAULT, VIS_ADD_STENCIL)
        stencil_doc.Title = f"{spec.site.get('name', 'Racks') if spec.site else 'Racks'} (Grouped & Locked)"
        work_doc = app.Documents.Add("")

        masters_added = 0
        for ps in spec.pages:
            if get(ps, "skip"):
                continue
            ctx = PageContext(ps)
            if not ctx.is_rack:
                continue
            racks = page_racks(ps, spec.pages)
            page_face = str(get(ps, "face", "front")).lower()
            for rack in racks:
                r_name = ps_str(get(rack, "name", get(rack, "id", f"Rack-{masters_added + 1}")))
                face = str(get(rack, "face", page_face)).lower()
                master_name = f"{r_name} ({face.title()})"

                # Build this single rack cleanly on a scratch page, group & lock it, then copy into Master
                pg = work_doc.Pages.Add()
                pg.PageSheet.CellsU("PageWidth").FormulaU = "17"
                pg.PageSheet.CellsU("PageHeight").FormulaU = "11"
                single_ps = dict(ps)
                single_ps["racks"] = [dict(rack, x=0.5)]
                single_ps["face"] = face
                s_dg = dict(get(ps, "diagram") or {})
                s_dg.setdefault("rackScale", SCALE_1_10)
                s_dg["show"] = {"titleBox": False, "infoBox": False, "footer": False, "legend": False}
                single_ps["diagram"] = s_dg
                s_ctx = PageContext(single_ps)
                add_rack_page(pg, s_ctx, single_ps["racks"], session)

                # Group on scratch page, drop into stencil Master, then apply outer + sub-shape locks once
                sel = pg.CreateSelection(1, 256)
                if sel.Count >= 2:
                    grp = sel.Group()
                elif pg.Shapes.Count == 1:
                    grp = pg.Shapes.Item(1)
                else:
                    grp = None
                if grp is not None:
                    grp.Name = re.sub(r"[^A-Za-z0-9_]", "_", master_name)
                    m = stencil_doc.Masters.Add()
                    m.Name = master_name
                    m.Prompt = f"{master_name} — grouped & locked rack elevation"
                    m.IconSize = 1
                    me = m.Open()
                    try:
                        dropped = me.Drop(grp, 0, 0)
                        lock_group_outer(dropped, lock_move=lock_move)
                    finally:
                        me.Close()
                    masters_added += 1
                    print(f"  + Master ({masters_added}): {m.Name}", flush=True)

        stencil_doc.SaveAs(out_abs)
        print(f"Saved {masters_added} grouped & locked rack master(s) -> {out_abs}")
    finally:
        if work_doc is not None:
            try:
                work_doc.Close()
            except Exception:  # noqa: BLE001
                pass
        if stencil_doc is not None:
            try:
                stencil_doc.Close()
            except Exception:  # noqa: BLE001
                pass
        session.master_index = {}
        session.close()

    if install_dir:
        os.makedirs(install_dir, exist_ok=True)
        dst = os.path.join(install_dir, os.path.basename(out_abs))
        shutil.copy2(out_abs, dst)
        print(f"Installed -> {dst}")
    return out_abs


def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="cisco_visio.build_stencils",
        description="Build reusable grouped & locked Visio rack resource stencil (.vssx) files.",
    )
    p.add_argument("--out-dir", default=None, help="Output folder for Rack-Frames.vssx and Rack-Components.vssx")
    p.add_argument("--from-spec", dest="from_spec", help="Build a .vssx stencil of assembled racks from a rack JSON spec")
    p.add_argument("--output", help="Output .vssx path (used with --from-spec)")
    p.add_argument("--install-my-shapes", action="store_true",
                   help="Also copy generated .vssx files into %%USERPROFILE%%\\Documents\\My Shapes\\Cisco\\Rack-Resources\\")
    p.add_argument("--lock-position", action="store_true",
                   help="Also lock outer X/Y move on dropped masters (off by default so masters can be positioned on a page)")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    install_dir = (
        os.path.join(os.environ.get("USERPROFILE", ""), "Documents", "My Shapes", "Cisco", "Rack-Resources")
        if args.install_my_shapes else None
    )
    if args.from_spec:
        if not args.output:
            sys.exit("--output <file.vssx> is required with --from-spec")
        build_stencil_from_spec(args.from_spec, args.output, install_dir=install_dir, lock_move=args.lock_position)
        return 0

    out_dir = args.out_dir or os.path.join(
        os.path.dirname(os.path.dirname(os.path.dirname(os.path.abspath(__file__)))), "resources"
    )
    build_library_stencils(out_dir, install_dir=install_dir, lock_move=args.lock_position)
    return 0


if __name__ == "__main__":
    sys.exit(main())
