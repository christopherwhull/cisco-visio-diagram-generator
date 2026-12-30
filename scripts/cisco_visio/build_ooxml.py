"""Pure non-COM from-scratch Visio (.vsdx) generator using OOXML + .vssx stencils.

Reads the exact same JSON specs as CiscoVisioDiagram.ps1 and scripts/cisco_visio/build.py,
shares the same layout calculations (tier auto-layout, row layout, PoE totals, FHRP rings,
node notes callouts, connector labels, VLAN/SSID tables, info box, legend, footer), extracts
real Cisco masters directly from .vssx stencil ZIPs, and writes a native multi-page .vsdx
without launching Microsoft Visio.

    python -m cisco_visio.build_ooxml --spec ..\\samples\\Campus-Network-Sample.json --output out\\campus.vsdx
"""
import argparse
import copy
import math
import os
import re
import sys
import time
import zipfile
from datetime import datetime
from xml.etree import ElementTree as ET

from .connectors import build_conn_label, visible_label_pos, zone_entries
from .legend import legend_rows
from .nodes import device_rows, page_point, ps_str, row_layout, safe_id, tier_layout
from .pages import PageContext, build_vlan_ssid_content, public_path
from .rack_csv import import_all
from .racks import GENERIC_STYLE, page_racks, parse_date, rack_members
from .session import builtin_stencil_path, resolve_stencils
from .spec import Spec, camel_to_label, get, has, output_paths, title_case
from .styles import LINK_STYLE, TIER_FILL, TLOC_STYLE, to_vis_bgr
from .validate import _estimate_text_box, _segment_intersects_box, print_report, validate_vsdx

VNS = "http://schemas.microsoft.com/office/visio/2012/main"
RNS = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PNS = "http://schemas.openxmlformats.org/package/2006/relationships"
CTNS = "http://schemas.openxmlformats.org/package/2006/content-types"

V = lambda tag: f"{{{VNS}}}{tag}"
R = lambda attr: f"{{{RNS}}}{attr}"

REL_TYPE_MASTER = "http://schemas.microsoft.com/visio/2010/relationships/master"
REL_TYPE_PAGE = "http://schemas.microsoft.com/visio/2010/relationships/page"

BASE_BLANK_PATH = os.path.join(os.path.dirname(os.path.abspath(__file__)), "assets", "base_blank.vsdx")


def _pt_to_in(pt_val) -> str:
    """Convert '2 pt' or 9 to Visio internal inches string."""
    if isinstance(pt_val, str):
        m = re.match(r"^\s*([0-9.]+)", pt_val)
        val = float(m.group(1)) if m else 1.0
    else:
        val = float(pt_val)
    return f"{val / 72.0:.12g}"


def _hex_norm(h: str, default: str = "#000000") -> str:
    if not h:
        return default
    s = str(h).strip()
    if s.lower() == "black":
        return "#000000"
    if s.lower() == "white":
        return "#ffffff"
    if re.match(r"^#[0-9A-Fa-f]{6}$", s):
        return s.lower()
    return default


def _themeguard_formula(hex_color: str) -> str:
    return f"THEMEGUARD({to_vis_bgr(_hex_norm(hex_color))})"


def _xml_bytes(root, standalone=False) -> bytes:
    if standalone:
        return b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' + ET.tostring(root, encoding="utf-8")
    return b'<?xml version="1.0" encoding="utf-8"?>\n' + ET.tostring(root, encoding="utf-8")


# ---------------------------------------------------------------------------
# Stencil (.vssx) master extractor (pure ZIP/XML, no COM)
# ---------------------------------------------------------------------------

class StencilLibrary:
    """Loads master definitions + media on demand from .vssx stencil ZIP files."""

    def __init__(self, stencil_paths: list):
        self._catalog = {}      # name_lower -> (stencil_path, master_el, master_file)
        self._zips = {}         # stencil_path -> ZipFile
        self._loaded = {}       # name_lower -> dict(id, target, shape_type, name)
        self._next_master_id = 2   # ID 1 is reserved for Dynamic connector
        self._next_media_id = 1
        self.master_entries = []   # (id, master_el, target_file, body_bytes, rels_bytes_or_None)
        self.media_files = {}      # "visio/media/imageN.ext" -> bytes
        self.media_exts = set()

        for sp in stencil_paths:
            if not sp or not os.path.exists(sp):
                print(f"WARNING: Stencil not found: {sp}")
                continue
            if not sp.lower().endswith(".vssx"):
                print(f"WARNING: Non-COM builder skips legacy binary stencil '{os.path.basename(sp)}' (convert to .vssx to use without COM)")
                continue
            try:
                zf = zipfile.ZipFile(sp, "r")
                self._zips[sp] = zf
                mroot = ET.fromstring(zf.read("visio/masters/masters.xml"))
                rroot = ET.fromstring(zf.read("visio/masters/_rels/masters.xml.rels"))
                rid_map = {r.attrib["Id"]: r.attrib["Target"] for r in rroot}
                for m in mroot.findall(V("Master")):
                    rel = m.find(V("Rel"))
                    if rel is None:
                        continue
                    tgt = rid_map.get(rel.attrib.get(R("id")))
                    if not tgt:
                        continue
                    for nm in (m.attrib.get("Name"), m.attrib.get("NameU")):
                        if nm:
                            self._catalog.setdefault(nm.lower(), (sp, m, tgt))
            except Exception as exc:  # noqa: BLE001
                print(f"WARNING: Failed to read stencil '{sp}': {exc}")

    def close(self):
        for zf in self._zips.values():
            try:
                zf.close()
            except Exception:  # noqa: BLE001
                pass
        self._zips.clear()

    def ensure_master(self, master_name: str):
        """Return dict(id, target, shape_type, name) if master exists in loaded .vssx stencils, else None."""
        if not master_name:
            return None
        key = str(master_name).strip().lower()
        if key in self._loaded:
            return self._loaded[key]
        entry = self._catalog.get(key)
        if entry is None:
            return None

        sp, orig_m, orig_tgt = entry
        zf = self._zips[sp]
        all_files = set(zf.namelist())
        mid = str(self._next_master_id)
        self._next_master_id += 1
        new_tgt = f"master{mid}.xml"

        m_copy = copy.deepcopy(orig_m)
        m_copy.attrib["ID"] = mid
        rel = m_copy.find(V("Rel"))
        if rel is not None:
            rel.attrib[R("id")] = f"rId{mid}"

        body_bytes = zf.read(f"visio/masters/{orig_tgt}")
        # Inspect master root shape metadata (Type, 1-D vs 2-D, natural size, ShowBack, child tree, existing Props)
        shape_type = "Foreign"
        is_1d = False
        nat_w, nat_h = 19.0, 1.75
        height_guarded = False
        loc_pin_y = 0.0
        has_show_back = False
        child_tree = []
        existing_props = {}
        try:
            broot = ET.fromstring(body_bytes)
            shapes_node = broot.find(V("Shapes"))
            first_sh = shapes_node.find(V("Shape")) if shapes_node is not None else broot.find(f".//{V('Shape')}")
            if first_sh is not None:
                if first_sh.attrib.get("Type"):
                    shape_type = first_sh.attrib["Type"]
                cells = {c.attrib.get("N"): c.attrib for c in first_sh.findall(V("Cell"))}
                is_1d = ("BeginX" in cells and "EndX" in cells)
                if "Width" in cells:
                    try:
                        nat_w = float(cells["Width"].get("V", nat_w))
                    except ValueError:
                        pass
                if "Height" in cells:
                    try:
                        nat_h = float(cells["Height"].get("V", nat_h))
                    except ValueError:
                        pass
                    hf = cells["Height"].get("F", "")
                    height_guarded = bool(re.search(r"(?i)GUARD|XScaleFactor", hf))
                if "LocPinY" in cells:
                    try:
                        loc_pin_y = float(cells["LocPinY"].get("V", 0.0))
                    except ValueError:
                        pass
                for sec in first_sh.findall(V("Section")):
                    sn = sec.attrib.get("N")
                    if sn == "User":
                        for row in sec.findall(V("Row")):
                            if row.attrib.get("N") == "ShowBack":
                                has_show_back = True
                    elif sn == "Property":
                        for row in sec.findall(V("Row")):
                            rn = row.attrib.get("N", "")
                            if rn:
                                existing_props[re.sub(r"[^A-Za-z0-9]", "", rn).lower()] = rn

                def _extract_children(parent_sh):
                    ch = parent_sh.find(V("Shapes"))
                    if ch is None:
                        return []
                    out = []
                    for sub in ch.findall(V("Shape")):
                        sub_cells = {}
                        for c in sub.findall(V("Cell")):
                            cn = c.attrib.get("N")
                            if cn in ("PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY",
                                      "ImgWidth", "ImgHeight", "ImgOffsetX", "ImgOffsetY"):
                                sub_cells[cn] = (c.attrib.get("V", ""), c.attrib.get("F", ""), c.attrib.get("U"))
                        out.append({
                            "id": sub.attrib.get("ID"),
                            "type": sub.attrib.get("Type", "Shape"),
                            "cells": sub_cells,
                            "children": _extract_children(sub),
                        })
                    return out

                child_tree = _extract_children(first_sh)
        except Exception:  # noqa: BLE001
            pass

        # Copy and remap any referenced media (e.g. ../media/image12.emf)
        rels_path = f"visio/masters/_rels/{orig_tgt}.rels"
        rels_bytes = None
        if rels_path in all_files:
            mrels = ET.fromstring(zf.read(rels_path))
            for mrel in mrels:
                tgt = mrel.attrib.get("Target", "")
                if not tgt:
                    continue
                norm_media = "visio/" + tgt.lstrip("./")
                if norm_media in all_files:
                    ext = os.path.splitext(norm_media)[1].lstrip(".").lower() or "emf"
                    new_media_name = f"image{self._next_media_id}.{ext}"
                    self._next_media_id += 1
                    self.media_files[f"visio/media/{new_media_name}"] = zf.read(norm_media)
                    self.media_exts.add(ext)
                    mrel.attrib["Target"] = f"../media/{new_media_name}"
            ET.register_namespace("", PNS)
            rels_bytes = _xml_bytes(mrels, standalone=True)

        self.master_entries.append((mid, m_copy, new_tgt, body_bytes, rels_bytes))
        info = {
            "id": mid,
            "target": new_tgt,
            "shape_type": shape_type,
            "name": m_copy.attrib.get("Name") or master_name,
            "is_1d": is_1d,
            "width": nat_w if nat_w > 0 else 19.0,
            "height": nat_h if nat_h > 0 else 1.75,
            "height_guarded": height_guarded,
            "loc_pin_y": loc_pin_y,
            "has_show_back": has_show_back,
            "child_tree": child_tree,
            "existing_props": existing_props,
        }
        # Cache under both Name and NameU
        self._loaded[key] = info
        for nm in (m_copy.attrib.get("Name"), m_copy.attrib.get("NameU")):
            if nm:
                self._loaded[nm.lower()] = info
        return info

    def has_master(self, master_name: str) -> bool:
        return bool(master_name and str(master_name).strip().lower() in self._catalog)


# ---------------------------------------------------------------------------
# XML Shape Builders
# ---------------------------------------------------------------------------

def _cell(parent, name, value, formula=None, unit=None):
    attrs = {"N": name, "V": str(value)}
    if unit is not None:
        attrs["U"] = unit
    if formula is not None:
        attrs["F"] = str(formula)
    return ET.SubElement(parent, V("Cell"), attrs)


def _add_rect_geometry(shape_el, w: float, h: float, no_fill=False, no_line=False):
    geom = ET.SubElement(shape_el, V("Section"), {"N": "Geometry", "IX": "0"})
    _cell(geom, "NoFill", "1" if no_fill else "0")
    _cell(geom, "NoLine", "1" if no_line else "0")
    _cell(geom, "NoShow", "0")
    _cell(geom, "NoSnap", "0")
    _cell(geom, "NoQuickDrag", "0")
    pts = [
        ("MoveTo", "1", 0.0, 0.0, "Width*0", "Height*0"),
        ("LineTo", "2", w,   0.0, "Width*1", "Height*0"),
        ("LineTo", "3", w,   h,   "Width*1", "Height*1"),
        ("LineTo", "4", 0.0, h,   "Width*0", "Height*1"),
        ("LineTo", "5", 0.0, 0.0, "Width*0", "Height*0"),
    ]
    for rtype, ix, x, y, fx, fy in pts:
        row = ET.SubElement(geom, V("Row"), {"T": rtype, "IX": ix})
        _cell(row, "X", f"{x:g}", formula=fx, unit="IN")
        _cell(row, "Y", f"{y:g}", formula=fy, unit="IN")


def _add_conn_geometry(shape_el, dx: float, dy: float, diagonal: bool, side: bool = False):
    """Write Dynamic connector Geometry overriding master1.xml's 3-row (MoveTo + 2 LineTo) default."""
    geom = ET.SubElement(shape_el, V("Section"), {"N": "Geometry", "IX": "0"})
    if diagonal or abs(dx) < 0.05 or abs(dy) < 0.05:
        r2 = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "2"})
        _cell(r2, "X", f"{dx:g}")
        _cell(r2, "Y", f"{dy:g}")
        ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "3", "Del": "1"})
    elif side:
        # Side-to-side orthogonal route (horizontal-vertical-horizontal)
        for ix, (x, y) in enumerate(((dx / 2.0, 0.0), (dx / 2.0, dy), (dx, dy)), start=2):
            row = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": str(ix)})
            _cell(row, "X", f"{x:g}")
            _cell(row, "Y", f"{y:g}")
    else:
        # Clean 3-segment orthogonal route (vertical-horizontal-vertical) matching Visio default
        mid_y = dy / 2.0
        r2 = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "2"})
        _cell(r2, "X", "0")
        _cell(r2, "Y", f"{mid_y:g}")
        r3 = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "3"})
        _cell(r3, "X", f"{dx:g}")
        _cell(r3, "Y", f"{mid_y:g}")
        r4 = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "4"})
        _cell(r4, "X", f"{dx:g}")
        _cell(r4, "Y", f"{dy:g}")


def _edge_anchor(src: dict, dst_x: float, dst_y: float):
    """Clip a center-to-center ray onto the nearest side of src's bounding box (matches _WALKGLUE)."""
    cx, cy, hw, hh = src["cx"], src["cy"], src["w"] / 2.0, src["h"] / 2.0
    dx, dy = dst_x - cx, dst_y - cy
    if abs(dx) < 1e-6 and abs(dy) < 1e-6:
        return cx, cy
    if abs(dy) >= abs(dx) * (hh / max(hw, 1e-6)):
        return cx, cy + (hh if dy > 0 else -hh)
    return cx + (hw if dx > 0 else -hw), cy


def _add_char_para(shape_el, font_size_pt=None, color_hex=None, bold=False,
                   font_name=None, horz_align=None):
    if any(x is not None for x in (font_size_pt, color_hex, font_name)) or bold:
        csec = ET.SubElement(shape_el, V("Section"), {"N": "Character"})
        crow = ET.SubElement(csec, V("Row"), {"IX": "0"})
        if font_name:
            _cell(crow, "Font", str(font_name))
        if color_hex:
            _cell(crow, "Color", _hex_norm(color_hex))
        if bold:
            _cell(crow, "Style", "17")
        if font_size_pt is not None:
            _cell(crow, "Size", _pt_to_in(font_size_pt), unit="PT")
    if horz_align is not None:
        psec = ET.SubElement(shape_el, V("Section"), {"N": "Paragraph"})
        prow = ET.SubElement(psec, V("Row"), {"IX": "0"})
        _cell(prow, "HorzAlign", str(horz_align))


def _add_text_el(shape_el, text: str):
    if text is None or text == "":
        return
    t = ET.SubElement(shape_el, V("Text"))
    cp = ET.SubElement(t, V("cp"), {"IX": "0"})
    pp = ET.SubElement(t, V("pp"), {"IX": "0"})
    pp.tail = str(text)


def _add_props_section(shape_el, fields: dict):
    non_empty = [(k, ps_str(v)) for k, v in (fields or {}).items() if v not in (None, "")]
    if not non_empty:
        return
    psec = ET.SubElement(shape_el, V("Section"), {"N": "Property"})
    seen = set()
    for key, val in non_empty:
        rn = re.sub(r"\s+", "", str(key))
        if not rn or rn.lower() in seen:
            continue
        seen.add(rn.lower())
        row = ET.SubElement(psec, V("Row"), {"N": rn})
        _cell(row, "Value", val, unit="STR")
        _cell(row, "Label", str(key))


def _make_rect(sid: int, name: str, left: float, bottom: float, width: float, height: float,
               *, text: str = "", fill_hex=None, line_hex=None, fill_pattern=None,
               line_pattern=None, line_weight=None, rounding=None, font_size=None,
               font_name=None, font_color=None, bold=False, horz_align=0, vert_align=0,
               margins_pt=None, obj_type=None, pin_x_f=None, pin_y_f=None, width_f=None):
    px = left + width / 2.0
    py = bottom + height / 2.0
    sh = ET.Element(V("Shape"), {
        "ID": str(sid),
        "NameU": name, "IsCustomNameU": "1",
        "Name": name, "IsCustomName": "1",
        "Type": "Shape",
        "LineStyle": "3", "FillStyle": "3", "TextStyle": "3",
    })
    _cell(sh, "PinX", f"{px:g}", formula=pin_x_f)
    _cell(sh, "PinY", f"{py:g}", formula=pin_y_f)
    _cell(sh, "Width", f"{width:g}", formula=width_f, unit="IN")
    _cell(sh, "Height", f"{height:g}", unit="IN")
    _cell(sh, "LocPinX", f"{width / 2.0:g}", formula="Width*0.5", unit="IN")
    _cell(sh, "LocPinY", f"{height / 2.0:g}", formula="Height*0.5", unit="IN")
    _cell(sh, "Angle", "0")
    _cell(sh, "FlipX", "0")
    _cell(sh, "FlipY", "0")
    _cell(sh, "ResizeMode", "0")
    if obj_type is not None:
        _cell(sh, "ObjType", str(obj_type))
    if fill_pattern is not None:
        _cell(sh, "FillPattern", str(fill_pattern))
    if fill_hex:
        _cell(sh, "FillForegnd", _hex_norm(fill_hex), formula=_themeguard_formula(fill_hex))
    if line_pattern is not None:
        _cell(sh, "LinePattern", str(line_pattern))
    if line_hex:
        _cell(sh, "LineColor", _hex_norm(line_hex), formula=_themeguard_formula(line_hex))
    if line_weight:
        _cell(sh, "LineWeight", _pt_to_in(line_weight), unit="PT")
    if rounding is not None:
        _cell(sh, "Rounding", f"{rounding:g}", unit="IN")
    if margins_pt is not None:
        # margins_pt can be a single number or (L, R, T, B)
        if isinstance(margins_pt, (int, float)):
            l_m = r_m = t_m = b_m = margins_pt
        else:
            l_m, r_m, t_m, b_m = margins_pt
        for cname, mv in (("LeftMargin", l_m), ("RightMargin", r_m),
                          ("TopMargin", t_m), ("BottomMargin", b_m)):
            _cell(sh, cname, _pt_to_in(mv), unit="PT")
    _cell(sh, "VerticalAlign", str(vert_align))
    _add_char_para(sh, font_size_pt=font_size, color_hex=font_color, bold=bold,
                   font_name=font_name, horz_align=horz_align)
    _add_rect_geometry(sh, width, height, no_fill=(fill_pattern == 0), no_line=(line_pattern == 0))
    _add_text_el(sh, text)
    return sh


def _add_line_geometry(shape_el, dx: float, dy: float):
    geom = ET.SubElement(shape_el, V("Section"), {"N": "Geometry", "IX": "0"})
    _cell(geom, "NoFill", "1")
    _cell(geom, "NoLine", "0")
    _cell(geom, "NoShow", "0")
    _cell(geom, "NoSnap", "0")
    _cell(geom, "NoQuickDrag", "0")
    r1 = ET.SubElement(geom, V("Row"), {"T": "MoveTo", "IX": "1"})
    _cell(r1, "X", "0", formula="Width*0")
    _cell(r1, "Y", "0", formula="Height*0")
    r2 = ET.SubElement(geom, V("Row"), {"T": "LineTo", "IX": "2"})
    _cell(r2, "X", f"{dx:g}", formula="Width*1")
    _cell(r2, "Y", f"{dy:g}", formula="Height*1")


def _make_line(sid: int, name: str, x1: float, y1: float, x2: float, y2: float,
               *, line_hex="#000000", line_weight="1 pt", line_pattern=None):
    dx, dy = x2 - x1, y2 - y1
    length = (dx * dx + dy * dy) ** 0.5
    sh = ET.Element(V("Shape"), {
        "ID": str(sid),
        "NameU": name, "IsCustomNameU": "1",
        "Name": name, "IsCustomName": "1",
        "Type": "Shape",
        "LineStyle": "3", "FillStyle": "3", "TextStyle": "3",
    })
    _cell(sh, "PinX", f"{(x1 + x2) / 2.0:g}", formula="(BeginX+EndX)/2")
    _cell(sh, "PinY", f"{(y1 + y2) / 2.0:g}", formula="(BeginY+EndY)/2")
    _cell(sh, "Width", f"{length:g}", formula="SQRT((EndX-BeginX)^2+(EndY-BeginY)^2)")
    _cell(sh, "Height", "0")
    _cell(sh, "LocPinX", f"{length / 2.0:g}", formula="Width*0.5")
    _cell(sh, "LocPinY", "0", formula="Height*0.5")
    _cell(sh, "Angle", "0", formula="ATAN2(EndY-BeginY,EndX-BeginX)")
    _cell(sh, "BeginX", f"{x1:g}")
    _cell(sh, "BeginY", f"{y1:g}")
    _cell(sh, "EndX", f"{x2:g}")
    _cell(sh, "EndY", f"{y2:g}")
    _cell(sh, "LineColor", _hex_norm(line_hex), formula=_themeguard_formula(line_hex))
    _cell(sh, "LineWeight", _pt_to_in(line_weight), unit="PT")
    if line_pattern:
        _cell(sh, "LinePattern", str(line_pattern))
    _cell(sh, "BeginArrow", "0")
    _cell(sh, "EndArrow", "0")
    _add_line_geometry(sh, length, 0.0)
    return sh


def _make_node_master_shape(sid: int, name: str, master_info: dict,
                            cx: float, cy: float, w: float, h: float,
                            *, inside: bool, text: str, font_size: float,
                            font_color: str, props: dict, comment: str):
    sh = ET.Element(V("Shape"), {
        "ID": str(sid),
        "NameU": name, "IsCustomNameU": "1",
        "Name": name, "IsCustomName": "1",
        "Type": master_info["shape_type"],
        "Master": master_info["id"],
    })
    _cell(sh, "PinX", f"{cx:g}")
    _cell(sh, "PinY", f"{cy:g}")
    _cell(sh, "Width", f"{w:g}", unit="IN")
    _cell(sh, "Height", f"{h:g}", unit="IN")
    _cell(sh, "LocPinX", f"{w / 2.0:g}", formula="Inh", unit="IN")
    _cell(sh, "LocPinY", f"{h / 2.0:g}", formula="Inh", unit="IN")
    if master_info["shape_type"] == "Foreign":
        _cell(sh, "ImgOffsetX", "0", formula="Inh", unit="IN")
        _cell(sh, "ImgOffsetY", "0", formula="Inh", unit="IN")
        _cell(sh, "ImgWidth", f"{w:g}", formula="Inh", unit="IN")
        _cell(sh, "ImgHeight", f"{h:g}", formula="Inh", unit="IN")
    _cell(sh, "ObjType", "1")
    if comment:
        _cell(sh, "Comment", comment)
    if inside:
        _cell(sh, "TxtPinX", f"{w * 0.5:g}", formula="Width*0.5", unit="IN")
        _cell(sh, "TxtPinY", f"{h * 0.5:g}", formula="Height*0.5", unit="IN")
        _cell(sh, "TxtLocPinX", f"{w * 0.425:g}", formula="TxtWidth*0.5", unit="IN")
        _cell(sh, "TxtLocPinY", f"{h * 0.425:g}", formula="TxtHeight*0.5", unit="IN")
        _cell(sh, "TxtWidth", f"{w * 0.85:g}", formula="Width*0.85", unit="IN")
        _cell(sh, "TxtHeight", f"{h * 0.85:g}", formula="Height*0.85", unit="IN")
        _cell(sh, "VerticalAlign", "1")
        _add_char_para(sh, font_size_pt=font_size, color_hex=font_color, horz_align=1)
        _add_text_el(sh, text)
    else:
        _add_char_para(sh, font_size_pt=font_size, color_hex=font_color)
    _add_props_section(sh, props)
    return sh


def _make_connector(sid: int, name: str, from_info: dict, to_info: dict,
                    *, from_side: str, diagonal: bool, line_hex: str, line_weight: str,
                    line_pattern, label: str, label_font_size: float, label_pos,
                    props: dict, comment: str, connects_list: list, entry=None):
    f_sid, f_cx, f_cy, f_w, f_h = from_info["sid"], from_info["cx"], from_info["cy"], from_info["w"], from_info["h"]
    t_sid, t_cx, t_cy = to_info["sid"], to_info["cx"], to_info["cy"]

    # Diagonal links aim at the device centres. The connector sits behind the icons, so the line meets
    # each icon's visible outline. An explicit fromSide keeps its A-end attachment.
    if diagonal and not from_side:
        from_side = "middle"

    # Initial endpoint coordinates (clipped to shape edge for _WALKGLUE links)
    if from_side == "left":
        bx, by = f_cx - 0.30, f_cy - f_h / 2.0
    elif from_side == "right":
        bx, by = f_cx + 0.30, f_cy - f_h / 2.0
    elif from_side == "center":
        bx, by = f_cx, f_cy - f_h / 2.0
    elif from_side == "middle":
        bx, by = f_cx, f_cy
    else:
        bx, by = _edge_anchor(from_info, t_cx, t_cy)
    ex, ey = (t_cx, t_cy) if diagonal else _edge_anchor(to_info, bx, by)
    b_off, e_off, side = entry or (None, None, False)   # diagram.linkEntry "zone" attachment points
    if b_off:
        bx, by = f_cx + b_off[0], f_cy + b_off[1]
    if e_off:
        ex, ey = t_cx + e_off[0], t_cy + e_off[1]
    elif entry:   # right-angle link: stays glued, on the edge ShapeRouteStyle picks
        sx, sy = (1 if t_cx > f_cx else -1, 0) if side else (0, 1 if t_cy > f_cy else -1)
        if not from_side:
            bx, by = f_cx + sx * f_w / 2.0, f_cy + sy * f_h / 2.0
        ex, ey = t_cx - sx * to_info["w"] / 2.0, t_cy - sy * to_info["h"] / 2.0
    dx, dy = ex - bx, ey - by

    sh = ET.Element(V("Shape"), {
        "ID": str(sid),
        "NameU": name, "IsCustomNameU": "1",
        "Name": name, "IsCustomName": "1",
        "Type": "Shape",
        "Master": "1",   # Dynamic connector
    })
    _cell(sh, "PinX", f"{(bx + ex) / 2.0:g}", formula="Inh")
    _cell(sh, "PinY", f"{(by + ey) / 2.0:g}", formula="Inh")
    _cell(sh, "Width", f"{dx:g}", formula="GUARD(EndX-BeginX)")
    _cell(sh, "Height", f"{dy:g}", formula="GUARD(EndY-BeginY)")
    _cell(sh, "LocPinX", f"{dx / 2.0:g}", formula="Inh")
    _cell(sh, "LocPinY", f"{dy / 2.0:g}", formula="Inh")

    def pin_end(end, x, y, dev_sid, dx_f="", dy_f=""):
        fx, fy = page_point(f"Sheet.{dev_sid}", dx_f, dy_f)
        _cell(sh, f"{end}X", f"{x:g}", formula=fx)
        _cell(sh, f"{end}Y", f"{y:g}", formula=fy)

    bottom = f"-Sheet.{f_sid}!Height*0.5"
    if b_off:
        pin_end("Begin", bx, by, f_sid, f"+{ps_str(b_off[0])} in", f"+{ps_str(b_off[1])} in")
    elif from_side == "left":
        pin_end("Begin", bx, by, f_sid, "-0.30 in", bottom)
    elif from_side == "right":
        pin_end("Begin", bx, by, f_sid, "+0.30 in", bottom)
    elif from_side == "middle":
        pin_end("Begin", bx, by, f_sid)
    elif from_side == "center":
        pin_end("Begin", bx, by, f_sid, "", bottom)
    else:
        _cell(sh, "BeginX", f"{bx:g}", formula="_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)")
        _cell(sh, "BeginY", f"{by:g}", formula="_WALKGLUE(BegTrigger,EndTrigger,WalkPreference)")
        _cell(sh, "BegTrigger", "2", formula=f"_XFTRIGGER(Sheet.{f_sid}!EventXFMod)")
    # Listed for every link, not just _WALKGLUE ones: Visio follows the formulas above, but
    # draw.io ignores formulas and only attaches the ends that have a <Connect> row.
    connects_list.append({
        "FromSheet": str(sid), "FromCell": "BeginX", "FromPart": "9",
        "ToSheet": str(f_sid), "ToCell": "PinX", "ToPart": "3",
    })

    if e_off:
        pin_end("End", ex, ey, t_sid, f"+{ps_str(e_off[0])} in", f"+{ps_str(e_off[1])} in")
    elif diagonal:
        pin_end("End", ex, ey, t_sid)
    else:
        _cell(sh, "EndX", f"{ex:g}", formula="_WALKGLUE(EndTrigger,BegTrigger,WalkPreference)")
        _cell(sh, "EndY", f"{ey:g}", formula="_WALKGLUE(EndTrigger,BegTrigger,WalkPreference)")
        _cell(sh, "EndTrigger", "2", formula=f"_XFTRIGGER(Sheet.{t_sid}!EventXFMod)")
    connects_list.append({
        "FromSheet": str(sid), "FromCell": "EndX", "FromPart": "12",
        "ToSheet": str(t_sid), "ToCell": "PinX", "ToPart": "3",
    })

    _cell(sh, "LayerMember", "0")
    _cell(sh, "WalkPreference", "3")
    _cell(sh, "ShapeRouteStyle", "2" if diagonal else "4" if side else "3" if entry else "1")
    _cell(sh, "LineColor", _hex_norm(line_hex), formula=_themeguard_formula(line_hex))
    _cell(sh, "LineWeight", _pt_to_in(line_weight), unit="PT")
    if line_pattern:
        _cell(sh, "LinePattern", str(line_pattern))
    if comment:
        _cell(sh, "Comment", comment)

    # Always override Dynamic connector master's default TextPosition (0, -1) -> midpoint or labelPos
    if label_pos is not None or diagonal:
        pos = float(label_pos) if label_pos is not None else 0.5
        if dx < 0:
            pos = 1.0 - pos
        if diagonal:
            pos = visible_label_pos(pos, (bx, by), (ex, ey), (f_cx, f_cy, f_w, f_h),
                                    (t_cx, t_cy, to_info["w"], to_info["h"]))
        tx_v, ty_v = dx * pos, dy * pos
        tx_f, ty_f = f"Width*{ps_str(pos)}", f"Height*{ps_str(pos)}"
    else:
        tx_v, ty_v = dx * 0.5, dy * 0.5
        tx_f = ty_f = None
    _cell(sh, "TxtPinX", f"{tx_v:g}", formula="Inh")
    _cell(sh, "TxtPinY", f"{ty_v:g}", formula="Inh")
    csec = ET.SubElement(sh, V("Section"), {"N": "Control"})
    crow = ET.SubElement(csec, V("Row"), {"N": "TextPosition"})
    _cell(crow, "X", f"{tx_v:g}", formula=tx_f)
    _cell(crow, "Y", f"{ty_v:g}", formula=ty_f)
    _cell(crow, "XDyn", f"{tx_v:g}", formula="Inh")
    _cell(crow, "YDyn", f"{ty_v:g}", formula="Inh")
    _cell(crow, "XCon", "0" if label else "5", formula="Inh")

    if label:
        _add_char_para(sh, font_size_pt=label_font_size)
        _add_text_el(sh, label)

    _add_conn_geometry(sh, dx, dy, diagonal=diagonal, side=side)
    _add_props_section(sh, props)
    return sh


def _group_device(gid: int, sid_name: str, icon, label=None, note=None, leader=None):
    """Wrap a device icon, its name label and its note box + leader in one group_device_<id> shape.
    Label and leader formulas refer to shapes in the same group, so they stay as they are."""
    bottom_up = [el for el in (leader, icon, label, note) if el is not None]
    return _group_shapes(gid, f"group_device_{sid_name}", bottom_up, [el for el in (icon, note) if el is not None],
                         [el for el in (icon, label, note) if el is not None])


def _group_shapes(gid: int, name: str, members: list, scaled: list, bounded: list):
    """Group shape with the structure Visio writes: members (bottom to top) in group coordinates, those in
    `scaled` resizing with the group. Its box covers the shapes in `bounded`."""
    def cells(el):
        return {c.get("N"): c for c in el.findall(V("Cell"))}

    def num(cs, n):
        return float(cs[n].get("V"))

    boxes = []
    for el in bounded:
        c = cells(el)
        w, h = num(c, "Width"), num(c, "Height")
        boxes.append((num(c, "PinX") - w / 2.0, num(c, "PinY") - h / 2.0, num(c, "PinX") + w / 2.0, num(c, "PinY") + h / 2.0))
    x0, y0 = min(b[0] for b in boxes), min(b[1] for b in boxes)
    gw, gh = max(b[2] for b in boxes) - x0, max(b[3] for b in boxes) - y0

    grp = ET.Element(V("Shape"), {
        "ID": str(gid), "NameU": name, "IsCustomNameU": "1", "Name": name, "IsCustomName": "1",
        "Type": "Group", "LineStyle": "3", "FillStyle": "3", "TextStyle": "3",
    })
    for n, v, f in (("PinX", x0 + gw / 2.0, None), ("PinY", y0 + gh / 2.0, None), ("Width", gw, None), ("Height", gh, None),
                    ("LocPinX", gw / 2.0, "Width*0.5"), ("LocPinY", gh / 2.0, "Height*0.5")):
        _cell(grp, n, f"{v:g}", formula=f)
    for n in ("Angle", "FlipX", "FlipY", "ResizeMode"):
        _cell(grp, n, "0")
    # ObjType 4 = connectors route around the icon, not the group; 8 = holds placeable shapes, without which
    # glued links stop following the group once the file is reopened
    _cell(grp, "ObjType", "12")

    kids = ET.SubElement(grp, V("Shapes"))
    for el in members:
        one_d = "BeginX" in cells(el)
        for n, c in cells(el).items():
            if n in ("PinX", "BeginX", "EndX"):
                c.set("V", f"{float(c.get('V')) - x0:g}")
            elif n in ("PinY", "BeginY", "EndY"):
                c.set("V", f"{float(c.get('V')) - y0:g}")
            # 1-D shapes follow their ends; a guarded Height ("Inh") follows the width by itself
            sizing = ("BeginX", "EndX", "BeginY", "EndY") if one_d else ("PinX", "Width", "PinY", "Height")
            if el in scaled and n in sizing and not (n == "Height" and c.get("F") == "Inh"):
                axis, size = ("Width", gw) if n in ("PinX", "Width", "BeginX", "EndX") else ("Height", gh)
                c.set("F", f"Sheet.{gid}!{axis}*{float(c.get('V')) / size:.12g}")
        kids.append(el)
    return grp


def _order_connectors(conns: list, font_pt: float, pg_name: str) -> list:
    """Bottom-to-top order that puts a line crossing another connector's label underneath that label.
    Each label is part of its own connector, so stacking is the only way to keep lines off it. When
    connectors cross each other's labels no order works for all; the fewest-covered goes first."""
    def val(el, name):
        return next((float(c.get("V")) for c in el.findall(V("Cell")) if c.get("N") == name), 0.0)

    paths, boxes = [], []
    for sh in conns:
        x0, y0 = val(sh, "BeginX"), val(sh, "BeginY")
        secs = {s.get("N"): s for s in sh.findall(V("Section"))}
        pts = [(x0, y0)] + [(x0 + val(r, "X"), y0 + val(r, "Y"))
                            for r in secs["Geometry"].findall(V("Row")) if r.get("Del") != "1"]
        paths.append(list(zip(pts, pts[1:])))
        text = sh.find(V("Text"))
        label = "".join(text.itertext()).strip() if text is not None else ""
        if label and "Control" in secs:
            row = secs["Control"].find(V("Row"))
            cx, cy = x0 + val(row, "X"), y0 + val(row, "Y")
            w, h = _estimate_text_box(label, font_pt)
            boxes.append((cx - w / 2.0, cy - h / 2.0, cx + w / 2.0, cy + h / 2.0))
        else:
            boxes.append(None)

    below = [{i for i, segs in enumerate(paths) if i != j and box is not None
              and any(_segment_intersects_box(*p, *q, box, margin=0.0) for p, q in segs)}
             for j, box in enumerate(boxes)]
    left, order = list(range(len(conns))), []
    while left:
        j = min(left, key=lambda k: len(below[k] & set(left)))   # ties keep spec order
        left.remove(j)
        order.append(conns[j])
        for i in sorted(below[j] & set(left)):
            print(f"  [{pg_name}] Label of {conns[j].get('Name')} is crossed by {conns[i].get('Name')} "
                  "- adjust labelPos to separate them")
    return order


# ---------------------------------------------------------------------------
# Per-Page OOXML Builder
# ---------------------------------------------------------------------------

def _add_rack_props_section(shape_el, fields: dict, types: dict, pg_name: str, who: str, existing_props: dict = None):
    """Write Visio Shape Data (Prop.*) rows with real Date (Type=5) and Number (Type=2) support."""
    bad = 0
    if not fields:
        return 0
    existing_props = existing_props or {}
    psec = ET.Element(V("Section"), {"N": "Property"})
    # Insert before <Shapes> or <Text> to match Visio OOXML schema element order
    insert_at = len(shape_el)
    for idx_el, child_el in enumerate(shape_el):
        if child_el.tag in (V("Shapes"), V("Text")):
            insert_at = idx_el
            break
    shape_el.insert(insert_at, psec)
    seen = set()
    for name, raw in fields.items():
        val = ps_str(raw).strip()
        row = re.sub(r"[^A-Za-z0-9_]", "", name)
        if not row:
            continue
        if row[0].isdigit():
            row = f"F{row}"
        norm_k = re.sub(r"[^A-Za-z0-9]", "", name).lower()
        row_name = existing_props.get(norm_k, row)
        if row_name.lower() in seen:
            continue
        seen.add(row_name.lower())

        tp = get(types, name)
        kind = str(tp).lower() if tp else ("date" if re.search(r"(?i)date|expir", name) else "string")
        row_el = ET.SubElement(psec, V("Row"), {"N": row_name})
        if kind == "date":
            if val:
                dt = parse_date(val)
                if dt:
                    _cell(row_el, "Type", "5")
                    _cell(row_el, "Value", f"{dt.year:04d}-{dt.month:02d}-{dt.day:02d}T00:00:00",
                          formula=f"DATE({dt.year},{dt.month},{dt.day})", unit="DATE")
                else:
                    print(f"WARNING:   [{pg_name}] {who} '{name}' = '{val}' is not a date (use yyyy-mm-dd) - stored as text")
                    bad += 1
                    _cell(row_el, "Type", "0")
                    _cell(row_el, "Value", val, unit="STR")
            else:
                _cell(row_el, "Type", "5")
                _cell(row_el, "Value", "", unit="DATE")
        elif kind == "number" and val:
            try:
                num_s = ps_str(float(val))
                _cell(row_el, "Type", "2")
                _cell(row_el, "Value", num_s)
            except ValueError:
                _cell(row_el, "Type", "0")
                _cell(row_el, "Value", val, unit="STR")
        else:
            _cell(row_el, "Type", "0")
            _cell(row_el, "Value", val, unit="STR")
        if norm_k not in existing_props:
            _cell(row_el, "Label", str(name))
    return bad


def _append_group_children(parent_el, child_tree: list, alloc_id,
                           sx: float, sy: float, target_w: float, target_h: float, show_back: bool = False):
    """Mirror master group sub-shapes with scaled cached cell values so Visio renders exact rack size immediately."""
    if not child_tree:
        return
    shapes_el = ET.SubElement(parent_el, V("Shapes"))
    for node in child_tree:
        sub = ET.SubElement(shapes_el, V("Shape"), {
            "ID": str(alloc_id()),
            "Type": node["type"],
            "MasterShape": str(node["id"]),
        })
        cells = node["cells"]

        # Check if this child is an F5 ShowBack rear faceplate gated by IF(...User.ShowBack, ...*factor, 0)
        sb_w = sb_h = None
        if show_back:
            w_f = cells.get("Width", ("", "", None))[1]
            h_f = cells.get("Height", ("", "", None))[1]
            mw = re.search(r"(?i)IF\([^,]*User\.ShowBack\s*,[^,]*Width\*([0-9.]+)\s*,\s*0\)", w_f)
            mh = re.search(r"(?i)IF\([^,]*User\.ShowBack\s*,[^,]*Height\*([0-9.]+)\s*,\s*0\)", h_f)
            if mw and mh:
                sb_w = target_w * float(mw.group(1))
                sb_h = target_h * float(mh.group(1))

        for cn in ("PinX", "PinY", "Width", "Height", "LocPinX", "LocPinY",
                   "ImgOffsetX", "ImgOffsetY", "ImgWidth", "ImgHeight"):
            if cn not in cells:
                continue
            raw_v, _raw_f, unit = cells[cn]
            if sb_w is not None:
                if cn == "Width" or cn == "ImgWidth":
                    val = sb_w
                elif cn == "Height" or cn == "ImgHeight":
                    val = sb_h
                elif cn == "LocPinX":
                    val = sb_w * 0.5
                elif cn == "LocPinY":
                    val = sb_h * 0.5
                elif cn in ("PinX", "ImgOffsetX"):
                    try:
                        val = float(raw_v) * sx
                    except ValueError:
                        continue
                else:
                    try:
                        val = float(raw_v) * sy
                    except ValueError:
                        continue
            else:
                try:
                    v0 = float(raw_v)
                except ValueError:
                    continue
                scale_f = sx if cn in ("PinX", "Width", "LocPinX", "ImgWidth", "ImgOffsetX") else sy
                val = v0 * scale_f
            _cell(sub, cn, f"{val:g}", formula="Inh", unit=unit)

        if node["children"]:
            _append_group_children(sub, node["children"], alloc_id, sx, sy, target_w, target_h, show_back=show_back)


def _add_rack_elements(ctx: PageContext, racks: list, stencils: StencilLibrary,
                       alloc_id, z_devices: list, z_overlays: list, used_masters: set):
    """Build all rack frames, U rails, Cisco/F5 faceplates, generic blocks, labels, and summaries."""
    ps, dg, pg_w, pg_h, pg_name = ctx.ps, ctx.dg, ctx.width, ctx.height, ctx.name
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
    max_u = max(int(round(float(get(r, "uHeight", 42)))) for r in racks)
    scale = (pg_h - top_in - bot_in - 2 * cap_h) / (max_u * u_in)
    if all(not has(r, "x") for r in racks):
        n = len(racks)
        start_x = float(get(dg, "rackStartX", 0.4))
        fixed_w = n * (2 * rail_w + lbl_gap + lbl_w) + (n - 1) * gap_x
        w_scale = (pg_w - 0.15 - start_x - fixed_w) / (19.0 * n)
        if w_scale > 0:
            scale = min(scale, w_scale)
    if has(dg, "rackScale"):
        scale = min(scale, float(dg["rackScale"]))
    scale = math.floor(scale * 10000) / 10000
    inner_w = 19.0 * scale
    u_h = u_in * scale
    floor_y = bot_in + cap_h
    print(f"  [{pg_name}] Rack scale {ps_str(scale)} ({ps_str(round(u_h, 3))} in per RU), {len(racks)} rack(s)")

    d_types = get(ps, "dataTypes", get(dg, "dataTypes"))
    label_fields = list(get(ps, "rackLabelFields", get(dg, "rackLabelFields", [])) or [])

    placed = 0
    fallbacks = 0
    next_x = float(get(dg, "rackStartX", 0.4))

    for rack in racks:
        rid = re.sub(r"[^A-Za-z0-9]", "_", ps_str(get(rack, "id", f"rack{placed}")))
        r_name = ps_str(get(rack, "name", rid))
        units = int(round(float(get(rack, "uHeight", 42))))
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

        # Rack outer frame and white inner opening
        z_devices.append(_make_rect(
            alloc_id(), f"rack_{rid}_frame",
            left=fl, bottom=ib - cap_h, width=fr - fl, height=(it + cap_h) - (ib - cap_h),
            fill_hex="#404040", line_hex="#1A1A1A", obj_type=4,
        ))
        z_devices.append(_make_rect(
            alloc_id(), f"rack_{rid}_opening",
            left=il, bottom=ib, width=inner_w, height=units * u_h,
            fill_hex="#FFFFFF", line_pattern=0, obj_type=4,
        ))

        # Horizontal U gridlines and left-rail U numbers
        num_pt = min(5.0, max(3.5, round(u_h * 72 * 0.6, 1)))
        num_step = 1 if u_h >= 0.09 else 5
        for u in range(1, units + 1):
            yb = ib + (u - 1) * u_h
            if u > 1:
                ln = _make_line(alloc_id(), f"rack_{rid}_u{u}", il, yb, ir, yb,
                                line_hex="#E3E3E3", line_weight="0.25 pt")
                _cell(ln, "ObjType", "4")
                z_devices.append(ln)
            if u % num_step == 0 or u == 1:
                z_overlays.append(_make_rect(
                    alloc_id(), f"rack_{rid}_n{u}",
                    left=fl, bottom=yb, width=rail_w, height=u_h,
                    text=str(u), fill_pattern=0, line_pattern=0,
                    font_size=num_pt, font_color="#FFFFFF", horz_align=1, vert_align=1,
                    margins_pt=0, obj_type=4,
                ))

        # Rack title caption
        z_overlays.append(_make_rect(
            alloc_id(), f"rack_{rid}_name",
            left=fl, bottom=it + cap_h + 0.04, width=(fr + lbl_gap + lbl_w) - fl, height=0.26,
            text=r_name, fill_pattern=0, line_pattern=0,
            font_size=9, font_color="#000000", bold=True, horz_align=0, vert_align=1,
            margins_pt=0, obj_type=4,
        ))

        occupied = {}
        warnings = 0
        items = list(get(rack, "items", []) or [])
        for ix, item in enumerate(items):
            if not has(item, "u"):
                print(f"WARNING:   [{pg_name}] {r_name} item {ix} has no 'u' - skipped")
                warnings += 1
                continue
            u = int(round(float(item["u"])))
            label = ps_str(get(item, "label", ""))
            detail = ps_str(get(item, "detail", ""))
            typ = ps_str(get(item, "type", "")).lower()
            m_name = ps_str(get(item, "master", ""))
            ru = int(round(float(item["ru"]))) if has(item, "ru") else 0
            iname = f"rackitem_{rid}_{ix}"
            model = ps_str(get(item, "model", ""))
            model_text = ""
            if not m_name and not typ and model:
                for cand in (f"{model} Front", model):
                    if stencils.has_master(cand):
                        m_name = cand
                        break
                if not m_name:
                    typ, model_text = "generic", model
                    print(f"  [{pg_name}] {r_name} '{label}': no .vssx master for model '{model}' - drawn as a block")
            if not detail and model:
                detail = model

            minfo, show_back = None, False
            if m_name:
                minfo = stencils.ensure_master(m_name)
                rear_given = ps_str(get(item, "masterRear", ""))
                if minfo is None:
                    print(f"WARNING:   [{pg_name}] Master '{m_name}' not found in loaded .vssx stencils - drawing placeholder for '{label}'")
                    warnings += 1
                    fallbacks += 1
                elif face == "rear" and not rear_given and minfo["has_show_back"]:
                    show_back = True
                elif face == "rear":
                    rear_name = rear_given
                    if not rear_name and re.search(r"(?i) Front$", m_name):
                        rear_name = re.sub(r"(?i) Front$", " Rear", m_name)
                    rear_info = stencils.ensure_master(rear_name) if rear_name else None
                    if rear_info is not None:
                        minfo, m_name = rear_info, rear_name
                    elif rear_name:
                        print(f"WARNING:   [{pg_name}] No rear view '{rear_name}' for '{label}' - using front view")
                        warnings += 1
                    else:
                        print(f"WARNING:   [{pg_name}] '{m_name}' has no rear view - using front view")
                        warnings += 1

            yb = ib + (u - 1) * u_h
            ru_given = ru > 0

            if minfo is not None:
                used_masters.add(minfo["target"])
                w0, h0 = minfo["width"], minfo["height"]
                ratio = h0 / w0 if w0 > 0 else (u_in / 19.0)
                if minfo["is_1d"]:
                    # 1-D Cisco & F5 rack masters: span full rack width, preserve native aspect ratio
                    target_w = inner_w
                    target_h = target_w * ratio
                    nat_ru = ratio * 19.0 / u_in
                    if not ru_given:
                        ru = max(1, int(round(nat_ru)))
                    drawn_ru = target_h / u_h
                    sh = ET.Element(V("Shape"), {
                        "ID": str(alloc_id()),
                        "NameU": iname, "IsCustomNameU": "1",
                        "Name": iname, "IsCustomName": "1",
                        "Type": minfo["shape_type"],
                        "Master": minfo["id"],
                    })
                    _cell(sh, "PinX", f"{il + target_w / 2.0:g}", formula="Inh")
                    _cell(sh, "PinY", f"{yb:g}", formula="Inh")
                    _cell(sh, "Width", f"{target_w:g}", formula="Inh")
                    if minfo["height_guarded"]:
                        _cell(sh, "Height", f"{target_h:g}", formula="Inh")
                    else:
                        _cell(sh, "Height", f"{target_h:g}", formula=f"Width*{ratio:.12g}")   # so resizing the rack group keeps the aspect ratio
                    _cell(sh, "LocPinX", f"{target_w / 2.0:g}", formula="Inh")
                    _cell(sh, "LocPinY", "0", formula="Inh")
                    _cell(sh, "BeginX", f"{il:g}")
                    _cell(sh, "BeginY", f"{yb:g}")
                    _cell(sh, "EndX", f"{il + target_w:g}")
                    _cell(sh, "EndY", f"{yb:g}")
                    if show_back:
                        usec = ET.SubElement(sh, V("Section"), {"N": "User"})
                        urow = ET.SubElement(usec, V("Row"), {"N": "ShowBack"})
                        _cell(urow, "Value", "1")
                else:
                    # 2-D rack / desktop chassis master (e.g. ASA 5505)
                    full_width = w0 >= 16.0
                    target_w = inner_w if full_width else w0 * scale
                    target_h = target_w * ratio
                    nat_ru = ratio * (19.0 if full_width else w0) / u_in
                    if not ru_given:
                        ru = max(1, int(round(nat_ru)))
                    drawn_ru = target_h / u_h
                    loc_y_frac = (minfo["loc_pin_y"] / h0) if h0 > 0 else 0.0
                    sh = ET.Element(V("Shape"), {
                        "ID": str(alloc_id()),
                        "NameU": iname, "IsCustomNameU": "1",
                        "Name": iname, "IsCustomName": "1",
                        "Type": minfo["shape_type"],
                        "Master": minfo["id"],
                    })
                    _cell(sh, "PinX", f"{il + inner_w / 2.0:g}")
                    _cell(sh, "PinY", f"{yb + target_h * loc_y_frac:g}")
                    _cell(sh, "Width", f"{target_w:g}", unit="IN")
                    if minfo["height_guarded"]:
                        _cell(sh, "Height", f"{target_h:g}", formula="Inh", unit="IN")
                    else:
                        _cell(sh, "Height", f"{target_h:g}", unit="IN")
                    _cell(sh, "LocPinX", f"{target_w / 2.0:g}", formula="Inh", unit="IN")
                    _cell(sh, "LocPinY", f"{target_h * loc_y_frac:g}", formula="Inh", unit="IN")
                    if minfo["shape_type"] == "Foreign":
                        # Single-picture faceplate: scale the picture with the shape, or Visio crops it
                        _cell(sh, "ImgOffsetX", "0", formula="Inh", unit="IN")
                        _cell(sh, "ImgOffsetY", "0", formula="Inh", unit="IN")
                        _cell(sh, "ImgWidth", f"{target_w:g}", formula="Inh", unit="IN")
                        _cell(sh, "ImgHeight", f"{target_h:g}", formula="Inh", unit="IN")

                if ru_given and abs(drawn_ru - ru) > 0.3:
                    print(f"WARNING:   [{pg_name}] '{m_name}' is drawn {drawn_ru:,.1f} RU tall but placed as {ru} RU - check U{u}")
                    warnings += 1
                elif not ru_given and abs(nat_ru - round(nat_ru)) > 0.15:
                    print(f"WARNING:   [{pg_name}] '{m_name}' is drawn {nat_ru:,.1f} RU tall, reserving U{u}-U{u + ru - 1} ({ru} RU)")
                    warnings += 1

                # Shape Data (before child <Shapes> to follow Visio XML schema order)
                fields = {"Rack": r_name, "U Position": str(u), "Rack Units": str(ru if ru > 0 else 1), "Face": face}
                if label:
                    fields["Label"] = label
                for k, v in (get(item, "data") or {}).items():
                    fields[k] = v
                types = {"U Position": "number", "Rack Units": "number"}
                types.update(d_types or {})
                warnings += _add_rack_props_section(sh, fields, types, pg_name, f"{r_name} '{label or iname}'", minfo["existing_props"])
                if minfo["child_tree"]:
                    sx = target_w / w0 if w0 > 0 else 1.0
                    sy = target_h / h0 if h0 > 0 else 1.0
                    _append_group_children(sh, minfo["child_tree"], alloc_id, sx, sy, target_w, target_h, show_back=show_back)
                z_devices.append(sh)
            else:
                if ru <= 0:
                    ru = 1
                st = GENERIC_STYLE.get(typ, GENERIC_STYLE["generic"])
                inner_txt = ps_str(get(item, "text", m_name or model_text or st["name"]))
                box_pt = min(font_pt, max(4.0, round(u_h * 72 * 0.55, 1)))
                sh = _make_rect(
                    alloc_id(), iname,
                    left=il + 0.01, bottom=yb + 0.006,
                    width=inner_w - 0.02, height=max(0.01, ru * u_h - 0.012),
                    text=inner_txt,
                    fill_hex=st["fill"],
                    line_hex="#C00000" if m_name else "#1A1A1A",
                    line_weight="1 pt" if m_name else "0.25 pt",
                    font_size=box_pt, font_color=st["text"],
                    horz_align=1, vert_align=1, margins_pt=(2, 2, 0, 0),
                )
                fields = {"Rack": r_name, "U Position": str(u), "Rack Units": str(ru), "Face": face}
                if label:
                    fields["Label"] = label
                for k, v in (get(item, "data") or {}).items():
                    fields[k] = v
                types = {"U Position": "number", "Rack Units": "number"}
                types.update(d_types or {})
                warnings += _add_rack_props_section(sh, fields, types, pg_name, f"{r_name} '{label or iname}'")
                z_devices.append(sh)

            for lf in label_fields:
                if str(lf) in fields and ps_str(fields[str(lf)]).strip():
                    detail = f"{detail}  {ps_str(fields[str(lf)])}".strip()
            placed += 1

            top_u = u + ru - 1
            if u < 1 or top_u > units:
                print(f"WARNING:   [{pg_name}] {r_name} '{label}' U{u}-U{top_u} is outside the {units}U rack")
                warnings += 1
            for k in range(u, top_u + 1):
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
                cy_l = yb + ru * u_h / 2.0
                z_overlays.append(_make_rect(
                    alloc_id(), f"rackLabel_{rid}_{ix}",
                    left=fr + lbl_gap, bottom=cy_l - l_h / 2.0, width=lbl_w, height=l_h,
                    text=txt, fill_pattern=0, line_pattern=0,
                    font_size=l_pt, font_color="#000000", horz_align=0, vert_align=1,
                    margins_pt=0, obj_type=4,
                ))

        used = sum(1 for k in occupied if 1 <= k <= units)
        summary = f"{units}U  |  {used} U used  |  {units - used} U free  |  {title_case(face)} view"
        z_overlays.append(_make_rect(
            alloc_id(), f"rack_{rid}_summary",
            left=fl, bottom=ib - cap_h - 0.24, width=(fr + lbl_gap + lbl_w) - fl, height=0.20,
            text=summary, fill_pattern=0, line_pattern=0,
            font_size=6, font_color="#404040", horz_align=0, vert_align=1,
            margins_pt=0, obj_type=4,
        ))
        print(f"  [{pg_name}] Rack '{r_name}': {len(items)} items, {used}/{units} U used, {warnings} warning(s)")

    return placed, fallbacks


def _build_page_ooxml(ctx: PageContext, spec: Spec, stencils: StencilLibrary,
                      output_path: str, started_dt: datetime, public_user: str):
    """Build (page_xml_bytes, page_rels_bytes, stats) for one topology or rack page."""
    ps, dg = ctx.ps, ctx.dg
    pg_w, pg_h = ctx.width, ctx.height

    # Deep copy nodes so tier_layout/row_layout can fill x/y without mutating caller
    ps = copy.deepcopy(ps)
    ctx = PageContext(ps)

    tier_layout(ctx)
    row_layout(ps, pg_w)

    next_id = [1]

    def alloc_id():
        i = next_id[0]
        next_id[0] += 1
        return i

    # Buckets in strict Visio Z-order (first emitted = backmost, last emitted = frontmost)
    z_tier_bands = []
    z_panel_boxes = []
    z_connectors = []
    z_devices = []
    z_overlays = []
    connects_list = []
    used_masters = {"master1.xml"}   # Always include Dynamic connector

    # 1. Title box
    if ctx.shown("titleBox"):
        tx = ctx.ly("titleBox", "x", 0.4)
        ty = ctx.ly("titleBox", "yFromTop", 0.1)
        tw = ctx.ly("titleBox", "width", 5.1)
        th = ctx.ly("titleBox", "height", 0.4)
        z_panel_boxes.append(_make_rect(
            alloc_id(), "diagram_title",
            left=tx, bottom=pg_h - ty - th, width=tw, height=th,
            text=ctx.title,
            fill_hex=ctx.st("titleBox", "fillColor", "#FFFFFF"),
            line_hex=ctx.st("titleBox", "lineColor", "#FFFFFF"),
            font_size=ctx.st("titleBox", "fontSize", 14),
            bold=True, horz_align=0, vert_align=0,
        ))

    # 1b. Rack elevations (when page type is "rack")
    rack_items_placed = 0
    rack_fallbacks = 0
    rack_shapes = 0
    if ctx.is_rack:
        racks = page_racks(ps, spec.pages)
        if not racks:
            print(f"WARNING:   [{ctx.name}] Rack page has no racks[]")
        else:
            parts, texts = [], []
            rack_items_placed, rack_fallbacks = _add_rack_elements(
                ctx, racks, stencils, alloc_id, parts, texts, used_masters
            )
            by_name = {el.get("Name"): el for el in parts + texts}
            for rid, names in rack_members(by_name):
                els = [by_name[n] for n in names]
                box = [el for n, el in zip(names, els) if n.endswith(("_frame", "_name", "_summary")) or n.startswith("rackLabel_")]
                grp = _group_shapes(alloc_id(), f"group_rack_{rid}", els, els, box)
                lock = ET.Element(V("Cell"), {"N": "LockAspect", "V": "1"})   # resizing must not stretch faceplates
                grp.insert(len(grp) - 1, lock)
                z_devices.append(grp)
                rack_shapes += len(names) - 1

    # 2. Precompute PoE totals per upstream switch and FHRP role lines per member
    poe_by_node = {
        n["id"]: float(n["poeW"])
        for n in ps.get("nodes") or []
        if has(n, "poeW") and float(n["poeW"] or 0) > 0
    }
    poe_totals = {}
    for c in ps.get("connectors") or []:
        if c.get("to") in poe_by_node:
            poe_totals[c["from"]] = poe_totals.get(c["from"], 0.0) + poe_by_node[c["to"]]

    fhrp_role_lines = {}
    for fg in ps.get("fhrp") or []:
        proto = str(get(fg, "protocol", "HSRP")).upper()
        for m in fg.get("members") or []:
            if get(m, "node") and get(m, "role"):
                line = f"{proto} {title_case(str(m['role']))}"
                if has(m, "priority") and ps_str(m["priority"]):
                    line += f" ({ps_str(m['priority'])})"
                fhrp_role_lines.setdefault(m["node"], []).append(line)

    # 3. Nodes + outside labels
    members = {}      # node_id -> icon, label, note, leader elements that become one group
    node_info = {}    # node_id -> {sid, cx, cy, w, h, lbl_bounds}
    fallback_count = 0
    for node in ps.get("nodes") or []:
        nid = node["id"]
        nx, ny, nw, nh = float(node["x"]), float(node["y"]), float(node["width"]), float(node["height"])
        cx, cy = nx + nw / 2.0, pg_h - ny - nh / 2.0

        node_label = ps_str(get(node, "label", ""))
        if has(node, "poeW") and float(node["poeW"] or 0) > 0:
            node_label += f"\n{ps_str(node['poeW'])}W PoE"
        if poe_totals.get(nid, 0.0) > 0:
            node_label += f"\nPoE {poe_totals[nid]:.1f}W"
        for fline in fhrp_role_lines.get(nid, []):
            node_label += f"\n{fline}"

        font_size = float(get(node, "fontSize", 9))
        side = str(get(node, "labelSide", "outer")).lower()
        if get(node, "labelInside"):
            side = "inside"
        if side == "outer":
            side = "left" if cx < pg_w / 2.0 else "right"
        inside = (side == "inside")

        raw_lc = get(node, "labelColor", "#FFFFFF" if inside else "#000000")
        font_color = None if str(raw_lc).lower() == "auto" else _hex_norm(raw_lc, "#FFFFFF" if inside else "#000000")

        label_lines = node_label.split("\n")
        hostname = label_lines[0] if label_lines else ""
        ip = ps_str(node["ip"]) if has(node, "ip") else (label_lines[1] if len(label_lines) > 1 else "")

        props = {
            "NodeID": ps_str(nid),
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
        }
        if isinstance(node.get("data"), dict):
            for dk, dv in node["data"].items():
                props[dk] = dv
        if get(node, "notes"):
            raw_n = node["notes"]
            ntxt = "\n".join(ps_str(x) for x in raw_n) if isinstance(raw_n, list) else ps_str(raw_n)
            props["Notes"] = ntxt.replace("\n", " | ")

        alt = [f"Hostname: {hostname}"]
        if ip:
            alt.append(f"IP: {ip}")
        for key, lab in (("master", "Type"), ("tier", "Tier"), ("model", "Model")):
            if get(node, key):
                alt.append(f"{lab}: {ps_str(node[key])}")
        if has(node, "poeW") and float(node["poeW"] or 0) > 0:
            alt.append(f"PoE: {ps_str(node['poeW'])}W")
        comment = ", ".join(alt)

        nsid = alloc_id()
        sname = f"node_{safe_id(nid)}"
        master_info = stencils.ensure_master(get(node, "master"))
        if master_info is not None:
            used_masters.add(master_info["target"])
            nshape = _make_node_master_shape(
                nsid, sname, master_info, cx, cy, nw, nh,
                inside=inside, text=node_label, font_size=font_size,
                font_color=font_color, props=props, comment=comment,
            )
        else:
            fallback_count += 1
            print(f"WARNING:   Master '{get(node, 'master')}' not found - using rectangle for '{nid}'")
            tier = str(get(node, "tier", "default")).lower()
            fill_h = TIER_FILL.get(tier, TIER_FILL["default"])
            nshape = _make_rect(
                nsid, sname, left=nx, bottom=pg_h - ny - nh, width=nw, height=nh,
                text=node_label if inside else "",
                fill_hex=fill_h, line_hex="#666666",
                font_size=font_size, font_color=font_color, horz_align=1, vert_align=1,
                obj_type=1,
            )
            if comment:
                _cell(nshape, "Comment", comment)
            _add_props_section(nshape, props)
        members[nid] = {"icon": nshape}

        lbl_bounds = None
        if not inside:
            lines = len(node_label.split("\n"))
            lbl_h = round(lines * font_size * 1.25 / 72.0 + 0.04, 3)
            if side in ("below", "above"):
                lbl_w = max(nw * 1.6, 1.3)
                lbl_px = cx
                lbl_py = (cy - nh / 2.0 - 0.02 - lbl_h / 2.0) if side == "below" else (cy + nh / 2.0 + 0.02 + lbl_h / 2.0)
                h_align = 1
                px_f = f"Sheet.{nsid}!PinX"
                py_f = (f"Sheet.{nsid}!PinY-Sheet.{nsid}!Height*0.5-0.02 in-Height*0.5" if side == "below"
                        else f"Sheet.{nsid}!PinY+Sheet.{nsid}!Height*0.5+0.02 in+Height*0.5")
                w_f = f"MAX(Sheet.{nsid}!Width*1.6,1.3 in)"
            else:
                left_side = (side == "left")
                lbl_w = 1.3
                lbl_px = (cx - nw / 2.0 - 0.05 - lbl_w / 2.0) if left_side else (cx + nw / 2.0 + 0.05 + lbl_w / 2.0)
                lbl_py = cy + nh / 2.0 - lbl_h / 2.0
                h_align = 2 if left_side else 0
                px_f = (f"Sheet.{nsid}!PinX-Sheet.{nsid}!Width*0.5-0.05 in-Width*0.5" if left_side
                        else f"Sheet.{nsid}!PinX+Sheet.{nsid}!Width*0.5+0.05 in+Width*0.5")
                py_f = f"Sheet.{nsid}!PinY+Sheet.{nsid}!Height*0.5-Height*0.5"
                w_f = None

            lbl_shape = _make_rect(
                alloc_id(), f"label_{safe_id(nid)}",
                left=lbl_px - lbl_w / 2.0, bottom=lbl_py - lbl_h / 2.0,
                width=lbl_w, height=lbl_h,
                text=node_label,
                fill_pattern=0, line_pattern=0, obj_type=4,
                font_size=font_size, font_color=font_color,
                horz_align=h_align, vert_align=0, margins_pt=0,
                pin_x_f=px_f, pin_y_f=py_f, width_f=w_f,
            )
            members[nid]["label"] = lbl_shape
            lbl_bounds = (lbl_px - lbl_w / 2.0, lbl_px + lbl_w / 2.0, lbl_py - lbl_h / 2.0, lbl_py + lbl_h / 2.0)

        node_info[nid] = {
            "sid": nsid, "cx": cx, "cy": cy, "w": nw, "h": nh,
            "bounds": (cx - nw / 2.0, cx + nw / 2.0, cy - nh / 2.0, cy + nh / 2.0),
            "lbl_bounds": lbl_bounds,
        }

    # 4. Connectors
    conn_idx = 1
    lbl_fs = float(ctx.st("connector", "labelFontSize", 5))
    entries = zone_entries(ps, {k: (n["cx"], n["cy"], n["w"], n["h"]) for k, n in node_info.items()})
    for c, entry in zip(ps.get("connectors") or [], entries):
        f_id, t_id = c.get("from"), c.get("to")
        if f_id not in node_info or t_id not in node_info:
            print(f"WARNING:   Connector skipped (unknown node: {f_id} -> {t_id})")
            continue
        fi, ti = node_info[f_id], node_info[t_id]
        lt = str(get(c, "linkType", "default")).lower()
        ls = LINK_STYLE.get(lt, LINK_STYLE["default"])
        color_hex = ls["color"]
        if get(c, "tloc"):
            tk = str(c["tloc"]).lower()
            color_hex = TLOC_STYLE[tk]["hex"] if tk in TLOC_STYLE else "#808080"
        if get(c, "color"):
            color_hex = c["color"]
        lpat = ls.get("pattern") or ("2" if ls.get("dash") else None)

        fside = str(get(c, "fromSide", "")).lower()
        by_est = (fi["cy"] - fi["h"] / 2.0) if fside in ("left", "right", "center") else fi["cy"]
        horiz = abs(by_est - ti["cy"]) < 0.05
        if get(c, "labelStack"):
            horiz = False
        label = build_conn_label(c, horiz)

        cprops = {
            "LinkType": lt,
            "FromNode": ps_str(f_id),
            "ToNode": ps_str(t_id),
            "APort": ps_str(c.get("aPort")) if has(c, "aPort") else "",
            "ZPort": ps_str(c.get("zPort")) if has(c, "zPort") else "",
            "AIP": ps_str(c.get("aIp")) if has(c, "aIp") else "",
            "ZIP": ps_str(c.get("zIp")) if has(c, "zIp") else "",
            "AGW": ps_str(c.get("aGw")) if has(c, "aGw") else "",
            "ZGW": ps_str(c.get("zGw")) if has(c, "zGw") else "",
            "Bandwidth": ps_str(c.get("bandwidth")) if has(c, "bandwidth") else "",
            "TLOC": ps_str(c.get("tloc")) if has(c, "tloc") else "",
            "Label": label,
        }
        ccomment = f"{lt} link: {f_id} -> {t_id}" + (f" ({label.replace(chr(10), ' | ')})" if label else "")

        z_connectors.append(_make_connector(
            alloc_id(), f"connector_{conn_idx:03d}", fi, ti,
            from_side=fside,
            diagonal=bool(get(c, "diagonal")),
            line_hex=color_hex, line_weight=ls["weight"], line_pattern=lpat,
            label=label, label_font_size=lbl_fs,
            label_pos=c["labelPos"] if has(c, "labelPos") else None,
            props=cprops, comment=ccomment, connects_list=connects_list, entry=entry,
        ))
        conn_idx += 1

    # 5. FHRP rings & captions
    for f_idx, fg in enumerate(ps.get("fhrp") or [], start=1):
        proto = str(get(fg, "protocol", "HSRP")).upper()
        known = [m for m in (fg.get("members") or []) if get(m, "node") in node_info]
        if not known:
            continue
        L = B = float("inf")
        R_ = T = float("-inf")
        for m in known:
            ni = node_info[m["node"]]
            for box in (ni["bounds"], ni["lbl_bounds"]):
                if box:
                    L, R_ = min(L, box[0]), max(R_, box[1])
                    B, T = min(B, box[2]), max(T, box[3])
        pad = float(get(fg, "padding", 0.08))
        L, R_, B, T = L - pad, R_ + pad, B - pad, T + pad
        ring_hex = get(fg, "color", "#2E75B6")
        z_overlays.append(_make_rect(
            alloc_id(), f"fhrp_ring_{f_idx}",
            left=L, bottom=B, width=R_ - L, height=T - B,
            fill_pattern=0, line_pattern=2, line_weight="1.25 pt",
            line_hex=ring_hex, rounding=0.15, obj_type=4,
        ))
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
        cap_h = round(cap_fs * 1.25 / 72.0 + 0.04, 3)
        cap_w = 2.6
        cx_r = (L + R_) / 2.0
        cap_top = (T + 0.02 + cap_h) if get(fg, "captionPos") == "top" else (B - 0.02)
        z_overlays.append(_make_rect(
            alloc_id(), f"fhrp_caption_{f_idx}",
            left=cx_r - cap_w / 2.0, bottom=cap_top - cap_h, width=cap_w, height=cap_h,
            text=caption, fill_pattern=0, line_pattern=0, obj_type=4,
            font_size=cap_fs, font_color=ring_hex, bold=True, horz_align=1, vert_align=1, margins_pt=0,
        ))

    # 6. Node notes callouts + dashed leaders
    for n in ps.get("nodes") or []:
        if not get(n, "notes") or n.get("id") not in node_info:
            continue
        ni = node_info[n["id"]]
        raw = n["notes"]
        ntext = "\n".join(ps_str(x) for x in raw) if isinstance(raw, list) else ps_str(raw)
        fs = float(get(n, "notesFontSize", 6))
        nw_box = float(get(n, "notesWidth", 1.8))
        nh_box = round(len(ntext.split("\n")) * fs * 1.25 / 72.0 + 0.08, 3)
        side = str(get(n, "notesSide", "below")).lower()
        gap = 0.2
        L, R_, B, T = ni["bounds"]
        if ni["lbl_bounds"]:
            lb = ni["lbl_bounds"]
            L, R_, B, T = min(L, lb[0]), max(R_, lb[1]), min(B, lb[2]), max(T, lb[3])
        cx_n = (L + R_) / 2.0
        if side == "above":
            left, top = cx_n - nw_box / 2.0, T + gap + nh_box
        elif side == "left":
            left, top = L - gap - nw_box, T
        elif side == "right":
            left, top = R_ + gap, T
        else:
            left, top = cx_n - nw_box / 2.0, B - gap
        off = get(n, "notesOffset")
        if isinstance(off, list) and len(off) == 2:
            left, top = left + float(off[0]), top - float(off[1])

        nsid_box = alloc_id()
        box_cx, box_cy = left + nw_box / 2.0, top - nh_box / 2.0
        members[n["id"]]["note"] = _make_rect(
            nsid_box, f"note_{safe_id(n['id'])}",
            left=left, bottom=top - nh_box, width=nw_box, height=nh_box,
            text=ntext, fill_hex="#FFF9DB", line_hex="#BF9000", line_weight="0.5 pt",
            font_size=fs, font_name="Consolas", horz_align=0, vert_align=1,
            margins_pt=(3, 3, 2, 2), obj_type=4,
        )
        # Dashed leader from note box center formula to node edge
        ldr_id = alloc_id()
        ex_l, ey_l = _edge_anchor(ni, box_cx, box_cy)
        dx_l, dy_l = ex_l - box_cx, ey_l - box_cy
        ldr = ET.Element(V("Shape"), {
            "ID": str(ldr_id),
            "NameU": f"note_{safe_id(n['id'])}_leader", "IsCustomNameU": "1",
            "Name": f"note_{safe_id(n['id'])}_leader", "IsCustomName": "1",
            "Type": "Shape", "Master": "1",
        })
        _cell(ldr, "PinX", f"{(box_cx + ex_l) / 2.0:g}", formula="Inh")
        _cell(ldr, "PinY", f"{(box_cy + ey_l) / 2.0:g}", formula="Inh")
        _cell(ldr, "Width", f"{dx_l:g}", formula="GUARD(EndX-BeginX)")
        _cell(ldr, "Height", f"{dy_l:g}", formula="GUARD(EndY-BeginY)")
        _cell(ldr, "BeginX", f"{box_cx:g}", formula=f"Sheet.{nsid_box}!PinX")
        _cell(ldr, "BeginY", f"{box_cy:g}", formula=f"Sheet.{nsid_box}!PinY")
        _cell(ldr, "EndX", f"{ex_l:g}", formula="_WALKGLUE(EndTrigger,BegTrigger,WalkPreference)")
        _cell(ldr, "EndY", f"{ey_l:g}", formula="_WALKGLUE(EndTrigger,BegTrigger,WalkPreference)")
        _cell(ldr, "EndTrigger", "2", formula=f"_XFTRIGGER(Sheet.{ni['sid']}!EventXFMod)")
        connects_list.append({
            "FromSheet": str(ldr_id), "FromCell": "BeginX", "FromPart": "9",
            "ToSheet": str(nsid_box), "ToCell": "PinX", "ToPart": "3",
        })
        connects_list.append({
            "FromSheet": str(ldr_id), "FromCell": "EndX", "FromPart": "12",
            "ToSheet": str(ni["sid"]), "ToCell": "PinY", "ToPart": "3",
        })
        _cell(ldr, "ShapeRouteStyle", "2")
        _cell(ldr, "LineColor", "#bf9000", formula=_themeguard_formula("#BF9000"))
        _cell(ldr, "LineWeight", _pt_to_in("0.5 pt"), unit="PT")
        _cell(ldr, "LinePattern", "2")
        _add_conn_geometry(ldr, dx_l, dy_l, diagonal=True)
        members[n["id"]]["leader"] = ldr

    devices = {nid: _group_device(alloc_id(), safe_id(nid), **m) if len(m) > 1 else m["icon"]
               for nid, m in members.items()}
    for name, ids in device_rows(ps):   # diagram.groupRows
        row = [devices.pop(i) for i in ids]
        devices[name] = _group_shapes(alloc_id(), name, row, row, row)
    top_devices = len(devices)
    z_devices.extend(devices.values())

    # 7. Text boxes (including tier bands and VLAN/SSID tables)
    for tb in ps.get("textBoxes") or []:
        tx, ty, tw, th = float(tb["x"]), float(tb["y"]), float(tb["width"]), float(tb["height"])
        tname = "textbox_" + re.sub(r"[^A-Za-z0-9]", "_", str(tb.get("id", "")))
        if get(tb, "generateFrom") == "vlans-ssids":
            content = build_vlan_ssid_content(ps)
        else:
            content = get(tb, "content", "") or ""
        h_al = {"center": 1, "right": 2}.get(str(get(tb, "align", "left")).lower(), 0)
        v_al = {"middle": 1, "bottom": 2}.get(str(get(tb, "verticalAlign", "top")).lower(), 0)
        sh = _make_rect(
            alloc_id(), tname,
            left=tx, bottom=pg_h - ty - th, width=tw, height=th,
            text=content,
            fill_hex=get(tb, "bgColor", "#F7F7F7"), line_hex="#CCCCCC",
            font_size=float(get(tb, "fontSize", 8)),
            font_name=get(tb, "fontName"),
            bold=bool(get(tb, "bold")),
            horz_align=h_al, vert_align=v_al,
        )
        if tname.startswith("textbox_tier_"):
            z_tier_bands.append(sh)
        else:
            z_panel_boxes.append(sh)

    # 8. Branch / site info box
    info = ps["branchInfo"] if has(ps, "branchInfo") else spec.site
    if info and ctx.shown("infoBox"):
        iw = ctx.ly("infoBox", "width", 2.70)
        ih = ctx.ly("infoBox", "height", 1.40)
        xr = ctx.ly("infoBox", "xFromRight", 0.15)
        yt = ctx.ly("infoBox", "yFromTop", 0.25)
        z_panel_boxes.append(_make_rect(
            alloc_id(), "branch_info",
            left=pg_w - iw - xr, bottom=pg_h - yt - ih, width=iw, height=ih,
            text="\n".join(f"{title_case(k)}: {v}" for k, v in info.items()),
            fill_hex=ctx.st("infoBox", "fillColor", "#EBF3FB"),
            line_hex=ctx.st("infoBox", "lineColor", "#7BAFD4"),
            font_size=float(ctx.st("infoBox", "fontSize", 6)),
            horz_align=0, vert_align=0,
        ))

    # 9. Legend
    if ctx.shown("legend"):
        rows = legend_rows(ps)
        xr = ctx.ly("legend", "xFromRight", 0.15)
        y_top = float(dg["legendYTop"]) if has(dg, "legendYTop") else ctx.ly("legend", "yFromTop", 4.40)
        lw = ctx.ly("legend", "width", 2.70)
        lh = ctx.ly("legend", "height", 1.20)
        pad = 0.08
        row_h = ctx.ly("legend", "rowHeight", 0.115)
        need = pad + 0.12 + 0.06 + len(rows) * row_h + pad
        if lh < need:
            lh = round(need, 3)
        if ctx.shown("footer"):
            max_top = pg_h - ctx.ly("footer", "bottomMargin", 0.20) - ctx.ly("footer", "height", 1.10) - lh - 0.05
            if y_top > max_top:
                y_top = max_top
        lx = pg_w - lw - xr
        sw_w = ctx.ly("legend", "swatchWidth", 0.22)
        bg = ctx.st("legend", "bgColor", "#FAFAFA")
        border = ctx.st("legend", "borderColor", "#AAAAAA")
        lfs = float(ctx.st("legend", "fontSize", 6))

        z_panel_boxes.append(_make_rect(
            alloc_id(), "legend_bg",
            left=lx, bottom=pg_h - y_top - lh, width=lw, height=lh,
            fill_hex=bg, line_hex=border,
        ))
        z_overlays.append(_make_rect(
            alloc_id(), "legend_header",
            left=lx + pad, bottom=pg_h - y_top - pad - 0.12, width=lw - 2 * pad, height=0.12,
            text="CONNECTION LEGEND", fill_hex=bg, line_hex=bg,
            font_size=lfs, bold=True, horz_align=0, vert_align=0, margins_pt=0,
        ))
        for i, r in enumerate(rows):
            row_top = y_top + pad + 0.12 + 0.06 + i * row_h
            line_y = pg_h - row_top - row_h / 2.0
            lpat = r["pattern"] or ("2" if r["dash"] else None)
            z_overlays.append(_make_line(
                alloc_id(), f"legend_line_{i}",
                lx + pad, line_y, lx + pad + sw_w, line_y,
                line_hex=r["color"], line_weight=r["weight"], line_pattern=lpat,
            ))
            z_overlays.append(_make_rect(
                alloc_id(), f"legend_lbl_{i}",
                left=lx + pad + sw_w + 0.06, bottom=pg_h - row_top - row_h,
                width=lw - 2 * pad - sw_w - 0.06, height=row_h,
                text=r["name"], fill_hex=bg, line_hex=bg,
                font_size=lfs, horz_align=0, vert_align=1, margins_pt=0,
            ))

    # 10. Footer
    if ctx.shown("footer"):
        fh = ctx.ly("footer", "height", 1.10)
        bot = ctx.ly("footer", "bottomMargin", 0.20)
        side = ctx.ly("footer", "sideMargin", 0.15)
        left, right = side, pg_w - side
        mid = left + (right - left) * ctx.ly("footer", "splitRatio", 0.50)
        bg = ctx.st("footer", "bgColor", "#F2F2F2")
        rt = ctx.st("footer", "rightFillColor", "#EBF3FB")
        ffs = float(ctx.st("footer", "fontSize", 6))

        z_panel_boxes.append(_make_rect(
            alloc_id(), "footer_bg",
            left=left, bottom=bot, width=right - left, height=fh,
            fill_hex=bg, line_hex="#AAAAAA",
        ))
        elapsed = round((datetime.now() - started_dt).total_seconds(), 2)
        shown_path = public_path(output_path, public_user) if public_user else output_path
        doc_txt = (
            f"Document: {ctx.title}\n"
            f"File: {os.path.basename(output_path)}\n"
            f"Path: {shown_path}\n"
            f"Created: {datetime.now():%Y-%m-%d %H:%M:%S}  |  Draw time: {elapsed}s (OOXML)"
        )
        z_overlays.append(_make_rect(
            alloc_id(), "footer_doc",
            left=left + 0.08, bottom=bot + 0.06, width=(mid - 0.05) - (left + 0.08), height=fh - 0.12,
            text=doc_txt, fill_hex=bg, line_hex=bg, font_size=ffs, horz_align=0, vert_align=0,
        ))
        if spec.project:
            ptxt = "\n".join(["PROJECT"] + [f"{camel_to_label(k)}: {v}" for k, v in spec.project.items()])
            z_overlays.append(_make_rect(
                alloc_id(), "footer_project",
                left=mid + 0.05, bottom=bot + 0.06, width=(right - 0.08) - (mid + 0.05), height=fh - 0.12,
                text=ptxt, fill_hex=rt, line_hex=bg, font_size=ffs, horz_align=0, vert_align=0,
            ))

    # Assemble PageContents XML in strict Z-order
    ET.register_namespace("", VNS)
    ET.register_namespace("r", RNS)
    page_root = ET.Element(V("PageContents"), {"xml:space": "preserve"})
    shapes_el = ET.SubElement(page_root, V("Shapes"))
    z_connectors = _order_connectors(z_connectors, float(ctx.st("connector", "labelFontSize", 5)), ctx.name)
    for bucket in (z_tier_bands, z_panel_boxes, z_connectors, z_devices, z_overlays):
        for sh in bucket:
            shapes_el.append(sh)
    if connects_list:
        conns_el = ET.SubElement(page_root, V("Connects"))
        for c_attr in connects_list:
            ET.SubElement(conns_el, V("Connect"), c_attr)
    # Serialize before "" is re-registered to PNS below; otherwise every element
    # gets an ns0: prefix, which Visio accepts but draw.io imports as an empty page.
    page_bytes = _xml_bytes(page_root)

    # Page relationships (every master referenced on this page)
    ET.register_namespace("", PNS)
    prels = ET.Element(f"{{{PNS}}}Relationships")
    for idx, mtgt in enumerate(sorted(used_masters), start=1):
        ET.SubElement(prels, f"{{{PNS}}}Relationship", {
            "Id": f"rId{idx}",
            "Type": REL_TYPE_MASTER,
            "Target": f"../masters/{mtgt}",
        })

    stats = {
        "page": ctx.name,
        "is_rack": ctx.is_rack,
        "nodes": len(node_info),
        "connectors": conn_idx - 1,
        "rack_items": rack_items_placed,
        "shapes": len(shapes_el) - top_devices + rack_shapes + sum(len(m) for m in members.values()),   # groups count as their members
        "fallbacks": fallback_count + rack_fallbacks,
    }
    return page_bytes, _xml_bytes(prels, standalone=True), stats


def _make_page_element(page_idx: int, ctx: PageContext):
    pg = ET.Element(V("Page"), {
        "ID": str(page_idx),
        "NameU": ctx.name, "IsCustomNameU": "1",
        "Name": ctx.name, "IsCustomName": "1",
        "ViewScale": "-1",
        "ViewCenterX": f"{ctx.width / 2.0:g}",
        "ViewCenterY": f"{ctx.height / 2.0:g}",
    })
    psheet = ET.SubElement(pg, V("PageSheet"), {"LineStyle": "0", "FillStyle": "0", "TextStyle": "0"})
    _cell(psheet, "PageWidth", f"{ctx.width:g}")
    _cell(psheet, "PageHeight", f"{ctx.height:g}")
    _cell(psheet, "PageScale", "1", unit="IN_F")
    _cell(psheet, "DrawingScale", "1", unit="IN_F")
    _cell(psheet, "DrawingSizeType", "0")
    _cell(psheet, "DrawingScaleType", "0")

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
    _cell(psheet, "PaperKind", str(paper))
    _cell(psheet, "PrintPageOrientation", str(orient))
    _cell(psheet, "PagesX", str(fit_x))
    _cell(psheet, "PagesY", str(fit_y))
    if fit_x > 0 or fit_y > 0:
        _cell(psheet, "OnPage", "1")

    # Standard Connector layer (IX=0) referenced by Dynamic connector shapes
    lsec = ET.SubElement(psheet, V("Section"), {"N": "Layer"})
    lrow = ET.SubElement(lsec, V("Row"), {"IX": "0"})
    for cname, cval in (("Name", "Connector"), ("Color", "255"), ("Status", "0"),
                        ("Visible", "1"), ("Print", "1"), ("Active", "0"),
                        ("Lock", "0"), ("Snap", "1"), ("Glue", "1"),
                        ("NameUniv", "Connector"), ("ColorTrans", "0")):
        _cell(lrow, cname, cval)

    ET.SubElement(pg, V("Rel"), {R("id"): f"rId{page_idx + 1}"})
    return pg


# ---------------------------------------------------------------------------
# Document Assembly
# ---------------------------------------------------------------------------

def build_ooxml_diagram(spec_path: str, output_path: str, *,
                        public_user: str = None, add_timestamp: bool = True) -> dict:
    t0 = time.perf_counter()
    started_dt = datetime.now()
    spec = Spec(spec_path)
    import_all(spec)   # Rack CSV import (pure Python, before building pages)

    if add_timestamp:
        out_vsdx, _ = output_paths(output_path, None, spec)
    else:
        os.makedirs(os.path.dirname(os.path.abspath(output_path)), exist_ok=True)
        out_vsdx = os.path.abspath(output_path)

    stencil_paths = [builtin_stencil_path()] + resolve_stencils(spec.stencils)
    stencils = StencilLibrary(stencil_paths)

    try:
        built_pages = []
        for ps in spec.pages:
            if get(ps, "skip"):
                print(f"  Skipping page: {get(get(ps, 'diagram', {}), 'pageName', '(unnamed)')}")
                continue
            ctx = PageContext(ps)
            pxml, prels, pstats = _build_page_ooxml(ctx, spec, stencils, out_vsdx, started_dt, public_user)
            built_pages.append((ctx, pxml, prels, pstats))

        if not built_pages:
            raise ValueError("No active pages built from spec.")

        with zipfile.ZipFile(BASE_BLANK_PATH, "r") as zbase:
            base_files = {name: zbase.read(name) for name in zbase.namelist()}

        # Assemble masters.xml + masters.xml.rels (ID=1 Dynamic connector + extracted Cisco masters)
        ET.register_namespace("", VNS)
        ET.register_namespace("r", RNS)
        mroot = ET.fromstring(base_files["visio/masters/masters.xml"])
        ET.register_namespace("", PNS)
        mrels = ET.fromstring(base_files["visio/masters/_rels/masters.xml.rels"])

        for mid, m_el, mtgt, _body, _mrel in stencils.master_entries:
            mroot.append(m_el)
            ET.SubElement(mrels, f"{{{PNS}}}Relationship", {
                "Id": f"rId{mid}",
                "Type": REL_TYPE_MASTER,
                "Target": mtgt,
            })

        # Assemble pages.xml + pages.xml.rels
        ET.register_namespace("", VNS)
        ET.register_namespace("r", RNS)
        proot = ET.Element(V("Pages"), {"xml:space": "preserve"})
        ET.register_namespace("", PNS)
        prels_root = ET.Element(f"{{{PNS}}}Relationships")
        for idx, (ctx, _pxml, _prels, _pstats) in enumerate(built_pages):
            proot.append(_make_page_element(idx, ctx))
            ET.SubElement(prels_root, f"{{{PNS}}}Relationship", {
                "Id": f"rId{idx + 1}",
                "Type": REL_TYPE_PAGE,
                "Target": f"page{idx + 1}.xml",
            })

        # Update [Content_Types].xml
        ET.register_namespace("", CTNS)
        ct_root = ET.fromstring(base_files["[Content_Types].xml"])
        existing_exts = {d.attrib.get("Extension", "").lower() for d in ct_root.findall(f"{{{CTNS}}}Default")}
        ext_mimes = {"emf": "image/x-emf", "wmf": "image/x-wmf", "png": "image/png", "jpg": "image/jpeg", "jpeg": "image/jpeg"}
        for ext in stencils.media_exts:
            if ext not in existing_exts:
                ET.SubElement(ct_root, f"{{{CTNS}}}Default", {
                    "Extension": ext,
                    "ContentType": ext_mimes.get(ext, "application/octet-stream"),
                })
        existing_parts = {o.attrib.get("PartName") for o in ct_root.findall(f"{{{CTNS}}}Override")}
        for _mid, _m_el, mtgt, _body, _mrel in stencils.master_entries:
            pn = f"/visio/masters/{mtgt}"
            if pn not in existing_parts:
                ET.SubElement(ct_root, f"{{{CTNS}}}Override", {
                    "PartName": pn,
                    "ContentType": "application/vnd.ms-visio.master+xml",
                })
        for idx in range(1, len(built_pages) + 1):
            pn = f"/visio/pages/page{idx}.xml"
            if pn not in existing_parts:
                ET.SubElement(ct_root, f"{{{CTNS}}}Override", {
                    "PartName": pn,
                    "ContentType": "application/vnd.ms-visio.page+xml",
                })

        # Update docProps/app.xml with real page names
        page_names_xml = "".join(f"<vt:lpstr>{ctx.name}</vt:lpstr>" for ctx, _, _, _ in built_pages)
        app_xml = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            '<Properties xmlns="http://schemas.openxmlformats.org/officeDocument/2006/extended-properties" '
            'xmlns:vt="http://schemas.openxmlformats.org/officeDocument/2006/docPropsVTypes">'
            '<Application>Microsoft Visio</Application>'
            f'<HeadingPairs><vt:vector size="2" baseType="variant">'
            f'<vt:variant><vt:lpstr>Pages</vt:lpstr></vt:variant>'
            f'<vt:variant><vt:i4>{len(built_pages)}</vt:i4></vt:variant>'
            f'</vt:vector></HeadingPairs>'
            f'<TitlesOfParts><vt:vector size="{len(built_pages)}" baseType="lpstr">{page_names_xml}</vt:vector></TitlesOfParts>'
            '</Properties>'
        ).encode("utf-8")

        skip_base = {
            "[Content_Types].xml", "docProps/app.xml",
            "visio/masters/masters.xml", "visio/masters/_rels/masters.xml.rels",
            "visio/pages/pages.xml", "visio/pages/_rels/pages.xml.rels",
            "visio/pages/page1.xml", "visio/pages/_rels/page1.xml.rels",
        }

        ET.register_namespace("", VNS)
        ET.register_namespace("r", RNS)
        masters_xml_bytes = _xml_bytes(mroot)
        pages_xml_bytes = _xml_bytes(proot)
        ET.register_namespace("", PNS)
        masters_rels_bytes = _xml_bytes(mrels, standalone=True)
        pages_rels_bytes = _xml_bytes(prels_root, standalone=True)
        ET.register_namespace("", CTNS)
        ct_bytes = _xml_bytes(ct_root, standalone=True)

        with zipfile.ZipFile(out_vsdx, "w", zipfile.ZIP_DEFLATED) as zout:
            for name, raw in base_files.items():
                if name not in skip_base:
                    zout.writestr(name, raw)
            zout.writestr("[Content_Types].xml", ct_bytes)
            zout.writestr("docProps/app.xml", app_xml)
            zout.writestr("visio/masters/masters.xml", masters_xml_bytes)
            zout.writestr("visio/masters/_rels/masters.xml.rels", masters_rels_bytes)
            for _mid, _m_el, mtgt, body, mrel in stencils.master_entries:
                zout.writestr(f"visio/masters/{mtgt}", body)
                if mrel is not None:
                    zout.writestr(f"visio/masters/_rels/{mtgt}.rels", mrel)
            for mpath, mbytes in stencils.media_files.items():
                zout.writestr(mpath, mbytes)
            zout.writestr("visio/pages/pages.xml", pages_xml_bytes)
            zout.writestr("visio/pages/_rels/pages.xml.rels", pages_rels_bytes)
            for idx, (_ctx, pxml, prels, _pstats) in enumerate(built_pages, start=1):
                zout.writestr(f"visio/pages/page{idx}.xml", pxml)
                zout.writestr(f"visio/pages/_rels/page{idx}.xml.rels", prels)

        return {
            "output": out_vsdx,
            "elapsed_s": round(time.perf_counter() - t0, 3),
            "masters_extracted": len(stencils.master_entries),
            "pages": [pstats for _, _, _, pstats in built_pages],
        }
    finally:
        stencils.close()


def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="cisco_visio.build_ooxml",
        description="Build Cisco Visio diagrams (.vsdx) from scratch in pure OOXML (non-COM) using the exact same JSON specs and layouts.",
    )
    p.add_argument("--spec", "-SpecPath", dest="spec", required=True, help="JSON spec file")
    p.add_argument("--output", "-OutputPath", dest="output", required=True, help="Output .vsdx path")
    p.add_argument("--no-timestamp", action="store_true", help="Write exact --output filename without timestamp")
    p.add_argument("--public-paths", "-PublicPaths", dest="public_paths", action="store_true",
                   help="Mask footer path as C:\\Users\\<public-user>\\...")
    p.add_argument("--public-user", "-PublicUser", dest="public_user", default="johnsmith")
    p.add_argument("--no-validate", "-NoValidate", dest="no_validate", action="store_true",
                   help="Skip post-render OOXML defect validation")
    p.add_argument("--strict-validate", "-StrictValidate", dest="strict_validate", action="store_true",
                   help="Exit non-zero if validation finds any error or warning")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    if not os.path.exists(args.spec):
        sys.exit(f"Spec file not found: {args.spec}")
    res = build_ooxml_diagram(
        args.spec, args.output,
        public_user=args.public_user if args.public_paths else None,
        add_timestamp=not args.no_timestamp,
    )
    print(f"\nBuilt in {res['elapsed_s']}s (non-COM OOXML) | {res['masters_extracted']} stencil master(s) extracted")
    for p in res["pages"]:
        if p.get("is_rack"):
            print(f"  [{p['page']}] {p['rack_items']} rack items, {p['shapes']} shapes"
                  + (f" ({p['fallbacks']} fallback)" if p["fallbacks"] else ""))
        else:
            print(f"  [{p['page']}] {p['nodes']} nodes, {p['connectors']} connectors, {p['shapes']} shapes"
                  + (f" ({p['fallbacks']} fallback)" if p["fallbacks"] else ""))
    print(f"Output : {res['output']}")
    if not args.no_validate:
        report = validate_vsdx(res["output"])
        print_report(report)
        if args.strict_validate and not report["summary"]["ok"]:
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
