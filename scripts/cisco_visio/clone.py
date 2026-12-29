"""Fast non-COM Visio (.vsdx) tab cloner & object updater powered by python-vsdx.

Workflow:
  1. Build clean archetype template tab(s) once with Visio COM (CiscoVisioDiagram.ps1 or cisco_visio).
  2. Duplicate template tabs and update text, connectors, VLAN/SSID tables, info boxes,
     footers, and Visio Shape Data (Prop.*) in pure OOXML — no Visio launch required.

Supports JSON manifests (--spec), CSV inventories (--csv), or both together:

    python -m cisco_visio.clone --template template.vsdx --spec sites.json --output out\\sites.vsdx
    python -m cisco_visio.clone --template template.vsdx --csv sites.csv --output out\\sites.vsdx
    python -m cisco_visio.clone --template template.vsdx --spec sites.json --csv assets.csv --output out\\sites.vsdx
"""
import argparse
import csv
import json
import os
import re
import sys
import time
from datetime import datetime
from xml.etree import ElementTree as ET

import vsdx

from .connectors import build_conn_label
from .nodes import ps_str, safe_id
from .pages import build_vlan_ssid_content, public_path
from .spec import camel_to_label, get, has, title_case
from .validate import print_report, validate_vsdx

VNS = "http://schemas.microsoft.com/office/visio/2012/main"
V_TEXT = f"{{{VNS}}}Text"
V_CELL = f"{{{VNS}}}Cell"
V_SECTION = f"{{{VNS}}}Section"
V_ROW = f"{{{VNS}}}Row"
V_CP = f"{{{VNS}}}cp"
V_PP = f"{{{VNS}}}pp"
V_TP = f"{{{VNS}}}tp"


def _norm(s: str) -> str:
    return re.sub(r"[^A-Za-z0-9]", "", str(s or "")).lower()


def _prop_row_name(key: str) -> str:
    """Visio Prop row names cannot contain spaces."""
    return re.sub(r"\s+", "", str(key))


def _walk_shapes(shapes):
    """Yield every Shape recursively, including shapes inside class groups (group_Devices etc.)."""
    for s in shapes:
        yield s
        if s.child_shapes:
            yield from _walk_shapes(s.child_shapes)


def _index_page_shapes(page):
    """Build fast lookup tables for a cloned page: by Name/NameU, and connectors by (from, to)."""
    by_name = {}
    by_name_lower = {}
    conns_by_pair = {}
    all_shapes = list(_walk_shapes(page.child_shapes))
    for s in all_shapes:
        name = s.xml.attrib.get("Name") or s.xml.attrib.get("NameU") or ""
        name_u = s.xml.attrib.get("NameU") or ""
        if name:
            by_name.setdefault(name, s)
            by_name_lower.setdefault(name.lower(), s)
        if name_u and name_u != name:
            by_name.setdefault(name_u, s)
            by_name_lower.setdefault(name_u.lower(), s)
        props = s.data_properties
        if "FromNode" in props and "ToNode" in props:
            pair = (str(props["FromNode"].value or "").strip().lower(),
                    str(props["ToNode"].value or "").strip().lower())
            conns_by_pair.setdefault(pair, []).append(s)
    return all_shapes, by_name, by_name_lower, conns_by_pair


def _find_shape(by_name, by_name_lower, key: str):
    if not key:
        return None
    if key in by_name:
        return by_name[key]
    return by_name_lower.get(key.lower())


def _set_shape_text(shape, new_text: str):
    """Update a shape's <Text> while preserving leading Visio <cp>/<pp>/<tp> formatting runs."""
    text_str = str(new_text)
    if text_str and not text_str.endswith("\n"):
        text_str += "\n"
    txt_el = shape.xml.find(V_TEXT)
    if txt_el is None:
        txt_el = ET.SubElement(shape.xml, V_TEXT)
        txt_el.text = text_str
        return

    # Keep the leading formatting markers (cp/pp/tp) that precede the first text content
    markers = []
    for child in list(txt_el):
        if child.tag in (V_CP, V_PP, V_TP) and not markers_done(txt_el, child):
            markers.append(child)
        else:
            txt_el.remove(child)
    if markers:
        txt_el.text = None
        for m in markers[:-1]:
            m.tail = None
        markers[-1].tail = text_str
    else:
        txt_el.text = text_str


def markers_done(txt_el, child):
    """True if real text appeared before this child marker inside <Text>."""
    if txt_el.text and txt_el.text.strip():
        return True
    for prev in txt_el:
        if prev is child:
            return False
        if prev.tail and prev.tail.strip():
            return True
    return False


def _get_cell(shape, cell_name: str):
    for c in shape.xml.findall(V_CELL):
        if c.attrib.get("N") == cell_name:
            return c
    return None


def _set_cell(shape, cell_name: str, value: str, formula: str = None, unit: str = None):
    c = _get_cell(shape, cell_name)
    if c is None:
        c = ET.SubElement(shape.xml, V_CELL, {"N": cell_name})
    c.attrib["V"] = str(value)
    if formula is not None:
        c.attrib["F"] = str(formula)
    elif "F" in c.attrib:
        del c.attrib["F"]
    if unit is not None:
        c.attrib["U"] = unit


def _get_char_size_pt(shape, default_pt: float = 9.0) -> float:
    for sec in shape.xml.findall(V_SECTION):
        if sec.attrib.get("N") == "Character":
            for row in sec.findall(V_ROW):
                for cell in row.findall(V_CELL):
                    if cell.attrib.get("N") == "Size":
                        try:
                            # Visio stores Char.Size in inches internally (1 in = 72 pt)
                            val = float(cell.attrib.get("V", "0"))
                            if val > 0:
                                return val * 72.0
                        except ValueError:
                            pass
    return default_pt


def _resize_label_height(label_shape, new_text: str):
    """Adjust an outside label_<id> box's Height if line count changed, matching nodes.py."""
    lines = max(1, len(str(new_text).rstrip("\n").split("\n")))
    pt = _get_char_size_pt(label_shape, 9.0)
    new_h = round(lines * pt * 1.25 / 72.0 + 0.04, 3)
    h_cell = _get_cell(label_shape, "Height")
    if h_cell is not None:
        try:
            old_h = float(h_cell.attrib.get("V", "0"))
            if abs(old_h - new_h) < 0.005:
                return
        except ValueError:
            pass
    _set_cell(label_shape, "Height", f"{new_h:g}", unit="IN")


def _set_shape_props(shape, fields: dict):
    """Update existing Shape Data (Prop.*) rows by Label or normalized Row name, or append new ones."""
    if not fields:
        return
    prop_sec = None
    for sec in shape.xml.findall(V_SECTION):
        if sec.attrib.get("N") == "Property":
            prop_sec = sec
            break
    if prop_sec is None:
        prop_sec = ET.SubElement(shape.xml, V_SECTION, {"N": "Property"})

    existing_by_norm = {}
    for row in prop_sec.findall(V_ROW):
        rn = row.attrib.get("N", "")
        if rn:
            existing_by_norm[_norm(rn)] = row
        for c in row.findall(V_CELL):
            if c.attrib.get("N") == "Label" and c.attrib.get("V"):
                existing_by_norm[_norm(c.attrib["V"])] = row

    for key, val in fields.items():
        if val is None:
            continue
        val_str = ps_str(val)
        k_norm = _norm(key)
        row = existing_by_norm.get(k_norm)
        if row is None:
            rn = _prop_row_name(key)
            row = ET.SubElement(prop_sec, V_ROW, {"N": rn})
            ET.SubElement(row, V_CELL, {"N": "Value", "V": val_str, "U": "STR"})
            ET.SubElement(row, V_CELL, {"N": "Label", "V": str(key)})
            existing_by_norm[k_norm] = row
        else:
            v_cell = None
            for c in row.findall(V_CELL):
                if c.attrib.get("N") == "Value":
                    v_cell = c
                    break
            if v_cell is None:
                v_cell = ET.SubElement(row, V_CELL, {"N": "Value", "U": "STR"})
            v_cell.attrib["V"] = val_str
            # Clear stale cached formula so Visio renders the updated string value directly
            if "F" in v_cell.attrib:
                del v_cell.attrib["F"]


def _get_prop_value(shape, prop_key: str) -> str:
    k_norm = _norm(prop_key)
    for k, dp in shape.data_properties.items():
        if _norm(k) == k_norm or _norm(dp.name) == k_norm:
            return str(dp.value or "")
    return ""


def _update_node_comment(node_shape, hostname: str, ip: str, model: str = None, poe_w=None):
    parts = [f"Hostname: {hostname}"]
    if ip:
        parts.append(f"IP: {ip}")
    master = _get_prop_value(node_shape, "Master")
    tier = _get_prop_value(node_shape, "Tier")
    mdl = model or _get_prop_value(node_shape, "Model")
    if master:
        parts.append(f"Type: {master}")
    if tier:
        parts.append(f"Tier: {tier}")
    if mdl:
        parts.append(f"Model: {mdl}")
    if poe_w not in (None, "", 0, "0"):
        parts.append(f"PoE: {ps_str(poe_w)}W")
    _set_cell(node_shape, "Comment", ", ".join(parts))


def _apply_replace(all_shapes, replacements: dict):
    """Apply string replacements across shape text, Shape Data values, and comments on a page."""
    if not replacements:
        return
    pairs = [(str(k), str(v)) for k, v in replacements.items() if k]
    if not pairs:
        return
    for s in all_shapes:
        cur_text = s.text or ""
        if cur_text:
            updated = cur_text
            for old, new in pairs:
                if old in updated:
                    updated = updated.replace(old, new)
            if updated != cur_text:
                _set_shape_text(s, updated.rstrip("\n"))
        for sec in s.xml.findall(V_SECTION):
            if sec.attrib.get("N") == "Property":
                for row in sec.findall(V_ROW):
                    for c in row.findall(V_CELL):
                        if c.attrib.get("N") == "Value" and c.attrib.get("V"):
                            v = c.attrib["V"]
                            nv = v
                            for old, new in pairs:
                                if old in nv:
                                    nv = nv.replace(old, new)
                            if nv != v:
                                c.attrib["V"] = nv
                                c.attrib.pop("F", None)
        cm = _get_cell(s, "Comment")
        if cm is not None and cm.attrib.get("V"):
            v = cm.attrib["V"]
            nv = v
            for old, new in pairs:
                if old in nv:
                    nv = nv.replace(old, new)
            if nv != v:
                cm.attrib["V"] = nv
                cm.attrib.pop("F", None)


def _apply_node_update(by_name, by_name_lower, node_id: str, spec: dict, warnings: list):
    sid = safe_id(node_id)
    node_shape = _find_shape(by_name, by_name_lower, f"node_{sid}")
    label_shape = _find_shape(by_name, by_name_lower, f"label_{sid}")
    if node_shape is None and label_shape is None:
        warnings.append(f"Node '{node_id}' (node_{sid}) not found on template page")
        return False

    label = spec.get("label")
    hostname = spec.get("hostname")
    ip = spec.get("ip")
    poe_w = spec.get("poeW")

    if label is None and (hostname or ip):
        lines = [x for x in (hostname, ip) if x]
        label = "\n".join(lines)

    if label is not None:
        full_label = str(label)
        if poe_w not in (None, "", 0, "0"):
            try:
                if float(poe_w) > 0 and "PoE" not in full_label:
                    full_label += f"\n{ps_str(poe_w)}W PoE"
            except ValueError:
                pass
        if label_shape is not None:
            _set_shape_text(label_shape, full_label)
            _resize_label_height(label_shape, full_label)
        elif node_shape is not None:
            _set_shape_text(node_shape, full_label)
        lines = full_label.split("\n")
        if not hostname and lines:
            hostname = lines[0]
        if ip is None and len(lines) > 1:
            ip = lines[1]

    if node_shape is not None:
        props = {}
        if hostname:
            props["Hostname"] = hostname
        if ip is not None:
            props["IPAddress"] = ip
        if get(spec, "model"):
            props["Model"] = spec["model"]
        if get(spec, "tier"):
            props["Tier"] = spec["tier"]
        if poe_w not in (None, ""):
            props["PoeW"] = f"{ps_str(poe_w)}W"
        if isinstance(spec.get("data"), dict):
            props.update(spec["data"])
        _set_shape_props(node_shape, props)
        if hostname or ip or get(spec, "model"):
            _update_node_comment(
                node_shape,
                hostname or _get_prop_value(node_shape, "Hostname"),
                ip if ip is not None else _get_prop_value(node_shape, "IPAddress"),
                model=get(spec, "model"),
                poe_w=poe_w,
            )
    return True


def _is_connector_horizontal(conn_shape) -> bool:
    by = _get_cell(conn_shape, "BeginY")
    ey = _get_cell(conn_shape, "EndY")
    if by is not None and ey is not None:
        try:
            return abs(float(by.attrib.get("V", "0")) - float(ey.attrib.get("V", "0"))) < 0.05
        except ValueError:
            pass
    return False


def _apply_connector_update(by_name, by_name_lower, conns_by_pair, conn_spec: dict, warnings: list):
    target = None
    shape_name = get(conn_spec, "shape") or get(conn_spec, "name") or get(conn_spec, "id")
    if shape_name:
        target = _find_shape(by_name, by_name_lower, shape_name)
    if target is None and get(conn_spec, "from") and get(conn_spec, "to"):
        pair = (str(conn_spec["from"]).strip().lower(), str(conn_spec["to"]).strip().lower())
        matches = conns_by_pair.get(pair) or conns_by_pair.get((pair[1], pair[0])) or []
        idx = int(get(conn_spec, "index", 0) or 0)
        if 0 <= idx < len(matches):
            target = matches[idx]
    if target is None:
        desc = shape_name or f"{conn_spec.get('from')}->{conn_spec.get('to')}"
        warnings.append(f"Connector '{desc}' not found on template page")
        return False

    # Merge existing Shape Data with overrides so partial updates preserve untouched fields
    merged = {
        "linkType": get(conn_spec, "linkType") or _get_prop_value(target, "LinkType") or "default",
        "aPort": conn_spec["aPort"] if "aPort" in conn_spec else _get_prop_value(target, "APort"),
        "zPort": conn_spec["zPort"] if "zPort" in conn_spec else _get_prop_value(target, "ZPort"),
        "aIp": conn_spec["aIp"] if "aIp" in conn_spec else _get_prop_value(target, "AIP"),
        "zIp": conn_spec["zIp"] if "zIp" in conn_spec else _get_prop_value(target, "ZIP"),
        "bandwidth": conn_spec["bandwidth"] if "bandwidth" in conn_spec else _get_prop_value(target, "Bandwidth"),
        "label": conn_spec.get("label"),
    }
    if conn_spec.get("text") is not None:
        new_label = str(conn_spec["text"])
    else:
        horiz = _is_connector_horizontal(target) and not bool(conn_spec.get("labelStack"))
        new_label = build_conn_label(merged, horizontal=horiz)

    if new_label:
        _set_shape_text(target, new_label)

    props = {
        "LinkType": merged["linkType"],
        "APort": merged["aPort"],
        "ZPort": merged["zPort"],
        "AIP": merged["aIp"],
        "ZIP": merged["zIp"],
        "Bandwidth": merged["bandwidth"],
        "Label": new_label,
    }
    if isinstance(conn_spec.get("data"), dict):
        props.update(conn_spec["data"])
    _set_shape_props(target, {k: v for k, v in props.items() if v not in (None, "")})
    return True


def _apply_site_to_page(page, site_spec: dict, output_path: str, project: dict,
                        started_ts: float, public_user: str, warnings: list):
    """Apply all site overrides to a freshly duplicated Visio page."""
    all_shapes, by_name, by_name_lower, conns_by_pair = _index_page_shapes(page)
    updated_count = 0

    # 1. Global token replacements first so explicit field overrides win afterwards
    if isinstance(site_spec.get("replace"), dict):
        _apply_replace(all_shapes, site_spec["replace"])

    # 2. Title box
    title = get(site_spec, "title") or get(get(site_spec, "diagram"), "title")
    title_shape = _find_shape(by_name, by_name_lower, "diagram_title")
    if title and title_shape is not None:
        _set_shape_text(title_shape, title)
        updated_count += 1
    elif not title and title_shape is not None:
        title = (title_shape.text or "").strip()

    # 3. Branch / site info box
    info = site_spec.get("branchInfo") or site_spec.get("siteInfo")
    if isinstance(info, dict):
        bi_shape = _find_shape(by_name, by_name_lower, "branch_info")
        if bi_shape is not None:
            _set_shape_text(bi_shape, "\n".join(f"{title_case(k)}: {v}" for k, v in info.items()))
            updated_count += 1
        else:
            warnings.append(f"[{page.name}] branch_info shape not found on template page")

    # 4. Nodes (dict keyed by id, or list of {id, ...})
    nodes_spec = site_spec.get("nodes")
    if isinstance(nodes_spec, dict):
        for nid, nspec in nodes_spec.items():
            if _apply_node_update(by_name, by_name_lower, nid, nspec or {}, warnings):
                updated_count += 1
    elif isinstance(nodes_spec, list):
        for nspec in nodes_spec:
            if isinstance(nspec, dict) and nspec.get("id"):
                if _apply_node_update(by_name, by_name_lower, nspec["id"], nspec, warnings):
                    updated_count += 1

    # 5. Connectors
    for cspec in site_spec.get("connectors") or []:
        if isinstance(cspec, dict):
            if _apply_connector_update(by_name, by_name_lower, conns_by_pair, cspec, warnings):
                updated_count += 1

    # 6. Auto-generated VLAN / SSID table
    if site_spec.get("vlans") is not None or site_spec.get("ssids") is not None:
        vlan_text = build_vlan_ssid_content(site_spec)
        tb_target = (
            _find_shape(by_name, by_name_lower, "textbox_vlan_ssid_table")
            or _find_shape(by_name, by_name_lower, "textbox_vlan_table")
        )
        if tb_target is not None:
            _set_shape_text(tb_target, vlan_text)
            updated_count += 1
        else:
            warnings.append(f"[{page.name}] No textbox_vlan_ssid_table / textbox_vlan_table found")

    # 7. Explicit textBoxes (dict id -> content, or list of {id, content})
    tbs = site_spec.get("textBoxes")
    if isinstance(tbs, dict):
        for tid, content in tbs.items():
            tname = "textbox_" + re.sub(r"[^A-Za-z0-9]", "_", str(tid))
            sh = _find_shape(by_name, by_name_lower, tname) or _find_shape(by_name, by_name_lower, tid)
            if sh is not None:
                _set_shape_text(sh, content)
                updated_count += 1
            else:
                warnings.append(f"[{page.name}] Text box '{tid}' ({tname}) not found")
    elif isinstance(tbs, list):
        for tb in tbs:
            if isinstance(tb, dict) and tb.get("id") and "content" in tb:
                tname = "textbox_" + re.sub(r"[^A-Za-z0-9]", "_", str(tb["id"]))
                sh = _find_shape(by_name, by_name_lower, tname) or _find_shape(by_name, by_name_lower, tb["id"])
                if sh is not None:
                    _set_shape_text(sh, tb["content"])
                    updated_count += 1
                else:
                    warnings.append(f"[{page.name}] Text box '{tb['id']}' ({tname}) not found")

    # 8. Direct arbitrary shape overrides by exact Visio Name (works for rack items, notes, FHRP, etc.)
    if isinstance(site_spec.get("shapes"), dict):
        for sname, sspec in site_spec["shapes"].items():
            sh = _find_shape(by_name, by_name_lower, sname)
            if sh is None:
                warnings.append(f"[{page.name}] Shape '{sname}' not found")
                continue
            if isinstance(sspec, str):
                _set_shape_text(sh, sspec)
            elif isinstance(sspec, dict):
                if "text" in sspec and sspec["text"] is not None:
                    _set_shape_text(sh, sspec["text"])
                if isinstance(sspec.get("data"), dict):
                    _set_shape_props(sh, sspec["data"])
                if "comment" in sspec and sspec["comment"] is not None:
                    _set_cell(sh, "Comment", str(sspec["comment"]))
            updated_count += 1

    # 9. Refresh footer_doc and footer_project
    footer_doc = _find_shape(by_name, by_name_lower, "footer_doc")
    if footer_doc is not None:
        elapsed = round(time.perf_counter() - started_ts, 2)
        shown_path = public_path(output_path, public_user) if public_user else output_path
        doc_title = title or page.name
        footer_text = (
            f"Document: {doc_title}\n"
            f"File: {os.path.basename(output_path)}\n"
            f"Path: {shown_path}\n"
            f"Created: {datetime.now():%Y-%m-%d %H:%M:%S}  |  Draw time: {elapsed}s (vsdx clone)"
        )
        _set_shape_text(footer_doc, footer_text)

    proj = site_spec.get("project") or project
    footer_proj = _find_shape(by_name, by_name_lower, "footer_project")
    if isinstance(proj, dict) and footer_proj is not None:
        _set_shape_text(
            footer_proj,
            "\n".join(["PROJECT"] + [f"{camel_to_label(k)}: {v}" for k, v in proj.items()]),
        )

    return updated_count


# ---------------------------------------------------------------------------
# CSV loader -> merges into the same site_specs list used by JSON
# ---------------------------------------------------------------------------

_CSV_RESERVED = {
    "page", "pagename", "site", "tab", "tabname",
    "template", "templatepage", "title", "diagramtitle",
    "target", "object", "id", "node", "nodeid", "shape", "shapename",
    "label", "text", "hostname", "ip", "ipaddress", "model", "tier", "poew", "poe",
    "from", "to", "linktype", "aport", "aip", "zport", "zip", "bandwidth", "labelstack",
    "replacefrom", "replaceto",
}


def _decode_newlines(val: str) -> str:
    return val.replace("\\n", "\n")


def load_csv_sites(csv_path: str, default_template=None) -> list:
    """Parse a multi-site CSV into the same site_spec list format used by JSON manifests."""
    sites_by_page = {}
    order = []

    with open(csv_path, encoding="utf-8-sig", newline="") as f:
        reader = csv.DictReader(f)
        if not reader.fieldnames:
            return []
        norm_map = {_norm(h): h for h in reader.fieldnames}

        def col(row, *aliases):
            for a in aliases:
                hdr = norm_map.get(a)
                if hdr is not None:
                    val = (row.get(hdr) or "").strip()
                    if val != "":
                        return val
            return None

        for row in reader:
            page_name = col(row, "page", "pagename", "site", "tab", "tabname")
            if not page_name:
                continue
            if page_name not in sites_by_page:
                sites_by_page[page_name] = {
                    "pageName": page_name,
                    "templatePage": default_template,
                    "nodes": {},
                    "connectors": [],
                    "shapes": {},
                    "replace": {},
                }
                order.append(page_name)
            site = sites_by_page[page_name]

            tmpl = col(row, "template", "templatepage")
            if tmpl is not None:
                site["templatePage"] = tmpl
            title = col(row, "title", "diagramtitle")
            if title is not None:
                site["title"] = title
            r_from = col(row, "replacefrom")
            r_to = col(row, "replaceto")
            if r_from is not None and r_to is not None:
                site["replace"][r_from] = r_to

            # Collect all non-reserved columns as Visio Shape Data (Prop.*)
            extra_data = {}
            for raw_hdr in reader.fieldnames:
                nh = _norm(raw_hdr)
                if nh in _CSV_RESERVED:
                    continue
                val = (row.get(raw_hdr) or "").strip()
                if val != "":
                    extra_data[raw_hdr.strip()] = val

            target = col(row, "target", "object", "id", "node", "nodeid", "shape", "shapename")
            c_from = col(row, "from")
            c_to = col(row, "to")

            # Connector row: explicit From/To or target "a->b" or "connector_..."
            if (c_from and c_to) or (target and ("->" in target or target.lower().startswith("connector_"))):
                cspec = {}
                if c_from and c_to:
                    cspec["from"], cspec["to"] = c_from, c_to
                elif target and "->" in target:
                    a, b = target.split("->", 1)
                    cspec["from"], cspec["to"] = a.strip(), b.strip()
                else:
                    cspec["shape"] = target
                for field, aliases in (
                    ("linkType", ("linktype",)),
                    ("aPort", ("aport",)),
                    ("aIp", ("aip",)),
                    ("zPort", ("zport",)),
                    ("zIp", ("zip",)),
                    ("bandwidth", ("bandwidth",)),
                    ("label", ("label",)),
                    ("text", ("text",)),
                ):
                    v = col(row, *aliases)
                    if v is not None:
                        cspec[field] = _decode_newlines(v)
                ls = col(row, "labelstack")
                if ls is not None:
                    cspec["labelStack"] = ls.lower() in ("true", "1", "yes")
                if extra_data:
                    cspec["data"] = extra_data
                site["connectors"].append(cspec)
                continue

            if not target or target.upper() == "PAGE":
                # Page-level branchInfo shortcut: columns prefixed with "Branch " go into branchInfo
                if extra_data:
                    bi = site.setdefault("branchInfo", {})
                    for k, v in extra_data.items():
                        bi[re.sub(r"^Branch\s+", "", k, flags=re.IGNORECASE)] = v
                continue

            # Direct shape override (textbox_*, branch_info, diagram_title, rackitem_*, etc.)
            if target.lower().startswith(("textbox_", "branch_info", "diagram_title", "footer_", "rackitem_", "note_", "fhrp_")):
                sspec = {}
                txt = col(row, "text", "label")
                if txt is not None:
                    sspec["text"] = _decode_newlines(txt)
                if extra_data:
                    sspec["data"] = extra_data
                site["shapes"][target] = sspec
                continue

            # Default: Node update by node ID (accepts "rtr1" or "node_rtr1")
            nid = re.sub(r"^node_", "", target, flags=re.IGNORECASE)
            nspec = site["nodes"].setdefault(nid, {})
            lbl = col(row, "label", "text")
            if lbl is not None:
                nspec["label"] = _decode_newlines(lbl)
            for field, aliases in (
                ("hostname", ("hostname",)),
                ("ip", ("ip", "ipaddress")),
                ("model", ("model",)),
                ("tier", ("tier",)),
                ("poeW", ("poew", "poe")),
            ):
                v = col(row, *aliases)
                if v is not None:
                    nspec[field] = v
            if extra_data:
                nspec.setdefault("data", {}).update(extra_data)

    return [sites_by_page[k] for k in order]


def _merge_sites(json_sites: list, csv_sites: list) -> list:
    """Merge CSV site rows onto JSON site definitions by pageName (preserving order)."""
    merged = {}
    order = []
    for s in json_sites:
        pn = s.get("pageName")
        if not pn:
            continue
        merged[pn] = dict(s)
        order.append(pn)
    for cs in csv_sites:
        pn = cs["pageName"]
        if pn not in merged:
            merged[pn] = cs
            order.append(pn)
            continue
        dst = merged[pn]
        if cs.get("title") and not dst.get("title"):
            dst["title"] = cs["title"]
        if cs.get("templatePage") is not None and dst.get("templatePage") is None:
            dst["templatePage"] = cs["templatePage"]
        if cs.get("replace"):
            dst.setdefault("replace", {}).update(cs["replace"])
        if cs.get("branchInfo"):
            dst.setdefault("branchInfo", {}).update(cs["branchInfo"])
        if cs.get("nodes"):
            if isinstance(dst.get("nodes"), list):
                dst["nodes"] = {n["id"]: n for n in dst["nodes"] if isinstance(n, dict) and n.get("id")}
            dst_nodes = dst.setdefault("nodes", {})
            for nid, nspec in cs["nodes"].items():
                cur = dst_nodes.setdefault(nid, {})
                for k, v in nspec.items():
                    if k == "data":
                        cur.setdefault("data", {}).update(v)
                    else:
                        cur[k] = v
        if cs.get("connectors"):
            dst.setdefault("connectors", []).extend(cs["connectors"])
        if cs.get("shapes"):
            dst.setdefault("shapes", {}).update(cs["shapes"])
    return [merged[k] for k in order]


def _resolve_template_page(vis: vsdx.VisioFile, ref):
    if ref is None or ref == "":
        return vis.pages[0]
    if isinstance(ref, int):
        return vis.pages[ref]
    if isinstance(ref, str) and ref.isdigit():
        return vis.pages[int(ref)]
    p = vis.get_page_by_name(str(ref))
    if p is None:
        raise ValueError(f"Template page '{ref}' not found. Available: {[pg.name for pg in vis.pages]}")
    return p


def clone_diagram(template_path: str, output_path: str, sites: list,
                  keep_templates: bool = False, project: dict = None,
                  public_user: str = None, add_timestamp: bool = True) -> dict:
    """Duplicate template tabs and apply site updates using python-vsdx (non-COM)."""
    t0 = time.perf_counter()
    if not os.path.exists(template_path):
        raise FileNotFoundError(f"Template .vsdx not found: {template_path}")
    if not sites:
        raise ValueError("No sites specified in JSON or CSV input.")

    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)
    if add_timestamp:
        base, ext = os.path.splitext(os.path.basename(output_path))
        ts = datetime.now().strftime("%Y%m%d-%H%M%S")
        final_out = os.path.join(out_dir, f"{base}-{ts}{ext or '.vsdx'}")
    else:
        final_out = os.path.abspath(output_path)

    warnings = []
    stats = {"pages_created": [], "objects_updated": 0, "warnings": warnings, "output": final_out}

    with vsdx.VisioFile(template_path) as vis:
        orig_template_pages = list(vis.pages)
        orig_names = {p.name for p in orig_template_pages}

        for site in sites:
            target_name = str(site.get("pageName") or "").strip()
            if not target_name:
                warnings.append("Skipping site entry with missing pageName")
                continue
            src_page = _resolve_template_page(vis, site.get("templatePage"))
            # Copy at end so original template indices stay stable until cleanup
            new_page = vis.copy_page(src_page, index=len(vis.pages), name=target_name)
            count = _apply_site_to_page(new_page, site, final_out, project, t0, public_user, warnings)
            stats["pages_created"].append(new_page.name)
            stats["objects_updated"] += count

        if not keep_templates:
            # Remove original template pages (only those that were not kept on purpose)
            for _ in range(len(orig_template_pages)):
                vis.remove_page_by_index(0)
            # If any cloned page collided with an original template name, copy_page appended a suffix
            # — restore clean names now that the original templates are removed.
            desired = [str(s["pageName"]).strip() for s in sites if s.get("pageName")]
            for pg, want in zip(vis.pages, desired):
                if pg.name != want and want in orig_names:
                    pg.name = want

        vis.save_vsdx(final_out)

    stats["elapsed_s"] = round(time.perf_counter() - t0, 3)
    return stats


def parse_args(argv=None):
    p = argparse.ArgumentParser(
        prog="cisco_visio.clone",
        description="Fast non-COM Visio tab cloner & updater (python-vsdx) supporting JSON and CSV manifests.",
    )
    p.add_argument("--template", "-TemplatePath", dest="template",
                   help="COM-built template .vsdx (optional if specified inside --spec JSON)")
    p.add_argument("--spec", "-SpecPath", dest="spec", help="JSON site manifest")
    p.add_argument("--csv", "-CsvPath", dest="csv", help="CSV site/device inventory")
    p.add_argument("--template-page", "-TemplatePage", dest="template_page",
                   help="Default template tab name or 0-based index (default: 0)")
    p.add_argument("--output", "-OutputPath", dest="output", required=True, help="Output .vsdx path")
    p.add_argument("--no-timestamp", action="store_true", help="Write exact --output filename without timestamp")
    p.add_argument("--keep-templates", action="store_true", help="Keep original template tab(s) in output")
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
    if not args.spec and not args.csv:
        sys.exit("Provide --spec <sites.json>, --csv <sites.csv>, or both.")

    json_sites, csv_sites = [], []
    template_path = args.template
    keep_templates = args.keep_templates
    project = None
    public_user = args.public_user if args.public_paths else None

    if args.spec:
        spec_dir = os.path.dirname(os.path.abspath(args.spec))
        with open(args.spec, encoding="utf-8-sig") as f:
            manifest = json.load(f)
        if not template_path and manifest.get("template"):
            t = manifest["template"]
            template_path = t if os.path.isabs(t) else os.path.join(spec_dir, t)
        if not args.keep_templates and manifest.get("keepTemplates"):
            keep_templates = True
        if manifest.get("publicPaths") and not public_user:
            public_user = manifest.get("publicUser") or args.public_user
        project = manifest.get("project")
        json_sites = list(manifest.get("sites") or manifest.get("pages") or [])
        if args.template_page is not None:
            for s in json_sites:
                s.setdefault("templatePage", args.template_page)

    if args.csv:
        csv_sites = load_csv_sites(args.csv, default_template=args.template_page)

    if not template_path:
        sys.exit("Template .vsdx required via --template or JSON 'template' field.")

    sites = _merge_sites(json_sites, csv_sites)
    stats = clone_diagram(
        template_path=template_path,
        output_path=args.output,
        sites=sites,
        keep_templates=keep_templates,
        project=project,
        public_user=public_user,
        add_timestamp=not args.no_timestamp,
    )

    print(f"Cloned {len(stats['pages_created'])} page(s) in {stats['elapsed_s']}s: {', '.join(stats['pages_created'])}")
    print(f"Objects updated: {stats['objects_updated']}")
    print(f"Output         : {stats['output']}")
    for w in stats["warnings"]:
        print(f"WARNING: {w}")
    if not args.no_validate:
        report = validate_vsdx(stats["output"])
        print_report(report)
        if args.strict_validate and not report["summary"]["ok"]:
            return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())
