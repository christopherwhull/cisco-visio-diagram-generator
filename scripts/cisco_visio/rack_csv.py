"""Rack CSV import (runs before Visio starts). Ported from New-CiscoVisioDiagram.ps1 (Import-RackCsv).

A rack page's "racksCsv" (path, or list of paths, relative to the spec) is merged into racks[]:
  - a row with Rack and U places a device (Master column, else Model looked up as
    "<Model> Front" / "<Model>", else a labelled block); unknown racks are created
  - a row without Rack/U adds its data to the existing device whose label matches the key
    column (csvKey; default Label, Hostname or Name)
Every other column becomes a shape data field on the device (item["data"]).
"""
import csv
import os
import re

from .spec import get, has

PLACEMENT = {   # normalised header -> item field
    "rack": "rack", "rackname": "rack", "rackid": "rack",
    "u": "u", "startu": "u", "position": "u", "rackposition": "u", "upos": "u",
    "ru": "ru", "height": "ru", "rackunits": "ru", "heightu": "ru",
    "master": "master", "masterrear": "masterRear", "type": "type", "text": "text",
    "detail": "detail", "face": "face", "fontsize": "fontSize",
    "rackheight": "rackHeight", "racksize": "rackHeight", "rackuheight": "rackHeight",
}
LABEL_COLS = ("label", "hostname", "name", "devicename")
MODEL_COLS = ("model", "modelnumber", "pid", "productid", "partnumber")


def norm(h):
    return re.sub(r"[^A-Za-z0-9]", "", h).lower()


def _try_int(s):
    """[int]::TryParse: whole numbers only (surrounding spaces and a sign allowed)."""
    try:
        return int(s.strip())
    except ValueError:
        return None


def import_rack_csv(ps, spec_dir):
    pg = get(get(ps, "diagram"), "pageName", "rack page")
    racks = list(ps.get("racks") or [])
    key_norm = norm(str(ps["csvKey"])) if has(ps, "csvKey") else ""
    warn = placed_n = enriched_n = 0
    sources = ps["racksCsv"] if isinstance(ps["racksCsv"], list) else [ps["racksCsv"]]
    for rel in sources:
        path = str(rel) if os.path.isabs(str(rel)) else os.path.join(spec_dir, str(rel))
        if not os.path.exists(path):
            print(f"WARNING: [{pg}] racksCsv not found: {path}")
            continue
        with open(path, encoding="utf-8-sig", newline="") as f:
            reader = csv.DictReader(f)
            cols = list(reader.fieldnames or [])
            rows = list(reader)
        if not rows:
            print(f"WARNING: [{pg}] racksCsv is empty: {path}")
            continue
        label_col = model_col = None
        for c in cols:
            n = norm(c)
            if not label_col and (n == key_norm or (not key_norm and n in LABEL_COLS)):
                label_col = c
            if not model_col and n in MODEL_COLS:
                model_col = c
        if key_norm and not label_col:
            print(f"WARNING: [{pg}] csvKey '{ps['csvKey']}' is not a column in {path}")
            warn += 1
        seen = {}
        for row_no, row in enumerate(rows, start=2):
            fld, data = {}, {}
            for c in cols:
                val = (row.get(c) or "").strip()
                n = norm(c)
                if n in PLACEMENT:
                    if val:
                        fld[PLACEMENT[n]] = val
                elif c.strip():
                    data[c.strip()] = val
            key = (row.get(label_col) or "").strip() if label_col else ""
            if key:
                if key.lower() in seen:
                    print(f"WARNING: [{pg}] CSV row {row_no}: '{key}' appears more than once (rows {seen[key.lower()]} and {row_no})")
                    warn += 1
                else:
                    seen[key.lower()] = row_no
            if "rack" in fld and "u" in fld:
                rk = fld["rack"].lower()
                rack = next((r for r in racks if str(get(r, "id", "")).lower() == rk or str(get(r, "name", "")).lower() == rk), None)
                if rack is None:
                    rack = {"id": re.sub(r"[^A-Za-z0-9]", "_", fld["rack"]), "name": fld["rack"],
                            "uHeight": int(round(float(fld["rackHeight"]))) if "rackHeight" in fld else 42, "items": []}
                    racks.append(rack)
                u = _try_int(fld["u"])
                if u is None:
                    print(f"WARNING: [{pg}] CSV row {row_no}: U '{fld['u']}' is not a number - skipped")
                    warn += 1
                    continue
                item = {"u": u}
                if "ru" in fld and _try_int(fld["ru"]) is not None:
                    item["ru"] = _try_int(fld["ru"])
                for k in ("master", "masterRear", "type", "text", "detail", "face"):
                    if k in fld:
                        item[k] = fld[k]
                if "fontSize" in fld:
                    item["fontSize"] = float(fld["fontSize"])
                if key:
                    item["label"] = key
                if model_col and (row.get(model_col) or "").strip():
                    item["model"] = row[model_col].strip()
                item["data"] = data
                rack["items"] = list(rack.get("items") or []) + [item]
                placed_n += 1
            elif key:
                hits = 0
                for rk in racks:
                    for it in rk.get("items") or []:
                        if it is None or str(get(it, "label", "")).lower() != key.lower():
                            continue
                        if get(it, "data") is None:
                            it["data"] = {}
                        it["data"].update(data)
                        hits += 1
                if hits == 0:
                    print(f"WARNING: [{pg}] CSV row {row_no}: no device labelled '{key}' (add Rack and U columns to place it)")
                    warn += 1
                else:
                    enriched_n += 1
            else:
                print(f"WARNING: [{pg}] CSV row {row_no}: no Rack/U and no {label_col or 'Label/Hostname/Name'} value - skipped")
                warn += 1
        print(f"  [{pg}] {os.path.basename(path)}: {len(rows)} rows, {placed_n} placed, {enriched_n} matched to devices, {warn} warning(s)")
    ps["racks"] = racks


def import_all(spec):
    for ps in spec.pages:
        if get(ps, "racksCsv"):
            import_rack_csv(ps, spec.dir)
