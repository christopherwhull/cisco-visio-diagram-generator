"""Export a generated .vsdx (or a JSON spec) to an editable draw.io (.drawio) file.

draw.io Desktop does the .vsdx conversion; this module fixes what its importer gets wrong for these diagrams:
  - link ends that follow a device by PinX/PinY formula are attached to it (draw.io only reads <Connect> rows)
  - connectors go back behind the devices, in the .vsdx stacking order (draw.io puts attached links on top)
  - each device's name label becomes a child of its icon, so both move together
  - runs of spaces in text are kept, so space-padded table columns stay aligned

Usage (from scripts\\):
  python -m cisco_visio.drawio --input diagram.vsdx --output diagram.drawio
  python -m cisco_visio.drawio --spec ..\\samples\\SD-WAN-Overlay.json --output out\\sdwan.drawio
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
import zipfile
from xml.etree import ElementTree as ET

from .build_ooxml import RNS, V, VNS, R, _xml_bytes, build_ooxml_diagram

LINK_NAME = re.compile(r"^(connector_\d+|note_.+_leader)$")   # the generators' names for links and note leaders
PIN_REF = re.compile(r"^\s*Sheet\.(\d+)!PinX\b")


def find_drawio(explicit: str = None) -> str:
    """Path of the draw.io Desktop executable: --drawio-exe, DRAWIO_EXE, PATH, then the usual install folders."""
    wanted = explicit or os.environ.get("DRAWIO_EXE")
    if wanted:
        if os.path.isfile(wanted):
            return wanted
        raise FileNotFoundError(f"draw.io executable not found: {wanted}")
    for name in ("drawio", "draw.io"):
        hit = shutil.which(name)
        if hit:
            return hit
    candidates = [os.path.join(os.environ[var], *sub, "draw.io", "draw.io.exe")
                  for var, sub in (("LOCALAPPDATA", ("Programs",)), ("ProgramFiles", ())) if var in os.environ]
    candidates.append("/Applications/draw.io.app/Contents/MacOS/draw.io")
    for path in candidates:
        if os.path.isfile(path):
            return path
    raise FileNotFoundError("draw.io Desktop not found. Install it from "
                            "https://github.com/jgraph/drawio-desktop/releases or pass --drawio-exe.")


def _page_parts(zf: zipfile.ZipFile) -> list:
    """[(page name, part name)] in tab order."""
    rels = {r.get("Id"): r.get("Target") for r in ET.fromstring(zf.read("visio/pages/_rels/pages.xml.rels"))}
    return [(p.get("Name"), "visio/pages/" + rels[p.find(V("Rel")).get(R("id"))])
            for p in ET.fromstring(zf.read("visio/pages/pages.xml")).findall(V("Page"))]


def _attach_formula_ends(page_root) -> int:
    """Add a <Connect> row for each connector end that has none but follows a shape's PinX by formula."""
    conns = page_root.find(V("Connects"))
    have = {(c.get("FromSheet"), c.get("FromCell")) for c in (conns if conns is not None else [])}
    added = 0
    for sh in page_root.iterfind(f"{V('Shapes')}/{V('Shape')}"):
        for c in sh.findall(V("Cell")):
            cell = c.get("N")
            m = PIN_REF.match(c.get("F") or "") if cell in ("BeginX", "EndX") else None
            if not m or (sh.get("ID"), cell) in have:
                continue
            if conns is None:
                conns = ET.SubElement(page_root, V("Connects"))
            ET.SubElement(conns, V("Connect"), {
                "FromSheet": sh.get("ID"), "FromCell": cell, "FromPart": "9" if cell == "BeginX" else "12",
                "ToSheet": m.group(1), "ToCell": "PinX", "ToPart": "3",
            })
            added += 1
    return added


def _prepare_vsdx(src: str, dst: str) -> list:
    """Copy src to dst with every followed end attached. Returns [(page name, [(shape ID, name)], link count)]."""
    ET.register_namespace("", VNS)
    ET.register_namespace("r", RNS)
    pages = []
    with zipfile.ZipFile(src) as zin, zipfile.ZipFile(dst, "w", zipfile.ZIP_DEFLATED) as zout:
        parts = _page_parts(zin)
        changed = {}
        for name, part in parts:
            root = ET.fromstring(zin.read(part))
            if _attach_formula_ends(root):
                changed[part] = _xml_bytes(root)
            shapes = [(s.get("ID"), s.get("NameU") or s.get("Name") or "")
                      for s in root.iterfind(f"{V('Shapes')}/{V('Shape')}")]
            pages.append((name, shapes, sum(bool(LINK_NAME.match(n)) for _, n in shapes)))
        for item in zin.infolist():
            zout.writestr(item.filename, changed.get(item.filename) or zin.read(item.filename))
    return pages


def _cell_of(el):
    return el if el.tag == "mxCell" else el.find("mxCell")


def _vsdx_id(el):
    m = re.search(r"(?:^|;)vsdxID=(\d+)", _cell_of(el).get("style") or "")
    return m.group(1) if m else None


def _keep_spaces(root) -> None:
    """Make runs of spaces in label text non-breaking: draw.io labels are HTML, which collapses padded columns."""
    for el in root.iter():
        for attr in ("label", "value"):
            text = el.get(attr)
            if text and "  " in text:
                el.set(attr, "".join(
                    part if part.startswith("<") else re.sub(" {2,}", lambda m: "\u00a0" * len(m.group()), part)
                    for part in re.split(r"(<[^>]*>)", text)))


def _fix_page(root, shapes: list) -> dict:
    """Reorder connectors, nest labels and keep padded text columns in one draw.io page's <root>."""
    _keep_spaces(root)
    rank = {sid: i for i, (sid, _) in enumerate(shapes)}
    name_of = dict(shapes)
    kids = [k for k in root if _cell_of(k) is not None]
    top = [k for k in kids if _cell_of(k).get("parent") == "1"]

    links = [k for k in top if _cell_of(k).get("edge") == "1"
             and _cell_of(k).get("source") and _cell_of(k).get("target")]
    links.sort(key=lambda k: rank.get(_vsdx_id(k), len(rank)))
    ends = {_cell_of(k).get(a) for k in links for a in ("source", "target")}

    # Name labels -> children of their icon (child geometry is relative to the parent)
    by_name = {name_of.get(_vsdx_id(k)): k for k in top if _cell_of(k).get("vertex") == "1"}
    labels = {}
    for name, icon in by_name.items():
        label = by_name.get("label_" + name[5:]) if name and name.startswith("node_") else None
        if label is None:
            continue
        ig, lg = _cell_of(icon).find("mxGeometry"), _cell_of(label).find("mxGeometry")
        for axis in ("x", "y"):
            lg.set(axis, f"{float(lg.get(axis, 0)) - float(ig.get(axis, 0)):g}")
        _cell_of(label).set("parent", icon.get("id"))
        ic = _cell_of(icon)
        ic.set("style", (ic.get("style") or "").rstrip(";") + ";container=0;collapsible=0;recursiveResize=0;")
        labels[icon.get("id")] = label

    moved = {id(k) for k in links} | {id(k) for k in labels.values()}
    order, placed = [], False
    for k in kids:
        if id(k) in moved:
            continue
        if not placed and k.get("id") in ends:
            order.extend(links)
            placed = True
        order.append(k)
        if k.get("id") in labels:
            order.append(labels[k.get("id")])
    if not placed:
        order.extend(links)
    assert len(order) == len(kids), "draw.io page lost cells while reordering"
    for k in kids:
        root.remove(k)
    root.extend(order)
    return {"links": len(links), "labels": len(labels)}


def export_drawio(vsdx_path: str, output_path: str, *, drawio_exe: str = None, timeout: int = 300) -> dict:
    exe = find_drawio(drawio_exe)
    out = os.path.abspath(output_path)
    os.makedirs(os.path.dirname(out), exist_ok=True)
    # A private profile keeps the export independent of any draw.io window that is already open
    with tempfile.TemporaryDirectory(prefix="cisco_visio_drawio_", ignore_cleanup_errors=True) as tmp:
        src, raw = os.path.join(tmp, "in.vsdx"), os.path.join(tmp, "out.xml")
        pages = _prepare_vsdx(vsdx_path, src)
        proc = subprocess.run(
            [exe, f"--user-data-dir={os.path.join(tmp, 'profile')}", "--disable-update",
             "-x", "-f", "xml", "-u", "-a", "-o", raw, src],
            capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=timeout)
        if proc.returncode or not os.path.isfile(raw):
            raise RuntimeError(f"draw.io export failed (exit {proc.returncode}): "
                               f"{(proc.stderr or proc.stdout).strip()}")
        tree = ET.parse(raw)

    diagrams = tree.getroot().findall("diagram")
    if [d.get("name") for d in diagrams] != [name for name, _, _ in pages]:
        raise RuntimeError(f"draw.io returned pages {[d.get('name') for d in diagrams]}, "
                           f"expected {[name for name, _, _ in pages]}")
    stats = []
    for d, (name, shapes, expected) in zip(diagrams, pages):
        s = _fix_page(d.find(".//root"), shapes)
        stats.append({"page": name, "expected_links": expected, **s})
    tree.write(out, encoding="utf-8")
    return {"output": out, "pages": stats}


def parse_args(argv=None):
    p = argparse.ArgumentParser(prog="cisco_visio.drawio",
                                description="Export a generated .vsdx or a JSON spec to an editable .drawio file "
                                            "(needs draw.io Desktop; Visio is not used).")
    src = p.add_mutually_exclusive_group(required=True)
    src.add_argument("--input", help="Existing .vsdx to convert")
    src.add_argument("--spec", help="JSON spec; the .vsdx is built next to the output first")
    p.add_argument("--output", required=True, help="Output .drawio path (overwritten if it exists)")
    p.add_argument("--drawio-exe", help="draw.io Desktop executable (default: DRAWIO_EXE, PATH, usual folders)")
    p.add_argument("--public-paths", action="store_true",
                   help="With --spec: mask the footer path as C:\\Users\\<public-user>\\...")
    p.add_argument("--public-user", default="johnsmith")
    return p.parse_args(argv)


def main(argv=None):
    args = parse_args(argv)
    source = args.input or args.spec
    if not os.path.isfile(source):
        sys.exit(f"File not found: {source}")
    if not args.output.lower().endswith(".drawio"):
        sys.exit("--output must end in .drawio")
    try:
        exe = find_drawio(args.drawio_exe)
        vsdx = args.input
        if args.spec:
            vsdx = build_ooxml_diagram(args.spec, os.path.splitext(args.output)[0] + ".vsdx", add_timestamp=False,
                                       public_user=args.public_user if args.public_paths else None)["output"]
        res = export_drawio(vsdx, args.output, drawio_exe=exe)
    except (FileNotFoundError, RuntimeError, subprocess.TimeoutExpired) as e:
        sys.exit(str(e))
    short = False
    for s in res["pages"]:
        print(f"  [{s['page']}] {s['links']} attached links, {s['labels']} labels joined to devices")
        if s["links"] != s["expected_links"]:
            short = True
            print(f"  [{s['page']}] WARN  expected {s['expected_links']} attached links")
    print(f"Output : {res['output']}")
    return 1 if short else 0


if __name__ == "__main__":
    sys.exit(main())
