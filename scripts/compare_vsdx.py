"""Compare two .vsdx files shape by shape (cv-12 parity check: Python port vs PowerShell).

Shapes are matched by name on pages matched by name. Reports shapes missing on either side
and differences in geometry, text, a few style cells, shape data (Prop rows) alt text and the Comment cell. The footer_doc text (time stamps,
file name) is ignored. Shapes inside the generators' group_* groups are compared too, in page coordinates, along
with the group they belong to and the routed path and label position of each connector.

    python scripts/compare_vsdx.py reference.vsdx candidate.vsdx [--ignore-prefix node_ --ignore-prefix connector_]
    --ignore-groups compares against a file that was grouped differently
"""
import argparse
import sys

import pythoncom
from win32com.client import dynamic

GEOMETRY = ("PinX", "PinY", "Width", "Height")
STYLE = ("FillForegnd", "LineColor", "LinePattern", "LineWeight", "Char.Size", "Char.Style",
         "Para.HorzAlign", "VerticalAlign")
SKIP_TEXT = {"footer_doc"}


def walk(shapes, dx=0.0, dy=0.0, group=""):
    """Yield (shape, page offset x, y, group name), going into group_* shapes but not into masters."""
    for i in range(1, shapes.Count + 1):
        s = shapes.Item(i)
        yield s, dx, dy, group
        if s.Name.startswith("group_"):
            x, y = (s.CellsU(p).ResultIU - s.CellsU(q).ResultIU for p, q in (("PinX", "LocPinX"), ("PinY", "LocPinY")))
            yield from walk(s.Shapes, dx + x, dy + y, s.Name)


def path_of(s):
    """Vertices of a connector's first geometry section, relative to its begin point."""
    n = s.RowCount(10) if s.SectionExists(10, 0) else 0
    return [tuple(round(s.CellsSRC(10, r, c).ResultIU, 2) for c in (0, 1)) for r in range(1, n)]


def label_at(s):
    """Position of a connector's text (its TextPosition control), relative to its begin point."""
    if not s.OneD or not s.Text or not s.CellExistsU("Controls.TextPosition", 0):
        return ()
    return tuple(round(s.CellsU(c).ResultIU, 3) for c in ("Controls.TextPosition", "Controls.TextPosition.Y"))


def read_doc(app, path):
    d = app.Documents.OpenEx(path, 2)   # read-only
    pages = {}
    try:
        for pi in range(1, d.Pages.Count + 1):
            pg = d.Pages.Item(pi)
            shapes = {}
            for s, dx, dy, group in walk(pg.Shapes):
                info = {"text": s.Text, "group": group, "path": path_of(s) if s.OneD else [], "label": label_at(s)}
                for c in GEOMETRY:
                    info[c] = round(s.CellsU(c).ResultIU + {"PinX": dx, "PinY": dy}.get(c, 0.0), 3)
                for c in STYLE:
                    try:
                        info[c] = s.CellsU(c).FormulaU
                    except pythoncom.com_error:
                        info[c] = None
                # Shape data: row name -> (label, type, value formula); plus alt text
                props = {}
                if s.SectionExists(243, 0):
                    for r in range(s.RowCount(243)):
                        v = s.CellsSRC(243, r, 0)
                        props[v.RowNameU] = (s.CellsSRC(243, r, 2).FormulaU, s.CellsSRC(243, r, 5).FormulaU, v.FormulaU)
                info["props"] = props
                try:
                    alt = s.AlternativeText
                except pythoncom.com_error:   # raises when the shape has no alt text
                    alt = ""
                info["alt"] = (alt, s.CellsU("Comment").FormulaU)
                shapes[s.Name] = info
            pages[pg.Name] = shapes
    finally:
        d.Close()
    return pages


def main(argv=None):
    ap = argparse.ArgumentParser()
    ap.add_argument("reference")
    ap.add_argument("candidate")
    ap.add_argument("--ignore-prefix", action="append", default=[], help="skip shapes whose name starts with this")
    ap.add_argument("--tolerance", type=float, default=0.002, help="inches")
    ap.add_argument("--ignore-groups", action="store_true", help="do not compare which group each shape is in")
    a = ap.parse_args(argv)
    if a.ignore_groups:
        a.ignore_prefix.append("group_")

    pythoncom.CoInitialize()
    app = dynamic.Dispatch("Visio.InvisibleApp")
    try:
        ref, cand = read_doc(app, a.reference), read_doc(app, a.candidate)
    finally:
        app.Quit()

    problems = 0
    for pname in sorted(set(ref) | set(cand)):
        if pname not in cand or pname not in ref:
            print(f"PAGE {pname}: only in {'reference' if pname in ref else 'candidate'}")
            problems += 1
            continue
        r, c = ref[pname], cand[pname]
        keep = lambda n: not any(n.startswith(p) for p in a.ignore_prefix)   # noqa: E731
        rn, cn = {n for n in r if keep(n)}, {n for n in c if keep(n)}
        for n in sorted(rn - cn):
            print(f"[{pname}] missing in candidate: {n}"); problems += 1
        for n in sorted(cn - rn):
            print(f"[{pname}] extra in candidate:   {n}"); problems += 1
        for n in sorted(rn & cn):
            for k in GEOMETRY:
                if abs(r[n][k] - c[n][k]) > a.tolerance:
                    print(f"[{pname}] {n}.{k}: {r[n][k]} vs {c[n][k]}"); problems += 1
            if r[n]["group"] != c[n]["group"] and not a.ignore_groups:
                print(f"[{pname}] {n} group: {r[n]['group']!r} vs {c[n]['group']!r}"); problems += 1
            pr, pc = r[n]["path"], c[n]["path"]
            if len(pr) != len(pc) or any(abs(u - v) > 0.02 for p, q in zip(pr, pc) for u, v in zip(p, q)):
                print(f"[{pname}] {n} path: {pr} vs {pc}"); problems += 1
            lr, lc = r[n]["label"], c[n]["label"]
            if len(lr) != len(lc) or any(abs(u - v) > 0.02 for u, v in zip(lr, lc)):
                print(f"[{pname}] {n} label position: {lr} vs {lc}"); problems += 1
            for k in STYLE:
                if r[n][k] != c[n][k]:
                    print(f"[{pname}] {n}.{k}: {r[n][k]!r} vs {c[n][k]!r}"); problems += 1
            for row in sorted(set(r[n]["props"]) | set(c[n]["props"])):
                if r[n]["props"].get(row) != c[n]["props"].get(row):
                    print(f"[{pname}] {n}.Prop.{row}: {r[n]['props'].get(row)!r} vs {c[n]['props'].get(row)!r}"); problems += 1
            if r[n]["alt"] != c[n]["alt"]:
                print(f"[{pname}] {n}.AltText: {r[n]['alt']!r} vs {c[n]['alt']!r}"); problems += 1
            if n not in SKIP_TEXT and r[n]["text"] != c[n]["text"]:
                print(f"[{pname}] {n}.Text differs:\n    ref:  {r[n]['text']!r}\n    cand: {c[n]['text']!r}"); problems += 1
        print(f"[{pname}] compared {len(rn & cn)} shapes")
    print("PARITY OK" if problems == 0 else f"{problems} difference(s)")
    return 0 if problems == 0 else 1


if __name__ == "__main__":
    sys.exit(main())
