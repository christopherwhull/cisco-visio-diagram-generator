"""Compare two .vsdx files shape by shape (cv-12 parity check: Python port vs PowerShell).

Shapes are matched by name on pages matched by name. Reports shapes missing on either side
and differences in geometry, text, a few style cells, shape data (Prop rows) alt text and the Comment cell. The footer_doc text (time stamps,
file name) is ignored.

    python scripts/compare_vsdx.py reference.vsdx candidate.vsdx [--ignore-prefix node_ --ignore-prefix connector_]
"""
import argparse
import sys

import pythoncom
from win32com.client import dynamic

GEOMETRY = ("PinX", "PinY", "Width", "Height")
STYLE = ("FillForegnd", "LineColor", "LinePattern", "LineWeight", "Char.Size", "Char.Style",
         "Para.HorzAlign", "VerticalAlign")
SKIP_TEXT = {"footer_doc"}


def read_doc(app, path):
    d = app.Documents.OpenEx(path, 2)   # read-only
    pages = {}
    try:
        for pi in range(1, d.Pages.Count + 1):
            pg = d.Pages.Item(pi)
            shapes = {}
            for si in range(1, pg.Shapes.Count + 1):
                s = pg.Shapes.Item(si)
                info = {"text": s.Text}
                for c in GEOMETRY:
                    info[c] = round(s.CellsU(c).ResultIU, 3)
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
    a = ap.parse_args(argv)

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
