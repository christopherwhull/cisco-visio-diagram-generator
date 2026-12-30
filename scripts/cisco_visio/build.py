"""Build a .vsdx from a spec: the page loop of CiscoVisioDiagram.ps1."""
import argparse
import os
import sys
from datetime import datetime

from . import __version__
from .pages import (PageContext, setup_page, add_title_box, add_text_boxes, add_info_box,
                    add_footer, final_z_order, group_by_class, group_devices, group_rows,
                    group_racks, refresh_footers)
from .connectors import draw_connectors
from .legend import add_legend
from .notes import add_node_notes
from .nodes import place_nodes, add_poe_budgets, add_fhrp_rings
from .rack_csv import import_all
from .racks import add_rack_page, page_racks
from .session import VisioSession, builtin_stencil_path, resolve_stencils
from .spec import Spec, get, has, output_paths, page_png_path
from .validate import print_report, validate_vsdx


def parse_args(argv=None):
    p = argparse.ArgumentParser(prog="cisco_visio", description="Generate a Cisco Visio diagram from a JSON spec (Python port, all page types).")
    p.add_argument("--spec", "-SpecPath", dest="spec", required=True, help="JSON spec file")
    p.add_argument("--output", "-OutputPath", dest="output", required=True, help="output .vsdx (a timestamp is added)")
    p.add_argument("--preview", "-PreviewPath", dest="preview", help="PNG for page 1 (default: next to the .vsdx)")
    p.add_argument("--public-paths", "-PublicPaths", dest="public_paths", action="store_true",
                   help="footer path shows C:\\Users\\<public-user> instead of the real profile folder")
    p.add_argument("--public-user", "-PublicUser", dest="public_user", default="johnsmith")
    p.add_argument("--list-masters", "-ListMasters", dest="list_masters", action="store_true")
    p.add_argument("--kill-existing-visio", "-KillExistingVisio", dest="kill_existing", action="store_true",
                   help="force-close running Visio and clear its recovery folder first (discards unsaved work)")
    p.add_argument("--no-validate", "-NoValidate", dest="no_validate", action="store_true",
                   help="skip post-render OOXML defect validation")
    p.add_argument("--strict-validate", "-StrictValidate", dest="strict_validate", action="store_true",
                   help="exit non-zero if validation finds any error or warning")
    p.add_argument("--fast", "-Fast", dest="fast", action="store_true",
                   help="turn off Visio's screen updates, events and undo while drawing")
    p.add_argument("--version", action="version", version=f"cisco_visio {__version__}")
    return p.parse_args(argv)




def main(argv=None):
    args = parse_args(argv)
    started = datetime.now()
    if not os.path.exists(args.spec):
        sys.exit(f"Spec file not found: {args.spec}")
    spec = Spec(args.spec)
    out_vsdx, out_png = output_paths(args.output, args.preview, spec)
    import_all(spec)   # rack CSVs, before Visio starts
    stencil_paths = [builtin_stencil_path()] + resolve_stencils(spec.stencils)

    session = VisioSession(kill_existing=args.kill_existing)
    doc = None
    try:
        session.load_stencils(stencil_paths)
        if args.list_masters:
            session.list_masters()
            return 0

        doc = session.docs.Add("")
        first_page = True
        first_spec = None
        rack_items = 0
        for ps in spec.pages:
            if get(ps, "skip"):
                print(f"  Skipping page: {get(get(ps, 'diagram', {}), 'pageName', '(unnamed)')}")
                continue
            ctx = PageContext(ps)
            if first_page:
                page = doc.Pages.Item(1)
                first_page = False
                first_spec = ps
            else:
                page = doc.Pages.Add()
            page.Name = ctx.name
            if args.fast:
                session.fast_on()
            setup_page(page, ctx)
            add_title_box(page, ctx)

            if ctx.is_rack:

                racks = page_racks(ps, spec.pages)
                if not racks:
                    print(f"WARNING:   [{ctx.name}] Rack page has no racks[]")
                else:
                    rack_items += add_rack_page(page, ctx, racks, session)
            shape_map = place_nodes(page, ctx, session)
            if args.fast:
                session.app.ShowChanges = True   # with this off, Visio misplaces link ends and link labels
            draw_connectors(page, ctx, session.app, shape_map)
            if args.fast:
                session.app.ShowChanges = False
            add_poe_budgets(page, ctx, shape_map)
            add_fhrp_rings(page, ctx, shape_map)
            add_node_notes(page, ctx, session.app, shape_map)

            add_text_boxes(page, ctx, doc)
            add_info_box(page, ctx, spec.site)
            add_footer(page, ctx, spec.project, out_vsdx, started,
                       args.public_user if args.public_paths else None)
            add_legend(page, ctx)
            final_z_order(page)
            if args.fast:
                session.app.ShowChanges = True   # Visio refuses to group shapes while this is off
            group_devices(page, session.app)
            group_rows(page, session.app, ps)
            group_racks(page, session.app)
            group_by_class(page, session.app)

            session.fast_off()   # before the export

        refresh_footers(doc, started)
        for i in range(1, doc.Pages.Count + 1):
            page = doc.Pages.Item(i)
            png = out_png if i == 1 else page_png_path(out_png, page.Name)
            print(f"Exporting preview: {png}")
            page.Export(png)

        session.app.AlertResponse = 1
        print(f"Saving: {out_vsdx}")
        doc.SaveAs(out_vsdx)
        print("Closing doc...")
        doc.Close()
        doc = None

        print(f"\nDone in {(datetime.now() - started).total_seconds():.1f}s, including export and save.")
        print(f"  Diagram : {out_vsdx}")
        print(f"  Preview : {out_png}")
        verify(session, out_vsdx, first_spec, rack_items)
        if not args.no_validate:
            report = validate_vsdx(out_vsdx)
            print_report(report)
            if args.strict_validate and not report["summary"]["ok"]:
                return 1
        return 0
    finally:
        session.fast_off()
        if doc is not None:
            try:
                doc.Saved = True   # a failed build must not stop on a save prompt
                doc.Close()
            except Exception:  # noqa: BLE001
                pass
        session.master_index = {}
        session.close()


def verify(session, path, first_spec, rack_items=0):
    d = session.docs.Open(path)
    try:
        pg = d.Pages.Item(1)
        # Count recursively: devices sit inside class groups once grouping is on
        placed = sum(1 for s in _shapes(pg) if s.Name.startswith("node_"))
        expected = len(first_spec.get("nodes") or []) if first_spec else 0
        if placed < expected:
            print(f"WARNING: Verification: expected {expected} nodes on page 1, found {placed}")
        else:
            print(f"Verification passed: {placed}/{expected} nodes on page 1.")
        if rack_items > 0:
            found = sum(1 for p in range(1, d.Pages.Count + 1) for s in _shapes(d.Pages.Item(p))
                        if s.Name.startswith("rackitem_"))
            if found < rack_items:
                print(f"WARNING: Verification: placed {rack_items} rack items, found {found} after reopening")
            else:
                print(f"Verification passed: {found}/{rack_items} rack items.")
        print(f"Total pages in document: {d.Pages.Count}")
    finally:
        d.Close()


def _shapes(page):
    """Every shape on the page, including shapes nested inside groups."""
    return list(_walk(page.Shapes))


def _walk(shapes):
    for i in range(1, shapes.Count + 1):
        s = shapes.Item(i)
        yield s
        if s.Shapes.Count > 0:
            yield from _walk(s.Shapes)