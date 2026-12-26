"""Spec loading and the small lookups the page builders share.

JSON objects stay plain dicts. A key that is present counts as set even when its value is
falsy, matching the PowerShell script's PSObject.Properties[...] checks.
"""
import json
import os
import re
from datetime import datetime


def has(obj, key):
    return isinstance(obj, dict) and key in obj


def get(obj, key, default=None):
    if isinstance(obj, dict) and key in obj and obj[key] is not None:
        return obj[key]
    return default


def title_case(s: str) -> str:
    """Like .NET TextInfo.ToTitleCase on a lower-cased string."""
    return re.sub(r"[A-Za-z]+", lambda m: m.group(0)[0].upper() + m.group(0)[1:], s.lower())


def camel_to_label(name: str) -> str:
    """projectName -> 'Project Name' (PowerShell: -creplace '([A-Z])',' $1', ToLower, ToTitleCase)."""
    return title_case(re.sub(r"([A-Z])", r" \1", name).lstrip())


class Spec:
    def __init__(self, path: str):
        self.path = os.path.abspath(path)
        self.dir = os.path.dirname(self.path)
        with open(self.path, encoding="utf-8-sig") as f:
            self.data = json.load(f)
        d = self.data
        self.is_multipage = isinstance(d.get("pages"), list) and len(d["pages"]) > 0
        self.pages = list(d["pages"]) if self.is_multipage else [d]
        self.site = d.get("site") if has(d, "site") else None
        self.project = d.get("project") if has(d, "project") else None
        self.stencils = list(d.get("stencils") or [])

    def site_basename(self):
        """Sanitised site.name for the output file name, or None."""
        if self.site and has(self.site, "name"):
            s = re.sub(r"[^\w\s-]", "", str(self.site["name"]))
            s = re.sub(r"\s+", "-", s)
            s = re.sub(r"-{2,}", "-", s)
            return s.strip("-")
        return None


def output_paths(output_path: str, preview_path, spec: Spec):
    """Timestamped .vsdx and .png paths, named after site.name when the spec has one."""
    if not output_path.lower().endswith(".vsdx"):
        raise ValueError("OutputPath must end in .vsdx")
    ts = datetime.now().strftime("%Y%m%d-%H%M%S")
    out_dir = os.path.dirname(os.path.abspath(output_path))
    os.makedirs(out_dir, exist_ok=True)   # Visio refuses to export into a missing folder
    base = os.path.splitext(os.path.basename(output_path))[0]
    vsdx = os.path.join(out_dir, f"{base}-{ts}.vsdx")
    png = preview_path or os.path.join(out_dir, f"{base}-{ts}.png")
    print(f"Output  : {vsdx}")
    print(f"Preview : {png}")
    site = spec.site_basename()
    if site:
        vsdx = os.path.join(out_dir, f"{site}-{ts}.vsdx")
        png = os.path.join(out_dir, f"{site}-{ts}.png")
        print(f"Output  : {vsdx}  (from site.name)")
        print(f"Preview : {png}")
    return vsdx, png


def page_png_path(preview_path: str, page_name: str) -> str:
    root, _ = os.path.splitext(preview_path)
    return f"{root}-{page_name}.png"
