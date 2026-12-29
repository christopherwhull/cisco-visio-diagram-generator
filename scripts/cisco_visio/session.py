"""Visio COM session: launch, stencils, master lookup, clean shutdown.

Late binding only (win32com.client.dynamic): the generated early-binding cache (gen_py) can go
stale and break COM calls, the Python counterpart of the PowerShell script's broken-PIA issue.
"""
import os
import subprocess
import shutil
import time

import pythoncom
import win32com.client
from win32com.client import dynamic

BUILTIN_STENCIL = r"C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX"
VIS_OPEN_RO_DOCKED = 64   # visOpenDocked (same flag the PowerShell script passes to OpenEx)


def builtin_stencil_path():
    if os.path.exists(BUILTIN_STENCIL):
        return BUILTIN_STENCIL
    alt = os.path.join(os.environ["USERPROFILE"], "Documents", "My Shapes", "Cisco", "CISCONETWORKSHAPES_M.VSSX")
    if os.path.exists(alt):
        return alt
    raise FileNotFoundError("Cisco stencil not found.")


def resolve_stencils(spec_stencils):
    paths = []
    for p in spec_stencils:
        expanded = os.path.expandvars(p)
        if os.path.exists(expanded):
            paths.append(expanded)
        else:
            print(f"WARNING: Stencil not found (skipped): {p}")
    return paths


# --fast: Visio does less work per COM call while a page is being drawn
FAST_SETTINGS = (("ScreenUpdating", 0), ("EventsEnabled", 0), ("ShowChanges", False), ("UndoEnabled", False))


class VisioSession:
    def __init__(self, kill_existing=False):
        self.app = None
        self.stencils = []
        self.master_index = {}
        self.saved_settings = []
        self.unique_masters = 0
        pythoncom.CoInitialize()
        print("Connecting to Visio...")
        if kill_existing:
            # Destructive to any other open Visio document: only on explicit request
            print("  --kill-existing-visio set: closing any running Visio process and clearing its recovery folder...")
            subprocess.run(["taskkill", "/IM", "VISIO.EXE", "/F"], capture_output=True)
            time.sleep(1)
            rec = os.path.join(os.environ["LOCALAPPDATA"], "Microsoft", "Visio")
            if os.path.isdir(rec):
                for name in os.listdir(rec):
                    full = os.path.join(rec, name)
                    try:
                        shutil.rmtree(full) if os.path.isdir(full) else os.remove(full)
                    except OSError:
                        pass
            print("  Recovery folder cleared.")
        # Always a separate Visio process, never the user's: an open drawing must not be touched.
        # Dispatch("Visio.Application") would attach to a running Visio, so create the object directly.
        print("  Launching Visio...")
        self.app = dynamic.Dispatch(pythoncom.CoCreateInstance(
            "Visio.Application", None, pythoncom.CLSCTX_LOCAL_SERVER, pythoncom.IID_IDispatch))
        print(f"  Visio {self.app.Version} ready.")
        self.docs = self.app.Documents

    def load_stencils(self, paths):
        print("Loading stencils...")
        for sf in paths:
            st = self.docs.OpenEx(sf, VIS_OPEN_RO_DOCKED)
            self.stencils.append(st)
            print(f"  {os.path.basename(sf)}: {st.Masters.Count} masters")
        # Flat name -> master lookup, first match wins: local names, then universal names
        # (some stencils, e.g. F5's, keep an older NameU: "VELOCITY 4U" = "VELOS 4U")
        for st in self.stencils:
            for i in range(1, st.Masters.Count + 1):
                m = st.Masters.Item(i)
                self.master_index.setdefault(m.Name.lower(), m)
        self.unique_masters = len(self.master_index)
        for st in self.stencils:
            for i in range(1, st.Masters.Count + 1):
                m = st.Masters.Item(i)
                key = (m.NameU or "").lower()
                if key:
                    self.master_index.setdefault(key, m)
        print(f"  {self.unique_masters} unique masters across {len(self.stencils)} stencil(s).")

    def find_master(self, name):
        if not name:
            return None
        return self.master_index.get(str(name).lower())

    def list_masters(self):
        source = {}
        for st in self.stencils:
            st_name = os.path.basename(st.FullName)
            for i in range(1, st.Masters.Count + 1):
                source.setdefault(st.Masters.Item(i).Name.lower(), st_name)
        print("MasterName\tStencil")
        for k in sorted(source):
            print(f"{k}\t{source[k]}")

    def fast_on(self):
        """Apply FAST_SETTINGS, remembering the current values."""
        for name, value in FAST_SETTINGS:
            try:
                old = getattr(self.app, name)
                setattr(self.app, name, value)
                self.saved_settings.append((name, old))
            except (pythoncom.com_error, AttributeError) as exc:
                print(f"WARNING: --fast: could not set {name}: {exc}")

    def fast_off(self):
        """Put the remembered settings back."""
        while self.saved_settings:
            name, old = self.saved_settings.pop()
            try:
                setattr(self.app, name, old)
            except pythoncom.com_error as exc:
                print(f"WARNING: --fast: could not restore {name}: {exc}")

    def close(self):
        """Close the stencils and quit, unless a drawing this script did not open is in this Visio
        (Windows can open a double-clicked file here while a build is running)."""
        self.fast_off()
        for st in self.stencils:
            try:
                st.Close()
            except (pythoncom.com_error, AttributeError):
                pass
        self.stencils = []
        if self.app is not None:
            try:
                if not any(self.docs.Item(i).Type == 1 for i in range(1, self.docs.Count + 1)):   # 1 = drawing
                    self.app.Quit()
                else:
                    self.app.AlertResponse = 0
                    print("  Left Visio running: another drawing is open in it.")
            except (pythoncom.com_error, AttributeError):
                pass
        self.docs = None
        self.app = None
        pythoncom.CoUninitialize()
