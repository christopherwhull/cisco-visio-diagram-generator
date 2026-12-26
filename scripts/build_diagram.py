"""
Cisco Visio diagram builder template.
Copy and modify this script for each diagram task.
Requires: pip install vsdx
"""
import os
import vsdx
from datetime import date

# --- Configuration ---
OUTPUT_PATH = "diagram-output.vsdx"
STENCIL_BASE = os.path.join(os.path.expanduser("~"), r"Documents\My Shapes\Cisco")

# Common stencil paths — adjust if Cisco stencils are elsewhere
STENCILS = {
    "campus_lan":  f"{STENCIL_BASE}\\Cisco_Campus_LAN.vssx",
    "routers":     f"{STENCIL_BASE}\\Cisco_Routers.vssx",
    "security":    f"{STENCIL_BASE}\\Cisco_Security.vssx",
    "data_center": f"{STENCIL_BASE}\\Cisco_Data_Center.vssx",
    "wireless":    f"{STENCIL_BASE}\\Cisco_Wireless.vssx",
    "topology":    f"{STENCIL_BASE}\\Cisco_Network_Topology.vssx",
}

# Link colors (hex)
LINK_COLORS = {
    "routed":    "#003087",
    "trunk":     "#E07000",
    "access":    "#808080",
    "mgmt":      "#7030A0",
    "wan":       "#C00000",
    "internet":  "#800000",
    "wireless":  "#00B0F0",
}


def build_topology_diagram(devices, links):
    """
    Build a network topology diagram.

    devices: list of dicts with keys:
        - name (str): hostname
        - ip (str): mgmt IP
        - model (str): device model
        - stencil (str): key from STENCILS dict
        - master (str): master shape name in stencil
        - x (float): x position in inches
        - y (float): y position in inches

    links: list of dicts with keys:
        - from_device (str): hostname
        - to_device (str): hostname
        - type (str): key from LINK_COLORS
        - label (str): link label text
    """
    with vsdx.VisioFile() as visio:
        page = visio.get_page(0)
        page.name = "Network Topology"

        shape_map = {}

        # Place devices
        for dev in devices:
            stencil_path = STENCILS[dev["stencil"]]
            master = visio.load_master_page(stencil_path, dev["master"])
            shape = page.add_master(master, x_pos=dev["x"], y_pos=dev["y"])
            shape.text = f"{dev['name']}\n{dev['ip']}"
            shape_map[dev["name"]] = shape

        # Draw links
        for link in links:
            src = shape_map[link["from_device"]]
            dst = shape_map[link["to_device"]]
            connector = page.connect_shapes(src, dst, label=link.get("label", ""))
            connector.set_line_color(LINK_COLORS.get(link["type"], "#000000"))

        output = OUTPUT_PATH.replace(".vsdx", f"-{date.today()}.vsdx")
        visio.save_vsdx(output)
        print(f"Saved: {output}")


# --- Example usage ---
if __name__ == "__main__":
    devices = [
        {
            "name": "CORE-9500-01",
            "ip": "10.0.0.1",
            "model": "Catalyst 9500",
            "stencil": "campus_lan",
            "master": "Catalyst 9500 Series",
            "x": 4.0, "y": 1.5
        },
        {
            "name": "ASA-01",
            "ip": "10.0.0.2",
            "model": "ASA 5516-X",
            "stencil": "security",
            "master": "ASA 5500-X Series",
            "x": 4.0, "y": 0.5
        },
    ]

    links = [
        {
            "from_device": "ASA-01",
            "to_device": "CORE-9500-01",
            "type": "routed",
            "label": "Gi0/0 — Gi1/0/48\n10.0.0.0/30"
        },
    ]

    build_topology_diagram(devices, links)
