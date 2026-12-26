"""Colours and line styles shared by every page type (same values as the PowerShell script)."""


def to_vis_bgr(hex_color: str) -> str:
    """'#RRGGBB' -> Visio formula 'RGB(r,g,b)'."""
    h = hex_color.lstrip("#")
    return f"RGB({int(h[0:2], 16)},{int(h[2:4], 16)},{int(h[4:6], 16)})"


def themeguard(hex_color: str) -> str:
    return f"THEMEGUARD({to_vis_bgr(hex_color)})"


LINK_STYLE = {
    "routed":      {"color": "#003087", "weight": "2 pt",    "dash": False},
    "trunk":       {"color": "#E07000", "weight": "1.5 pt",  "dash": False},
    "access":      {"color": "#808080", "weight": "1 pt",    "dash": False},
    "wan":         {"color": "#C00000", "weight": "2 pt",    "dash": False},
    "management":  {"color": "#7030A0", "weight": "0.75 pt", "dash": True},
    "wireless":    {"color": "#00B0F0", "weight": "1 pt",    "dash": False},
    "portchannel": {"color": "#C55A11", "weight": "1.5 pt",  "dash": False},
    "ha":          {"color": "#00A651", "weight": "1.5 pt",  "dash": True},
    # SD-WAN: IPsec data-plane tunnel between edges, DTLS/TLS control connection to controllers
    "overlay":     {"color": "#008B8B", "weight": "1.5 pt",  "dash": True, "pattern": "2"},
    "control":     {"color": "#7F7F7F", "weight": "1 pt",    "dash": True, "pattern": "3"},
    "default":     {"color": "#808080", "weight": "1 pt",    "dash": False},
}

# SD-WAN transport (TLOC) colours, keyed by Cisco SD-WAN colour keyword (insertion order kept)
TLOC_STYLE = {
    "mpls":            {"hex": "#7030A0", "name": "MPLS"},
    "biz-internet":    {"hex": "#C00000", "name": "Business internet"},
    "public-internet": {"hex": "#E46C0A", "name": "Public internet"},
    "lte":             {"hex": "#00A651", "name": "LTE"},
    "metro-ethernet":  {"hex": "#2E75B6", "name": "Metro Ethernet"},
    "private1":        {"hex": "#8B5A2B", "name": "Private 1"},
    "private2":        {"hex": "#5B9BD5", "name": "Private 2"},
    "gold":            {"hex": "#BF9000", "name": "Gold"},
    "silver":          {"hex": "#A6A6A6", "name": "Silver"},
}

TIER_FILL = {
    "core": "#BDD7EE", "distribution": "#E2EFDA", "access": "#FFFF99", "wan": "#FFE0E0",
    "dmz": "#FCE4D6", "datacenter": "#EAD1DC", "management": "#F2F2F2", "default": "#F2F2F2",
}
