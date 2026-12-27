# Diagram Type Layouts and Conventions

Layout patterns aligned with `scripts/CiscoVisioDiagram.ps1` and `scripts/cisco_visio/`.

## Network Topology (L2/L3 & Campus)

**Page**: Tabloid landscape (`17" x 11"`, `paperKind: 5`) for campus/large sites, or `9" x 6.5"` for compact branch tabs.

**Layout pattern** (top to bottom):
```
[ WAN / Internet clouds ]       (labelSide: "inside", labelColor: "black", fromSide: "middle")
           |
[ Edge routers / ASA HA ]       (ha link type between failover pairs)
           |
[ Core / Distro switches ]      (fhrp[] ring for HSRP/VRRP/GLBP pairs)
       /       \
[ Access switches ]             (PoE totals auto-appended from downstream poeW)
   /    \     /    \
[ APs / Workstations / Phones ] (labelSide: "below" on bottom row)
```

**Conventions**:
- Use manual `x`/`y` coordinates or omit `x`/`y` with `tier` for automatic tier-band layout (`samples/Tier-Auto-Layout.json`).
- **Cross-Connected Redundant Pairs:** When wiring two upper HA/redundant devices to two lower devices (e.g. Router pair ↔ Core pair, or Core pair ↔ Distribution pair), align the pairs vertically, draw vertical links (`labelPos: 0.50`) plus crossing `diagonal: true` links with staggered `labelPos` (`0.30` / `0.70` or `0.33` / `0.67`), and add horizontal `portchannel` or `ha` peer links between each pair. Place device labels on the open outer sides (or center corridor between two pods).
- Use `aPort`/`zPort` and `aIp`/`zIp` on connectors; `routed` and `wan` links combine `Interface IP(CIDR)` on one line per end.
- Use `labelPos: 0.33` / `0.67` on crossing link pairs and `labelStack: true` on short horizontal links.
- Draw tier background zones using `textBoxes[]` with `id` starting with `tier-` (sent behind all shapes during z-order).
- Generate VLAN/SSID tables automatically with `vlans[]`, `ssids[]`, and a text box using `"generateFrom": "vlans-ssids"`.

## Rack Elevation (`"type": "rack"`)

**Page**: Tabloid landscape (`17" x 11"`) with multiple racks standing side by side on a common floor line (auto-scaled to fit height and width). Sample: `samples/Rack-Elevation.json`.

**Layout pattern** (EIA-310 standard — **U1 at the bottom**, U42/U24 at the top):
```
U42 - Patch panels / Fiber panels
U40 - Core / Access switches (real Cisco faceplates)
U36 - Firewalls / Routers / WLC / F5 BIG-IP
...
U1  - UPS / bottom PDU
```

**Conventions**:
- Specify `"u"` as the **lowest** rack unit occupied (`u: 1, ru: 2` occupies U1–U2).
- Use real front/rear product faceplates from `references/rack-masters.tsv` (Cisco) and `references/f5-rack-masters.tsv` (F5), adding required stencil paths to `stencils[]`.
- Keep native aspect ratio on all faceplates; set `"ru"` explicitly for masters with tall antennas (e.g. `C8300-1N1S-6G Front`) or F5 `r10000` (`"ru": 2`).
- Reuse front racks on a rear page via `"face": "rear"` and `"racksFrom": "<frontPageName>"`.
- Use `"racksCsv"` to place devices or enrich Visio Shape Data (asset tags, serial numbers, install/decom dates).

## WAN / SD-WAN Overlay

**Page**: Tabloid landscape (`17" x 11"`). Sample: `samples/SD-WAN-Overlay.json`.

**Layout pattern** (3 horizontal bands):
```
[ vManage ]       [ vBond (offset Y) ]       [ vSmart ]    (control plane: dotted gray)
         \                 |                 /
  [ MPLS Cloud ]   [ Biz-Internet ]   [ LTE Cloud ]        (underlay: TLOC-colored wan links)
         /                 |                 \
  [ cEdge-HQ ] ==== [ cEdge-Branch1 ] ==== [ cEdge-Branch2 ] (overlay: dashed teal IPsec)
```

**Conventions**:
- Use `linkType: "control"` (DTLS/TLS) to controllers, `linkType: "wan"` + `tloc` for color-coded underlays, and `linkType: "overlay"` for edge-to-edge IPsec tunnels.
- Set `bandwidth` on every data circuit and overlay tunnel, and `diagonal: true` so crossing links stay distinct.
- Set `diagram.legendUsedOnly: true` so the legend displays only the transports and link types used on the page.
- Offset `vBond` vertically so the `vManage`–`vSmart` control line does not pass through it.

## Wireless

**Page**: Branch (`9" x 6.5"`) or Tabloid landscape (`17" x 11"`).

**Layout pattern**:
- Logical hierarchy: `Core/Distro` -> `WLAN controller` (Catalyst 9800 HA pair using `ha` link) + `Access PoE switches` -> `AccessPoint` nodes (`poeW` set on each AP so upstream switches display cumulative PoE watts).

**Conventions**:
- Put AP labels `labelSide: "below"` on the bottom row.
- Include `ssids[]` + `vlans[]` with `"generateFrom": "vlans-ssids"` to render the SSID-to-VLAN table automatically.
- Use `linkType: "wireless"` (teal) for CAPWAP / wireless links.
