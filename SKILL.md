---
name: cisco-visio
description: >
  Generates Cisco-centric Visio diagrams (.vsdx) using Visio COM automation and the user's
  installed Cisco stencils. Use this skill whenever the user wants to create or modify a
  network diagram, topology map, rack diagram, WAN diagram, or wireless layout in Visio
  format. Triggers on: "draw a diagram", "create a visio", "make a topology", "rack diagram",
  "network map", "visio diagram", "cisco diagram", "draw the network", "diagram this", or any
  request involving network layout, device placement, or connectivity visualization.
---

# Cisco Visio Diagram Skill

Generates `.vsdx` Visio files using **Visio COM automation** (PowerShell driving Visio
directly). Cisco stencil shapes are placed with `Page.Drop()` — no XML editing, no ZIP
manipulation. The result is a fully native Visio file with real Cisco icons.

## Requirements

- Windows with Microsoft Visio desktop installed and licensed
- PowerShell 5.1 or 7
- Cisco stencil: `CISCONETWORKSHAPES_M.VSSX` (checked automatically at two locations)

## Diagram types supported

| Type | Use for |
|------|---------|
| Network topology (L2/L3) | Routers, switches, firewalls, ASA, links with IP/VLAN labels |
| WAN / SD-WAN | Site-to-site, MPLS clouds, internet edge |
| Wireless | AP placement, 9800 WLC, RF zones |
| Data center | Nexus, UCS, server racks |

Read `references/diagram-types.md` for layout patterns and conventions per type.

## How to build a diagram

### Step 1 — Gather intent

Ask the user (or infer from context):
- Devices in scope and how they connect
- IP addresses, VLANs, interface names if labeling links
- Output path for the `.vsdx` file

### Step 2 — Write the JSON spec

Create a spec file following the format in `references/spec-schema.md`.

Key fields per node:
- `id` — unique identifier (letters, numbers, hyphens)
- `master` — exact Cisco stencil master name from `references/stencil-map.md`
- `label` — displayed text (use `\n` for hostname + IP on separate lines)
- `x`, `y` — position in inches from top-left of page
- `width`, `height` — shape size in inches (typical Cisco icon: 1.0 × 0.75)
- `tier` — `core`, `distribution`, `access`, `wan`, `dmz`, `datacenter`, `management`

Key fields per connector:
- `from`, `to` — node IDs to connect
- `linkType` — `routed`, `trunk`, `access`, `wan`, `management`, `wireless`, `portchannel`
- `label` — optional interface/VLAN annotation

See `samples/branch-office-spec.json` for a complete working example.

### Step 3 — Run the script

```powershell
powershell -ExecutionPolicy Bypass -File `
  "C:\Users\chris\Projects\.claude\skills\cisco-visio\scripts\New-CiscoVisioDiagram.ps1" `
  -SpecPath "path\to\spec.json" `
  -OutputPath "path\to\output.vsdx" `
  -PreviewPath "path\to\preview.png"
```

Add `-Force` to overwrite an existing file. Add `-Visible` to watch Visio draw the diagram.

The script:
1. Opens `CISCONETWORKSHAPES_M.VSSX` read-only via COM
2. Creates a new blank document and sets page size
3. Places each node using `Page.Drop(master, x, y)` — real Cisco icons
4. Draws connectors with `ConnectorToolDataObject`, glued to shapes
5. Colors connectors per `references/color-guide.md`
6. Saves, exports a PNG preview, then reopens to verify shape count

### Step 4 — Deliver

Tell the user:
- Path to the `.vsdx` file
- Path to the PNG preview
- Any nodes that fell back to rectangles (master name not found in stencil)

## Stencil master names

See `references/stencil-map.md` for the full list. Common ones:

| Device | Master name |
|--------|------------|
| ISR 4000 | `ISR 4000 Series` |
| ASR 1000 | `ASR 1000 Series` |
| Catalyst 9300 | `Catalyst 9300 Series` |
| Catalyst 9200 | `Catalyst 9200 Series` |
| ASA 5500-X | `ASA 5500-X Series` |
| Catalyst 9800-40 | `Catalyst 9800-40` |
| AP 9100 | `Catalyst 9100 Access Point` |
| Nexus 9300 | `Nexus 9300 Series` |
| Generic cloud | `Cloud` |
| Internet | `Internet` |
| PC | `PC` |
| IP Phone | `IP Phone` |

## Link colors (auto-applied by linkType)

| linkType | Color |
|----------|-------|
| `routed` | Dark blue #003087 — 2pt |
| `trunk` | Orange #E07000 — 1.5pt |
| `access` | Gray #808080 — 1pt |
| `wan` | Red #C00000 — 2pt |
| `management` | Purple #7030A0 — 0.75pt dashed |
| `wireless` | Teal #00B0F0 — 1pt |
| `portchannel` | Dark orange #C55A11 — 1.5pt |
