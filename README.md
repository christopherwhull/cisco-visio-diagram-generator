# Cisco Visio Diagram Generator

A PowerShell script (with a feature-matched Python `pywin32` port) that generates multi-page Cisco and F5 network topology and rack-elevation diagrams (`.vsdx`) from a structured JSON specification, using native Visio COM automation and official vendor stencils.

![Sample campus network diagram: two ISPs, firewalls, routers, distribution and access switches, and wireless access points](docs/readme-sample.png)

*Sample output: the `ACCESS-01` page of [`samples/Company-Network-Branch-Offices.json`](samples/Company-Network-Branch-Offices.json).*

## Features

- **Post-render defect validation (`validate.py`)** — pure OOXML checks after every build/clone for `OUT_OF_BOUNDS`, `UNGLUED_CONNECTOR`, `OVERLAP`, `CONNECTOR_LABEL_COLLISION`, `CONNECTOR_OCCLUSION`, `TEXT_OVERFLOW`, `LOW_CONTRAST_TEXT`, and `FALLBACK_SHAPE`
- **draw.io export (`drawio.py`)** — turns a spec or generated `.vsdx` into an editable `.drawio` file with links attached, connectors behind the icons, and labels that move with their devices
- **Multi-page diagrams** — one tab per branch/site, all from a single JSON spec
- **A/Z end connector labels** — each link shows port, IP, and gateway for both endpoints
- **Clean device labels** — name/IP sit beside each icon (`labelSide`), never on it, and never bend links
- **HA links** — `ha` link type (green dashed) for firewall/router failover pairs; its legend row appears only on pages that use it
- **SD-WAN overlay** — `overlay` (IPsec tunnel) and `control` (DTLS/TLS) link types, underlay links coloured by TLOC transport, legend rows only for what the page uses
- **HSRP / VRRP / GLBP pairs** — dashed ring and caption around each redundant gateway pair, role/priority in member labels, group numbers and names in the VLAN table
- **Rack elevations (Cisco & F5)** — `"type": "rack"` pages draw front/rear rack views with real Cisco & F5 faceplates, CSV asset import into Visio Shape Data, patch panels, PDUs and UPS blocks, U usage, and overlap/range warnings
- **Tier-based auto-layout** — omit `x`/`y` on nodes with a `tier` to place and space devices automatically across horizontal tier bands
- **Node notes / callouts** — attach config snippets or reminders (`notes`) as Consolas callout boxes with dashed leaders and Shape Data
- **Structured VLAN & SSID tables** — defined as JSON arrays, rendered automatically
- **Devices move as one object** — each icon is grouped with its name label and its note callout (`group_device_<id>`), and links stay attached when you drag the group. Click once for the group and again for the icon to see its Shape Data
- **Faster Visio builds** — `--fast` (Python) or `-Fast` (PowerShell) turns off Visio's screen updates, events and undo while drawing; sample builds finished about a quarter to a half sooner, with the same result (pages with many links gain least)
- **Racks move as one object** — each rack's frame, equipment and labels are one group (`group_rack_<id>`) with its proportions locked
- **Optional row groups** — `diagram.groupRows: true` also groups each horizontal row of same-tier devices, so a whole access or core row moves together
- **PoE budget totals** — calculates and displays cumulative PoE watts as a line in each switch's name label
- **Branch info box** — dynamic top-right panel rendered from JSON fields
- **Document footer** — file path (maskable via `-PublicPaths`), creation date, script run time, project metadata
- **Connection legend** — colored line swatches matching actual connector styles; custom entries supported
- **Fully JSON-driven layout** — every auto-placed element (title, info box, legend, footer) has pixel-exact overrides with hardcoded defaults
- **Style overrides** — colors and font sizes per element via `diagram.style`
- **Show/hide toggles** — suppress any panel per page via `diagram.show`
- **Print setup** — tabloid landscape fit-1×1 by default; paper size, orientation, scale all JSON-driven

## Requirements

| Mode | Component | Minimum | Notes |
|------|-----------|---------|-------|
| **COM-less (`build_ooxml.py`)** | **Python** | 3.10+ | Python standard library only — builds topology & rack `.vsdx` files from `.vssx` stencils in ~0.05–0.70s with **no Desktop Visio required**. Tested on Windows; macOS and Linux are not supported yet because the Cisco stencil lookup uses Windows folders. |
| **COM-less (`clone.py`)** | **Python + `vsdx`** | 3.10+ / `vsdx>=0.6.0` | Duplicates archetype tabs and patches objects/Shape Data from JSON and/or CSV without Desktop Visio. |
| **COM (`CiscoVisioDiagram.ps1` / `cisco_visio`)** | **PowerShell** | 5.1 | Declared via `#Requires -Version 5.1`. Ships with Windows 10/11. PowerShell 7 also works. |
| **COM mode** | **Microsoft Visio** | 2016 (16.0) | Desktop app (Standard or Professional) required only for COM builds, legacy binary `.vss` stencils, per-page PNG export, and `build_stencils.py`. |
| **COM mode** | **Windows** | 10 / Server 2016 | COM automation is Windows-only. |

**Tested on:** Visio Professional 2024 (LTSC, 64-bit), version 16.0.20729, on Windows 11 Pro. Visio 2016, 2019, 2021 and the Microsoft 365 desktop app share the same 16.0 major version and are expected to work, but have not been tested.

**Also tested with draw.io:** draw.io Desktop 33.0.9 on Windows. To edit a diagram in draw.io, use the [draw.io export](#drawio-export) instead of opening the `.vsdx` directly: draw.io's own import puts connectors on top of the device icons. `.vsdx` files from `build_ooxml.py` built before commit `360c09a` import as an empty page; rebuild them first.

### Cisco stencil — `CISCONETWORKSHAPES_M.VSSX`

The script checks two paths in order:

```
C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX
%USERPROFILE%\Documents\My Shapes\Cisco\CISCONETWORKSHAPES_M.VSSX
```

The first path is populated automatically by a Click-to-Run / Microsoft 365 Visio install.  
If you have a standalone or older install, create the `Cisco\` subfolder under `My Shapes` and copy the file there.  
The stencil is a free download from [cisco.com](https://www.cisco.com/c/en/us/products/visio-stencil-listing.html).

### Quick install & setup

Run the setup script on a fresh clone to install the bundled grouped & locked rack `.vssx` stencils into Visio's `My Shapes\Cisco\Rack-Resources\`, check prerequisites, and (optionally) create a local `.venv` from `requirements.txt`:

```powershell
# Install bundled rack stencils + verify prerequisites
powershell -ExecutionPolicy Bypass -File .\scripts\Install-CiscoVisio.ps1

# Also create local .venv with vsdx + pywin32 (for Python COM / cloner / stencil builder)
powershell -ExecutionPolicy Bypass -File .\scripts\Install-CiscoVisio.ps1 -SetupPython
```

### Directory layout

```
cisco-visio-diagram-generator\
├── requirements.txt                ← Python deps (vsdx + pywin32; build_ooxml uses stdlib only)
├── scripts\
│   ├── Install-CiscoVisio.ps1      ← installs rack .vssx stencils + optional .venv setup
│   ├── CiscoVisioDiagram.ps1       ← default PowerShell COM generator
│   ├── cisco_visio\                ← Python COM port + non-COM OOXML (build_ooxml), cloner (clone), draw.io export (drawio), stencil builder (build_stencils)
│   └── compare_vsdx.py             ← PowerShell ↔ Python parity checker
├── resources\                      ← grouped & locked rack .vssx stencils (Rack-Frames, Rack-Components, Sample-Racks)
├── references\                     ← schema, color guide, stencil & rack master indexes
├── samples\                        ← sample topology, SD-WAN, rack, auto-layout & clone manifests
└── docs\                           ← GitHub Pages site, preview PNGs, and demo videos
```

Missing output directories for `-OutputPath` / `--output` are created automatically. *(Legacy pre-COM prototype scripts `build_branch_diagram.py`, `build_diagram.py`, and `circle_test.py` in `scripts\` are deprecated.)*

## Usage

```powershell
.\scripts\CiscoVisioDiagram.ps1 `
    -SpecPath  "samples\Company-Network-Branch-Offices.json" `
    -OutputPath "output\diagram.vsdx"
```

The output filename is auto-timestamped. If the spec has a `site.name`, that becomes the filename base.

**Python port (cv-12).** `scripts/cisco_visio/` is a Python version driving the same Visio COM
API through pywin32 (`pip install pywin32`). It covers every page type: topology pages (nodes,
connectors, PoE, FHRP rings, tier auto-layout, node notes, legend), rack pages (Cisco and F5 masters,
rear views, shape data) and rack CSV import, and matches the PowerShell output across nine
samples (`Company-Network-Branch-Offices`, `SD-WAN-Overlay`, `Campus-Network-Sample`, `Three-Device-Test`,
`Tier-Auto-Layout`, `Rack-Elevation`, `Rack-From-CSV`, `IDF-Feed-Rack`, and `Enterprise-12-Sites`). Run it from `scripts\`:
`python -m cisco_visio --spec ..\samples\SD-WAN-Overlay.json --output out\sdwan.vsdx --public-paths`.
`scripts/compare_vsdx.py ref.vsdx cand.vsdx` checks the two versions shape by shape (geometry, style, text, alt text, and shape data).

**Fast non-COM from-scratch builder (`scripts/cisco_visio/build_ooxml.py`).** Generates topology
**and** `"type": "rack"` `.vsdx` files directly from the exact same JSON specs in pure OOXML
without launching Visio (~0.05–0.70s vs. minutes over COM), extracting real Cisco & F5 masters
from `.vssx` stencils and sharing the same layout engine (tier/row auto-layout, PoE totals, FHRP
rings, node notes callouts, SD-WAN overlays, VLAN/SSID tables, rack elevations with Cisco & F5
front/rear `User.ShowBack` faceplates, `racksFrom`, `racksCsv` with real Visio dates, legend,
footer, and `node.data` Shape Data):

```powershell
python -m cisco_visio.build_ooxml --spec ..\samples\Campus-Network-Sample.json --output out\campus.vsdx --no-timestamp --public-paths
python -m cisco_visio.build_ooxml --spec ..\samples\Rack-Elevation.json --output out\racks.vsdx --public-paths
```

*(Only legacy binary `.vss` stencils require the COM generators unless converted to `.vssx`.)*

**Fast non-COM template cloner (`scripts/cisco_visio/clone.py`).** Once an archetype `.vsdx`
template is built (with COM or `build_ooxml`), `cisco_visio.clone` uses `python-vsdx` (`pip install vsdx`) to
duplicate tabs and patch device labels, connectors (matched by shape name or `from->to` Shape Data),
VLAN/SSID tables, info boxes, footers, and Visio Shape Data (`Prop.*`) directly in OOXML without
opening Visio. Accepts JSON (`--spec`), CSV (`--csv`), or both:

```powershell
python -m cisco_visio.clone --template out\campus.vsdx --spec ..\samples\Clone-Sites-Sample.json --csv ..\samples\Clone-Sites-Sample.csv --output out\sites.vsdx --public-paths
```

### draw.io export

`scripts/cisco_visio/drawio.py` writes an editable `.drawio` file from a JSON spec or an existing generated
`.vsdx`, all pages included. Links stay attached when you move a device, connectors stay behind the icons, and
each device's name label and note move with its icon. It needs [draw.io Desktop](https://github.com/jgraph/drawio-desktop/releases)
(found through `--drawio-exe`, `DRAWIO_EXE`, `PATH`, or the usual install folders); Visio is not used.

```powershell
python -m cisco_visio.drawio --spec ..\samples\SD-WAN-Overlay.json --output out\sdwan.drawio --public-paths
python -m cisco_visio.drawio --input out\campus.vsdx --output out\campus.drawio
```

![SD-WAN overlay open in draw.io Desktop with router DC-CEDGE1 selected and its device data shown in the Data panel](docs/preview-drawio.png)

Device data carries over too: select a device and choose **Data** from the dropdown at the top of the right panel.

With `--spec`, the `.vsdx` is also saved next to the `.drawio`. An existing output file is overwritten. Space-padded
table columns stay aligned when the text box uses a monospace `fontName`.

### Validation and rack stencils

**Post-render defect validation (`scripts/cisco_visio/validate.py`, cv-06).** Pure Python stdlib
OOXML validator that runs automatically after `build_ooxml`, `clone`, `cisco_visio`, and
`CiscoVisioDiagram.ps1` (disable with `--no-validate` / `-NoValidate`, or enforce zero warnings with
`--strict-validate`). Checks every page for `OUT_OF_BOUNDS`, `UNGLUED_CONNECTOR`, `OVERLAP`,
`CONNECTOR_LABEL_COLLISION`, `CONNECTOR_OCCLUSION`, `TEXT_OVERFLOW`, `LOW_CONTRAST_TEXT`, and
`FALLBACK_SHAPE`:

```powershell
python -m cisco_visio.validate out\campus.vsdx
```

**Grouped & locked rack resource stencils (`scripts/cisco_visio/build_stencils.py`).** Reusable
`.vssx` stencils under `resources/` (also copied to `%USERPROFILE%\Documents\My Shapes\Cisco\Rack-Resources\`):
- `resources/Rack-Frames.vssx` — 12U, 24U, 42U, 45U, 48U EIA-310 rack cabinets (1:10 scale, matching Cisco drop scale)
- `resources/Rack-Components.vssx` — 13 grouped & locked 19" hardware masters (patch/fiber panels, cable managers, blanks, shelf, PDU, UPS, generic 1U/2U)
- `resources/Sample-Racks.vssx` — 8 populated Front/Rear sample racks packaged as single drag-and-drop Visio Masters

Every master has outer group protection (`LockGroup`, `LockWidth`, `LockHeight`, `LockAspect`,
`LockRotate`, `LockTextEdit`, `SelectMode=0`) and locked sub-shapes (`LockMoveX/Y`, `LockDelete`,
`LockSelect`, `LockFormat`). Rebuild or package any rack JSON spec:

```powershell
python -m cisco_visio.build_stencils --out-dir ..\resources --install-my-shapes
python -m cisco_visio.build_stencils --from-spec ..\samples\Rack-Elevation.json --output ..\resources\Sample-Racks.vssx --install-my-shapes
```

Building images to publish? Add `-PublicPaths`: the footer's Path line then shows
`C:\Users\johnsmith\...` instead of your real profile folder (`-PublicUser <name>` changes the name).

The script always starts its own copy of Visio, so drawings you already have open are not
touched. Add `-KillExistingVisio` only if you need to force-close a hung
Visio process and clear its recovery folder first — this discards unsaved work in *any* open
Visio document, including another user's session on a shared machine, so it's off unless you
explicitly ask for it.

## JSON Spec Structure

```json
{
  "site":    { "name": "...", "code": "...", "noc": "...", "emergency": "..." },
  "project": { "name": "...", "start": "...", "end": "...", "funded": "...",
               "clientAcceptance": "...", "designAcceptedBy": "..." },
  "pages": [
    {
      "diagram":    { "title": "...", "pageName": "...", "pageWidthIn": 9, "pageHeightIn": 6.5 },
      "branchInfo": { "name": "...", "code": "...", "address": "...", "noc": "...", "emergency": "..." },
      "nodes":      [ { "id": "isr", "master": "Router", "label": "ISR4331\n10.1.0.1",
                        "x": 2.95, "y": 0.65, "width": 0.35, "height": 0.27,
                        "tier": "wan", "fontSize": 6 } ],
      "connectors": [ { "from": "internet", "to": "isr", "linkType": "wan",
                        "aPort": "ISP-GE", "aIp": "203.0.113.1/30",
                        "zPort": "Gi0/0/0", "zIp": "203.0.113.2/30" } ],
      "vlans":      [ { "id": 10, "name": "Users", "subnet": "10.1.10.0/24", "gw": "10.1.10.1" } ],
      "ssids":      [ { "name": "Corp-Secure", "vlan": 30, "security": "WPA3-Ent", "band": "5GHz" } ],
      "textBoxes":  [ { "id": "vlan-ssid-table", "x": 0.4, "y": 0.4,
                        "width": 3.5, "height": 2.75, "fontSize": 6,
                        "bgColor": "#F0F7ED", "generateFrom": "vlans-ssids" } ]
    }
  ]
}
```

### Node fields
| Field | Description |
|---|---|
| `id` | Unique identifier (letters, numbers, hyphens) |
| `master` | Stencil master name — case-insensitive; see `references/master-index.json` |
| `label` | Shape label — use `\n` for multi-line |
| `x`, `y` | Position in inches from top-left of page. Optional with `tier`: the node is placed in its tier's band |
| `width`, `height` | Shape size in inches |
| `tier` | Fallback rectangle color (see tiers below), and the band for a node without `y`: one band per tier used, top to bottom wan > dmz > core > distribution > access > datacenter > management (`diagram.tierOrder` overrides). See `samples/Tier-Auto-Layout.json` |
| `notes` | Optional note in a callout box beside the node (string or array of lines), with a dashed leader. `notesSide` (below / above / left / right), `notesOffset`, `notesWidth`, `notesFontSize` |
| `data` | *(PowerShell)* Arbitrary key/value object written as Visio Shape Data rows on the node (e.g. `Room`, `Rack`, `Asset Tag`, `Serial Number`) |
| `fontSize` | Label font size in pt (default `9`) |
| `poeW` | PoE watts drawn — summed and shown in the upstream switch's name label |
| `labelSide` | `outer` (default — left or right of the icon, away from the page centre), `left`, `right`, `above`, `below`, or `inside` (white text centred on the shape; use `labelColor: black` on clouds) |
| `labelInside` | Legacy — `true` equals `"labelSide": "inside"` |

### Node tiers (control background color)
`wan` · `dmz` · `core` · `distribution` · `access` · `datacenter` · `management`

### Connector link types (control line color/weight)
`wan` · `routed` · `trunk` · `access` · `wireless` · `management` · `portchannel` · `ha` · `overlay` · `control`

### Connector fields
| Field | Description |
|---|---|
| `aPort` / `zPort` | Interface name on A (from) / Z (to) end |
| `aIp` / `zIp` | IP address or mode (Trunk, VLAN N) |
| `aGw` / `zGw` | Gateway IP (routed links) |
| `diagonal` | `true` for a straight center-to-center line behind the icons (an explicit `fromSide` still sets the A end) |
| `fromSide` | `"left"` or `"right"` to offset the A-end attachment point; `"center"` for bottom-centre; `"middle"` to start at the shape centre (use on clouds) |
| `labelStack` | `true` to stack the A and Z labels on two lines even on a horizontal link — for short horizontal gaps |
| `bandwidth` | Circuit or tunnel speed, e.g. `"500 Mbps"` — shown on the middle line between the A and Z labels (or as an extra line), and stored in the connector's Shape Data |
| `tloc` | SD-WAN transport colour for an underlay link (`mpls`, `biz-internet`, `lte`…) — sets the line colour and adds a legend row |
| `color` | Hex line colour override, e.g. `"#008B8B"` |
| `labelPos` | `0`-`1` fraction along the connector to move the label — use e.g. `0.33`/`0.67` on a crossing pair so the two labels don't overlap at the intersection |

For `linkType: "routed"` or `"wan"` with both `aPort`/`aIp` (and/or `zPort`/`zIp`) set, the label renders as
`Interface IP(CIDR)` on one line per end, with a blank line between the A and Z ends. Other link
types keep the interface name and IP/mode (`Trunk`, `VLAN N`) on separate lines.

### SD-WAN overlay
Draw controllers, transports and edges on one page (see `samples/SD-WAN-Overlay.json`):

- `linkType: "overlay"` — IPsec data-plane tunnel between edges (teal, dashed). Put the transports in `label`, e.g. `"IPsec: mpls, biz-internet"`.
- `linkType: "control"` — DTLS/TLS control connection to vManage / vBond / vSmart (gray, dotted).
- `tloc` on an underlay (`wan`) link — colours the line by transport and adds an "Underlay: …" legend row:
  `mpls` purple, `biz-internet` red, `public-internet` orange, `lte` green, `metro-ethernet` blue, `private1`, `private2`, `gold`, `silver`.
- `bandwidth` on any connector — circuit speed on underlay links (`"500 Mbps"`), or the bottleneck on a tunnel (`"up to 300 Mbps"`); drawn between the A and Z labels.
- `color` on any connector — hex override for its line colour.
- `diagram.linkEntry: "zone"` — links that change `tier` (and ISP cloud to router links) meet devices at the top/bottom; same-tier links meet them at the sides. Default `"center"`.
- `diagram.groupRows: true` — each horizontal row of devices with the same `tier` also becomes one group (`group_row_<tier>_<n>`) holding the device groups. Default `false`.
- `diagram.legendUsedOnly: true` — the legend lists only the link types the page uses. The legend box grows to fit its rows.
- `fontName` on a text box (e.g. `"Consolas"`) — a monospace font keeps space-padded table columns aligned.

The Cisco stencil has no SD-WAN controller icons; the sample uses `Network management` (vManage), `Directory server` (vBond) and `Software based server` (vSmart). Use `diagonal: true` on overlay and underlay links so they cross instead of sharing right-angle routes.

### HSRP / VRRP / GLBP (`fhrp`)

A page-level `fhrp` array marks redundant gateway pairs. Each entry draws a dashed blue ring around
its members with a caption ("HSRP groups 10, 20, 30 +4"), adds a role line to each member's label
("HSRP Active (110)") and adds an HSRP column to the VLAN table listing each VLAN's group and name.

```json
"fhrp": [{
  "protocol": "HSRP",
  "members": [ { "node": "dist1", "role": "active",  "priority": 110 },
               { "node": "dist2", "role": "standby", "priority": 100 } ],
  "groups":  [ { "id": 10, "vlan": 10, "name": "USERS-GW", "vip": "10.10.10.1" } ]
}]
```

Optional: `label` (caption text), `captionPos` (`bottom`/`top`), `color`, `padding`, `fontSize`.
Full field reference: [references/spec-schema.md](references/spec-schema.md).

### Rack elevations (`"type": "rack"`)

A rack page has `racks[]` instead of nodes and connectors. Each item sits on its lowest rack unit
(`u`, U1 at the bottom) and is either a Cisco front-panel master or a generic block
(`patch-panel`, `fiber-panel`, `cable-manager`, `blank`, `shelf`, `pdu`, `ups`, `generic`):

```json
{ "type": "rack",
  "diagram": { "title": "MDF Racks", "pageName": "Racks Front", "pageWidthIn": 17, "pageHeightIn": 11 },
  "racks": [ { "id": "a", "name": "MDF Rack A", "uHeight": 42, "items": [
      { "u": 42, "type": "patch-panel", "text": "24-port Cat6", "label": "PP-A1" },
      { "u": 40, "master": "C9300-48P Front", "label": "CORE-SW1", "detail": "C9300-48P  10.0.2.1" },
      { "u": 1,  "ru": 2, "type": "ups", "text": "UPS 3 kVA" } ] } ] }
```

Faceplates come from Cisco's product stencils ([cisco.com Visio stencil listing](https://www.cisco.com/c/en/us/products/visio-stencil-listing.html));
unzip each into its own folder under `%USERPROFILE%\Documents\My Shapes\Cisco\` and list the ones a
spec uses in `stencils[]`. [`references/rack-masters.tsv`](references/rack-masters.tsv) lists 930
front/rear panel masters with their RU, width and stencil path. `"face": "rear"` swaps each
`… Front` master for its `… Rear` view (`masterRear` when the name differs), and
`"racksFrom": "<pageName>"` reuses another page's racks for a rear page. 19-inch chassis fill the
rack; narrower desktop chassis (ISR 4221/4321, ASA 5505) are drawn at true width, centred. Line cards and
modules for chassis slots are not placed. Faceplates keep their own aspect ratio. F5 hardware
(BIG-IP, i-Series, rSeries, VIPRION, VELOS) works too, from the F5 Hardware Stencils v2.2: see
[`references/f5-rack-masters.tsv`](references/f5-rack-masters.tsv). Racks are scaled to fit the page
between the title and the footer; the run warns about overlapping or out-of-range units, missing
masters and masters drawn taller than their `ru`.

**Asset data and CSV import.** Add `"racksCsv": "assets.csv"` to a rack page to pull an asset
export into the drawing. Rows with `Rack` and `U` columns place devices (from `Master`, or `Model`
looked up as `"<Model> Front"`); rows without them add data to the device whose label matches the
`Hostname` / `Label` column. Every other column — Asset Tag, Serial Number, Date Installed, Date Into
Production, Owning Department, Managing Department, Predicted Decom Date, Scheduled Decom Date,
Warranty Expiration, or anything else — becomes Visio **shape data** on the device, so it shows in
the Shape Data pane and in Review > Shape Reports. Date columns are stored as real dates;
`rackLabelFields` prints chosen fields (e.g. the asset tag) next to each device. See
[Rack CSV import](references/spec-schema.md#rack-csv-import), `samples/Rack-Elevation-Assets.csv`
and `samples/Rack-From-CSV.json`.

### Example: a rack built from a conversation

`samples/IDF-Feed-Rack.json` was built by asking for one change at a time; each request edited the same spec and rebuilt
the drawing. Rolled into one, the conversation comes down to this prompt:

> Build a 24U IDF feed rack with front and rear side by side on one page. Put a fiber tray at the top, then four 48-port Panduit Ethernet feed panels and four 48-port switches, with a 1U Panduit horizontal cable manager above and below every panel and every switch (neighbors share one). Put a 2U UPS at the bottom.

| Request (lightly edited) | Result |
|---|---|
| Make me a rack with 4 IDF feed panels, 4 switches and 5 horizontal cable managers | 24U rack, 17U used |
| The 48-port feed panels should have 1U above and 1U below | Panels share managers; switches move below them |
| The switches need 1U above each and 1U at the bottom | Nine managers, 21U used |
| Put a fiber tray at the top | Tray at U24, everything else down one |
| Put a 2U UPS at the bottom | U2–U1, rack full |
| Put front and back on one page | Two racks on one page, each with its own `face` |

![IDF feed rack, front and rear](docs/preview-idf-rack.png)

**[&#9654; Watch Visio draw this rack](https://christopherwhull.github.io/cisco-visio-diagram-generator/#idf-rack)** (42 seconds, 3x speed, stencil loading and final grouping cut; [MP4](docs/idf-rack-demo.mp4))

**No need to wait for Visio:** the headless builder (`cisco_visio.build_ooxml`) makes this same rack in about half a second without
opening Visio, pulling faceplates from more than one vendor's stencils in a single run (Cisco and Panduit here; F5 is also supported).

| U | Equipment | Model |
|---|---|---|
| 24 | Fiber tray | Panduit FCE1U |
| 23–11 | IDF-1 to IDF-4 feed panels (2U each) with cable managers 1–5 around them | Panduit DP48688TGY, NMF1 |
| 10–3 | SW1 to SW4 with cable managers 6–9 below each | Cisco C9300-48P, Panduit NMF1 |
| 2–1 | UPS | Generic block |

The rear view shows the real C9300-48P rear faceplates and labeled blocks for everything
else. The layout is one example, not a rule: the generators draw whatever positions the spec gives.

The finished drawing is [`docs/IDF-Feed-Rack.vsdx`](docs/IDF-Feed-Rack.vsdx), also available for draw.io as [`docs/IDF-Feed-Rack.drawio`](docs/IDF-Feed-Rack.drawio). The Panduit stencil is not included in this
repo. To rebuild, the sample looks for
`%USERPROFILE%\Documents\My Shapes\Panduit\Panduit-Rack-Parts.vssx` with the masters `DP48688TGY Front`, `NMF1 Front` and
`FCE1U Front`; without it, those items are drawn as labeled placeholders.

## Layout, Style & Show Overrides

All box placements and styles have hardcoded defaults. Add any of these to `diagram` to override — omit any field to keep the default.

### Print setup
```json
"printSetup": {
  "paperKind": 5,
  "landscape": true,
  "fitPagesX": 1,
  "fitPagesY": 1
}
```

`paperKind` is 5 for Tabloid (11×17"), 1 for Letter or 9 for A4.

### Show/hide panels
```json
"show": {
  "titleBox": true,
  "infoBox":  true,
  "footer":   true,
  "legend":   true
}
```

### Box positions (`diagram.layout`)
| Section | Fields | Defaults |
|---------|--------|----------|
| `titleBox` | `x`, `yFromTop`, `width`, `height` | 0.4, 0.1, 5.1, 0.4 |
| `infoBox` | `xFromRight`, `yFromTop`, `width`, `height` | 0.15, 0.25, 2.70, 1.40 |
| `legend` | `xFromRight`, `yFromTop`, `width`, `height`, `rowHeight`, `swatchWidth` | 0.15, 4.40, 2.70, 1.20, 0.115, 0.22 |
| `footer` | `height`, `bottomMargin`, `sideMargin`, `splitRatio` | 1.10, 0.20, 0.15, 0.50 |

### Colors & fonts (`diagram.style`)
| Section | Fields | Defaults |
|---------|--------|----------|
| `titleBox` | `fontSize`, `fillColor`, `lineColor` | 14, #FFFFFF, #FFFFFF |
| `infoBox` | `fontSize`, `fillColor`, `lineColor` | 6, #EBF3FB, #7BAFD4 |
| `legend` | `fontSize`, `bgColor`, `borderColor` | 6, #FAFAFA, #AAAAAA |
| `footer` | `fontSize`, `bgColor`, `rightFillColor` | 6, #F2F2F2, #EBF3FB |
| `connector` | `labelFontSize` | 5 |

### Custom legend entries
```json
"legendEntries": [
  { "name": "WAN Uplink",   "color": "#C00000", "weight": "2 pt",    "dash": false },
  { "name": "Routed L3",    "color": "#003087", "weight": "2 pt",    "dash": false },
  { "name": "Management",   "color": "#7030A0", "weight": "0.75 pt", "dash": true  }
]
```

## Samples

The included `samples/Company-Network-Branch-Offices.json` defines a 4-tab diagram (`AUS-01`, `DAL-01`, and `HOU-01` keep `skip: true` in the repo sample; build from a temp copy with `skip: false` to render all 4 tabs):

| Tab | Description |
|-----|-------------|
| AUS-01 | Austin branch — dual WAN HA (ISR4331 pair), SDN-FW, C9300, access switch, WLC, 3 APs |
| DAL-01 | Dallas branch — single WAN, same downstream topology |
| HOU-01 | Houston branch — single WAN, same downstream topology |
| ACCESS-01 | Campus access layer — Tabloid 17×11", dual internet → ASA HA firewall pair → dual router → HSRP distro pair → 2 access switches → 4 APs (2 per switch), PoE totals, port labels on every link |

- `samples/SD-WAN-Overlay.json` — one `SDWAN-01` page: vManage / vBond / vSmart control plane, MPLS / Internet / LTE underlay coloured by TLOC, and three cEdges in a full mesh of IPsec overlay tunnels.
- `samples/Rack-Elevation.json` — two rack pages: the front of four racks (MDF network, MDF servers, MDF load balancers, 24U IDF) with C9300, C9800-40, Secure Firewall 3110, C8300, Nexus 93180YC-FX, UCS C220/C240, C9200 and F5 BIG-IP r5000 / i5000 faceplates, then the rear view of the same racks. The F5 rack needs the F5 Hardware Stencils v2.2 (`My Shapes\F5\`, not from cisco.com); without it the script warns and draws placeholders. Its front page also reads `samples/Rack-Elevation-Assets.csv` (invented asset data) into each device's shape data.
- `samples/Rack-From-CSV.json` — builds a 24U IDF rack entirely from `samples/Rack-From-CSV.csv`: placement, models and asset fields.
- `samples/IDF-Feed-Rack.json` — front and rear of a full 24U rack, side by side on one page: fiber tray, four 48-port Panduit feed panels, four C9300-48P switches, nine 1U cable managers and a 2U UPS ([how it was built](#example-a-rack-built-from-a-conversation)).
- `samples/Tier-Auto-Layout.json` — demonstrates coordinate-free tier-band auto-layout (`wan` → `dmz` → `core` → `distribution` → `access`) plus node `notes` callout boxes.
- `samples/Campus-Network-Sample.json` — 3-ISP campus topology demonstrating custom per-node `data` Shape Data fields and monospace site/location tables.
- `samples/Enterprise-12-Sites.json` — 12-tab enterprise workbook built in ~0.5s with COM-less `build_ooxml.py` using **Cross-Connected Redundant Pairs** between router/core/distribution tiers: 2 Campus tabs (3 ISPs, 4 routers, 4 cores, 4 distro, 10 access switches, no APs) and 10 Branch tabs (2 ISPs, 2 routers, 2 cores, 2 distro, 4 access switches, 10 WAPs with PoE totals).
- `samples/Clone-Sites-Sample.json` & `samples/Clone-Sites-Sample.csv` — sample JSON and CSV manifests for fast non-COM tab cloning (`python -m cisco_visio.clone`).

## Stencils & shape names

The script loads the built-in Cisco stencil (`CISCONETWORKSHAPES_M.VSSX`) automatically. Add extra stencil files via `spec.stencils[]` — any `.vssx` or `.vss` file Visio can open.

**Available stencils** (extract ZIPs from [cisco.com/c/en/us/about/brand-center/network-topology-icons.html](https://www.cisco.com/c/en/us/about/brand-center/network-topology-icons.html) into `%USERPROFILE%\Documents\My Shapes\Cisco\`):

| File | Masters | Description |
|------|---------|-------------|
| `CISCONETWORKSHAPES_M.vssx` | 289 | Built-in with Visio — loaded automatically |
| `doc.vss` | 89 | Grey / black-and-white topology icons |
| `PPT.vss` | 36 | Colour PPT set (access point, router, gateway …) |
| `Telepresence.vss` | 15 | TelePresence endpoints, codecs, servers |
| `3015.vss` | 11 | PMS colour set — mostly duplicates built-in |

**440 entries (427 unique names)** across all five stencils are catalogued in [`references/master-index.json`](references/master-index.json).

### Discover shape names

```powershell
# List every master name and its source stencil — no diagram is drawn
.\scripts\CiscoVisioDiagram.ps1 `
    -SpecPath "samples\Company-Network-Branch-Offices.json" `
    -OutputPath "out\diag.vsdx" `
    -ListMasters
```

Output is tab-separated (`MasterName <TAB> Stencil`), so pipe to a file for easy searching:

```powershell
.\scripts\CiscoVisioDiagram.ps1 ... -ListMasters | Out-File masters.tsv
```

### Use a shape from an extra stencil

```json
{
  "stencils": [
    "%USERPROFILE%\\Documents\\My Shapes\\Cisco\\doc.vss",
    "%USERPROFILE%\\Documents\\My Shapes\\Cisco\\PPT.vss"
  ],
  "pages": [ ... ]
}
```

Then reference the master name exactly as listed (lowercase):

```json
{ "id": "ap1", "master": "access point", "label": "AP-01", ... }
```

Master names are matched case-insensitively. The built-in stencil is searched first; extra stencils fill in anything not already covered.

## References

- `references/spec-schema.md` — full JSON spec field reference
- `references/master-index.json` — master names catalogued by stencil (440 entries, 427 unique)
- `references/rack-masters.tsv` — 930 Cisco front/rear panel masters with RU, width and stencil path
- `references/f5-rack-masters.tsv` — 24 F5 hardware masters with RU, rear-view support and stencil path
- `references/stencil-map.md` — common master name quick-reference
- `references/color-guide.md` — color conventions
- `references/diagram-types.md` — layout patterns by diagram type
- `resources/Rack-Frames.vssx`, `Rack-Components.vssx`, `Sample-Racks.vssx` — grouped & locked rack resource stencils (1:10 scale)

## Roadmap

Planned / under evaluation: line cards in rack chassis slots, edit mode for existing `.vsdx`, opt-in `-Strict` missing-master mode, and SVG/PDF export. *(Post-render OOXML defect validation `validate.py` shipped.)*

### Future: Microsoft Visio MCP server (on hold)

The plan is to support Microsoft's [Visio Desktop MCP Server](https://microsoft.github.io/Visio-Desktop-MCP-Server/) as an optional backend for reading, exporting and making small edits to generated drawings. It is a preview and **not yet ready to generate these diagrams**. In a test of the sample page `ACCESS-01` with version `1.0.0-preview.60663490` (2026-12-29), it placed the Cisco icons correctly and glued every link, but:

- Connectors are always right-angled, so crossing links between redundant pairs share segments ([reported upstream](https://github.com/microsoft/Visio-Desktop-MCP-Server/issues/14)).
- Text cannot be rotated or left/right aligned, so the VLAN and SSID table columns do not line up.
- Text of 5–9 pt is saved as 12 pt when a drawing is created, and needs a second update to correct.
- Unsupported formatting settings are ignored but reported as successful.

This will be retested when diagonal connectors and text alignment are supported. Until then, use the generators in this repo.

## AI Agent Skill (Claude Code & Antigravity)

This repo includes a `SKILL.md` usable as a [Claude Code](https://claude.ai/code) skill or discovered by Google Antigravity via `.agents/skills.json`, letting AI coding agents generate or update Cisco network diagrams directly from a conversation.
