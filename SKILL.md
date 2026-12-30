---
name: cisco-visio
description: >
  Generates Cisco and F5 Visio diagrams (.vsdx) using either native Visio COM automation
  (PowerShell or Python pywin32) or fast COM-less Python OOXML / python-vsdx builders
  (build_ooxml.py and clone.py) with installed Cisco/F5 stencils. Use this skill only for
  network diagrams: topology maps, rack elevations, SD-WAN overlays, wireless layouts, cloned
  multi-site workbooks, rack stencils (.vssx), or any request to draw or visualize network
  layout, device placement, or connectivity, even without mentioning Visio. For these, prefer it
  over inline diagrams (Mermaid, ASCII, SVG, HTML). Do not use it for flowcharts, software
  architecture, charts, or other non-network diagrams.
---

# Cisco Visio Diagram Skill

Generates native `.vsdx` Visio diagrams (and grouped & locked `.vssx` rack stencils) from
structured JSON specs and CSV inventories using two complementary engines:

- **COM-less Python OOXML / `python-vsdx` (fastest, no Visio launch):**
  - `scripts/cisco_visio/build_ooxml.py` — builds topology & rack `.vsdx` files from scratch in ~0.05–0.70s using Python stdlib + `.vssx` stencils (cross-platform; no Desktop Visio required).
  - `scripts/cisco_visio/clone.py` — duplicates golden template tabs and patches labels, connectors, tables, and Shape Data from JSON and/or CSV via `python-vsdx`.
  - `scripts/cisco_visio/drawio.py` — exports a spec or generated `.vsdx` to an editable `.drawio` file (needs draw.io Desktop).
- **Native Visio COM automation (Windows Desktop Visio):**
  - `scripts/CiscoVisioDiagram.ps1` (default COM) & `scripts/cisco_visio/` (`pywin32` port) — drives Desktop Visio via `Page.Drop()` for legacy binary `.vss` stencils, per-page PNG export, and `build_stencils.py` (`.vssx` resource stencil authoring).

## Requirements

| Mode | Component | Minimum |
|------|-----------|---------|
| **COM-less (`build_ooxml.py`)** | Python | 3.10+ (stdlib only; `.vssx` stencils, works without Visio on Windows/macOS/Linux) |
| **COM-less (`clone.py`)** | Python + `vsdx` | 3.10+ & `vsdx>=0.6.0` (no Desktop Visio required) |
| **COM (`CiscoVisioDiagram.ps1` / `cisco_visio`)** | PowerShell / Windows / Visio | PS 5.1+ (or PS7), Windows 10/Server 2016+, Desktop Visio 2016/16.0+ (Standard or Professional) |

The built-in Cisco stencil (`CISCONETWORKSHAPES_M.VSSX`) is loaded automatically from the
Visio install. Extra stencils (rack `.vssx`/`.vss`, grey icons, F5 hardware, etc.) can be
added via `spec.stencils[]`.

## Diagram types supported

| Type | Use for |
|------|---------|
| Network topology (L2/L3) | Routers, switches, firewalls, ASA, links with IP/VLAN labels |
| WAN / SD-WAN | Site-to-site, MPLS clouds, internet edge; SD-WAN controllers, TLOC-coloured underlay and IPsec overlay tunnels |
| Wireless | AP placement, 9800 WLC, RF zones |
| Data center | Nexus, UCS, server racks |
| Campus access layer | Multi-switch/AP hierarchy, dual distro, PoE totals |
| Rack elevation | Front/rear rack views with real Cisco faceplates, patch panels, PDUs, UPS, U usage |

Read `references/diagram-types.md` for layout patterns and conventions per type.

## How to build a diagram

### Step 1 — Gather intent

Ask the user (or infer from context):
- Devices in scope and how they connect
- IP addresses, VLANs, interface names if labeling links
- Page size (default: tabloid 17×11" landscape for large diagrams, 9×6.5" for branch)
- Output path for the `.vsdx` file

### Step 2 — Write the JSON spec

Create a spec file following the format in `references/spec-schema.md`.

**Key fields per node:**
- `id` — unique identifier (letters, numbers, hyphens)
- `master` — exact stencil master name from `references/master-index.json` (case-insensitive)
- `label` — displayed text (use `\n` for hostname + IP on separate lines)
- `x`, `y` — position in inches from top-left of page
- `width`, `height` — shape size in inches (typical Cisco icon: 1.0 × 0.75)
- `tier` — `core`, `distribution`, `access`, `wan`, `dmz`, `datacenter`, `management`
- `poeW` — PoE watts drawn; non-zero values are summed and shown as a "PoE NN.NW" line in each upstream switch's name label
- `fontSize` — label font size in pt (default `9`)
- `labelSide` — where the label goes: `outer` (default: left of nodes in the left half of the page, right of the rest, away from links), `left`, `right`, `above`, `below`, or `inside`. Outside labels are separate text shapes that follow the node and that connectors do not route around. Use `inside` with `"labelColor": "black"` on Cloud shapes, `below` for bottom-row devices such as APs, `above` for top-row routers whose sides carry WAN link labels, and `above` for a single firewall (no HA peer) fed by links on both sides
- `labelInside` — legacy; `true` is the same as `"labelSide": "inside"`
- `data` — optional key/value object written as Visio Shape Data rows on the node (e.g. `Room`, `Rack`, `Asset Tag`, `Serial Number`)
- `notes` — optional config snippet or reminder (string or array of lines) rendered as a Consolas callout box with a dashed leader (`notesSide`, `notesOffset`, `notesWidth`, `notesFontSize`)

**Key fields per connector:**
- `from`, `to` — node IDs to connect
- `linkType` — `routed`, `trunk`, `access`, `wan`, `management`, `wireless`, `portchannel`, `ha`, `overlay`, `control`
- `aPort`/`zPort`, `aIp`/`zIp`, `aGw`/`zGw` — A/Z end labels for interface, IP, gateway
- `diagonal: true` — straight center-to-center line behind the icons instead of right-angle routing (an explicit `fromSide` still sets the A end)
- `fromSide` — `"left"` or `"right"` to offset A-end attachment; `"center"` = bottom-centre; `"middle"` = shape centre (line emerges from behind the shape — use on clouds)
- `bandwidth` — circuit/tunnel speed (`"500 Mbps"`), drawn between the A and Z labels
- `labelStack` — `true` stacks A over Z on a horizontal link (use when the gap is too short for side-by-side labels)
- `labelPos` — `0`-`1` fraction along the connector to move the label; use e.g. `0.33`/`0.67` on
  a crossing pair so the labels don't overlap at the intersection
- Label format: `linkType: "routed"` and `"wan"` combine `Interface IP(CIDR)` on one line per end (blank
  line between A/Z); other link types keep interface and IP/mode on separate lines

**SD-WAN overlay** — one page with controllers, transports and edges (sample `samples/SD-WAN-Overlay.json`):
- `linkType: "overlay"` (teal dashed IPsec tunnel, edge to edge) and `"control"` (gray dotted DTLS/TLS, edge or transport to controllers)
- `tloc` on an underlay `wan` link colours it by transport — `mpls`, `biz-internet`, `public-internet`, `lte`, `metro-ethernet`, `private1`, `private2`, `gold`, `silver` — and adds an "Underlay: …" legend row
- `bandwidth` on every SD-WAN data link: circuit speed on underlay links (`"500 Mbps"`), bottleneck on overlay tunnels (`"up to 300 Mbps"`) — rendered on the middle line between A and Z, or after the `label`; also written to Shape Data
- `color` (hex) on any connector overrides its line colour
- `diagram.linkEntry: "zone"` attaches links that change `tier` (and ISP cloud to router links) at the top/bottom of devices and same-tier links at the sides; default `"center"`
- `diagram.groupRows: true` also groups each horizontal row of same-tier devices as `group_row_<tier>_<n>` (device groups stay inside it; one more click to reach a device); default `false`
- `diagram.legendUsedOnly: true` lists only the link types the page uses; the legend box grows to fit
- Controller stand-ins (no SD-WAN icons in the stencil): `Network management` = vManage, `Directory server` = vBond, `Software based server` = vSmart; edges use `Router`
- Use `diagonal: true` on overlay and underlay links so they cross cleanly; put controllers in a top band, transport clouds in the middle, edges at the bottom, and offset vBond vertically so the vManage–vSmart line doesn't pass through it
- Text boxes take `fontName` (e.g. `"Consolas"`) so space-padded site tables line up

**HSRP / VRRP / GLBP pairs** — page-level `fhrp` array, one entry per redundant pair:
- `protocol` (`HSRP` default, `VRRP`, `GLBP`); `members[]` of `{ node, role, priority }` — role adds
  e.g. "HSRP Active (110)" to the member's label
- `groups[]` of `{ id, vlan, name, vip }` — fills an HSRP column in the VLAN table ("10 USERS-GW");
  keep `vip` equal to the VLAN's `gw`
- Draws a dashed ring around the members (icons + labels) with a caption; optional `label`,
  `captionPos` (`bottom`/`top`), `color`, `padding`, `fontSize`
- One entry per pair, not per group: several VLANs on the same pair share one ring

**Rack elevations** — a page with `"type": "rack"` and `racks[]` instead of nodes/connectors (sample `samples/Rack-Elevation.json`, full fields in `references/spec-schema.md`):
- Each rack: `id`, `name`, `uHeight` (default 42), `items[]`; racks stand side by side on one floor line, auto-scaled to the page
- Each item: `u` (lowest U, U1 at the bottom), then either `master` (a Cisco front-panel master such as `"C9300-48P Front"`) or `type` (`patch-panel`, `fiber-panel`, `cable-manager`, `blank`, `shelf`, `pdu`, `ups`, `generic`, with optional `text`); `ru` for height (default from the master, else 1); `label` + `detail` print beside the rack
- Look up master names, RU and the stencil path in `references/rack-masters.tsv`, and list each needed stencil in `stencils[]`. 19-inch masters fill the rack; narrower desktop chassis (ISR 4221/4321, ASA 5505; Width "narrow" in the index) are drawn at true width, centred. Don't place line cards or modules (A9K-*, NIM-*, SM-X-*): they go in chassis slots, not rack units
- Rear views: `"face": "rear"` on the page or rack swaps `… Front` for `… Rear`; `masterRear` names the rear master when it differs (C9200: `"C9200-48x Rear"`). `"racksFrom": "<pageName>"` reuses another page's racks, so a rear page needs no copy
- Asset data: `"racksCsv": "<file>.csv"` on the page (path relative to the spec). Rows with `Rack` + `U` place devices (`Master`, else `Model` → `"<Model> Front"`, else `Type`); rows without them add data to the item whose `label` matches `Label`/`Hostname`/`Name` (or `csvKey`). Every other column — Asset Tag, Serial Number, Date Installed, Date Into Production, Owning/Managing Department, Predicted/Scheduled Decom Date, anything — becomes Visio shape data on the device; an item's `data` object does the same from JSON. Headers with "date"/"expir" become real dates (write `yyyy-mm-dd`); `dataTypes` overrides; `rackLabelFields` prints chosen fields beside the rack. Never put the user's real inventory in `samples/`
- Images for GitHub (README, `docs/` site previews, videos): always build with `-PublicPaths` so the footer shows `C:\Users\johnsmith\...` instead of the real profile path
- The run logs overlapping U, items outside the rack, missing masters (red placeholder) and masters drawn taller than their `ru` (antennas, modules); each rack gets a U used/free summary
- ISR 4000 front/rear views are installed (`routers-isr-4000\routers_isr_4000.vss`: ISR 4221–4461). ASA 55xx front/rear views are installed as a converted copy, `products_visio_icon0900aecd8050a7d7\Security-Cisco ASA 55xx.vssx` (ASA 5505, 5510–5555-X, 5580, 5585-X) — use the `.vssx`, not the `.vss` (Visio 2000-2002 format, refused by File Block). Not available: ASA 5506-X / 5508-X / 5516-X and Catalyst 9800-L — substitute (ASA 5512-X / 5515-X, Secure Firewall 1200/3100 "ASA" models) or use `type: "generic"` with `text`
- F5 hardware is installed at `%USERPROFILE%\Documents\My Shapes\F5\F5_Hardware_Stencils_v2.2\F5_Hardware_Stencils_v2.2.vssx` (BIG-IP 1600–110x0, i2000–i10000, rSeries r5000/r10000, VIPRION 2400/4400/4800, VELOS 4U/16U, EM 4000); names, RU and rear support are in `references/f5-rack-masters.tsv`. F5 shapes are never stretched: they keep their own aspect ratio. The i-Series and rSeries switch to their own rear view on rear pages; the others are front-only (a warning). The stencil draws the r10000 as 1U, so give it `"ru": 2`

**Layout, style and show overrides** (all optional, all have hardcoded defaults):
```json
"diagram": {
  "printSetup": { "paperKind": 5, "landscape": true, "fitPagesX": 1, "fitPagesY": 1 },
  "show":   { "titleBox": true, "infoBox": true, "footer": true, "legend": true },
  "layout": { "legend": { "yFromTop": 1.80 }, "footer": { "splitRatio": 0.50 } },
  "style":  { "titleBox": { "fontSize": 14 } },
  "legendEntries": [ { "name": "WAN", "color": "#C00000", "weight": "2 pt", "dash": false } ]
}
```

See `references/spec-schema.md` for the full field reference.

**Extra stencils** — add `stencils[]` at the top level to load grey/PPT/TelePresence icons:
```json
{
  "stencils": [
    "%USERPROFILE%\\Documents\\My Shapes\\Cisco\\doc.vss",
    "%USERPROFILE%\\Documents\\My Shapes\\Cisco\\PPT.vss"
  ],
  "pages": [ ... ]
}
```

See `references/master-index.json` for all 440 available master names across all 5 stencils.

### Step 3 — Run the script

```powershell
powershell -ExecutionPolicy Bypass -File `
  "$env:USERPROFILE\Projects\.claude\skills\cisco-visio\scripts\CiscoVisioDiagram.ps1" `
  -SpecPath "path\to\spec.json" `
  -OutputPath "path\to\output.vsdx" `
  -PreviewPath "path\to\preview.png"
```

Every run writes a new file with a timestamp in its name, so existing files are never
overwritten; give the user the timestamped path. `-Force` is accepted but has no effect.

Add `-KillExistingVisio` only if you need to force-close a hung Visio process and clear its
recovery folder before starting — off by default, since it discards unsaved work in any other
open Visio document (including another user's session on a shared machine).

Add `-ListMasters` to dump every available master name and its source stencil — no diagram
is drawn. Output is tab-separated (`MasterName <TAB> Stencil`):

```powershell
.\scripts\CiscoVisioDiagram.ps1 -SpecPath spec.json -OutputPath out\diag.vsdx -ListMasters |
    Out-File masters.tsv
```

The script:
1. Opens all stencils (built-in + any in `spec.stencils[]`) read-only via COM
2. Builds a merged name→master index across all stencils (first match wins, case-insensitive)
3. Creates a new blank document and sets page size + print setup
4. Places each node using `Page.Drop(master, x, y)` — real Cisco icons; falls back to a
   colored rectangle if the master name is not found in any loaded stencil
5. Draws connectors with `ConnectorToolDataObject`, glued to shapes
6. Renders VLAN/SSID tables, info box, footer and connection legend, and adds each switch's PoE total to its name label (rack pages: draws rack frames, U numbers, faceplates, generic blocks and labels instead of nodes and links)
7. Final z-order pass: tables and their boxes behind devices and links, tier bands at the very back
   `-Fast` / `--fast` turns off Visio's screen updates, events and undo while drawing (about a quarter to a half less time on the samples, same output; off by default)
8. Groups each device icon with its name label and its note box and leader as `group_device_<id>` (all three generators; links stay attached when the group is moved, and Shape Data stays on `node_<id>` inside it). The COM generators also group the other non-connector shapes by class: `group_Zones`, `group_Tables`, `group_FHRP`, `group_Racks`, `group_Legend`, `group_Footer`
9. Creates missing output folders automatically, saves, exports a PNG preview per page, then reopens to verify shape count

**Python version.** `scripts/cisco_visio/` does the same job through pywin32
(`pip install pywin32`) and takes the same specs. Use it when the user asks for Python;
otherwise the PowerShell script stays the default. Run it from `scripts\`:

```powershell
python -m cisco_visio --spec "path\to\spec.json" --output "path\to\output.vsdx" --preview "path\to\preview.png"
```

`--public-paths`, `--list-masters` and `--kill-existing-visio` match the PowerShell switches.
To check that the two versions agree after a change to either one, build the same spec with
both and run `python scripts\compare_vsdx.py ps.vsdx py.vsdx`. It prints `PARITY OK`, or else
each difference.

**Fast non-COM from-scratch builder (`cisco_visio.build_ooxml`).** Builds topology **and**
`"type": "rack"` diagrams (`.vsdx`) directly from the same JSON specs in pure OOXML (~0.05–0.70s,
no Visio COM launch needed), extracting real Cisco & F5 masters from `.vssx` stencils
(`CISCONETWORKSHAPES_M.VSSX` + `spec.stencils[]`) and sharing the exact same layout engine
(tier/row auto-layout, PoE, HSRP/VRRP rings, node notes, SD-WAN TLOC/overlay/control, VLAN/SSID
tables, rack elevations with front/rear Cisco & F5 `User.ShowBack` faceplates, `racksFrom`,
`racksCsv` with real Visio Date/Number Shape Data, info box, legend, footer, and `node.data`).
*(Legacy binary `.vss` stencils still require the COM builder unless converted to `.vssx`.)*

```powershell
python -m cisco_visio.build_ooxml --spec samples\Campus-Network-Sample.json --output out\campus.vsdx --public-paths
```

**Fast non-COM template cloner (`cisco_visio.clone`).** Once a golden archetype `.vsdx` template
is built (with COM or `build_ooxml`), duplicate tabs and update nodes/labels, connectors, VLAN/SSID
tables, info boxes, footers, and Shape Data (`Prop.*`) without launching Visio (uses `python-vsdx`,
~1s for multi-tab workbooks; supports JSON `--spec`, CSV `--csv`, or both):

```powershell
python -m cisco_visio.clone --template template.vsdx --spec samples\Clone-Sites-Sample.json --csv samples\Clone-Sites-Sample.csv --output out\sites.vsdx --public-paths
```

**draw.io export (`cisco_visio.drawio`).** When the user wants to edit in draw.io, deliver a `.drawio` file from this
command, not the `.vsdx`: draw.io's own `.vsdx` import puts connectors on top of the icons. Handles all pages, keeps
links attached and behind the icons, and joins each name label and note to its device. Overwrites `--output`:

```powershell
python -m cisco_visio.drawio --spec samples\SD-WAN-Overlay.json --output out\sdwan.drawio --public-paths
python -m cisco_visio.drawio --input out\campus.vsdx --output out\campus.drawio
```

**Post-render OOXML defect validator (`cisco_visio.validate`).** Runs automatically after every
build (`build_ooxml`, `clone`, Python COM `cisco_visio`, and PowerShell `CiscoVisioDiagram.ps1` when
Python is available; opt out with `--no-validate` / `-NoValidate`, or fail CI on warnings with
`--strict-validate`). Checks pure OOXML in milliseconds for `OUT_OF_BOUNDS`, `UNGLUED_CONNECTOR`,
`OVERLAP`, `CONNECTOR_LABEL_COLLISION`, `CONNECTOR_OCCLUSION`, `TEXT_OVERFLOW`, `LOW_CONTRAST_TEXT`,
and `FALLBACK_SHAPE`:

```powershell
python -m cisco_visio.validate output\diagram.vsdx [--strict] [--json]
```

**Grouped & locked rack resource stencils (`cisco_visio.build_stencils`).** Reusable Visio
`.vssx` stencils live in `resources/` (and are installed under
`%USERPROFILE%\Documents\My Shapes\Cisco\Rack-Resources\`):
- `resources/Rack-Frames.vssx` — 12U, 24U, 42U, 45U, 48U EIA-310 rack cabinets (1:10 scale)
- `resources/Rack-Components.vssx` — 13 generic 19" rack hardware masters (patch/fiber panels, cable managers, blanks, shelf, PDU, UPS, generic 1U/2U)
- `resources/Sample-Racks.vssx` — 8 complete populated racks (MDF A/B/C + IDF-1 Front & Rear)

Every master is grouped (`SelectMode=0`, `LockGroup=1`, `LockWidth=1`, `LockHeight=1`,
`LockAspect=1`, `LockRotate=1`, `LockTextEdit=1`) with all sub-shapes locked. Install the
pre-built stencils (and optional local `.venv` from `requirements.txt`) on any machine, or
rebuild/package any rack JSON spec:

```powershell
# Copy pre-built resources\*.vssx into My Shapes\Cisco\Rack-Resources\ (+ optional -SetupPython)
powershell -ExecutionPolicy Bypass -File scripts\Install-CiscoVisio.ps1

# Rebuild library stencils or package a custom rack spec
python -m cisco_visio.build_stencils --out-dir resources --install-my-shapes
python -m cisco_visio.build_stencils --from-spec samples\Rack-Elevation.json --output resources\Sample-Racks.vssx --install-my-shapes
```

### Step 4 — Deliver

Tell the user:
- Path to the `.vsdx` file
- Path to the PNG preview(s)
- Any nodes that fell back to rectangles (master name not found in any stencil)

## Stencil master names

Full catalogue: `references/master-index.json` — 440 names across 5 stencils.

Common verified masters from the built-in topology stencil (`CISCONETWORKSHAPES_M.VSSX`; matching is case-insensitive):

| Device | Master name |
|--------|-------------|
| ISR / branch / cEdge router | `Router` |
| ASR 1000 | `ASR 1000 series` |
| Catalyst 9300 / 9500 (L3 switch) | `Layer 3 switch` |
| Catalyst 9200 / 3850 (L2 switch) | `Workgroup switch` |
| Catalyst 9800 WLC | `WLAN controller` |
| Catalyst 9100 AP | `AccessPoint` |
| ASA 5500-X | `ASA 5500` |
| Firepower / Secure Firewall / generic FW | `Firewall` |
| Nexus 5000 / 7000 / 1000V | `Nexus 5000`, `Nexus 7000`, `Nexus 1000` |
| SD-WAN vManage / vBond / vSmart (stand-ins) | `Network management`, `Directory server`, `Software based server` |
| Generic / Internet / MPLS cloud | `Cloud` |
| Workstation / PC | `Workstation` or `PC` |
| IP Phone | `IP phone` |

*(No Catalyst 9000 / 9800 / Firepower-specific icons exist in `CISCONETWORKSHAPES_M.VSSX` — use the generic topology masters above. Real hardware front/rear faceplates for rack pages come from the product stencils indexed in `references/rack-masters.tsv` and `references/f5-rack-masters.tsv`.)*

Cisco product stencils (front/rear panel views, all 33 cisco.com equipment stencils dated 2020+)
are installed one folder per family under `%USERPROFILE%\Documents\My Shapes\Cisco\`; their
rack-mountable masters are indexed in `references/rack-masters.tsv`. F5 hardware shapes are in
`%USERPROFILE%\Documents\My Shapes\F5\`, indexed in `references/f5-rack-masters.tsv`.

Extra stencils available in `%USERPROFILE%\Documents\My Shapes\Cisco\`:

| File | Masters | Description |
|------|---------|-------------|
| `doc.vss` | 89 | Grey / black-and-white topology icons |
| `PPT.vss` | 36 | Colour PPT set (`access point`, `router`, `gateway` …) |
| `Telepresence.vss` | 15 | TelePresence endpoints, codecs, servers |
| `3015.vss` | 11 | PMS colour set — mostly duplicates built-in |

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
| `ha` | Green #00A651 — 1.5pt dashed (firewall/router HA or failover link) |
| `overlay` | Teal #008B8B — 1.5pt dashed (SD-WAN IPsec tunnel) |
| `control` | Gray #7F7F7F — 1pt dotted (SD-WAN DTLS/TLS control plane) |

Underlay links with `tloc` take the transport colour instead: mpls #7030A0, biz-internet #C00000, public-internet #E46C0A, lte #00A651, metro-ethernet #2E75B6.

## Layout tips

- Check every PNG preview before delivering: look for labels on icons, labels on links, and
  boxes overlapping each other or the footer.
- Device labels: leave `labelSide` at `outer` unless a link enters from that side; then use
  `above`/`below`. Clouds: `inside` + `labelColor: black`.
- Cloud → device links: centre the cloud over the device and use `fromSide: "middle"`.
- Short horizontal links: give ~1.0 in between shapes and set `labelStack: true`.
- **Cross-Connected Redundant Pairs** (2 upper ↔ 2 lower devices with vertical + crossing `X` links, e.g., Router ↔ Core or Core ↔ Distro): align the pairs vertically, set `diagonal: true` with staggered `labelPos` (`0.30` / `0.70` or `0.33` / `0.67`) on the crossing pair so labels never collide, add horizontal `portchannel`/`ha` peer links between pairs, and keep device labels on the open outer sides.
- Quick layouts: give nodes a `tier` and leave out `x`/`y`; each tier gets its own band, top to bottom (wan, dmz, core, distribution, access, datacenter, management), with its nodes spread across it. Add `x`/`y` only to nodes that need a fixed spot. Mark links between bands `diagonal: true` so they don't route along a row.
- Device notes: put config snippets or reminders in a node's `notes` (an array for several lines). The callout goes `below` by default; point it at open space with `notesSide`, and widen it with `notesWidth` for long config lines. Check the preview, since notes are not moved out of the way of links.
- FHRP rings: the caption sits below the ring by default; use `captionPos: "top"` if links or labels crowd the space below. Rings don't add a legend row.
- The legend auto-moves up to clear the footer; keep the column above it free (short VLAN tables
  on 9×6.5 pages). The HA row appears only when a page has an `ha` link.

## Visio label and routing quirks

| Behaviour | Handling in the script |
|-----------|------------------------|
| Dynamic connectors route around a node's text block | Outside labels are separate text shapes with `ObjType = 4` (not routed around), positioned by formula from the node |
| Connector `TxtPinX` is SETATREF-bound to `Controls.TextPosition` | `labelPos` moves the control, not `TxtPinX` |
| Default 4 pt text margins overflow small boxes | Margins zeroed on legend header and label shapes |
| Ring/caption shapes would make connectors detour | FHRP ring and caption also use `ObjType = 4`, no fill |
| Cloud outline doesn't fill its frame | `fromSide: "middle"` starts the link at the shape centre, behind the cloud |

## Open issues and roadmap

Tracked on GitHub: https://github.com/christopherwhull/cisco-visio-diagram-generator/issues

## Page setup — COM ShapeSheet notes

Three Visio COM behaviors that are non-obvious and must be preserved in the script:

| Goal | Correct call | What fails |
|------|-------------|------------|
| Set canvas width/height | `CellsU('PageWidth').FormulaU = "17"` | `CellsSRC(1,0,0)` returns null/zero in PS7 |
| Activate fit-to-pages print zoom | `CellsU('OnPage').FormulaU = "TRUE"` | Setting `PagesX`/`PagesY` alone — `OnPage` stays FALSE and dialog shows "Adjust to 100%" |
| Start Visio in PS7 | `New-Object -ComObject Visio.Application` | `Marshal.GetActiveObject` removed in .NET Core |

**Canvas size**: use a bare number — `"17"` not `"17 in"` or `"17 in."`. PageWidth/PageHeight native unit is inches, so the number is taken directly. Any unit suffix causes a silent failure.

**Print zoom**: `OnPage` is the mode switch. Without it, `PagesX = 1` and `PagesY = 1` are stored in the XML but Visio's Page Setup ▸ Print Setup tab still shows "Adjust to 100% normal size". Set `OnPage = TRUE` to activate "Fit to 1×1 pages" mode.

**paperKind mapping** (schema → Visio `PaperKind` cell value):

| JSON `paperKind` | Paper | Visio cell value |
|-----------------|-------|-----------------|
| `5` | Tabloid 11×17" | `5` |
| `1` | Letter 8.5×11" | `1` |
| `9` | A4 210×297 mm | `9` |
