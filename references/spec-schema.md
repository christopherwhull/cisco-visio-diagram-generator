# Cisco Visio Diagram JSON Spec Schema

The spec file drives `CiscoVisioDiagram.ps1`. All coordinates are in inches,
origin at top-left of the page.

---

## Top-level keys

| Key | Required | Description |
|-----|----------|-------------|
| `diagram` | Yes | Page-level settings |
| `nodes` | Yes (topology pages) | Array of device shapes. Not used on rack pages |
| `connectors` | Yes (topology pages) | Array of links between nodes. Not used on rack pages |
| `type` | No | `"rack"` for a rack elevation page — see **Rack elevation pages** below |
| `fhrp` | No | Array of HSRP/VRRP/GLBP redundancy pairs — see below |

---

## `diagram` object

| Field | Required | Default | Description |
|-------|----------|---------|-------------|
| `title` | Yes | — | Diagram title, shown in top-left label |
| `pageName` | No | `Network` | Visio page tab name |
| `pageWidthIn` | No | `11` | Page width in inches |
| `pageHeightIn` | No | `8.5` | Page height in inches |
| `legendUsedOnly` | No | `false` | `true` drops default legend rows for link types the page doesn't use. HA, TLOC, overlay and control rows are always added only when used; the legend box grows to fit its rows |
| `legendYTop` | No | `4.40` | Legend top edge, inches from page top (deprecated; prefer `layout.legend.yFromTop`) |
| `printSetup` | No | tabloid/landscape/fit-1×1 | Print settings — see **`printSetup` object** below |
| `layout` | No | — | Override box placements — see **`layout` object** below |

---

## `diagram.printSetup` object

| Field | Default | Description |
|-------|---------|-------------|
| `paperKind` | `5` | Windows paper kind (5=Tabloid/11×17, 1=Letter, 9=A4) |
| `landscape` | `true` | `true` for landscape, `false` for portrait |
| `fitPagesX` | `1` | Fit-to-page columns (0 = use scalePct instead) |
| `fitPagesY` | `1` | Fit-to-page rows |
| `scalePct` | — | Fixed scale percent; setting this disables fit-to-page |

---

## `diagram.layout` object

Override any auto-placed box. All measurements in inches. Omit any field to use the default.

### `layout.titleBox`
| Field | Default | Description |
|-------|---------|-------------|
| `x` | `0.4` | Left edge from page left |
| `yFromTop` | `0.1` | Top edge from page top |
| `width` | `5.1` | Box width |
| `height` | `0.4` | Box height |

### `layout.infoBox`
| Field | Default | Description |
|-------|---------|-------------|
| `xFromRight` | `0.15` | Right margin from page right |
| `yFromTop` | `0.25` | Top edge from page top |
| `width` | `2.70` | Box width |
| `height` | `1.40` | Box height |

### `layout.legend`
| Field | Default | Description |
|-------|---------|-------------|
| `xFromRight` | `0.15` | Right margin from page right |
| `yFromTop` | `4.40` | Top edge from page top |
| `width` | `2.70` | Box width |
| `height` | `1.20` | Box height |

### `layout.footer`
| Field | Default | Description |
|-------|---------|-------------|
| `height` | `1.10` | Footer band height |
| `bottomMargin` | `0.20` | Gap between footer and page bottom |
| `sideMargin` | `0.15` | Left/right margin |

---

## `nodes` array — per node

| Field | Required | Description |
|-------|----------|-------------|
| `id` | Yes | Unique identifier. Pattern: `^[A-Za-z][A-Za-z0-9_-]*$` |
| `master` | Yes | Exact stencil master name (see stencil-map.md). If not found, falls back to a colored rectangle. |
| `label` | Yes | Displayed text. Use `\n` for hostname + IP on two lines. |
| `x` | No* | Left edge of shape in inches from page left. Omit it to auto-place by `row`, or by `tier` (see below) |
| `y` | No* | Top edge of shape in inches from page top. Omit it to auto-place by `tier` (see below) |
| `width` | Yes | Shape width in inches. Typical Cisco icon: `1.0` |
| `height` | Yes | Shape height in inches. Typical Cisco icon: `0.75` |
| `tier` | No | Zone: sets the rectangle fallback fill color, and the band a node without `y` is placed in. Values: `wan`, `dmz`, `core`, `distribution`, `access`, `datacenter`, `management` (other values work for layout and fall back to the default fill) |
| `notes` | No | Note shown in a callout box beside the node: a string, or an array of lines (config snippets, reminders). Drawn in Consolas on a light-yellow box with a dashed leader to the node, and stored in the node's `Notes` shape data |
| `notesSide` | No | Where the note goes, outside the icon and its label: `below` (default), `above`, `left`, `right` |
| `notesOffset` | No | `[dx, dy]` inches to nudge the note (dy is downward, like `y`) |
| `notesWidth` | No | Note box width in inches (default `1.8`); the height fits the lines |
| `notesFontSize` | No | Note font size in points (default `6`) |

\* A node needs `x` (or `row`, or `tier`) and `y` (or `tier`).

**Typical sizes by device type:**

| Device type | width | height |
|-------------|-------|--------|
| Router / firewall | 1.0 | 0.75 |
| Switch (access) | 1.0 | 0.75 |
| WLC / controller | 1.0 | 0.75 |
| Access point | 0.75 | 0.75 |
| Cloud / internet | 1.25 | 0.75 |
| PC / phone | 0.75 | 0.75 |

### Tier auto-layout

A node with a `tier` and no `y` is placed automatically, so a simple diagram needs no
coordinates at all (see `samples/Tier-Auto-Layout.json`):

- Each tier used on the page gets one horizontal band, top to bottom in the order
  `wan`, `dmz`, `core`, `distribution`, `access`, `datacenter`, `management`. Tiers that aren't
  in the order go last, in the order they first appear. Each node is centred vertically in its band.
- If the node also has no `x` and no `row`, the nodes of each tier are spread evenly
  across the page (the same spacing as `row`, between `contentStartX` and `contentEndX`).
- A node with its own `y` (or `x`) keeps it, so you can mix placed and auto-placed nodes.

| `diagram` field | Default | Description |
|-----------------|---------|-------------|
| `tierOrder` | see above | Array of tier names, top band first |
| `contentStartY` | `0.8` | Top of the first band, inches from page top |
| `contentEndY` | just above the footer | Bottom of the last band, inches from page top (0.4 in from the bottom when the footer is hidden) |

---

## `connectors` array — per connector

| Field | Required | Description |
|-------|----------|-------------|
| `from` | Yes | Source node `id` |
| `to` | Yes | Destination node `id` |
| `linkType` | No | `routed`, `trunk`, `access`, `wan`, `management`, `wireless`, `portchannel`, `ha`, `overlay` (SD-WAN IPsec tunnel, teal dashed), `control` (SD-WAN DTLS/TLS, gray dotted). Default: `default` (gray) |
| `bandwidth` | No | Circuit or tunnel speed, e.g. `"500 Mbps"`. Stacked labels show it on the middle line between A and Z; horizontal and `label`-only links add it as an extra line. Written to Shape Data as `Bandwidth` |
| `tloc` | No | SD-WAN transport colour for an underlay link: `mpls`, `biz-internet`, `public-internet`, `lte`, `metro-ethernet`, `private1`, `private2`, `gold`, `silver`. Sets the line colour and adds an "Underlay: …" legend row |
| `color` | No | Hex line colour override (wins over `linkType` and `tloc`) |
| `label` | No | Text shown on the connector (interface name, VLAN, subnet) |

**Label format suggestions:**
- Layer 3: `Gi0/0/1 — 10.0.0.0/30`
- Layer 2 trunk: `Gi1/0/1 — Trunk`
- Access: `Gi0/1 — VLAN 10`
- WAN: `Se0/1/0 — 100Mbps MPLS`

---

## `textBoxes` — extra fields

| Field | Required | Description |
|-------|----------|-------------|
| `fontName` | No | Font for the box text, e.g. `"Consolas"` — a monospace font keeps space-padded table columns aligned. Unknown fonts log a warning and keep the default |

---

## `fhrp` array — HSRP / VRRP / GLBP pairs

One entry per redundant pair of devices; an entry can carry many groups (one per VLAN).
Each entry draws a dashed ring around its members (icons and labels) with a caption, adds a
role line to each member's label, and adds a protocol column to the VLAN table.

| Field | Required | Description |
|-------|----------|-------------|
| `protocol` | No | `HSRP` (default), `VRRP` or `GLBP` |
| `members` | Yes | Array of `{ "node", "role", "priority" }`. `node` is a node `id`; `role` e.g. `active`/`standby` (HSRP) or `master`/`backup` (VRRP) adds a line such as "HSRP Active (110)" to the node label |
| `groups` | No | Array of `{ "id", "vlan", "name", "vip" }`. `id` is the group number; `name` (e.g. `USERS-GW`) shows in the VLAN table. A group is matched to a VLAN by `vlan`, else by `vip` = VLAN `gw`, else by `id` = VLAN `id` |
| `label` | No | Caption override. Default: one group → `HSRP 10 · VIP 10.10.10.1`; several → `HSRP groups 10, 20, 30 +4` |
| `captionPos` | No | `bottom` (default) or `top` of the ring |
| `color` | No | Ring and caption colour. Default `#2E75B6` |
| `padding` | No | Gap between the members and the ring, inches. Default `0.08` |
| `fontSize` | No | Caption size, pt. Default `7` |

```json
"fhrp": [{
  "protocol": "HSRP",
  "members": [ { "node": "dist1", "role": "active",  "priority": 110 },
               { "node": "dist2", "role": "standby", "priority": 100 } ],
  "groups":  [ { "id": 10, "vlan": 10, "name": "USERS-GW", "vip": "10.10.10.1" },
               { "id": 20, "vlan": 20, "name": "VOICE-GW", "vip": "10.10.20.1" } ]
}]
```

Keep each `vip` equal to the VLAN's `gw` so the diagram and the VLAN table agree.

---

## Rack elevation pages — `"type": "rack"`

A page with `"type": "rack"` draws rack elevations instead of a topology: no `nodes` or
`connectors`, and no legend unless `show.legend` is `true`. The title box, info box,
text boxes and footer work as on any page. Sample: `samples/Rack-Elevation.json`.

Cisco product shapes (front/rear panels) come from the cisco.com product stencils in
`%USERPROFILE%\Documents\My Shapes\Cisco\`. Find master names, their RU and the stencil path
to add to `stencils[]` in `references/rack-masters.tsv` (930 masters, 30 stencils, with a
Width column). 19-inch masters fill the rack width; narrower ones (desktop chassis such as
ISR 4221 / 4321, ASA 5505) are drawn at their true width, centred, as on a shelf or rack-mount kit.
Line cards and modules for chassis slots (e.g. `A9K-*`, NIM, SM-X) are not placed by this page type.
Masters keep their drawn aspect ratio: a faceplate is never stretched to fit `ru`.

F5 hardware (`%USERPROFILE%\Documents\My Shapes\F5\F5_Hardware_Stencils_v2.2\F5_Hardware_Stencils_v2.2.vssx`)
is listed in `references/f5-rack-masters.tsv` (24 masters). These are 1-D smart shapes: the builder
stretches the line to the rack width, scales the height by the same factor, and aligns the outline
on the item's U. A master's local name or its older universal name both work (`"VELOS 4U"` or `"VELOCITY 4U"`).
On rear pages the i-Series and rSeries switch on their own rear view (`User.ShowBack`); the others
have none. The stencil draws the r10000 as 1U, so give it `"ru": 2`.

### Page fields

| Field | Default | Description |
|-------|---------|-------------|
| `racks` | — | Array of racks (below). Required unless `racksFrom` or `racksCsv` is set |
| `racksFrom` | — | `pageName` of another rack page whose `racks` to reuse, e.g. a rear-view page of the same racks (it gets the CSV data too) |
| `face` | `front` | `front` or `rear` for every rack on the page; a rack's own `face` wins |
| `racksCsv` | — | CSV file (or array of files), path relative to the spec: places devices and/or adds asset data — see [Rack CSV import](#rack-csv-import) |
| `csvKey` | `Label` / `Hostname` / `Name` | CSV column that names the device (matched to item `label`) |
| `dataTypes` | — | Field types for shape data, e.g. `{ "PO Number": "string", "Purchase Cost": "number", "Go-Live": "date" }`. Without it, a field whose name contains "date" or "expir" is a date; everything else is text. Also allowed in `diagram` |
| `rackLabelFields` | — | Data fields printed after each label's detail, e.g. `["Asset Tag", "Scheduled Decom Date"]`. Also allowed in `diagram` |

### `diagram` fields for rack pages

| Field | Default | Description |
|-------|---------|-------------|
| `rackTopIn` | `1.0` | Space above the tallest rack (below the title), inches |
| `rackBottomIn` | `1.85` (`0.6` without footer) | Floor line above the page bottom, inches; all racks stand on it |
| `rackScale` | auto | Max page inches per real inch. Default fits the tallest rack between `rackTopIn` and `rackBottomIn` (≈0.108 for 42U on 11 in) and, when no rack sets `x`, fits all racks and their label columns across the page width |
| `rackStartX` | `0.4` | Left edge of the first rack; the next racks follow left to right |
| `rackLabelWidthIn` | `2.2` | Width of the label column right of each rack |
| `rackGapIn` | `0.35` | Gap between one rack's label column and the next rack |
| `rackRailIn` | `0.16` | Rail width (U numbers are printed on the left rail) |
| `rackFontSize` | `6` | Label size, pt |

### `racks[]`

| Field | Default | Description |
|-------|---------|-------------|
| `id` | — | Short id, used in shape names |
| `name` | `id` | Caption above the rack |
| `uHeight` | `42` | Rack units |
| `face` | page `face` | `front` or `rear` |
| `x` | auto | Frame left edge, inches |
| `items` | `[]` | Equipment (below) |

### `items[]`

| Field | Required | Description |
|-------|----------|-------------|
| `u` | Yes | Lowest rack unit the item occupies (U1 = bottom) |
| `master` | No | Product master, e.g. `"C9300-48P Front"`. Resized to the rack and bottom-aligned on `u`, keeping its own aspect ratio |
| `masterRear` | No | Master for rear views when it isn't `master` with `Front` → `Rear` (e.g. `"C9200-48x Rear"`) |
| `type` | No | Generic item drawn as a labelled block when there is no `master`: `patch-panel`, `fiber-panel`, `cable-manager`, `blank`, `shelf`, `pdu`, `ups`, `generic` |
| `ru` | No | Height in RU. Default: from the master's drawn height, or `1` for generic items |
| `text` | No | Text inside a generic block (default: the type name) |
| `label` | No | Hostname / asset name beside the rack |
| `detail` | No | Model, IP etc. after the label (next line when `ru` ≥ 2) |
| `fontSize` | No | Label size override, pt |
| `model` | No | Used when there is no `master` or `type`: tries `"<model> Front"`, then `"<model>"`; else a labelled block showing the model. Also the default `detail` |
| `data` | No | Asset fields stored as Visio shape data, e.g. `{ "Asset Tag": "HQ-100101", "Date Installed": "2024-03-15", "Owning Department": "IT" }` — any names, any number |

Every rack item gets shape data (right-click > Data > Shape Data in Visio, and usable in
Review > Shape Reports): `Rack`, `U Position`, `Rack Units`, `Face`, `Label`, then every `data`
field in order. Dates are real Visio dates (sortable and filterable in reports): write them as
`yyyy-mm-dd`; `m/d/yyyy` and `15-Mar-2024` are read too (slash dates are month first). A value that
doesn't parse as a date is stored as text with a warning; a blank value leaves the field empty.
A field the master already has (the F5 shapes carry `SerialNumber`, `AssetNumber` etc.) is filled in
rather than duplicated — names are matched without spaces.

Checks (logged as warnings, the page is still drawn): items past the top or below U1, two
items in the same U, a master drawn noticeably taller than its `ru`, or — with no `ru` — a
drawn height that isn't close to whole RUs (antennas, modules — e.g. `C8300-1N1S-6G Front` is
a 1RU router drawn 3.8 RU tall with LTE antennas: without `"ru": 1` it reserves 4U), a missing
master (red-outlined placeholder block), and a missing rear view (front view used). Each rack
gets a summary line: units, used, free, view.

```json
{ "type": "rack",
  "diagram": { "title": "MDF Racks", "pageName": "Racks Front", "pageWidthIn": 17, "pageHeightIn": 11 },
  "racks": [ { "id": "a", "name": "MDF Rack A", "uHeight": 42, "items": [
      { "u": 42, "type": "patch-panel", "text": "24-port Cat6", "label": "PP-A1" },
      { "u": 40, "master": "C9300-48P Front", "label": "CORE-SW1", "detail": "C9300-48P  10.0.2.1" },
      { "u": 31, "master": "C8300-2N2S-6T Front", "label": "RTR1" },
      { "u": 1,  "ru": 2, "type": "ups", "text": "UPS 3 kVA" } ] } ] }
```

### Rack CSV import

`"racksCsv": "assets.csv"` on a rack page reads a CSV (Excel "CSV UTF-8" is fine) before Visio
starts. Headers are matched ignoring case, spaces and punctuation. Each row does one of two things:

- **Place a device** — the row has `Rack` and `U`. The rack is matched by `id` or `name`, or created
  (`Rack Height` sets its size, default 42U). The device is drawn from `Master`, else `Model`
  (looked up as `"<Model> Front"`, then `"<Model>"`), else `Type` (`patch-panel`, `ups` …), else a
  labelled block.
- **Add data to a device** — no `Rack`/`U`: the row's `Label` / `Hostname` / `Name` (or `csvKey`)
  is matched to an item `label` already in `racks[]`. CSV values replace the item's `data` values
  of the same name.

| Column (aliases) | Used for |
|------------------|----------|
| `Rack` (`Rack Name`, `Rack ID`) | Rack to place the device in |
| `U` (`Start U`, `Position`, `Rack Position`) | Lowest U |
| `RU` (`Height`, `Rack Units`, `Height U`) | Height in RU |
| `Rack Height` (`Rack Size`) | Size of a rack the CSV creates |
| `Master`, `Master Rear`, `Type`, `Text`, `Detail`, `Face`, `Font Size` | As the `items[]` fields |
| `Label` (`Hostname`, `Name`, `Device Name`) | Item label and match key (also kept as data) |
| `Model` (`Model Number`, `PID`, `Product ID`, `Part Number`) | Master lookup and default detail (also kept as data) |
| **anything else** | A shape data field with the header as its name — e.g. `Asset Tag`, `Serial Number`, `Date Installed`, `Date Into Production`, `Owning Department`, `Managing Department`, `Cost Center`, `Support Contract`, `Warranty Expiration`, `End of Support Date`, `Predicted Decom Date`, `Scheduled Decom Date`, `Status`, `Notes` |

The run warns about rows that match no device, a label that appears twice, a `U` that isn't a
number, and rows with neither `Rack`/`U` nor a label. Samples: `samples/Rack-Elevation-Assets.csv`
(adds data to every device in `Rack-Elevation.json`) and `samples/Rack-From-CSV.json` +
`Rack-From-CSV.csv` (a whole rack placed from the CSV).

```csv
Rack,Rack Height,U,RU,Hostname,Model,Type,Text,Asset Tag,Date Installed,Owning Department,Scheduled Decom Date
IDF-2,24,24,,PP-I3,,patch-panel,24-port Cat6,,,,
IDF-2,24,22,,IDF2-SW1,C9300-48P,,,HQ-100501,2025-08-04,IT Infrastructure,2032-08-31
,,,,HQ-CORE-SW1,,,,HQ-100101,2024-03-15,IT Infrastructure,2030-06-30
```

---

## Layout tips

- Page is 11×8.5 inches (letter landscape). Keep all nodes between x: 0.5–10.5 and y: 0.5–8.0.
- Visio Y axis: top of page = 0, bottom = pageHeightIn. The script flips coords internally.
- Standard top-down tier layout:
  - Internet/WAN edge: y ≈ 0.5–1.5
  - Firewall/DMZ: y ≈ 1.8–2.5
  - Core switches: y ≈ 3.0–3.8
  - Distribution: y ≈ 4.0–4.8
  - Access / APs: y ≈ 5.0–5.8
  - End devices: y ≈ 6.5–7.5

---

## Example

```json
{
  "diagram": {
    "title": "Branch Office Network",
    "pageName": "Branch Topology",
    "pageWidthIn": 11,
    "pageHeightIn": 8.5
  },
  "nodes": [
    {
      "id": "isr",
      "master": "ISR 4000 Series",
      "label": "ISR4331\n10.0.0.1",
      "x": 4.75, "y": 0.6,
      "width": 1.0, "height": 0.75,
      "tier": "wan"
    },
    {
      "id": "core-sw",
      "master": "Catalyst 9300 Series",
      "label": "C9300-48P\n10.0.2.1",
      "x": 4.75, "y": 3.1,
      "width": 1.0, "height": 0.75,
      "tier": "core"
    }
  ],
  "connectors": [
    {
      "from": "isr",
      "to": "core-sw",
      "linkType": "routed",
      "label": "Gi0/0/1 — 10.0.0.0/30"
    }
  ]
}
```
