# Cisco Visio Diagram JSON Spec Schema

Authoritative field reference for JSON specs read by `scripts/CiscoVisioDiagram.ps1`, the Python COM port (`scripts/cisco_visio/`), and the pure non-COM OOXML builder (`scripts/cisco_visio/build_ooxml.py`). All coordinates are in inches, with origin `(0, 0)` at the **top-left** of the page (the generator converts to Visio's bottom-left Y axis internally).

> **Non-COM OOXML (`build_ooxml.py`):** Reads the exact same topology and `"type": "rack"` spec format below (including `racksFrom`, `racksCsv`, F5 `User.ShowBack` rear views, FHRP rings, node notes, and Visio Date/Number Shape Data) using `.vssx` stencils only; legacy binary `.vss` stencils require the COM builders unless converted to `.vssx`.

---

## Top-level keys

A spec can be **multi-page** (top-level `pages[]` array) or **single-page** (page keys directly at the top level).

| Key | Required | Description |
|-----|----------|-------------|
| `pages` | No | Array of page objects (one Visio tab per entry). Omit for a single-page spec |
| `site` | No | Site metadata shown in the top-right info box when a page does not define `branchInfo`; `site.name` also sets the timestamped output filename base |
| `project` | No | Project metadata shown in the right half of the document footer (`name`, `start`, `end`, `funded`, `clientAcceptance`, `designAcceptedBy`, or any custom camelCase keys) |
| `stencils` | No | Array of extra `.vssx`/`.vss` stencil paths to load in addition to the built-in `CISCONETWORKSHAPES_M.VSSX` (supports `%USERPROFILE%` expansion) |
| `diagram` | Yes (single-page) | Page-level settings (placed inside each `pages[]` entry for multi-page specs) |
| `nodes` | Yes (topology) | Array of device shapes. Not used on rack pages |
| `connectors` | Yes (topology) | Array of links between nodes. Not used on rack pages |
| `type` | No | Set to `"rack"` for a rack elevation page — see **Rack elevation pages** below |

### Page-level keys (inside each `pages[]` object, or top-level on single-page specs)

| Key | Required | Description |
|-----|----------|-------------|
| `diagram` | Yes | Page title, tab name, size, print setup, layout/style/show overrides |
| `skip` | No | `true` skips building this page (default `false`) |
| `type` | No | `"rack"` for a rack elevation page; omit for topology pages |
| `branchInfo` | No | Page-specific info box key/value map (overrides top-level `site`) |
| `nodes` | Topology | Device icons / shapes |
| `connectors` | Topology | Glued links between nodes |
| `fhrp` | No | Array of HSRP / VRRP / GLBP redundant gateway pairs |
| `vlans` | No | Structured VLAN array `{ id, name, subnet, gw }` for auto-generated tables |
| `ssids` | No | Structured SSID array `{ name, vlan, security, band }` for auto-generated tables |
| `textBoxes` | No | Array of manual text boxes, tier-band backgrounds (`id: "tier-..."`), or auto-generated VLAN/SSID tables (`generateFrom: "vlans-ssids"`) |
| `racks` / `racksFrom` / `racksCsv` | Rack | Rack definitions, rear-page reuse, or CSV import (see **Rack elevation pages**) |

---

## `diagram` object

| Field | Required | Default | Description |
|-------|----------|---------|-------------|
| `title` | Yes | `"Cisco Diagram"` | Diagram title shown in the top-left title box and footer |
| `pageName` | No | `"Network"` | Visio page tab name |
| `pageWidthIn` | No | `11` | Page width in inches |
| `pageHeightIn` | No | `8.5` | Page height in inches |
| `printSetup` | No | Tabloid / landscape / fit 1×1 | Print settings — see **`diagram.printSetup`** |
| `show` | No | All `true` (rack `legend`: `false`) | Show/hide panels — see **`diagram.show`** |
| `layout` | No | Built-in defaults | Override auto-placed box coordinates — see **`diagram.layout`** |
| `style` | No | Built-in defaults | Override panel colors and font sizes — see **`diagram.style`** |
| `legendUsedOnly` | No | `false` | `true` drops default legend rows for link types the page doesn't use. `ha`, `tloc`, `overlay`, and `control` rows always appear only when used; the legend box grows to fit |
| `legendEntries` | No | Built-in 7-row default | Custom array of `{ name, color, weight?, dash?, pattern? }` replacing the auto legend |
| `legendYTop` | No | `4.40` | Deprecated shortcut for `layout.legend.yFromTop` |
| `tierOrder` | No | `["wan","dmz","core","distribution","access","datacenter","management"]` | Top-to-bottom tier band order for auto-layout |
| `groupRows` | No | `false` | `true` also groups each horizontal row of devices with the same `tier` (centers within 0.1 in of the next) as `group_row_<tier>_<n>`, numbered top to bottom per tier. Each device keeps its own group inside the row. Rows of one device are skipped |
| `linkEntry` | No | `"center"` | Where links meet devices. `"center"`: `diagonal` links aim at the device centers. `"zone"`: links that change `tier`, or run between a `Cloud` and another device (ISP to router), use the top/bottom; links within a tier use the sides (top/bottom when one device sits directly above the other). `diagonal` links sharing an edge are spread along it. An explicit `fromSide` still sets the A end |
| `contentStartX` | No | `0.4` | Left bound (in) for `row` / tier auto-layout |
| `contentEndX` | No | `pageWidthIn * 0.65` | Right bound (in) for `row` / tier auto-layout |
| `contentStartY` | No | `0.8` | Top of first tier band (in from page top) |
| `contentEndY` | No | Above footer (`pageHeightIn - 0.4` if hidden) | Bottom of last tier band (in from page top) |

---

## `diagram.printSetup` object

| Field | Default | Description |
|-------|---------|-------------|
| `paperKind` | `5` | Windows paper kind (`5` = Tabloid 11×17", `1` = Letter 8.5×11", `9` = A4) |
| `landscape` | `true` | `true` for landscape, `false` for portrait |
| `fitPagesX` | `1` | Fit-to-page columns (`0` = use `scalePct` instead) |
| `fitPagesY` | `1` | Fit-to-page rows |
| `scalePct` | — | Fixed scale percent; setting this disables fit-to-page |

---

## `diagram.show` object

| Field | Default | Description |
|-------|---------|-------------|
| `titleBox` | `true` | Top-left diagram title |
| `infoBox` | `true` | Top-right site/branch info panel |
| `footer` | `true` | Bottom document + project metadata band |
| `legend` | `true` (`false` on rack pages) | Right-side connection legend |

---

## `diagram.layout` object

Override any auto-placed box. All measurements are in inches. Omit any field to keep the default.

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
| `yFromTop` | `4.40` | Top edge from page top (auto-clamped above footer) |
| `width` | `2.70` | Box width |
| `height` | `1.20` | Minimum box height (auto-expands to fit rows) |
| `rowHeight` | `0.115` | Height of each legend row |
| `swatchWidth` | `0.22` | Width of each line swatch |

### `layout.footer`
| Field | Default | Description |
|-------|---------|-------------|
| `height` | `1.10` | Footer band height |
| `bottomMargin` | `0.20` | Gap between footer and page bottom |
| `sideMargin` | `0.15` | Left and right margin |
| `splitRatio` | `0.50` | Fractional split between document info (left) and project info (right) |

---

## `diagram.style` object

| Section | Fields | Defaults |
|---------|--------|----------|
| `titleBox` | `fontSize`, `fillColor`, `lineColor` | `14`, `#FFFFFF`, `#FFFFFF` |
| `infoBox` | `fontSize`, `fillColor`, `lineColor` | `6`, `#EBF3FB`, `#7BAFD4` |
| `legend` | `fontSize`, `bgColor`, `borderColor` | `6`, `#FAFAFA`, `#AAAAAA` |
| `footer` | `fontSize`, `bgColor`, `rightFillColor` | `6`, `#F2F2F2`, `#EBF3FB` |
| `connector` | `labelFontSize` | `5` |

---

## `nodes` array — per node

| Field | Required | Default | Description |
|-------|----------|---------|-------------|
| `id` | Yes | — | Unique identifier (`^[A-Za-z][A-Za-z0-9_-]*$`), referenced by `connectors` and `fhrp` |
| `master` | Yes | — | Exact stencil master name (case-insensitive; see `references/stencil-map.md` and `references/master-index.json`). Falls back to a tier-tinted rectangle if not found |
| `label` | Yes | `""` | Displayed text. Use `\n` for hostname + IP on separate lines |
| `x` | No\* | auto | Left edge in inches from page left. Omit to auto-place via `row` or `tier` |
| `y` | No\* | auto | Top edge in inches from page top. Omit to auto-place via `tier` |
| `width` | Yes | — | Shape width in inches (typical Cisco icon: `1.0`) |
| `height` | Yes | — | Shape height in inches (typical Cisco icon: `0.75`) |
| `tier` | No | `"default"` | Zone (`wan`, `dmz`, `core`, `distribution`, `access`, `datacenter`, `management`). Sets fallback fill color and tier auto-layout band |
| `row` | No | — | Row group key: nodes sharing `row` without `x` are spaced evenly between `contentStartX` and `contentEndX` |
| `fontSize` | No | `9` | Label font size in points |
| `labelSide` | No | `"outer"` | Label placement: `outer` (left on left half of page, right on right half), `left`, `right`, `above`, `below`, or `inside`. Outside labels use separate `ObjType = 4` text shapes so connectors do not route around them |
| `labelColor` | No | `#000000` (`#FFFFFF` when `inside`) | Text color: `#RRGGBB`, `"black"`, or `"auto"` |
| `labelInside` | No | `false` | Legacy alias: `true` is equivalent to `"labelSide": "inside"` |
| `poeW` | No | `0` | PoE watts drawn; non-zero values append `<N>W PoE` to the node label and sum into the upstream switch's label (`PoE NN.NW`) |
| `ip` | No | 2nd line of `label` | Explicit management IP written to Shape Data (`IPAddress`) and alt text |
| `model` | No | — | Device model written to Shape Data (`Model`) and alt text |
| `data` | No | — | Arbitrary key/value object written as Visio Shape Data rows on the node (e.g., `Room`, `Rack`, `Asset Tag`, `Serial Number`) |
| `notes` | No | — | Config snippet or callout text (string or array of lines), rendered in Consolas on a light-yellow box with a dashed leader and stored in `Notes` shape data |
| `notesSide` | No | `"below"` | Callout placement outside icon and label: `below`, `above`, `left`, `right` |
| `notesOffset` | No | `[0, 0]` | `[dx, dy]` inches to nudge the note (`dy` is downward) |
| `notesWidth` | No | `1.8` | Note box width in inches (height auto-fits lines) |
| `notesFontSize` | No | `6` | Note font size in points |

\* A node needs `x` (or `row` or `tier`) and `y` (or `tier`).

**Typical sizes by device type:**

| Device type | `width` | `height` |
|-------------|---------|----------|
| Router / firewall | `1.0` | `0.75` |
| Switch (core / distro / access) | `1.0` | `0.75` |
| WLC / controller | `1.0` | `0.75` |
| Access point | `0.75` | `0.75` |
| Cloud / internet | `1.25` | `0.75` |
| Workstation / IP phone | `0.75` | `0.75` |

### Tier auto-layout

A node with a `tier` and no `y` is placed automatically (see `samples/Tier-Auto-Layout.json`):

- Each tier used on the page gets one horizontal band, top to bottom in the order `wan`, `dmz`, `core`, `distribution`, `access`, `datacenter`, `management` (unknown tiers go last in order of appearance). Each node is centered vertically in its band.
- If the node also omits `x` and `row`, nodes in the same tier are spread evenly across `contentStartX`..`contentEndX`.
- Nodes with explicit `x` or `y` keep their coordinates, so fixed and auto-placed nodes can be mixed.

---

## `connectors` array — per connector

| Field | Required | Default | Description |
|-------|----------|---------|-------------|
| `from` | Yes | — | Source (A-end) node `id` |
| `to` | Yes | — | Destination (Z-end) node `id` |
| `linkType` | No | `"default"` | `wan`, `routed`, `trunk`, `access`, `wireless`, `management`, `portchannel`, `ha`, `overlay` (SD-WAN IPsec, teal dashed), `control` (SD-WAN DTLS/TLS, gray dotted), or `default` (gray) |
| `aPort` / `zPort` | No | — | Interface name on the A (`from`) and Z (`to`) endpoints |
| `aIp` / `zIp` | No | — | IP address or mode string (`Trunk`, `VLAN 10`) on the A and Z endpoints |
| `aGw` / `zGw` | No | — | Gateway IP (stored in Shape Data) |
| `label` | No | — | Freeform connector text (used when `aPort`/`zPort`/`aIp`/`zIp` are omitted) |
| `bandwidth` | No | — | Circuit or tunnel speed (e.g. `"500 Mbps"`). Placed between A and Z on stacked labels, or on the final line for horizontal / `label`-only links; written to Shape Data as `Bandwidth` |
| `tloc` | No | — | SD-WAN transport color for underlay links: `mpls`, `biz-internet`, `public-internet`, `lte`, `metro-ethernet`, `private1`, `private2`, `gold`, `silver`. Overrides line color and adds an `"Underlay: ..."` legend row |
| `color` | No | — | Hex `#RRGGBB` line color override (wins over `linkType` and `tloc`) |
| `diagonal` | No | `false` | `true` forces straight diagonal routing (`ShapeRouteStyle = 2`) instead of right-angle. The line runs center to center behind the icons, so it meets each icon's visible outline; an explicit `fromSide` still sets the A end |
| `fromSide` | No | center glue | Offsets the A-end attachment: `"left"` or `"right"` (bottom ±0.30 in), `"center"` (bottom-center), or `"middle"` (shape center, line emerges from behind — use on `Cloud` shapes) |
| `labelStack` | No | `false` | `true` stacks A over Z vertically even on horizontal links (use for short horizontal gaps) |
| `labelPos` | No | `0.5` | `0`–`1` fraction along the connector (on `diagonal` links, along the part between the two device frames) via `Controls.TextPosition.X`, normalized left-to-right; use e.g. `0.33` / `0.67` on crossing link pairs |

**Label formatting rules:**
- `linkType: "routed"` and `"wan"` combine `Interface IP(CIDR)` on a single line per end; other link types put interface and IP/mode on separate lines.
- Horizontal links (`|BeginY - EndY| < 0.05 in`) render A and Z side by side unless `labelStack: true`.

---

## `vlans`, `ssids`, and `textBoxes`

### `vlans[]`
```json
{ "id": 10, "name": "Users", "subnet": "10.1.10.0/24", "gw": "10.1.10.1" }
```

### `ssids[]`
```json
{ "name": "Corp-Secure", "vlan": 30, "security": "WPA3-Ent", "band": "5GHz" }
```

### `textBoxes[]`

| Field | Required | Default | Description |
|-------|----------|---------|-------------|
| `id` | Yes | — | Box identifier (`textbox_<id>`). IDs starting with `tier-` (e.g. `tier-wan`) are sent behind all other boxes and shapes during the z-order pass |
| `x`, `y`, `width`, `height` | Yes | — | Box position and size in inches (top-left origin) |
| `content` | No | `""` | Static text content (ignored when `generateFrom` is set) |
| `generateFrom` | No | — | `"vlans-ssids"` auto-generates formatted VLAN (with FHRP column when `fhrp[]` is present) and SSID tables from the page's `vlans` and `ssids` arrays |
| `bgColor` | No | `"#F7F7F7"` | Fill color (`#RRGGBB`) |
| `fontSize` | No | `8` | Text size in points |
| `fontName` | No | Visio default | Font name (e.g. `"Consolas"` for aligned monospace tables); warns and keeps default if unavailable |
| `bold` | No | `false` | `true` renders bold text |
| `align` | No | `"left"` | Horizontal alignment: `left`, `center`, `right` |
| `verticalAlign` | No | `"top"` | Vertical alignment: `top`, `middle`, `bottom` |

---

## `fhrp` array — HSRP / VRRP / GLBP pairs

One entry per redundant gateway pair; one entry can hold multiple VLAN groups. Draws a dashed ring (`ObjType = 4`) around its members with a caption, adds a role line to each member's label, and adds an HSRP/VRRP/GLBP column to the generated VLAN table.

| Field | Required | Description |
|-------|----------|-------------|
| `protocol` | No | `HSRP` (default), `VRRP`, or `GLBP` |
| `members` | Yes | Array of `{ "node", "role", "priority" }`. Adds e.g. `"HSRP Active (110)"` to each member's label |
| `groups` | No | Array of `{ "id", "vlan", "name", "vip" }`. Matched to a VLAN by `vlan`, else `vip` = VLAN `gw`, else `id` = VLAN `id` |
| `label` | No | Caption override. Default: one group -> `HSRP 10 · VIP 10.10.10.1`; several -> `HSRP groups 10, 20, 30 +4` |
| `captionPos` | No | `bottom` (default) or `top` of the ring |
| `color` | No | Ring and caption color (default `#2E75B6`) |
| `padding` | No | Gap between members and ring in inches (default `0.08`) |
| `fontSize` | No | Caption size in points (default `7`) |

```json
"fhrp": [{
  "protocol": "HSRP",
  "members": [
    { "node": "dist1", "role": "active",  "priority": 110 },
    { "node": "dist2", "role": "standby", "priority": 100 }
  ],
  "groups": [
    { "id": 10, "vlan": 10, "name": "USERS-GW", "vip": "10.10.10.1" },
    { "id": 20, "vlan": 20, "name": "VOICE-GW", "vip": "10.10.20.1" }
  ]
}]
```

Keep each `vip` equal to the VLAN's `gw` so the ring and VLAN table stay consistent.

---

## Rack elevation pages — `"type": "rack"`

A page with `"type": "rack"` draws EIA-310 rack elevations (U1 at the bottom) instead of a topology: no `nodes` or `connectors`, and `show.legend` defaults to `false`. Title box, info box, text boxes, and footer work normally. Samples: `samples/Rack-Elevation.json`, `samples/Rack-From-CSV.json`.

Cisco product faceplates come from cisco.com product stencils unpacked under `%USERPROFILE%\Documents\My Shapes\Cisco\`, indexed in `references/rack-masters.tsv` (930 masters across 30 stencils). 19-inch masters fill the rack width; narrower desktop chassis (ISR 4221/4321, ASA 5505) render centered at true width. Line cards and chassis modules (`A9K-*`, NIM, SM-X) are not placed. Faceplates always keep their native aspect ratio.

F5 hardware stencils (`%USERPROFILE%\Documents\My Shapes\F5\F5_Hardware_Stencils_v2.2\F5_Hardware_Stencils_v2.2.vssx`) are indexed in `references/f5-rack-masters.tsv` (24 masters). Both local names and universal `NameU` names match (`"VELOS 4U"` / `"VELOCITY 4U"`). On rear pages, i-Series and rSeries toggle `User.ShowBack`; older models are front-only. Pass `"ru": 2` explicitly for `r10000` (its stencil artwork is 1U).

### Page fields

| Field | Default | Description |
|-------|---------|-------------|
| `racks` | — | Array of racks (below). Required unless `racksFrom` or `racksCsv` is set |
| `racksFrom` | — | `pageName` of another rack page whose `racks` (including merged CSV data) to reuse, e.g. for a rear-view page |
| `face` | `"front"` | `front` or `rear` for every rack on the page; a rack's own `face` wins |
| `racksCsv` | — | CSV file (or array of files), relative to the spec: places devices and/or enriches asset Shape Data — see [Rack CSV import](#rack-csv-import) |
| `csvKey` | `Label` / `Hostname` / `Name` | CSV column matched to item `label` |
| `dataTypes` | — | Shape Data type overrides, e.g. `{ "PO Number": "string", "Purchase Cost": "number", "Go-Live": "date" }`. Without it, field names containing `date` or `expir` become real Visio dates; others are text. Also allowed in `diagram` |
| `rackLabelFields` | — | Data fields printed after each label's detail, e.g. `["Asset Tag", "Scheduled Decom Date"]`. Also allowed in `diagram` |

### `diagram` fields for rack pages

| Field | Default | Description |
|-------|---------|-------------|
| `rackTopIn` | `1.0` | Space above the tallest rack (below title), inches |
| `rackBottomIn` | `1.85` (`0.6` without footer) | Floor line above page bottom, inches |
| `rackScale` | auto | Max page inches per real inch; auto-fits height and (when no rack sets `x`) page width |
| `rackStartX` | `0.4` | Left edge of the first rack |
| `rackLabelWidthIn` | `2.2` | Width of the label column right of each rack |
| `rackGapIn` | `0.35` | Gap between one rack's label column and the next rack |
| `rackRailIn` | `0.16` | Rail width (U numbers print on the left rail) |
| `rackFontSize` | `6` | Label font size in points |

### `racks[]`

| Field | Default | Description |
|-------|---------|-------------|
| `id` | — | Short identifier used in shape names |
| `name` | `id` | Caption above the rack |
| `uHeight` | `42` | Rack height in U |
| `face` | page `face` | `front` or `rear` |
| `x` | auto | Frame left edge in inches |
| `items` | `[]` | Array of rack equipment |

### `items[]`

| Field | Required | Description |
|-------|----------|-------------|
| `u` | Yes | Lowest rack unit occupied (U1 = bottom) |
| `master` | No | Product master, e.g. `"C9300-48P Front"` (resized to rack width, aspect ratio preserved, bottom-aligned on `u`) |
| `masterRear` | No | Rear master override when it is not `master` with `Front` -> `Rear` (e.g. `"C9200-48x Rear"`) |
| `type` | No | Generic block when no `master` is given: `patch-panel`, `fiber-panel`, `cable-manager`, `blank`, `shelf`, `pdu`, `ups`, `generic` |
| `ru` | No | Height in RU (default: derived from master height, or `1` for generic blocks) |
| `text` | No | Label printed inside a generic block (default: `type` name) |
| `label` | No | Hostname / asset name beside the rack |
| `detail` | No | Model, IP, etc. after `label` (next line when `ru >= 2`) |
| `fontSize` | No | Label font size override in points |
| `model` | No | Fallback when no `master`/`type`: tries `"<model> Front"`, then `"<model>"`, else draws a labelled block; also default `detail` |
| `data` | No | Arbitrary asset key/value map stored as Visio Shape Data |

Every rack item receives Visio Shape Data (`Rack`, `U Position`, `Rack Units`, `Face`, `Label`, plus all `data` fields). Dates (`yyyy-mm-dd`, `m/d/yyyy`, or `15-Mar-2024`) are stored as real sortable Visio dates. Warnings are logged for out-of-range U, overlapping U, antenna/oversized masters (`C8300-1N1S-6G Front` needs `"ru": 1`), missing masters (red placeholder), and missing rear views (front view fallback).

### Rack CSV import

`"racksCsv": "assets.csv"` reads a CSV (UTF-8 with or without BOM) before Visio starts. Headers are matched ignoring case, spaces, and punctuation:

- **Place a device** — row has `Rack` and `U` (matches or creates the rack; uses `Master`, else `Model` -> `"<Model> Front"` / `"<Model>"`, else `Type`, else a labelled block).
- **Add data to a device** — no `Rack`/`U`: matches `Label` / `Hostname` / `Name` (or `csvKey`) to an existing item's `label` and merges all remaining columns into its `data`.

| Column (aliases) | Used for |
|------------------|----------|
| `Rack` (`Rack Name`, `Rack ID`) | Target rack |
| `U` (`Start U`, `Position`, `Rack Position`, `U Pos`) | Lowest U |
| `RU` (`Height`, `Rack Units`, `Height U`) | Height in RU |
| `Rack Height` (`Rack Size`, `Rack U Height`) | Size of a CSV-created rack (default `42`) |
| `Master`, `Master Rear`, `Type`, `Text`, `Detail`, `Face`, `Font Size` | Same as `items[]` fields |
| `Label` (`Hostname`, `Name`, `Device Name`) | Item label and match key (also kept in Shape Data) |
| `Model` (`Model Number`, `PID`, `Product ID`, `Part Number`) | Master lookup and default detail (also kept in Shape Data) |
| **Any other column** | Stored as Visio Shape Data with the original header name |

---

## Minimal single-page example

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
      "master": "Router",
      "label": "ISR4331\n10.0.0.1",
      "x": 4.75, "y": 0.6,
      "width": 1.0, "height": 0.75,
      "tier": "wan"
    },
    {
      "id": "core-sw",
      "master": "Layer 3 switch",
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
      "aPort": "Gi0/0/1", "aIp": "10.0.0.1/30",
      "zPort": "Gi1/0/1", "zIp": "10.0.0.2/30"
    }
  ]
}
```

---

## Template cloner manifest schema (`cisco_visio.clone`)

`python -m cisco_visio.clone` duplicates archetype tabs from a template `.vsdx` in pure OOXML (`python-vsdx`) using a JSON manifest (`--spec`), a multi-site CSV (`--csv`), or both combined. Samples: `samples/Clone-Sites-Sample.json`, `samples/Clone-Sites-Sample.csv`.

### JSON manifest keys

| Key | Required | Description |
|-----|----------|-------------|
| `template` | No | Path to template `.vsdx` (optional if passed via `--template`) |
| `keepTemplates` | No | `true` keeps original template tabs in output (default `false`) |
| `publicPaths` / `publicUser` | No | Mask footer paths as `C:\Users\<publicUser>\...` |
| `project` | No | Project metadata written to `footer_project` |
| `sites` (or `pages`) | Yes | Array of site tab overrides (below) |

**Per-site object (`sites[]`):** `pageName` (new tab name), `templatePage` (source tab name or 0-based index, default `0`), `title` (`diagram_title`), `replace` (page-wide `{ "old": "new" }` string replacement across text/Shape Data/comments), `branchInfo`, `nodes` (dict by node `id` or list of `{ id, label, hostname, ip, model, poeW, data }`), `connectors` (`{ shape | from + to, linkType, aPort, aIp, zPort, zIp, bandwidth, label, labelStack, data }`), `vlans`/`ssids`/`fhrp` (regenerates `textbox_vlan_ssid_table`/`textbox_vlan_table`), `textBoxes` (dict or list), and `shapes` (direct overrides by exact Visio shape `Name`).

### CSV inventory columns (`--csv`)

Headers are matched case- and space-insensitively:
- **Page routing:** `Page` (`Site`/`Tab`), `Template` (`Template Page`), `Title`
- **Target object:** `Target` (`ID`/`Node`/`Shape`) — node ID (`rtr1`), connector (`isp1->rtr1` or `connector_001`), exact shape name (`textbox_*`, `rackitem_*`, `branch_info`), or `PAGE`/blank for page-level fields
- **Content & links:** `Label`/`Text` (`\n` for line breaks), `Hostname`, `IP`, `Model`, `PoE`, `From`, `To`, `LinkType`, `APort`, `AIp`, `ZPort`, `ZIp`, `Bandwidth`, `ReplaceFrom`/`ReplaceTo`
- **Any other column:** Written directly as Visio Shape Data (`Prop.*`) on the target shape (e.g., `Room`, `Rack`, `Asset Tag`, `Serial Number`, `Owner`)

