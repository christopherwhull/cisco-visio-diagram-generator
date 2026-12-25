# Cisco Visio Diagram JSON Spec Schema

The spec file drives `New-CiscoVisioDiagram.ps1`. All coordinates are in inches,
origin at top-left of the page.

---

## Top-level keys

| Key | Required | Description |
|-----|----------|-------------|
| `diagram` | Yes | Page-level settings |
| `nodes` | Yes | Array of device shapes |
| `connectors` | Yes | Array of links between nodes |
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
| `x` | Yes | Left edge of shape in inches from page left |
| `y` | Yes | Top edge of shape in inches from page top |
| `width` | Yes | Shape width in inches. Typical Cisco icon: `1.0` |
| `height` | Yes | Shape height in inches. Typical Cisco icon: `0.75` |
| `tier` | No | Zone for rectangle fallback fill color. Values: `core`, `distribution`, `access`, `wan`, `dmz`, `datacenter`, `management` |

**Typical sizes by device type:**

| Device type | width | height |
|-------------|-------|--------|
| Router / firewall | 1.0 | 0.75 |
| Switch (access) | 1.0 | 0.75 |
| WLC / controller | 1.0 | 0.75 |
| Access point | 0.75 | 0.75 |
| Cloud / internet | 1.25 | 0.75 |
| PC / phone | 0.75 | 0.75 |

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
