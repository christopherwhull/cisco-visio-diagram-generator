# Cisco Diagram Color Guide

Exact colors, weights, and line patterns applied by `scripts/CiscoVisioDiagram.ps1` and `scripts/cisco_visio/styles.py`.

## Link colors by `linkType`

| `linkType` | Color | Hex | Weight | Style |
|------------|-------|-----|--------|-------|
| `wan` | Dark red | `#C00000` | 2 pt | Solid |
| `routed` | Navy / dark blue | `#003087` | 2 pt | Solid |
| `trunk` | Orange | `#E07000` | 1.5 pt | Solid |
| `portchannel` | Burnt orange | `#C55A11` | 1.5 pt | Solid |
| `access` | Gray | `#808080` | 1 pt | Solid |
| `wireless` | Cyan / teal | `#00B0F0` | 1 pt | Solid |
| `management` | Purple | `#7030A0` | 0.75 pt | Dashed (`LinePattern 2`) |
| `ha` | Green | `#00A651` | 1.5 pt | Dashed (`LinePattern 2`) |
| `overlay` | Teal (SD-WAN IPsec) | `#008B8B` | 1.5 pt | Dashed (`LinePattern 2`) |
| `control` | Gray (SD-WAN DTLS/TLS) | `#7F7F7F` | 1 pt | Dotted (`LinePattern 3`) |
| `default` | Gray | `#808080` | 1 pt | Solid |

## SD-WAN underlay transport colors (`tloc`)

When `tloc` is set on a connector, it overrides the `linkType` color and adds an `"Underlay: ..."` legend row:

| `tloc` keyword | Legend label | Hex |
|----------------|--------------|-----|
| `mpls` | MPLS | `#7030A0` |
| `biz-internet` | Business internet | `#C00000` |
| `public-internet` | Public internet | `#E46C0A` |
| `lte` | LTE | `#00A651` |
| `metro-ethernet` | Metro Ethernet | `#2E75B6` |
| `private1` | Private 1 | `#8B5A2B` |
| `private2` | Private 2 | `#5B9BD5` |
| `gold` | Gold | `#BF9000` |
| `silver` | Silver | `#A6A6A6` |

Any connector can also set `"color": "#RRGGBB"` to override both `linkType` and `tloc`.

## Fallback rectangle fill colors by `tier`

Used when a node's `master` is not found in any loaded stencil:

| `tier` | Fill color | Hex |
|--------|------------|-----|
| `wan` | Light red | `#FFE0E0` |
| `dmz` | Light orange | `#FCE4D6` |
| `core` | Light blue | `#BDD7EE` |
| `distribution` | Light green | `#E2EFDA` |
| `access` | Light yellow | `#FFFF99` |
| `datacenter` | Light purple | `#EAD1DC` |
| `management` / `default` | Light gray | `#F2F2F2` |

## Default panel & annotation colors

| Element | Default Fill / Bg | Default Border / Line | Default Font |
|---------|-------------------|-----------------------|--------------|
| Title box | `#FFFFFF` | `#FFFFFF` | 14 pt bold |
| Info box | `#EBF3FB` | `#7BAFD4` | 6 pt |
| Legend | `#FAFAFA` | `#AAAAAA` | 6 pt |
| Footer (left / right) | `#F2F2F2` / `#EBF3FB` | `#AAAAAA` | 6 pt |
| Node label (outside / inside) | Transparent | None | 9 pt (`#000000` / `#FFFFFF`) |
| Connector label | Transparent | None | 5 pt |
| FHRP ring & caption | None | `#2E75B6` dashed | 7 pt |
| Node notes callout | Light yellow | Dashed leader | 6 pt Consolas |
