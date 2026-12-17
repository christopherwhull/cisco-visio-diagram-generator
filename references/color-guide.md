# Cisco Diagram Color Guide

Standard colors for Cisco network diagrams, consistent with Cisco dCloud and official templates.

## Link colors by type
| Link type | Color | Hex |
|-----------|-------|-----|
| Layer 3 routed link | Dark blue | #003087 |
| Layer 2 trunk | Orange | #E07000 |
| Layer 2 access | Gray | #808080 |
| Management (OOB) | Purple | #7030A0 |
| WAN / MPLS | Red | #C00000 |
| Internet / untrusted | Dark red | #800000 |
| Wireless backhaul | Teal | #00B0F0 |
| vPC / port-channel | Dark orange | #C55A11 |

## Shape fill colors by tier
| Tier / zone | Fill color | Hex |
|-------------|-----------|-----|
| Core layer | Light blue | #BDD7EE |
| Distribution layer | Light green | #E2EFDA |
| Access layer | Light yellow | #FFFF99 |
| WAN edge / internet | Light red | #FFE0E0 |
| DMZ | Light orange | #FCE4D6 |
| Data center | Light purple | #EAD1DC |
| Out-of-band / mgmt | Light gray | #F2F2F2 |

## Text
| Use | Style |
|-----|-------|
| Hostname | Bold, 10pt, black |
| IP address | Regular, 8pt, dark gray (#595959) |
| Link label | Regular, 7pt, matches link color |
| VLAN label | Regular, 7pt, dark blue |
| Zone / tier label | Bold italic, 11pt, matches tier fill border |

## Connector line weights
| Link type | Width |
|-----------|-------|
| Core uplinks | 2pt |
| Distribution uplinks | 1.5pt |
| Access / standard | 1pt |
| Management | 0.75pt dashed |
| Logical / virtual | 1pt dashed |
