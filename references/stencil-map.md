# Cisco Visio Stencil Map

Verified topology master names from `CISCONETWORKSHAPES_M.VSSX` (289 unique masters in `references/master-index.json`, built into Visio 16.0+).
Use these strings in the `master` field of topology specs (matching is **case-insensitive** across the generator's merged stencil index).

For **rack elevation faceplates**, see `references/rack-masters.tsv` (930 Cisco front/rear masters across 30 product stencils) and `references/f5-rack-masters.tsv` (24 F5 hardware masters).

## Routers
| Device | Master name |
|--------|-------------|
| Generic / ISR / branch / cEdge router | `Router` |
| ASR 1000 series | `ASR 1000 series` |
| Voice router | `Voice router` |
| Mobile access router | `Mobile access router` |
| Content service router | `Content service router` |
| Wireless router | `Wireless router` |

## Firewalls / Security
| Device | Master name |
|--------|-------------|
| ASA 5500-X | `ASA 5500` |
| Generic / Firepower / Secure Firewall | `Firewall` |
| PIX firewall | `PIX firewall` |
| IOS firewall (router+FW) | `IOS firewall` |
| Router + firewall combo | `Router firewall` |
| Firewall service module | `Firewall service module (FWSM)` |

## Switches
| Device | Master name |
|--------|-------------|
| Generic L3 switch / Catalyst 9300 / 9500 | `Layer 3 switch` |
| Generic L2 switch / Catalyst 9200 / 3850 | `Workgroup switch` |
| Multilayer remote switch | `Multilayer remote switch` |
| ATM switch | `ATM Switch` |
| Content switch | `Content switch` |
| Nexus 5000 | `Nexus 5000` |
| Nexus 7000 | `Nexus 7000` |
| Nexus 1000V | `Nexus 1000` |

## Wireless
| Device | Master name |
|--------|-------------|
| Access point / Catalyst 9100 AP | `AccessPoint` |
| WLAN controller / Catalyst 9800 | `WLAN controller` |
| Wireless bridge | `Wireless bridge` |
| Wireless location appliance | `Wireless location appliance` |

## Servers, SD-WAN Controllers & Endpoints
| Device | Master name |
|--------|-------------|
| SD-WAN vManage (stand-in) | `Network management` |
| SD-WAN vBond (stand-in) | `Directory server` |
| SD-WAN vSmart (stand-in) | `Software based server` |
| Generic server | `File server` |
| Web / application server | `WWW server` |
| Communications server | `Communications server` |
| IP phone | `IP phone` |
| PC / workstation | `Workstation` or `PC` |
| Generic PC | `PC man` |

## Network / Cloud
| Device | Master name |
|--------|-------------|
| Generic / Internet / MPLS cloud | `Cloud` |
| Hub | `Hub` |
| Bridge | `Bridge` |

## Notes
- No Catalyst 9000-specific topology icons exist in `CISCONETWORKSHAPES_M.VSSX` — use `Layer 3 switch` for 9300/9500 and `Workgroup switch` for 9200/3850 (real C9200/C9300/C9500 faceplates exist in the rack product stencils).
- No Firepower / Secure Firewall topology icons exist in `CISCONETWORKSHAPES_M.VSSX` — use `Firewall` or `ASA 5500`.
- No Catalyst 9800 or SD-WAN controller topology icons exist — use `WLAN controller` for 9800, and `Network management` / `Directory server` / `Software based server` for vManage / vBond / vSmart.
- Master lookup in `CiscoVisioDiagram.ps1` and `cisco_visio` is **case-insensitive**; the built-in stencil is searched first, followed by extra stencils listed in `spec.stencils[]`.
- Full topology catalogue (440 unique masters across all 5 topology stencils): `references/master-index.json`.
