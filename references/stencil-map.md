# Cisco Visio Stencil Map

Verified master names from `CISCONETWORKSHAPES_M.VSSX` (292 masters, Visio 16.0).
Use these exact strings in the `master` field of the JSON spec.

## Routers
| Device | Master name |
|--------|-------------|
| Generic router | `Router` |
| ISR / branch router | `Router` |
| ASR 1000 series | `ASR 1000 series` |
| Voice router | `Voice router` |
| Mobile access router | `Mobile access router` |
| Content service router | `Content service router` |
| Wireless router | `Wireless router` |

## Firewalls / Security
| Device | Master name |
|--------|-------------|
| ASA 5500-X | `ASA 5500` |
| PIX firewall | `PIX firewall` |
| Generic firewall | `Firewall` |
| IOS firewall (router+FW) | `IOS firewall` |
| Router + firewall combo | `Router firewall` |
| Firewall service module | `Firewall service module (FWSM)` |

## Switches
| Device | Master name |
|--------|-------------|
| Generic L3 switch / Catalyst 9300/9500 | `Layer 3 switch` |
| Generic L2 switch / Catalyst 9200/3850 | `Workgroup switch` |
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

## Servers / Endpoints
| Device | Master name |
|--------|-------------|
| Generic server | `File server` |
| Web / application server | `WWW server` |
| Communications server | `Communications server` |
| IP phone | `IP phone` |
| PC / workstation | `Workstation` |
| Generic PC | `PC man` |

## Network / Cloud
| Device | Master name |
|--------|-------------|
| Generic cloud | `Cloud` |
| Internet cloud | `Cloud` |
| Hub | `Hub` |
| Bridge | `Bridge` |

## Notes
- No Catalyst 9000 specific icons exist in this stencil — use `Layer 3 switch` for 9300/9500 and `Workgroup switch` for 9200/3850
- No Firepower 1000/2100 specific icons — use `Firewall`
- No Catalyst 9800 icon — use `WLAN controller`
- Master names are case-sensitive in `ItemU()` calls
