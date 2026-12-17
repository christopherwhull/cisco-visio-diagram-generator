# Cisco Visio Diagram Generator

A PowerShell script that generates multi-page Cisco network topology diagrams (`.vsdx`) from a structured JSON specification, using Visio COM automation and official Cisco stencils.

## Features

- **Multi-page diagrams** — one tab per branch/site, all from a single JSON spec
- **A/Z end connector labels** — each link shows port, IP, and gateway for both endpoints
- **Structured VLAN & SSID tables** — defined as JSON arrays, rendered automatically
- **PoE budget totals** — calculates and displays cumulative PoE watts above each switch
- **Branch info box** — dynamic top-right panel rendered from JSON fields (no hardcoding)
- **Document footer** — file path, creation date, script run time, project metadata
- **Connection legend** — colored line swatches matching actual connector styles
- **SDN / virtual device support** — node master shapes and labels fully configurable

## Requirements

- Windows with Microsoft Visio (desktop, Click-to-Run) installed
- Cisco Network Shapes stencil (`CISCONETWORKSHAPES_M.VSSX`)
  - Installed with Visio, or place in `~/Documents/My Shapes/Cisco/`
- PowerShell 5.1+

## Usage

```powershell
.\scripts\New-CiscoVisioDiagram.ps1 `
    -SpecPath  "samples\Company-Network-Branch-Offices.json" `
    -OutputPath "output\diagram.vsdx"
```

The output filename is auto-timestamped. If the spec has a `site.name`, that becomes the filename base.

## JSON Spec Structure

```json
{
  "site": { "name": "...", "code": "...", "noc": "...", "emergency": "..." },
  "project": { "name": "...", "start": "...", "end": "...", "funded": "...",
               "clientAcceptance": "...", "designAcceptedBy": "..." },
  "pages": [
    {
      "diagram":    { "title": "...", "pageName": "...", "pageWidthIn": 9, "pageHeightIn": 6.5 },
      "branchInfo": { "name": "...", "code": "...", "address": "...", "noc": "...", "emergency": "..." },
      "nodes":      [ { "id": "isr", "master": "Router", "label": "ISR4331\n10.1.0.1",
                        "x": 2.95, "y": 0.65, "width": 0.35, "height": 0.27,
                        "tier": "wan", "fontSize": 6, "poeW": 0 } ],
      "connectors": [ { "from": "internet", "to": "isr", "linkType": "wan",
                        "aPort": "ISP-GE", "aIp": "203.0.113.1/30",
                        "zPort": "Gi0/0/0", "zIp": "203.0.113.2/30", "zGw": "203.0.113.1" } ],
      "vlans": [ { "id": 10, "name": "Users", "subnet": "10.1.10.0/24", "gw": "10.1.10.1" } ],
      "ssids": [ { "name": "Corp-Secure", "vlan": 30, "security": "WPA3-Ent", "band": "5GHz" } ],
      "textBoxes": [ { "id": "vlan-ssid-table", "x": 6.15, "y": 1.80,
                       "width": 2.70, "height": 2.50, "fontSize": 6,
                       "bgColor": "#F0F7ED", "generateFrom": "vlans-ssids" } ]
    }
  ]
}
```

### Node tiers (control background color)
`wan` · `dmz` · `core` · `distribution` · `access` · `datacenter` · `management`

### Connector link types (control line color/weight)
`wan` · `routed` · `trunk` · `access` · `wireless` · `management` · `portchannel`

### Connector fields
| Field | Description |
|---|---|
| `aPort` / `zPort` | Interface name on A (from) / Z (to) end |
| `aIp` / `zIp` | IP address or mode (Trunk, VLAN N) |
| `aGw` / `zGw` | Gateway IP (routed links) |
| `diagonal` | `true` for straight diagonal routing |
| `fromSide` | `"left"` or `"right"` to offset the A-end attachment point |

## Sample

The included `samples/Company-Network-Branch-Offices.json` spec builds a 3-tab diagram for Austin, Dallas, and Houston branches (ISR → SDN-FW → Core Switch → Access/WLC → endpoints).

## Claude Code Skill

This repo includes a `SKILL.md` for use as a [Claude Code](https://claude.ai/code) skill. When installed, Claude can generate or update Cisco network diagrams directly from a conversation.
