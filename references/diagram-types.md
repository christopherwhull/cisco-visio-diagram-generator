# Diagram Type Layouts and Conventions

## Network Topology (L2/L3)

**Page**: Letter landscape (11" × 8.5")

**Layout pattern** (top to bottom):
```
[ WAN / Internet cloud ]
        |
[ Edge routers / ASA / FTD ]
        |
[ Core switches (9500/Nexus) ]
      /   \
[ Dist ]  [ Dist ]
  / \       / \
[Acc] [Acc] [Acc] [Acc]
```

**Conventions**:
- One row per tier, evenly spaced
- Label every link: near-end interface, far-end interface, IP subnet
- Show VLANs on trunk links as `Trunk: VL10,20,30`
- Show routing protocol on L3 links: `OSPF Area 0` or `BGP AS 65001`
- Group devices in a zone by drawing a light-fill rounded rectangle behind them
- Include a legend box (bottom right): link colors, shape key

## Data Center / Rack Diagram

**Page**: A3 portrait (11.69" × 16.54") or Letter portrait per rack

**Layout pattern**:
- One column per rack, left to right
- U positions top-down (1U at top = top of rack)
- Include: patch panels, PDUs, blank panels (gray fills)
- Label each device: hostname, model, U position range

**Rack order (typical)**:
```
1U  - Patch panel
2U  - Top-of-rack switch (Nexus/Cat 9300)
4U  - Servers / UCS blades
...
42U - PDU / UPS
```

**Conventions**:
- Color-code by function: network = blue, compute = green, storage = orange
- Draw cable paths as curved connectors between racks
- Note power draw (W) in device label if known

## WAN / SD-WAN

**Page**: Letter landscape

**Layout pattern**:
```
[ Site A ]              [ Site B ]
  router  ---MPLS---   router
    |          |           |
    +--Internet+--Zscaler--+
```

**Conventions**:
- Use MPLS Cloud shape for MPLS core
- Use Internet/Cloud shape for internet paths
- Label circuits: carrier, circuit ID, bandwidth (e.g., `AT&T MPLS — 100Mbps`)
- Show primary path solid, backup path dashed
- Include QoS policy notes on WAN links if relevant
- For SD-WAN (Silver Peak): show hub and spoke with orchestrator

## Wireless

**Page**: Letter landscape or matching floor plan scale

**Layout pattern**:
- If floor plan available: overlay APs on floor plan image
- If no floor plan: logical diagram showing WLC → AP groups → APs

**Conventions**:
- Group APs by AP group / RF profile
- Show WLC with redundancy pair (primary + secondary 9800)
- Label each AP: AP name, channel, model
- For anchor/foreign: show tunnel with dashed line between WLCs
- Show SSID-to-VLAN mappings in a table on the diagram
- Include HA/SSO relationship between WLC pair
