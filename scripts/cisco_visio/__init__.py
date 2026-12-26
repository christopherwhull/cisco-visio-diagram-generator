"""Python port of New-CiscoVisioDiagram.ps1 (cv-12), driving Visio through COM (pywin32).

Stage 1 (this version): spec loading, Visio session, stencils and master lookup, page setup,
title box, text boxes, info box, footer, z-order, PNG export, save and verification.
Not yet ported: nodes, connectors, PoE, FHRP, legend (stage 2), rack pages (stage 3),
rack CSV import and shape data (stage 4). Until then use the PowerShell script for those.
"""

__version__ = "0.1.0"
