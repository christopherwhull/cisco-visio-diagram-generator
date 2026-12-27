"""Python port of CiscoVisioDiagram.ps1, driving Visio through COM (pywin32).

Covers the same spec as the PowerShell script: network pages (nodes, connectors, PoE budgets,
notes, FHRP rings, legend), rack pages and rack CSV import, text boxes, title, info box and
footer, class grouping of non-connector shapes, shape data (including per-node "data"), PNG
export, save and verification. The PowerShell script is the reference: if a feature is in the
PowerShell script but not in these modules, use the PowerShell script for it.
"""

__version__ = "1.0.0"
