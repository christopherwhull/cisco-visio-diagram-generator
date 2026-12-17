#Requires -Version 5.1
<#
.SYNOPSIS
    Generates a Cisco network diagram (.vsdx) using Visio COM automation and Cisco stencils.
    Supports single-page specs and multi-page site specs (pages array).

.PARAMETER SpecPath
    Path to a JSON spec file. Single-page: top-level diagram/nodes/connectors.
    Multi-page: top-level site{} + pages[] array.

.PARAMETER OutputPath
    Path for the output .vsdx file (timestamped automatically).

.PARAMETER PreviewPath
    Optional path for a PNG preview of page 1. Defaults to OutputPath with .png extension.

.PARAMETER Force
    Accepted for compatibility; output is always a new timestamped file.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SpecPath,
    [Parameter(Mandatory)][string]$OutputPath,
    [string]$PreviewPath,
    [switch]$Force
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($OutputPath -notmatch '\.vsdx$') { throw "OutputPath must end in .vsdx" }
if (-not (Test-Path $SpecPath)) { throw "Spec file not found: $SpecPath" }

$SpecPath = Resolve-Path $SpecPath
$scriptStart = Get-Date
$ts       = Get-Date -Format 'yyyyMMdd-HHmmss'
$base     = [System.IO.Path]::GetFileNameWithoutExtension($OutputPath)
$dir      = if ([System.IO.Path]::IsPathRooted($OutputPath)) {
                [System.IO.Path]::GetDirectoryName($OutputPath)
            } else {
                Join-Path (Get-Location) ([System.IO.Path]::GetDirectoryName($OutputPath))
            }

$OutputPath  = Join-Path $dir "$base-$ts.vsdx"
$PreviewPath = if ($PreviewPath) { $PreviewPath } else { Join-Path $dir "$base-$ts.png" }
Write-Host "Output  : $OutputPath"
Write-Host "Preview : $PreviewPath"

$spec = Get-Content $SpecPath -Raw | ConvertFrom-Json

# If spec has a site.name, use it as the output filename base (sanitized)
if ($spec.PSObject.Properties['site'] -and $spec.site.PSObject.Properties['name']) {
    $siteName    = ($spec.site.name -replace '[^\w\s-]','' -replace '\s+','-' -replace '-{2,}','-').Trim('-')
    $OutputPath  = Join-Path $dir "$siteName-$ts.vsdx"
    $PreviewPath = Join-Path $dir "$siteName-$ts.png"
    Write-Host "Output  : $OutputPath  (from site.name)"
    Write-Host "Preview : $PreviewPath"
}

# Multi-page detection: spec has a 'pages' array
$isMultiPage = $spec.PSObject.Properties['pages'] -and $spec.pages.Count -gt 0
$pageSpecs   = if ($isMultiPage) { [array]$spec.pages } else { @($spec) }
$topSite     = if ($spec.PSObject.Properties['site']) { $spec.site } else { $null }
$topProject = if ($spec.PSObject.Properties['project']) { $spec.project } else { $null }

# Stencil
$stencilFile = "C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX"
if (-not (Test-Path $stencilFile)) {
    $stencilFile = "$env:USERPROFILE\Documents\My Shapes\Cisco\CISCONETWORKSHAPES_M.VSSX"
    if (-not (Test-Path $stencilFile)) { throw "Cisco stencil not found." }
}

function To-VisBgr([string]$hex) {
    $h = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0,2),16)
    $g = [Convert]::ToInt32($h.Substring(2,2),16)
    $b = [Convert]::ToInt32($h.Substring(4,2),16)
    return "RGB($r,$g,$b)"
}

function Build-VlanSsidContent($ps) {
    $lines = @()
    if ($ps.PSObject.Properties['vlans'] -and $ps.vlans.Count -gt 0) {
        $lines += 'VLAN TABLE'
        $lines += 'VLAN  Name        Subnet           GW'
        $lines += '----  ----------  ---------------  ----------'
        foreach ($v in $ps.vlans) {
            $id   = "$($v.id)".PadRight(5)
            $name = "$($v.name)".PadRight(11)
            if ($v.PSObject.Properties['gw'] -and $v.gw) {
                $sub = "$($v.subnet)".PadRight(16)
                $lines += "$id $name $sub $($v.gw)"
            } else {
                $lines += "$id $name $($v.subnet)"
            }
        }
    }
    if ($ps.PSObject.Properties['ssids'] -and $ps.ssids.Count -gt 0) {
        if ($lines.Count -gt 0) { $lines += '' }
        $lines += 'SSID MAP'
        $lines += 'SSID             VLAN  Security    Band'
        $lines += '---------------  ----  ----------  ----'
        foreach ($s in $ps.ssids) {
            $sname = "$($s.name)".PadRight(16)
            $vlan  = "$($s.vlan)".PadRight(5)
            $sec   = "$($s.security)".PadRight(11)
            $lines += "$sname $vlan $sec $($s.band)"
        }
    }
    return $lines -join "`n"
}

function Build-ConnLabel($conn) {
    $aLines = @()
    if ($conn.PSObject.Properties['aPort'] -and $conn.aPort) { $aLines += $conn.aPort }
    if ($conn.PSObject.Properties['aIp']   -and $conn.aIp)   { $aLines += $conn.aIp   }

    $zLines = @()
    if ($conn.PSObject.Properties['zPort'] -and $conn.zPort) { $zLines += $conn.zPort }
    if ($conn.PSObject.Properties['zIp']   -and $conn.zIp)   { $zLines += $conn.zIp   }

    if ($aLines.Count -gt 0 -or $zLines.Count -gt 0) {
        return ($aLines + @('') + $zLines) -join "`n"
    }
    if ($conn.PSObject.Properties['label'] -and $conn.label) { return $conn.label }
    return ''
}

$linkStyle = @{
    'routed'      = @{ color = To-VisBgr '#003087'; weight = '2 pt';    dash = $false }
    'trunk'       = @{ color = To-VisBgr '#E07000'; weight = '1.5 pt';  dash = $false }
    'access'      = @{ color = To-VisBgr '#808080'; weight = '1 pt';    dash = $false }
    'wan'         = @{ color = To-VisBgr '#C00000'; weight = '2 pt';    dash = $false }
    'management'  = @{ color = To-VisBgr '#7030A0'; weight = '0.75 pt'; dash = $true  }
    'wireless'    = @{ color = To-VisBgr '#00B0F0'; weight = '1 pt';    dash = $false }
    'portchannel' = @{ color = To-VisBgr '#C55A11'; weight = '1.5 pt';  dash = $false }
    'default'     = @{ color = To-VisBgr '#808080'; weight = '1 pt';    dash = $false }
}

$tierFill = @{
    'core'         = To-VisBgr '#BDD7EE'
    'distribution' = To-VisBgr '#E2EFDA'
    'access'       = To-VisBgr '#FFFF99'
    'wan'          = To-VisBgr '#FFE0E0'
    'dmz'          = To-VisBgr '#FCE4D6'
    'datacenter'   = To-VisBgr '#EAD1DC'
    'management'   = To-VisBgr '#F2F2F2'
    'default'      = To-VisBgr '#F2F2F2'
}

$visio   = $null
$doc     = $null
$ownProc = $false

Write-Host "Connecting to Visio..."
try {
    $visio = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Visio.Application")
    Write-Host "  Attached to running Visio."
} catch {
    Write-Host "  Launching Visio..."
    Start-Process -FilePath "VISIO.EXE"
    Start-Sleep -Seconds 5
    $visio = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Visio.Application")
    $ownProc = $true
    Write-Host "  Visio $($visio.Version) ready."
}

try {
    Write-Host "Loading stencil..."
    $stencil = $visio.Documents.OpenEx($stencilFile, 64)
    Write-Host "  $($stencil.Masters.Count) masters loaded."

    $doc = $visio.Documents.Add('')
    $firstVPage      = $true
    $previewExported = $false
    $firstPageSpec   = $null

    foreach ($ps in $pageSpecs) {
        $pgW    = if ($ps.diagram.PSObject.Properties['pageWidthIn'])  { $ps.diagram.pageWidthIn  } else { 11 }
        $pgH    = if ($ps.diagram.PSObject.Properties['pageHeightIn']) { $ps.diagram.pageHeightIn } else { 8.5 }
        $pgName = if ($ps.diagram.PSObject.Properties['pageName'])     { $ps.diagram.pageName     } else { 'Network' }
        $pgTitle= if ($ps.diagram.PSObject.Properties['title'])        { $ps.diagram.title        } else { 'Cisco Diagram' }

        if ($firstVPage) {
            $page = $doc.Pages.Item(1)
            $firstVPage  = $false
            $firstPageSpec = $ps
        } else {
            $page = $doc.Pages.Add()
        }
        $page.Name = $pgName

        $page.PageSheet.CellsSRC(1,0,0).FormulaU = "$pgW in"
        $page.PageSheet.CellsSRC(1,0,1).FormulaU = "$pgH in"

        # Title box (top-left)
        $titleShape = $page.DrawRectangle(0.4, ($pgH - 0.1), 5.5, ($pgH - 0.5))
        $titleShape.Text = $pgTitle
        $titleShape.Name = 'diagram_title'
        $titleShape.CellsU('LineColor').FormulaU      = 'THEMEGUARD(RGB(255,255,255))'
        $titleShape.CellsU('FillForegnd').FormulaU    = 'THEMEGUARD(RGB(255,255,255))'
        $titleShape.CellsU('Char.Size').FormulaU        = '14 pt'
        $titleShape.CellsU('Char.Style').FormulaU      = '17'
        $titleShape.CellsU('Para.HorzAlign').FormulaU  = '0'
        $titleShape.CellsU('VerticalAlign').FormulaU   = '0'
        $titleShape.SendToBack()

        # Row auto-layout: nodes with 'row' but no 'x' get evenly-spaced X
        $layoutStart = if ($ps.diagram.PSObject.Properties['contentStartX']) { $ps.diagram.contentStartX } else { 0.4 }
        $layoutEnd   = if ($ps.diagram.PSObject.Properties['contentEndX'])   { $ps.diagram.contentEndX   } else { $pgW * 0.65 }

        $rowGroups = @{}
        foreach ($node in $ps.nodes) {
            if ($node.PSObject.Properties['row'] -and -not $node.PSObject.Properties['x']) {
                $r = [string]$node.row
                if (-not $rowGroups.ContainsKey($r)) { $rowGroups[$r] = @() }
                $rowGroups[$r] += $node
            }
        }
        foreach ($r in $rowGroups.Keys) {
            $members = $rowGroups[$r]; $count = $members.Count
            $span = $layoutEnd - $layoutStart; $step = $span / ($count + 1)
            for ($ri = 0; $ri -lt $count; $ri++) {
                $members[$ri] | Add-Member -NotePropertyName 'x' -NotePropertyValue ([math]::Round($layoutStart + $step * ($ri + 1) - $members[$ri].width / 2, 3)) -Force
            }
        }

        # Place nodes
        Write-Host "  [$pgName] Placing $($ps.nodes.Count) nodes..."
        $shapeMap = @{}

        foreach ($node in $ps.nodes) {
            $master = $null
            try { $master = $stencil.Masters.ItemU($node.master) } catch {}

            if ($master) {
                $cx    = $node.x + ($node.width  / 2)
                $cy    = $pgH - $node.y - ($node.height / 2)
                $shape = $page.Drop($master, $cx, $cy)
                $shape.CellsU('Width').FormulaU  = "$($node.width) in"
                $shape.CellsU('Height').FormulaU = "$($node.height) in"
            } else {
                Write-Warning "  Master '$($node.master)' not found - using rectangle for '$($node.id)'"
                $left   = $node.x
                $top    = $pgH - $node.y
                $right  = $node.x + $node.width
                $bottom = $pgH - $node.y - $node.height
                $shape  = $page.DrawRectangle($left, $top, $right, $bottom)
                $tier   = if ($node.PSObject.Properties['tier']) { $node.tier.ToLower() } else { 'default' }
                $fill   = if ($tierFill.ContainsKey($tier)) { $tierFill[$tier] } else { $tierFill['default'] }
                $shape.CellsU('FillForegnd').FormulaU = "THEMEGUARD($fill)"
            }

            $shape.Name = "node_$($node.id -replace '-','_')"
            $nodeLabel = $node.label
            if ($node.PSObject.Properties['poeW'] -and [double]$node.poeW -gt 0) {
                $nodeLabel += "`n$($node.poeW)W PoE"
            }
            $shape.Text = $nodeLabel

            $nodeFontSize = if ($node.PSObject.Properties['fontSize']) { $node.fontSize } else { 7 }
            $shape.CellsU('Char.Size').FormulaU = "$nodeFontSize pt"
            $shapeMap[$node.id] = $shape
            Write-Host "    Placed: $($node.id)"
        }

        # Draw connectors
        Write-Host "  [$pgName] Drawing $($ps.connectors.Count) connectors..."
        $connIdx = 1

        foreach ($conn in $ps.connectors) {
            if (-not $shapeMap.ContainsKey($conn.from)) { Write-Warning "Unknown node '$($conn.from)' - skipping"; continue }
            if (-not $shapeMap.ContainsKey($conn.to))   { Write-Warning "Unknown node '$($conn.to)' - skipping";   continue }

            $fromShape = $shapeMap[$conn.from]
            $toShape   = $shapeMap[$conn.to]

            $connector = $page.Drop($visio.ConnectorToolDataObject, 0, 0)
            $connector.Name = "connector_$('{0:D3}' -f $connIdx)"
            $connIdx++

            $connector.CellsU('BeginX').GlueTo($fromShape.CellsU('PinX'))
            $connector.CellsU('EndX').GlueTo($toShape.CellsU('PinX'))

            $fromSideVal = if ($conn.PSObject.Properties['fromSide']) { $conn.fromSide } else { '' }
            if ($fromSideVal -eq 'left') {
                $connector.CellsU('BeginX').FormulaU = "$($fromShape.Name)!PinX - 0.13 in"
            } elseif ($fromSideVal -eq 'right') {
                $connector.CellsU('BeginX').FormulaU = "$($fromShape.Name)!PinX + 0.13 in"
            }

            $isDiagonal = $conn.PSObject.Properties['diagonal'] -and $conn.diagonal
            if ($isDiagonal) {
                try { $connector.CellsU('ShapeRouteStyle').FormulaU = '2' } catch {}
            }

            $connector.SendToBack()

            $lt = if ($conn.PSObject.Properties['linkType']) { $conn.linkType.ToLower() } else { 'default' }
            $ls = if ($linkStyle.ContainsKey($lt)) { $linkStyle[$lt] } else { $linkStyle['default'] }

            $connector.CellsU('LineColor').FormulaU  = "THEMEGUARD($($ls.color))"
            $connector.CellsU('LineWeight').FormulaU = $ls.weight
            if ($ls.dash) { $connector.CellsU('LinePattern').FormulaU = '2' }

            $connLabel = Build-ConnLabel $conn
            if ($connLabel) {
                $connector.Text = $connLabel
                $connector.CellsU('Char.Size').FormulaU = '5 pt'
            }

            Write-Host "    Connected: $($conn.from) -> $($conn.to)"
        }

        # PoE budget labels above switches
        $poeW_map = @{}
        foreach ($node in $ps.nodes) {
            if ($node.PSObject.Properties['poeW'] -and [double]$node.poeW -gt 0) {
                $poeW_map[$node.id] = [double]$node.poeW
            }
        }
        $switchPoeTotals = @{}
        foreach ($conn in $ps.connectors) {
            if ($poeW_map.ContainsKey($conn.to)) {
                if (-not $switchPoeTotals.ContainsKey($conn.from)) { $switchPoeTotals[$conn.from] = 0.0 }
                $switchPoeTotals[$conn.from] += $poeW_map[$conn.to]
            }
        }
        foreach ($swId in $switchPoeTotals.Keys) {
            $totalPoe = $switchPoeTotals[$swId]
            if ($totalPoe -gt 0 -and $shapeMap.ContainsKey($swId)) {
                $swNode = $ps.nodes | Where-Object { $_.id -eq $swId } | Select-Object -First 1
                $cx     = $swNode.x + $swNode.width  / 2
                $topV   = $pgH - $swNode.y
                $poeBox = $page.DrawRectangle(($cx - 0.50), ($topV + 0.22), ($cx + 0.50), ($topV + 0.07))
                $poeBox.Text = "PoE: $($totalPoe.ToString('F1'))W"
                $poeBox.CellsU('LinePattern').FormulaU    = '0'
                $poeBox.CellsU('FillPattern').FormulaU    = '0'
                $poeBox.CellsU('Char.Size').FormulaU      = '5 pt'
                $poeBox.CellsU('Para.HorzAlign').FormulaU = '1'
                $poeBox.CellsU('VerticalAlign').FormulaU  = '0'
                $poeBox.CellsU('Char.Color').FormulaU     = "THEMEGUARD($(To-VisBgr '#7030A0'))"
                $poeBox.SendToBack()
            }
        }
        Write-Host "  [$pgName] Added PoE budget labels."

        # Render textBoxes from spec
        if ($ps.PSObject.Properties['textBoxes']) {
            Write-Host "  [$pgName] Rendering $($ps.textBoxes.Count) text boxes..."
            foreach ($tb in $ps.textBoxes) {
                $tbLeft   = $tb.x
                $tbTop    = $pgH - $tb.y
                $tbRight  = $tb.x + $tb.width
                $tbBottom = $pgH - $tb.y - $tb.height
                $tbShape  = $page.DrawRectangle($tbLeft, $tbTop, $tbRight, $tbBottom)
                $tbShape.Name = "textbox_$($tb.id -replace '[^A-Za-z0-9]','_')"
                $tbContent = ''
                if ($tb.PSObject.Properties['generateFrom'] -and $tb.generateFrom -eq 'vlans-ssids') {
                    $tbContent = Build-VlanSsidContent $ps
                } elseif ($tb.PSObject.Properties['content'] -and $tb.content) {
                    $tbContent = $tb.content
                }
                $tbShape.Text = $tbContent

                $bgHex = if ($tb.PSObject.Properties['bgColor']) { $tb.bgColor } else { '#F7F7F7' }
                $tbShape.CellsU('FillForegnd').FormulaU = "THEMEGUARD($(To-VisBgr $bgHex))"
                $tbShape.CellsU('LineColor').FormulaU   = "THEMEGUARD($(To-VisBgr '#CCCCCC'))"

                $fs = if ($tb.PSObject.Properties['fontSize']) { $tb.fontSize } else { 8 }
                $tbShape.CellsU('Char.Size').FormulaU = "$fs pt"

                $bold = $tb.PSObject.Properties['bold'] -and $tb.bold
                if ($bold) { $tbShape.CellsU('Char.Style').FormulaU = '17' }

                $align = if ($tb.PSObject.Properties['align']) { $tb.align } else { 'left' }
                $tbShape.CellsU('Para.HorzAlign').FormulaU  = switch ($align) { 'center' { '1' } 'right' { '2' } default { '0' } }
                $tbShape.CellsU('VerticalAlign').FormulaU   = '0'
                $tbShape.SendToBack()

                Write-Host "    Text box: $($tb.id)"
            }
        }

        # Branch-info box (top-right) - all fields from branchInfo rendered dynamically
        $branchInfo = if ($ps.PSObject.Properties['branchInfo']) { $ps.branchInfo } elseif ($topSite) { $topSite } else { $null }
        if ($branchInfo) {
            $ibW    = 2.70
            $ibH    = 1.40
            $ibL    = $pgW - $ibW - 0.15
            $ibR    = $pgW - 0.15
            $ibTopV = $pgH - 0.25
            $ibBotV = $pgH - 0.25 - $ibH

            $ibShape = $page.DrawRectangle($ibL, $ibTopV, $ibR, $ibBotV)
            $ibShape.Name = 'branch_info'

            $lines = @()
            foreach ($prop in $branchInfo.PSObject.Properties) {
                $rawName = $prop.Name.ToLower(); $label = (Get-Culture).TextInfo.ToTitleCase($rawName)
                $lines += "${label}: $($prop.Value)"
            }
            $ibShape.Text = $lines -join "`n"

            $ibShape.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#EBF3FB'))"
            $ibShape.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#7BAFD4'))"
            $ibShape.CellsU('Char.Size').FormulaU       = '6 pt'
            $ibShape.CellsU('Para.HorzAlign').FormulaU = '0'
            $ibShape.CellsU('VerticalAlign').FormulaU  = '0'
            $ibShape.SendToBack()
            Write-Host "  [$pgName] Added branch-info box."
        }

        # Document footer — left: doc/file info  |  right: project info (if present)
        $elapsed   = (Get-Date) - $scriptStart
        $fH        = 1.10
        $fTopV     = 0.20 + $fH
        $fBotV     = 0.20
        $fL        = 0.15
        $fR        = $pgW - 0.15
        $fMid      = $fL + ($fR - $fL) * 0.50

        # Background
        $fBg = $page.DrawRectangle($fL, $fTopV, $fR, $fBotV)
        $fBg.Name = 'footer_bg'
        $fBg.Text = ''
        $fBg.CellsU('FillForegnd').FormulaU  = "THEMEGUARD($(To-VisBgr '#F2F2F2'))"
        $fBg.CellsU('LineColor').FormulaU    = "THEMEGUARD($(To-VisBgr '#AAAAAA'))"
        $fBg.SendToBack()

        # Doc info (left half)
        $fDoc = $page.DrawRectangle(($fL + 0.08), ($fTopV - 0.06), ($fMid - 0.05), ($fBotV + 0.06))
        $fDoc.Name = 'footer_doc'
        $fFileName = [System.IO.Path]::GetFileName($OutputPath)
        $fDoc.Text = "Document: $pgTitle`nFile: $fFileName`nPath: $OutputPath`nCreated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  |  Run time: $([math]::Round($elapsed.TotalSeconds,1))s"
        $fDoc.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#F2F2F2'))"
        $fDoc.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#F2F2F2'))"
        $fDoc.CellsU('Char.Size').FormulaU       = '6 pt'
        $fDoc.CellsU('Para.HorzAlign').FormulaU = '0'
        $fDoc.CellsU('VerticalAlign').FormulaU  = '0'
        $fDoc.SendToBack()

        # Project info (right half) — all fields from project{} rendered dynamically
        if ($topProject) {
            $fProj = $page.DrawRectangle(($fMid + 0.05), ($fTopV - 0.06), ($fR - 0.08), ($fBotV + 0.06))
            $fProj.Name = 'footer_project'
            $pLines = @('PROJECT')
            foreach ($prop in $topProject.PSObject.Properties) {
                $rawName = ($prop.Name -creplace '([A-Z])',' $1').TrimStart().ToLower(); $label = (Get-Culture).TextInfo.ToTitleCase($rawName)
                $pLines += "${label}: $($prop.Value)"
            }
            $fProj.Text = $pLines -join "`n"
            $fProj.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#EBF3FB'))"
            $fProj.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#F2F2F2'))"
            $fProj.CellsU('Char.Size').FormulaU       = '6 pt'
            $fProj.CellsU('Para.HorzAlign').FormulaU = '0'
            $fProj.CellsU('VerticalAlign').FormulaU  = '0'
            $fProj.SendToBack()
        }
        Write-Host "  [$pgName] Added doc footer."

        # Auto legend - right panel, below VLAN table - swatch lines drawn from linkStyle definitions
        $lgndDefs = @(
            @{ name = 'WAN Uplink';       color = '#C00000'; weight = '2 pt';    dash = $false }
            @{ name = 'Routed L3';        color = '#003087'; weight = '2 pt';    dash = $false }
            @{ name = '802.1Q Trunk';     color = '#E07000'; weight = '1.5 pt';  dash = $false }
            @{ name = 'Access Port';      color = '#808080'; weight = '1 pt';    dash = $false }
            @{ name = 'Wireless/CAPWAP';  color = '#00B0F0'; weight = '1 pt';    dash = $false }
            @{ name = 'Management';       color = '#7030A0'; weight = '0.75 pt'; dash = $true  }
            @{ name = 'Port-Channel';     color = '#C55A11'; weight = '1.5 pt';  dash = $false }
        )
        $lgX    = $pgW - 2.70 - 0.15
        $lgYTop = 4.40
        $lgW    = 2.70
        $lgH    = 0.90
        $lgPad  = 0.08
        $lgRowH = 0.090
        $lgSwW  = 0.22

        # Background box
        $lgBg = $page.DrawRectangle($lgX, ($pgH - $lgYTop), ($lgX + $lgW), ($pgH - $lgYTop - $lgH))
        $lgBg.Name = 'legend_bg'
        $lgBg.Text = ''
        $lgBg.CellsU('FillForegnd').FormulaU = "THEMEGUARD($(To-VisBgr '#FAFAFA'))"
        $lgBg.CellsU('LineColor').FormulaU   = "THEMEGUARD($(To-VisBgr '#AAAAAA'))"

        # Header label
        $lgHdr = $page.DrawRectangle(($lgX + $lgPad), ($pgH - $lgYTop - $lgPad),
                                     ($lgX + $lgW - $lgPad), ($pgH - $lgYTop - $lgPad - 0.10))
        $lgHdr.Name = 'legend_header'
        $lgHdr.Text = 'CONNECTION LEGEND'
        $lgHdr.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#FAFAFA'))"
        $lgHdr.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#FAFAFA'))"
        $lgHdr.CellsU('Char.Size').FormulaU       = '6 pt'
        $lgHdr.CellsU('Char.Style').FormulaU     = '17'
        $lgHdr.CellsU('Para.HorzAlign').FormulaU = '0'
        $lgHdr.CellsU('VerticalAlign').FormulaU  = '0'
        $lgHdr.SendToBack()

        # Swatch line + text label per link type
        for ($li = 0; $li -lt $lgndDefs.Count; $li++) {
            $ld      = $lgndDefs[$li]
            $rowYtop = $lgYTop + 0.13 + $li * $lgRowH
            $lineY   = $pgH - $rowYtop - ($lgRowH / 2)

            $lLine = $page.DrawLine(($lgX + $lgPad), $lineY, ($lgX + $lgPad + $lgSwW), $lineY)
            $lLine.Name = "legend_line_$li"
            $lLine.CellsU('LineColor').FormulaU  = "THEMEGUARD($(To-VisBgr $ld.color))"
            $lLine.CellsU('LineWeight').FormulaU = $ld.weight
            if ($ld.dash) { $lLine.CellsU('LinePattern').FormulaU = '2' }
            try { $lLine.CellsU('BeginArrow').FormulaU = '0' } catch {}
            try { $lLine.CellsU('EndArrow').FormulaU   = '0' } catch {}

            $lbl = $page.DrawRectangle(($lgX + $lgPad + $lgSwW + 0.06), ($pgH - $rowYtop),
                                       ($lgX + $lgW - $lgPad),            ($pgH - $rowYtop - $lgRowH))
            $lbl.Name  = "legend_lbl_$li"
            $lbl.Text  = $ld.name
            $lbl.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#FAFAFA'))"
            $lbl.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#FAFAFA'))"
            $lbl.CellsU('Char.Size').FormulaU       = '6 pt'
            $lbl.CellsU('Para.HorzAlign').FormulaU = '0'
            $lbl.CellsU('VerticalAlign').FormulaU  = '0'
            $lbl.SendToBack()
        }
        Write-Host "  [$pgName] Added legend."

        # Export PNG for every page — first page uses PreviewPath, others get -PageName suffix
        $pagePng = if (-not $previewExported) {
            $PreviewPath
        } else {
            [System.IO.Path]::ChangeExtension($PreviewPath, $null).TrimEnd('.') + "-$pgName.png"
        }
        Write-Host "Exporting preview: $pagePng"
        $page.Export($pagePng)
        if (-not $previewExported) { $previewExported = $true }
    }

    $visio.AlertResponse = 1
    Write-Host "Saving: $OutputPath"
    $doc.SaveAs($OutputPath)
    Write-Host "Closing doc..."
    $doc.Close()
    $doc = $null

    Write-Host ""
    Write-Host "Done." -ForegroundColor Green
    Write-Host "  Diagram : $OutputPath"
    Write-Host "  Preview : $PreviewPath"

    # Verify first page node count
    $verDoc   = $visio.Documents.Open($OutputPath)
    $verPage  = $verDoc.Pages.Item(1)
    $placed   = @($verPage.Shapes | Where-Object { $_.Name -match '^node_' }).Count
    $expected = if ($firstPageSpec) { $firstPageSpec.nodes.Count } else { 0 }
    if ($placed -lt $expected) {
        Write-Warning "Verification: expected $expected nodes on page 1, found $placed"
    } else {
        Write-Host "Verification passed: $placed/$expected nodes on page 1." -ForegroundColor Green
    }
    $totalPages = $verDoc.Pages.Count
    Write-Host "Total pages in document: $totalPages" -ForegroundColor Cyan
    $verDoc.Close()
    $verDoc = $null

} finally {
    if ($doc -ne $null)   { try { $doc.Close() } catch {} }
    if ($ownProc -and $visio -ne $null) { try { $visio.Quit() } catch {} }
    if ($visio -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($visio) | Out-Null }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
