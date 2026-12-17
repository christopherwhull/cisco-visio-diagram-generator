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
    [switch]$Force,
    [switch]$ListMasters   # dump all master names from every loaded stencil then exit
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

# Built-in Cisco stencil — resolved at startup
$builtInStencil = "C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX"
if (-not (Test-Path $builtInStencil)) {
    $builtInStencil = "$env:USERPROFILE\Documents\My Shapes\Cisco\CISCONETWORKSHAPES_M.VSSX"
    if (-not (Test-Path $builtInStencil)) { throw "Cisco stencil not found." }
}

# Extra stencils from spec.stencils[] (resolved at runtime after spec load)
$extraStencilPaths = @()
if ($spec.PSObject.Properties['stencils']) {
    foreach ($p in $spec.stencils) {
        $expanded = [System.Environment]::ExpandEnvironmentVariables($p)
        if (Test-Path $expanded) {
            $extraStencilPaths += $expanded
        } else {
            Write-Warning "Stencil not found (skipped): $p"
        }
    }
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
# Always kill hung Visio processes and wipe the recovery folder before starting
Get-Process -Name "VISIO" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
Start-Sleep -Seconds 1
Get-ChildItem "$env:LOCALAPPDATA\Microsoft\Visio" -ErrorAction SilentlyContinue |
    Remove-Item -Force -Recurse -ErrorAction SilentlyContinue
Write-Host "  Recovery folder cleared."

try {
    $visio = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Visio.Application")
    Write-Host "  Attached to running Visio."
} catch {
    Write-Host "  Launching Visio..."
    Start-Process -FilePath "VISIO.EXE"
    $visio = $null
    $waited = 0
    while (-not $visio -and $waited -lt 30) {
        Start-Sleep -Seconds 2; $waited += 2
        try { $visio = [System.Runtime.InteropServices.Marshal]::GetActiveObject("Visio.Application") } catch {}
    }
    if (-not $visio) { throw "Visio did not start within 30 seconds." }
    $ownProc = $true
    Write-Host "  Visio $($visio.Version) ready (waited ${waited}s)."
}

# Close any open/recovered documents so we start with a clean slate
$visio.AlertResponse = 2  # auto-dismiss alerts (2 = No/Don't Save)
$docsToClose = @()
foreach ($d in $visio.Documents) { $docsToClose += $d }
foreach ($d in $docsToClose) {
    try { $d.Saved = $true; $d.Close() } catch {}
}
$visio.AlertResponse = 0  # restore normal alert handling
Write-Host "  Closed $($docsToClose.Count) existing document(s)."

try {
    # Open built-in stencil first, then any extras from spec.stencils[]
    $allStencils = @()
    Write-Host "Loading stencils..."
    foreach ($sf in (@($builtInStencil) + $extraStencilPaths)) {
        $st = $visio.Documents.OpenEx($sf, 64)
        $allStencils += $st
        Write-Host "  $([System.IO.Path]::GetFileName($sf)): $($st.Masters.Count) masters"
    }

    # Build a flat name→master lookup across all stencils (first match wins)
    $masterIndex = @{}
    foreach ($st in $allStencils) {
        foreach ($m in $st.Masters) {
            $key = $m.Name.ToLower()
            if (-not $masterIndex.ContainsKey($key)) { $masterIndex[$key] = $m }
        }
    }
    Write-Host "  $($masterIndex.Count) unique masters across $($allStencils.Count) stencil(s)."

    function Find-Master([string]$name) {
        $k = $name.ToLower()
        if ($masterIndex.ContainsKey($k)) { return $masterIndex[$k] }
        return $null
    }

    # -ListMasters: dump all names + source stencil as TSV, then exit
    if ($ListMasters) {
        # Build reverse map: master name → stencil filename
        $masterSource = @{}
        foreach ($st in $allStencils) {
            $stName = [System.IO.Path]::GetFileName($st.FullName)
            foreach ($m in $st.Masters) {
                $k = $m.Name.ToLower()
                if (-not $masterSource.ContainsKey($k)) { $masterSource[$k] = $stName }
            }
        }
        Write-Output "MasterName`tStencil"
        $masterSource.GetEnumerator() | Sort-Object Key | ForEach-Object {
            Write-Output "$($_.Key)`t$($_.Value)"
        }
        foreach ($st in $allStencils) { try { $st.Close() } catch {} }
        exit 0
    }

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

        # Print setup — default: tabloid (5), landscape (2), fit 1x1
        $psPaperKind = 5; $psOrient = 2; $psFitX = 1; $psFitY = 1; $psScalePct = 0
        if ($ps.diagram.PSObject.Properties['printSetup']) {
            $psu = $ps.diagram.printSetup
            if ($psu.PSObject.Properties['paperKind'])  { $psPaperKind = [int]$psu.paperKind }
            if ($psu.PSObject.Properties['landscape'])  { $psOrient    = if ($psu.landscape) { 2 } else { 1 } }
            if ($psu.PSObject.Properties['fitPagesX'])  { $psFitX      = [int]$psu.fitPagesX }
            if ($psu.PSObject.Properties['fitPagesY'])  { $psFitY      = [int]$psu.fitPagesY }
            if ($psu.PSObject.Properties['scalePct'])   { $psScalePct  = [int]$psu.scalePct; $psFitX = 0; $psFitY = 0 }
        }
        try {
            $page.PageSheet.CellsU('PaperKind').FormulaU            = "$psPaperKind"
            $page.PageSheet.CellsU('PrintPageOrientation').FormulaU = "$psOrient"
            $page.PageSheet.CellsU('PagesX').FormulaU               = "$psFitX"
            $page.PageSheet.CellsU('PagesY').FormulaU               = "$psFitY"
        } catch { Write-Warning "Print setup skipped on $pgName`: $($_.Exception.Message)" }

        # Layout defaults — all box placements; each can be overridden via diagram.layout in JSON
        $ly = if ($ps.diagram.PSObject.Properties['layout']) { $ps.diagram.layout } else { $null }
        $sh = if ($ps.diagram.PSObject.Properties['style'])  { $ps.diagram.style  } else { $null }
        $showCfg = if ($ps.diagram.PSObject.Properties['show']) { $ps.diagram.show } else { $null }

        function Get-LyVal($section, $key, $default) {
            if ($ly -and $ly.PSObject.Properties[$section]) {
                $sec = $ly.PSObject.Properties[$section].Value
                if ($sec.PSObject.Properties[$key]) { return [double]$sec.PSObject.Properties[$key].Value }
            }
            return $default
        }
        function Get-StVal($section, $key, $default) {
            if ($sh -and $sh.PSObject.Properties[$section]) {
                $sec = $sh.PSObject.Properties[$section].Value
                if ($sec.PSObject.Properties[$key]) { return $sec.PSObject.Properties[$key].Value }
            }
            return $default
        }
        function Get-ShowVal($key) {
            if ($showCfg -and $showCfg.PSObject.Properties[$key]) { return [bool]($showCfg.PSObject.Properties[$key].Value) }
            return $true
        }

        # Title box defaults: x=0.4, yFromTop=0.1, width=5.1, height=0.4
        $tbX       = Get-LyVal 'titleBox' 'x'         0.4
        $tbYFrom   = Get-LyVal 'titleBox' 'yFromTop'  0.1
        $tbWidth   = Get-LyVal 'titleBox' 'width'     5.1
        $tbHeight  = Get-LyVal 'titleBox' 'height'    0.4
        if (Get-ShowVal 'titleBox') {
        $titleShape = $page.DrawRectangle($tbX, ($pgH - $tbYFrom), ($tbX + $tbWidth), ($pgH - $tbYFrom - $tbHeight))
        $titleShape.Text = $pgTitle
        $titleShape.Name = 'diagram_title'
        $titleShape.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr (Get-StVal 'titleBox' 'lineColor' '#FFFFFF')))"
        $titleShape.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr (Get-StVal 'titleBox' 'fillColor' '#FFFFFF')))"
        $titleShape.CellsU('Char.Size').FormulaU      = "$(Get-StVal 'titleBox' 'fontSize' 14) pt"
        $titleShape.CellsU('Char.Style').FormulaU     = '17'
        $titleShape.CellsU('Para.HorzAlign').FormulaU = '0'
        $titleShape.CellsU('VerticalAlign').FormulaU  = '0'
        $titleShape.SendToBack()
        }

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
            $master = Find-Master $node.master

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

            $nodeFontSize = if ($node.PSObject.Properties['fontSize']) { $node.fontSize } else { 9 }
            $shape.CellsU('Char.Size').FormulaU = "$nodeFontSize pt"

            # Default: white label. Override with "labelColor": "#RRGGBB" or named color.
            $rawColor = if ($node.PSObject.Properties['labelColor']) { $node.labelColor } else { '#FFFFFF' }
            if ($rawColor -match '^#([0-9A-Fa-f]{6})$') {
                $r = [Convert]::ToInt32($Matches[1].Substring(0,2),16)
                $g = [Convert]::ToInt32($Matches[1].Substring(2,2),16)
                $b = [Convert]::ToInt32($Matches[1].Substring(4,2),16)
                $visioRgb = "RGB($r,$g,$b)"
            } elseif ($rawColor -eq 'black') { $visioRgb = 'RGB(0,0,0)'
            } elseif ($rawColor -eq 'auto')   { $visioRgb = $null
            } else { $visioRgb = 'RGB(255,255,255)' }
            if ($visioRgb) { $shape.CellsU('Char.Color').FormulaU = $visioRgb }

            # Default: label sits on the device. Opt out with "labelInside": false.
            $labelInside = $true
            if ($node.PSObject.Properties['labelInside'] -and -not [bool]$node.labelInside) { $labelInside = $false }
            if ($labelInside) {
                $shape.CellsU('TxtPinX').FormulaU    = 'Width*0.5'
                $shape.CellsU('TxtPinY').FormulaU    = 'Height*0.5'
                $shape.CellsU('TxtLocPinX').FormulaU = 'TxtWidth*0.5'
                $shape.CellsU('TxtLocPinY').FormulaU = 'TxtHeight*0.5'
                $shape.CellsU('TxtWidth').FormulaU   = 'Width*0.85'
                $shape.CellsU('TxtHeight').FormulaU  = 'Height*0.85'
                $shape.CellsU('VerticalAlign').FormulaU = '1'
            }

            # Write Shape Data (Prop rows) — fields from the node JSON
            $labelLines = ($nodeLabel -split "`n")
            $nodeHostname  = $labelLines[0]
            $nodeIPAddress = if ($node.PSObject.Properties['ip']) { $node.ip }
                             elseif ($labelLines.Count -gt 1)     { $labelLines[1] }
                             else { '' }
            $nodeMeta = [ordered]@{
                'NodeID'    = $node.id
                'Hostname'  = $nodeHostname
                'IPAddress' = $nodeIPAddress
                'Master'    = if ($node.PSObject.Properties['master'])  { $node.master  } else { '' }
                'Tier'      = if ($node.PSObject.Properties['tier'])    { $node.tier    } else { '' }
                'Model'     = if ($node.PSObject.Properties['model'])   { $node.model   } else { '' }
                'PoeW'      = if ($node.PSObject.Properties['poeW'])    { "$($node.poeW)W" } else { '' }
                'PosX'      = "$($node.x) in"
                'PosY'      = "$($node.y) in"
                'Width'     = "$($node.width) in"
                'Height'    = "$($node.height) in"
            }
            foreach ($kv in $nodeMeta.GetEnumerator()) {
                if ($kv.Value -ne '') {
                    try {
                        $shape.AddNamedRow(243, $kv.Key, 0) 2>$null | Out-Null
                        $shape.CellsU("Prop.$($kv.Key)").FormulaU       = """$($kv.Value -replace '"',"'")"""
                        $shape.CellsU("Prop.$($kv.Key).Label").FormulaU = """$($kv.Key)"""
                    } catch [System.Runtime.InteropServices.COMException] {
                        # Row may already exist — try updating in place
                        try { $shape.CellsU("Prop.$($kv.Key)").FormulaU = """$($kv.Value -replace '"',"'")""" } catch {}
                    } catch {}
                }
            }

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
            $connector.CellsU('BeginY').GlueTo($fromShape.CellsU('PinY'))
            $connector.CellsU('EndX').GlueTo($toShape.CellsU('PinX'))
            $connector.CellsU('EndY').GlueTo($toShape.CellsU('PinY'))

            $fromSideVal = if ($conn.PSObject.Properties['fromSide']) { $conn.fromSide } else { '' }
            if ($fromSideVal -eq 'left') {
                $connector.CellsU('BeginX').FormulaU = "$($fromShape.Name)!PinX - 0.30 in"
                $connector.CellsU('BeginY').FormulaU = "$($fromShape.Name)!PinY - $($fromShape.Name)!Height*0.5"
            } elseif ($fromSideVal -eq 'right') {
                $connector.CellsU('BeginX').FormulaU = "$($fromShape.Name)!PinX + 0.30 in"
                $connector.CellsU('BeginY').FormulaU = "$($fromShape.Name)!PinY - $($fromShape.Name)!Height*0.5"
            } elseif ($fromSideVal -eq 'center') {
                $connector.CellsU('BeginY').FormulaU = "$($fromShape.Name)!PinY - $($fromShape.Name)!Height*0.5"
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
                $connector.CellsU('Char.Size').FormulaU = "$(Get-StVal 'connector' 'labelFontSize' 5) pt"
            }

            # Write Shape Data to connector
            $connMeta = [ordered]@{
                'LinkType'  = $lt
                'FromNode'  = $conn.from
                'ToNode'    = $conn.to
                'APort'     = if ($conn.PSObject.Properties['aPort'])  { $conn.aPort  } else { '' }
                'ZPort'     = if ($conn.PSObject.Properties['zPort'])  { $conn.zPort  } else { '' }
                'AIP'       = if ($conn.PSObject.Properties['aIp'])    { $conn.aIp    } else { '' }
                'ZIP'       = if ($conn.PSObject.Properties['zIp'])    { $conn.zIp    } else { '' }
                'VLAN'      = if ($conn.PSObject.Properties['vlan'])   { "$($conn.vlan)" } else { '' }
                'Label'     = if ($connLabel) { $connLabel } elseif ($conn.PSObject.Properties['label']) { $conn.label } else { '' }
            }
            foreach ($kv in $connMeta.GetEnumerator()) {
                if ($kv.Value -ne '') {
                    try {
                        $connector.AddNamedRow(243, $kv.Key, 0) 2>$null | Out-Null
                        $connector.CellsU("Prop.$($kv.Key)").FormulaU       = """$($kv.Value -replace '"',"'")"""
                        $connector.CellsU("Prop.$($kv.Key).Label").FormulaU = """$($kv.Key)"""
                    } catch [System.Runtime.InteropServices.COMException] {
                        try { $connector.CellsU("Prop.$($kv.Key)").FormulaU = """$($kv.Value -replace '"',"'")""" } catch {}
                    } catch {}
                }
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
                # poeLabel defaults: offsetX=0.05, width=0.90, halfHeight=0.08
                $plOffX = Get-LyVal 'poeLabel' 'offsetX'    0.05
                $plW    = Get-LyVal 'poeLabel' 'width'      0.90
                $plHH   = Get-LyVal 'poeLabel' 'halfHeight' 0.08
                $rightX = $swNode.x + $swNode.width + $plOffX
                $midV   = $pgH - $swNode.y - $swNode.height / 2
                $poeBox = $page.DrawRectangle($rightX, ($midV + $plHH), ($rightX + $plW), ($midV - $plHH))
                $poeBox.Text = "PoE: $($totalPoe.ToString('F1'))W"
                $poeBox.CellsU('LinePattern').FormulaU    = '0'
                $poeBox.CellsU('FillPattern').FormulaU    = '0'
                $poeBox.CellsU('Char.Size').FormulaU      = "$(Get-StVal 'poeLabel' 'fontSize' 5) pt"
                $poeBox.CellsU('Para.HorzAlign').FormulaU = '1'
                $poeBox.CellsU('VerticalAlign').FormulaU  = '0'
                $poeBox.CellsU('Char.Color').FormulaU     = "THEMEGUARD($(To-VisBgr (Get-StVal 'poeLabel' 'color' '#7030A0')))"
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
        if ($branchInfo -and (Get-ShowVal 'infoBox')) {
            # infoBox defaults: xFromRight=0.15, yFromTop=0.25, width=2.70, height=1.40
            $ibW    = Get-LyVal 'infoBox' 'width'       2.70
            $ibH    = Get-LyVal 'infoBox' 'height'      1.40
            $ibXR   = Get-LyVal 'infoBox' 'xFromRight'  0.15
            $ibYT   = Get-LyVal 'infoBox' 'yFromTop'    0.25
            $ibL    = $pgW - $ibW - $ibXR
            $ibR    = $pgW - $ibXR
            $ibTopV = $pgH - $ibYT
            $ibBotV = $pgH - $ibYT - $ibH

            $ibShape = $page.DrawRectangle($ibL, $ibTopV, $ibR, $ibBotV)
            $ibShape.Name = 'branch_info'

            $lines = @()
            foreach ($prop in $branchInfo.PSObject.Properties) {
                $rawName = $prop.Name.ToLower(); $label = (Get-Culture).TextInfo.ToTitleCase($rawName)
                $lines += "${label}: $($prop.Value)"
            }
            $ibShape.Text = $lines -join "`n"

            $ibShape.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr (Get-StVal 'infoBox' 'fillColor' '#EBF3FB')))"
            $ibShape.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr (Get-StVal 'infoBox' 'lineColor' '#7BAFD4')))"
            $ibShape.CellsU('Char.Size').FormulaU      = "$(Get-StVal 'infoBox' 'fontSize' 6) pt"
            $ibShape.CellsU('Para.HorzAlign').FormulaU = '0'
            $ibShape.CellsU('VerticalAlign').FormulaU  = '0'
            $ibShape.SendToBack()
            Write-Host "  [$pgName] Added branch-info box."
        }

        # Document footer — left: doc/file info  |  right: project info (if present)
        if (Get-ShowVal 'footer') {
        $elapsed   = (Get-Date) - $scriptStart
        # footer defaults: height=1.10, bottomMargin=0.20, sideMargin=0.15
        $fH        = Get-LyVal 'footer' 'height'       1.10
        $fBotMgn   = Get-LyVal 'footer' 'bottomMargin' 0.20
        $fSideMgn  = Get-LyVal 'footer' 'sideMargin'   0.15
        $fTopV     = $fBotMgn + $fH
        $fBotV     = $fBotMgn
        $fL        = $fSideMgn
        $fR        = $pgW - $fSideMgn
        $fSplit    = Get-LyVal 'footer' 'splitRatio'    0.50
        $fMid      = $fL + ($fR - $fL) * $fSplit

        $fBgColor  = Get-StVal 'footer' 'bgColor'         '#F2F2F2'
        $fRtColor  = Get-StVal 'footer' 'rightFillColor'  '#EBF3FB'
        $fFontSize = Get-StVal 'footer' 'fontSize'        6

        # Background
        $fBg = $page.DrawRectangle($fL, $fTopV, $fR, $fBotV)
        $fBg.Name = 'footer_bg'
        $fBg.Text = ''
        $fBg.CellsU('FillForegnd').FormulaU  = "THEMEGUARD($(To-VisBgr $fBgColor))"
        $fBg.CellsU('LineColor').FormulaU    = "THEMEGUARD($(To-VisBgr '#AAAAAA'))"
        $fBg.SendToBack()

        # Doc info (left half)
        $fDoc = $page.DrawRectangle(($fL + 0.08), ($fTopV - 0.06), ($fMid - 0.05), ($fBotV + 0.06))
        $fDoc.Name = 'footer_doc'
        $fFileName = [System.IO.Path]::GetFileName($OutputPath)
        $fDoc.Text = "Document: $pgTitle`nFile: $fFileName`nPath: $OutputPath`nCreated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  |  Run time: $([math]::Round($elapsed.TotalSeconds,1))s"
        $fDoc.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr $fBgColor))"
        $fDoc.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr $fBgColor))"
        $fDoc.CellsU('Char.Size').FormulaU      = "$fFontSize pt"
        $fDoc.CellsU('Para.HorzAlign').FormulaU = '0'
        $fDoc.CellsU('VerticalAlign').FormulaU  = '0'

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
            $fProj.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr $fRtColor))"
            $fProj.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr $fBgColor))"
            $fProj.CellsU('Char.Size').FormulaU      = "$fFontSize pt"
            $fProj.CellsU('Para.HorzAlign').FormulaU = '0'
            $fProj.CellsU('VerticalAlign').FormulaU  = '0'
        }
        Write-Host "  [$pgName] Added doc footer."
        } # /show footer

        # Auto legend - right panel, below VLAN table - swatch lines drawn from linkStyle definitions
        if (Get-ShowVal 'legend') {
        $lgndDefs = @(
            @{ name = 'WAN Uplink';       color = '#C00000'; weight = '2 pt';    dash = $false }
            @{ name = 'Routed L3';        color = '#003087'; weight = '2 pt';    dash = $false }
            @{ name = '802.1Q Trunk';     color = '#E07000'; weight = '1.5 pt';  dash = $false }
            @{ name = 'Access Port';      color = '#808080'; weight = '1 pt';    dash = $false }
            @{ name = 'Wireless/CAPWAP';  color = '#00B0F0'; weight = '1 pt';    dash = $false }
            @{ name = 'Management';       color = '#7030A0'; weight = '0.75 pt'; dash = $true  }
            @{ name = 'Port-Channel';     color = '#C55A11'; weight = '1.5 pt';  dash = $false }
        )
        # Override default entries if diagram.legendEntries is provided
        if ($ps.diagram.PSObject.Properties['legendEntries']) {
            $lgndDefs = @()
            foreach ($le in $ps.diagram.legendEntries) {
                $lgndDefs += @{
                    name   = $le.name
                    color  = $le.color
                    weight = if ($le.PSObject.Properties['weight']) { $le.weight } else { '1 pt' }
                    dash   = if ($le.PSObject.Properties['dash'])   { [bool]$le.dash } else { $false }
                }
            }
        }
        # legend defaults: xFromRight=0.15, yFromTop=4.40, width=2.70, height=1.20
        $lgXR   = Get-LyVal 'legend' 'xFromRight'  0.15
        $lgYTop = if ($ps.diagram.PSObject.Properties['legendYTop']) { [double]$ps.diagram.legendYTop } `
                  else { Get-LyVal 'legend' 'yFromTop' 4.40 }
        $lgW    = Get-LyVal 'legend' 'width'  2.70
        $lgH    = Get-LyVal 'legend' 'height' 1.20
        $lgX    = $pgW - $lgW - $lgXR
        $lgPad  = 0.08
        $lgRowH = Get-LyVal 'legend' 'rowHeight'    0.115
        $lgSwW  = Get-LyVal 'legend' 'swatchWidth'  0.22

        $lgBgColor     = Get-StVal 'legend' 'bgColor'     '#FAFAFA'
        $lgBorderColor = Get-StVal 'legend' 'borderColor' '#AAAAAA'
        $lgFontSize    = Get-StVal 'legend' 'fontSize'    6

        # Background box
        $lgBg = $page.DrawRectangle($lgX, ($pgH - $lgYTop), ($lgX + $lgW), ($pgH - $lgYTop - $lgH))
        $lgBg.Name = 'legend_bg'
        $lgBg.Text = ''
        $lgBg.CellsU('FillForegnd').FormulaU = "THEMEGUARD($(To-VisBgr $lgBgColor))"
        $lgBg.CellsU('LineColor').FormulaU   = "THEMEGUARD($(To-VisBgr $lgBorderColor))"

        # Header label
        $lgHdr = $page.DrawRectangle(($lgX + $lgPad), ($pgH - $lgYTop - $lgPad),
                                     ($lgX + $lgW - $lgPad), ($pgH - $lgYTop - $lgPad - 0.10))
        $lgHdr.Name = 'legend_header'
        $lgHdr.Text = 'CONNECTION LEGEND'
        $lgHdr.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr $lgBgColor))"
        $lgHdr.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr $lgBgColor))"
        $lgHdr.CellsU('Char.Size').FormulaU      = "$lgFontSize pt"
        $lgHdr.CellsU('Char.Style').FormulaU     = '17'
        $lgHdr.CellsU('Para.HorzAlign').FormulaU = '0'
        $lgHdr.CellsU('VerticalAlign').FormulaU  = '0'

        # Swatch line + text label per link type
        for ($li = 0; $li -lt $lgndDefs.Count; $li++) {
            $ld      = $lgndDefs[$li]
            $rowYtop = $lgYTop + 0.20 + $li * $lgRowH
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
            $lbl.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr $lgBgColor))"
            $lbl.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr $lgBgColor))"
            $lbl.CellsU('Char.Size').FormulaU      = "$lgFontSize pt"
            $lbl.CellsU('Para.HorzAlign').FormulaU = '0'
            $lbl.CellsU('VerticalAlign').FormulaU  = '1'
        }
        Write-Host "  [$pgName] Added legend."
        } # /show legend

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
    if ($allStencils)     { foreach ($st in $allStencils) { try { $st.Close() } catch {} } }
    if ($ownProc -and $visio -ne $null) { try { $visio.Quit() } catch {} }
    if ($visio -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($visio) | Out-Null }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
