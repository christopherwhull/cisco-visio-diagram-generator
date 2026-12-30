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

.PARAMETER PublicPaths
    For images that will be published (GitHub README, Pages site): the footer's Path line shows
    C:\Users\<PublicUser>\... instead of the real user profile folder. PublicUser defaults to johnsmith.

.PARAMETER Force
    Accepted for compatibility; output is always a new timestamped file.

.PARAMETER Fast
    Turn off Visio's screen updates, events and undo while each page is drawn (about a quarter to a
    half less time on the samples; pages with many links gain least).
    The previous settings are put back before the page is exported, and after an error.

.PARAMETER KillExistingVisio
    Off by default. When set, force-closes any running Visio process and clears its recovery
    folder before starting. This is destructive to unsaved work in any other open Visio
    document (including another user's session on a shared machine) — only use it when you
    know no other Visio session needs to be preserved.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$SpecPath,
    [Parameter(Mandatory)][string]$OutputPath,
    [string]$PreviewPath,
    [switch]$Force,
    [switch]$PublicPaths,  # for images published to GitHub: footer path shows C:\Users\<PublicUser> instead of the real profile folder
    [string]$PublicUser = 'johnsmith',
    [switch]$ListMasters,  # dump all master names from every loaded stencil then exit
    [switch]$KillExistingVisio,   # force-close any running Visio process and clear its recovery folder first (off by default — can discard unsaved work in other open Visio documents)
    [switch]$Fast,         # turn off Visio's screen updates, events and undo while drawing
    [switch]$NoValidate   # skip post-render OOXML defect validation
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
# Visio cannot save or export into a missing folder (the export fails and the unsaved
# drawing then raises a "Do you want to save" dialog that blocks the run)
if (-not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }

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

# ---------------------------------------------------------------------------------------
# Rack CSV import (runs before Visio starts). A rack page's "racksCsv" (path relative to the
# spec) is merged into its racks[]:
#   - a row with Rack and U places a device (Master column, else Model looked up as
#     "<Model> Front" / "<Model>", else a labelled block); unknown racks are created
#   - a row without Rack/U adds its data to the existing device whose label matches the
#     key column (csvKey; default Label, Hostname or Name)
# Every other column becomes a shape data field on the device (item.data).
# ---------------------------------------------------------------------------------------
$rackCsvPlacement = @{   # normalised header -> item field
    'rack' = 'rack'; 'rackname' = 'rack'; 'rackid' = 'rack'
    'u' = 'u'; 'startu' = 'u'; 'position' = 'u'; 'rackposition' = 'u'; 'upos' = 'u'
    'ru' = 'ru'; 'height' = 'ru'; 'rackunits' = 'ru'; 'heightu' = 'ru'
    'master' = 'master'; 'masterrear' = 'masterRear'; 'type' = 'type'; 'text' = 'text'
    'detail' = 'detail'; 'face' = 'face'; 'fontsize' = 'fontSize'
    'rackheight' = 'rackHeight'; 'racksize' = 'rackHeight'; 'rackuheight' = 'rackHeight'
}
$rackCsvLabelCols = @('label', 'hostname', 'name', 'devicename')
$rackCsvModelCols = @('model', 'modelnumber', 'pid', 'productid', 'partnumber')

function Get-RackCsvNorm([string]$h) { ($h -replace '[^A-Za-z0-9]', '').ToLower() }

function Import-RackCsv($ps, [string]$specDir) {
    $pgN = if ($ps.PSObject.Properties['diagram'] -and $ps.diagram.PSObject.Properties['pageName']) { $ps.diagram.pageName } else { 'rack page' }
    if (-not $ps.PSObject.Properties['racks']) { $ps | Add-Member -NotePropertyName racks -NotePropertyValue @() }
    $racks = [System.Collections.ArrayList]@($ps.racks)
    $keyNorm = if ($ps.PSObject.Properties['csvKey']) { Get-RackCsvNorm $ps.csvKey } else { '' }
    $warn = 0; $placedN = 0; $enrichedN = 0
    foreach ($csvRel in @($ps.racksCsv)) {
        $csvPath = if ([System.IO.Path]::IsPathRooted("$csvRel")) { "$csvRel" } else { Join-Path $specDir "$csvRel" }
        if (-not (Test-Path -LiteralPath $csvPath)) { Write-Warning "[$pgN] racksCsv not found: $csvPath"; continue }
        $rows = @(Import-Csv -LiteralPath $csvPath -Encoding UTF8)
        if ($rows.Count -eq 0) { Write-Warning "[$pgN] racksCsv is empty: $csvPath"; continue }
        $cols = @($rows[0].PSObject.Properties | ForEach-Object { $_.Name })
        $labelCol = $null; $modelCol = $null
        foreach ($c in $cols) {
            $n = Get-RackCsvNorm $c
            if (-not $labelCol -and ($n -eq $keyNorm -or (-not $keyNorm -and $rackCsvLabelCols -contains $n))) { $labelCol = $c }
            if (-not $modelCol -and $rackCsvModelCols -contains $n) { $modelCol = $c }
        }
        if ($keyNorm -and -not $labelCol) { Write-Warning "[$pgN] csvKey '$($ps.csvKey)' is not a column in $csvPath"; $warn++ }
        $seenKeys = @{}
        $rowNo = 1
        foreach ($row in $rows) {
            $rowNo++
            $f = @{}; $data = [ordered]@{}
            foreach ($c in $cols) {
                $val = "$($row.$c)".Trim()
                $n = Get-RackCsvNorm $c
                if ($rackCsvPlacement.ContainsKey($n)) { if ($val) { $f[$rackCsvPlacement[$n]] = $val } }
                elseif ($c.Trim()) { $data[$c.Trim()] = $val }
            }
            $key = if ($labelCol) { "$($row.$labelCol)".Trim() } else { '' }
            if ($key) {
                if ($seenKeys.ContainsKey($key.ToLower())) { Write-Warning "[$pgN] CSV row ${rowNo}: '$key' appears more than once (rows $($seenKeys[$key.ToLower()]) and $rowNo)"; $warn++ }
                else { $seenKeys[$key.ToLower()] = $rowNo }
            }
            if ($f.ContainsKey('rack') -and $f.ContainsKey('u')) {
                # Place a new device
                $rack = $racks | Where-Object { "$(Get-RackField $_ 'id')" -eq $f.rack -or "$(Get-RackField $_ 'name')" -eq $f.rack } | Select-Object -First 1
                if (-not $rack) {
                    $rh = 42; if ($f.ContainsKey('rackHeight')) { $rh = [int]$f.rackHeight }
                    $rack = [pscustomobject]@{ id = ($f.rack -replace '[^A-Za-z0-9]', '_'); name = $f.rack; uHeight = $rh; items = @() }
                    [void]$racks.Add($rack)
                }
                $u = 0
                if (-not [int]::TryParse($f.u, [ref]$u)) { Write-Warning "[$pgN] CSV row ${rowNo}: U '$($f.u)' is not a number - skipped"; $warn++; continue }
                $item = [pscustomobject]@{ u = $u }
                if ($f.ContainsKey('ru')) { $r = 0; if ([int]::TryParse($f.ru, [ref]$r)) { $item | Add-Member ru $r } }
                foreach ($k in 'master', 'masterRear', 'type', 'text', 'detail', 'face') { if ($f.ContainsKey($k)) { $item | Add-Member $k $f[$k] } }
                if ($f.ContainsKey('fontSize')) { $item | Add-Member fontSize ([double]$f.fontSize) }
                if ($key) { $item | Add-Member label $key }
                if ($modelCol -and "$($row.$modelCol)".Trim()) { $item | Add-Member model "$($row.$modelCol)".Trim() }
                $item | Add-Member data ([pscustomobject]$data)
                if (-not $rack.PSObject.Properties['items']) { $rack | Add-Member items @() }
                $rack.items = @($rack.items) + $item
                $placedN++
            } elseif ($key) {
                # Enrich the existing device(s) with this label
                $hits = 0
                foreach ($rk in $racks) {
                    foreach ($it in @(Get-RackField $rk 'items')) {
                        if ($null -eq $it -or "$(Get-RackField $it 'label')".ToLower() -ne $key.ToLower()) { continue }
                        $d = Get-RackField $it 'data'
                        if ($null -eq $d) { $d = [pscustomobject]@{}; $it | Add-Member data $d }
                        foreach ($dk in $data.Keys) { $d | Add-Member -NotePropertyName $dk -NotePropertyValue $data[$dk] -Force }
                        $hits++
                    }
                }
                if ($hits -eq 0) { Write-Warning "[$pgN] CSV row ${rowNo}: no device labelled '$key' (add Rack and U columns to place it)"; $warn++ }
                else { $enrichedN++ }
            } else {
                Write-Warning "[$pgN] CSV row ${rowNo}: no Rack/U and no $(if ($labelCol) { $labelCol } else { 'Label/Hostname/Name' }) value - skipped"; $warn++
            }
        }
        Write-Host "  [$pgN] $([System.IO.Path]::GetFileName($csvPath)): $($rows.Count) rows, $placedN placed, $enrichedN matched to devices, $warn warning(s)"
    }
    $ps.racks = @($racks)
}

function Get-RackField($obj, [string]$name) {
    if ($null -ne $obj -and $obj.PSObject.Properties[$name]) { return $obj.PSObject.Properties[$name].Value }
    return $null
}

$specDir = Split-Path -Parent $SpecPath
foreach ($ps in $pageSpecs) {
    if ($ps.PSObject.Properties['racksCsv'] -and $ps.racksCsv) { Import-RackCsv $ps $specDir }
}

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

# Map a 0-1 position on the part of a diagonal link between the two device frames to a fraction of
# its full length (ends sit at the device centres). Points are (x, y); boxes are (cx, cy, w, h).
function Get-FrameExit($p, $q, $box) {
    $t = 1.0
    foreach ($i in 0, 1) {
        $d = $q[$i] - $p[$i]
        if ([math]::Abs($d) -gt 1e-9) {
            $edge = if ($d -gt 0) { $box[$i] + $box[$i + 2] / 2.0 } else { $box[$i] - $box[$i + 2] / 2.0 }
            $t = [math]::Min($t, [math]::Max(0.0, ($edge - $p[$i]) / $d))
        }
    }
    $t
}
function Get-VisibleLabelPos([double]$pos, $begin, $end, $fromBox, $toBox) {
    $t0 = Get-FrameExit $begin $end $fromBox
    $t1 = 1.0 - (Get-FrameExit $end $begin $toBox)
    if ($t1 -gt $t0) { [math]::Round($t0 + $pos * ($t1 - $t0), 4) } else { $pos }
}

# diagram.linkEntry "zone": attachment points per connector index, as @{ b; e } offsets (x, y) from the
# device centres (y up). Right-angle links only get @{ side }: they stay glued, and ShapeRouteStyle
# picks the edge (3 = top/bottom, 4 = sides; WalkPreference has no effect). Same rules as zone_entries in cisco_visio/connectors.py - keep the two in step.
function Get-ZoneEntries($ps, $boxes) {
    $out = @{}
    if (-not $ps.diagram.PSObject.Properties['linkEntry'] -or "$($ps.diagram.linkEntry)" -ne 'zone') { return $out }
    $tier = @{}; $cloud = @{}
    foreach ($n in $ps.nodes) {
        $tier[$n.id]  = if ($n.PSObject.Properties['tier'] -and $n.tier) { "$($n.tier)".ToLower() } else { 'default' }
        $cloud[$n.id] = $n.PSObject.Properties['master'] -and "$($n.master)" -eq 'cloud'
    }
    $edges = @{}; $pts = @{}; $used = @()
    $i = -1
    foreach ($c in $ps.connectors) {
        $i++
        if (-not $boxes.ContainsKey($c.from) -or -not $boxes.ContainsKey($c.to) -or $c.from -eq $c.to) { continue }
        $A = $boxes[$c.from]; $Z = $boxes[$c.to]
        $dx = $Z[0] - $A[0]; $dy = $Z[1] - $A[1]
        $hgap = [math]::Abs($dx) - ($A[2] + $Z[2]) / 2.0
        $vgap = [math]::Abs($dy) - ($A[3] + $Z[3]) / 2.0
        $cross = ($tier[$c.from] -ne $tier[$c.to]) -or ($cloud[$c.from] -ne $cloud[$c.to])
        if ($vgap -gt 0 -and ($cross -or $hgap -le 0)) {
            $ends = if ($dy -gt 0) { 'top', 'bottom' } else { 'bottom', 'top' }
            $slope = $dx / [math]::Abs($dy)
        } elseif ($hgap -gt 0) {
            $ends = if ($dx -gt 0) { 'right', 'left' } else { 'left', 'right' }
            $slope = $dy / [math]::Abs($dx)
        } else { continue }
        if (-not ($c.PSObject.Properties['diagonal'] -and $c.diagonal)) {
            $out[$i] = @{ side = ($ends[0] -in 'left', 'right') }
            continue
        }
        $used += $i
        $keys = @("$($c.from)|$($ends[0])", "$($c.to)|$($ends[1])")
        $hasSide = $c.PSObject.Properties['fromSide'] -and $c.fromSide
        foreach ($end in 0, 1) {
            if ($end -eq 0 -and $hasSide) { continue }
            if (-not $edges.ContainsKey($keys[$end])) { $edges[$keys[$end]] = @() }
            $s = if ($end -eq 0) { $slope } else { -$slope }
            $edges[$keys[$end]] += [pscustomobject]@{ slope = [math]::Round($s, 4); i = $i; end = $end }
        }
    }
    foreach ($key in $edges.Keys) {
        $nid, $edge = $key -split '\|'
        $w = $boxes[$nid][2]; $h = $boxes[$nid][3]
        $links = @($edges[$key] | Sort-Object slope, i)
        $len = if ($edge -in 'left', 'right') { $h } else { $w }
        $step = [math]::Min(0.2, $len * 0.5 / [math]::Max($links.Count - 1, 1))
        for ($k = 0; $k -lt $links.Count; $k++) {
            $off = ($k - ($links.Count - 1) / 2.0) * $step
            $pts["$($links[$k].i)|$($links[$k].end)"] = switch ($edge) {
                'top'    { , @($off, ($h / 2.0)) }
                'bottom' { , @($off, (-$h / 2.0)) }
                'right'  { , @(($w / 2.0), $off) }
                'left'   { , @((-$w / 2.0), $off) }
            }
        }
    }
    foreach ($i in $used) {
        $c = @($ps.connectors)[$i]
        $A = $boxes[$c.from]; $Z = $boxes[$c.to]
        $e = $pts["$i|1"]; $b = $pts["$i|0"]
        # Carry the line on a little behind the icon, so it still meets outlines set in from the frame
        $bx = if ($b) { $b[0] } else { 0.0 }; $by = if ($b) { $b[1] } else { 0.0 }
        $ux = $Z[0] + $e[0] - $A[0] - $bx; $uy = $Z[1] + $e[1] - $A[1] - $by
        $ln = [math]::Sqrt($ux * $ux + $uy * $uy); if ($ln -eq 0) { $ln = 1.0 }
        $la = 0.25 * [math]::Min($A[2], $A[3]) / $ln; $lz = 0.25 * [math]::Min($Z[2], $Z[3]) / $ln
        $e = @(($e[0] + $ux * $lz), ($e[1] + $uy * $lz))
        if ($b) { $b = @(($bx - $ux * $la), ($by - $uy * $la)) }
        $out[$i] = @{
            b = if ($b) { , @($b | ForEach-Object { [math]::Round($_, 4) }) } else { $null }
            e = @($e | ForEach-Object { [math]::Round($_, 4) })
        }
    }
    $out
}

function To-VisBgr([string]$hex) {
    $h = $hex.TrimStart('#')
    $r = [Convert]::ToInt32($h.Substring(0,2),16)
    $g = [Convert]::ToInt32($h.Substring(2,2),16)
    $b = [Convert]::ToInt32($h.Substring(4,2),16)
    return "RGB($r,$g,$b)"
}

# Append one line to a node's name label: its separate label shape (label_<id>, grown by one
# line height so the text still fits) or, for inside labels, the node's own text.
function Add-NodeLabelLine($page, $shapeMap, [string]$nodeId, [string]$line) {
    $lblShape = $null
    try { $lblShape = $page.Shapes.ItemU("label_$($nodeId -replace '-','_')") } catch {}
    if ($lblShape) {
        $lineH = [double]$lblShape.CellsU('Char.Size').Result('in') * 1.25
        $lblShape.Text = "$($lblShape.Text)`n$line"
        $lblShape.CellsU('Height').FormulaU = "$([math]::Round($lblShape.CellsU('Height').Result('in') + $lineH, 3)) in"
    } elseif ($shapeMap.ContainsKey($nodeId)) {
        $shapeMap[$nodeId].Text = "$($shapeMap[$nodeId].Text)`n$line"
    }
}

function Build-VlanSsidContent($ps) {
    $lines = @()
    if ($ps.PSObject.Properties['vlans'] -and $ps.vlans.Count -gt 0) {
        # FHRP column: map each VLAN to its HSRP/VRRP/GLBP group. A group names its VLAN with
        # "vlan"; otherwise it matches the VLAN whose gw equals the group's vip, then the VLAN
        # whose id equals the group id. Cell text: "<group> <name>", e.g. "10 USERS-GW".
        $fhrpByVlan = @{}
        $fhrpProto  = $null
        if ($ps.PSObject.Properties['fhrp']) {
            foreach ($fg in $ps.fhrp) {
                $proto = if ($fg.PSObject.Properties['protocol']) { "$($fg.protocol)".ToUpper() } else { 'HSRP' }
                if (-not $fhrpProto) { $fhrpProto = $proto } elseif ($fhrpProto -ne $proto) { $fhrpProto = 'FHRP' }
                foreach ($g in @($fg.groups | Where-Object { $_ })) {
                    $vMatch = $null
                    if ($g.PSObject.Properties['vlan'] -and "$($g.vlan)") { $vMatch = $ps.vlans | Where-Object { "$($_.id)" -eq "$($g.vlan)" } | Select-Object -First 1 }
                    if (-not $vMatch -and $g.PSObject.Properties['vip'] -and $g.vip) { $vMatch = $ps.vlans | Where-Object { $_.PSObject.Properties['gw'] -and $_.gw -eq $g.vip } | Select-Object -First 1 }
                    if (-not $vMatch) { $vMatch = $ps.vlans | Where-Object { "$($_.id)" -eq "$($g.id)" } | Select-Object -First 1 }
                    if ($vMatch) {
                        $cell = "$($g.id)"; if ($g.PSObject.Properties['name'] -and $g.name) { $cell += " $($g.name)" }
                        $fhrpByVlan["$($vMatch.id)"] = $cell
                    }
                }
            }
        }
        $hasFhrp = $fhrpByVlan.Count -gt 0

        $lines += 'VLAN TABLE'
        if ($hasFhrp) {
            $lines += "VLAN  Name        Subnet           GW           $fhrpProto"
            $lines += '----  ----------  ---------------  -----------  ------------'
        } else {
            $lines += 'VLAN  Name        Subnet           GW'
            $lines += '----  ----------  ---------------  ----------'
        }
        foreach ($v in $ps.vlans) {
            $id   = "$($v.id)".PadRight(5)
            $name = "$($v.name)".PadRight(11)
            $fh   = if ($hasFhrp -and $fhrpByVlan.ContainsKey("$($v.id)")) { $fhrpByVlan["$($v.id)"] } else { '' }
            if ($v.PSObject.Properties['gw'] -and $v.gw) {
                $sub = "$($v.subnet)".PadRight(16)
                $gw  = if ($hasFhrp) { "$($v.gw)".PadRight(12) } else { "$($v.gw)" }
                $lines += ("$id $name $sub $gw $fh").TrimEnd()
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

function Build-ConnLabel($conn, [bool]$isHorizontal = $false) {
    # Routed and WAN links: "Interface IP(CIDR)" combined on one line per end (blank line between A/Z).
    # Other link types (trunk, access, wireless, ...): interface and IP/mode stay on separate
    # lines, since the Z-side value there is often a mode word like "Trunk" or "VLAN 10" rather
    # than an address that reads naturally next to the interface name.
    $lt = if ($conn.PSObject.Properties['linkType']) { $conn.linkType.ToLower() } else { '' }

    $aLines = @()
    if ($lt -in 'routed','wan' -and ($conn.PSObject.Properties['aPort'] -and $conn.aPort) -and ($conn.PSObject.Properties['aIp'] -and $conn.aIp)) {
        $aLines += "$($conn.aPort) $($conn.aIp)"
    } else {
        if ($conn.PSObject.Properties['aPort'] -and $conn.aPort) { $aLines += $conn.aPort }
        if ($conn.PSObject.Properties['aIp']   -and $conn.aIp)   { $aLines += $conn.aIp   }
    }

    $zLines = @()
    if ($lt -in 'routed','wan' -and ($conn.PSObject.Properties['zPort'] -and $conn.zPort) -and ($conn.PSObject.Properties['zIp'] -and $conn.zIp)) {
        $zLines += "$($conn.zPort) $($conn.zIp)"
    } else {
        if ($conn.PSObject.Properties['zPort'] -and $conn.zPort) { $zLines += $conn.zPort }
        if ($conn.PSObject.Properties['zIp']   -and $conn.zIp)   { $zLines += $conn.zIp   }
    }

    # "bandwidth" (e.g. "500 Mbps"): circuit or tunnel speed. Stacked labels put it on the middle
    # line between A and Z (where the blank separator was), otherwise it is an extra line.
    $bw = if ($conn.PSObject.Properties['bandwidth'] -and $conn.bandwidth) { "$($conn.bandwidth)" } else { '' }

    if ($aLines.Count -gt 0 -or $zLines.Count -gt 0) {
        if ($isHorizontal) {
            # On a horizontal connector, stacking A above a blank line above Z runs the label
            # well above/below the straight line it sits on. Put A and Z side by side instead,
            # 5 spaces apart (A-column padded to its widest line so multi-row labels still align).
            $maxRows = [Math]::Max($aLines.Count, $zLines.Count)
            $aWidth  = if ($aLines.Count -gt 0) { ($aLines | Measure-Object -Property Length -Maximum).Maximum } else { 0 }
            $rows = for ($i = 0; $i -lt $maxRows; $i++) {
                $a = if ($i -lt $aLines.Count) { $aLines[$i] } else { '' }
                $z = if ($i -lt $zLines.Count) { $zLines[$i] } else { '' }
                "$($a.PadRight($aWidth))     $z"
            }
            if ($bw) { $rows = @($rows) + $bw }
            return ($rows -join "`n")
        }
        return ($aLines + @($bw) + $zLines) -join "`n"
    }
    if ($conn.PSObject.Properties['label'] -and $conn.label) {
        if ($bw) { return "$($conn.label)`n$bw" }
        return $conn.label
    }
    return $bw
}

$linkStyle = @{
    'routed'      = @{ color = To-VisBgr '#003087'; weight = '2 pt';    dash = $false }
    'trunk'       = @{ color = To-VisBgr '#E07000'; weight = '1.5 pt';  dash = $false }
    'access'      = @{ color = To-VisBgr '#808080'; weight = '1 pt';    dash = $false }
    'wan'         = @{ color = To-VisBgr '#C00000'; weight = '2 pt';    dash = $false }
    'management'  = @{ color = To-VisBgr '#7030A0'; weight = '0.75 pt'; dash = $true  }
    'wireless'    = @{ color = To-VisBgr '#00B0F0'; weight = '1 pt';    dash = $false }
    'portchannel' = @{ color = To-VisBgr '#C55A11'; weight = '1.5 pt';  dash = $false }
    'ha'          = @{ color = To-VisBgr '#00A651'; weight = '1.5 pt';  dash = $true  }
    # SD-WAN: IPsec data-plane tunnel between edges, and DTLS/TLS control connection to controllers
    'overlay'     = @{ color = To-VisBgr '#008B8B'; weight = '1.5 pt';  dash = $true;  pattern = '2' }
    'control'     = @{ color = To-VisBgr '#7F7F7F'; weight = '1 pt';    dash = $true;  pattern = '3' }
    'default'    = @{ color = To-VisBgr '#808080'; weight = '1 pt';    dash = $false }
}

# SD-WAN transport (TLOC) colours: a connector with "tloc" takes this colour (underlay link from
# an edge to its transport). Names are Cisco SD-WAN TLOC colour keywords.
$tlocStyle = [ordered]@{
    'mpls'            = @{ hex = '#7030A0'; name = 'MPLS' }
    'biz-internet'    = @{ hex = '#C00000'; name = 'Business internet' }
    'public-internet' = @{ hex = '#E46C0A'; name = 'Public internet' }
    'lte'             = @{ hex = '#00A651'; name = 'LTE' }
    'metro-ethernet'  = @{ hex = '#2E75B6'; name = 'Metro Ethernet' }
    'private1'        = @{ hex = '#8B5A2B'; name = 'Private 1' }
    'private2'        = @{ hex = '#5B9BD5'; name = 'Private 2' }
    'gold'            = @{ hex = '#BF9000'; name = 'Gold' }
    'silver'          = @{ hex = '#A6A6A6'; name = 'Silver' }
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

# On some machines, a freshly launched (not attached) Visio.Application COM object throws
# TYPE_E_LIBNOTREGISTERED on direct property/method access (broken/stale PIA type-library
# registration — reproduced even on .Quit()). Routing these calls through reflection
# (InvokeMember) uses late binding and sidesteps the broken strong-typed interface cast.
# NOTE: only use Get-VisioAppProp for properties that return a primitive (e.g. Version) —
# PowerShell has been observed to null out a COM *object reference* returned via a function's
# 'return' statement, so object-returning properties (e.g. Documents) must call InvokeMember
# inline at the call site instead of through this helper.
function Get-VisioAppProp($app, [string]$name) {
    return $app.GetType().InvokeMember($name, [System.Reflection.BindingFlags]::GetProperty, $null, $app, @())
}
function Set-VisioAppProp($app, [string]$name, $value) {
    [void]$app.GetType().InvokeMember($name, [System.Reflection.BindingFlags]::SetProperty, $null, $app, @($value))
}
function Invoke-VisioAppMethod($app, [string]$name) {
    [void]$app.GetType().InvokeMember($name, [System.Reflection.BindingFlags]::InvokeMethod, $null, $app, @())
}

$visio   = $null
$doc     = $null
$fastSaved = [System.Collections.Generic.Stack[object]]::new()   # -Fast: (setting, previous value)
function Restore-FastSettings {
    while ($fastSaved.Count) {
        $kv = $fastSaved.Pop()
        try { Set-VisioAppProp $visio $kv[0] $kv[1] } catch { Write-Warning "-Fast: could not restore $($kv[0]): $($_.Exception.Message)" }
    }
}

Write-Host "Connecting to Visio..."
# Only kill hung Visio processes / wipe the recovery folder when explicitly requested —
# this is destructive to any other open Visio documents (including other users' sessions).
if ($KillExistingVisio) {
    Write-Host "  -KillExistingVisio set: closing any running Visio process and clearing its recovery folder..."
    Get-Process -Name "VISIO" -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Start-Sleep -Seconds 1
    Get-ChildItem "$env:LOCALAPPDATA\Microsoft\Visio" -ErrorAction SilentlyContinue |
        Remove-Item -Force -Recurse -ErrorAction SilentlyContinue
    Write-Host "  Recovery folder cleared."
}

# Always a separate Visio process, never the user's: an open drawing must not be touched
Write-Host "  Launching Visio..."
$visio = New-Object -ComObject Visio.Application
if (-not $visio) { throw "Failed to start Visio COM object." }
Write-Host "  Visio $(Get-VisioAppProp $visio 'Version') ready."

# Fetch Documents once via reflection — direct '$visio.Documents' access has been observed to
# silently return null on this class of broken-PIA machine (see Get-VisioAppProp above). This
# fetch must stay inline rather than go through a wrapper function: PowerShell has been observed
# to lose/null a COM object reference returned via a function's 'return' statement, even though
# the identical InvokeMember call inline (or returning a primitive like Version) works fine.
$visioDocs = $visio.GetType().InvokeMember('Documents', [System.Reflection.BindingFlags]::GetProperty, $null, $visio, @())

try {
    # Open built-in stencil first, then any extras from spec.stencils[]
    $allStencils = @()
    Write-Host "Loading stencils..."
    foreach ($sf in (@($builtInStencil) + $extraStencilPaths)) {
        $st = $visioDocs.OpenEx($sf, 64)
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
    $uniqueMasters = $masterIndex.Count
    # Universal names too (some stencils, e.g. F5's, keep an older NameU: "VELOCITY 4U" = "VELOS 4U")
    foreach ($st in $allStencils) {
        foreach ($m in $st.Masters) {
            $key = "$($m.NameU)".ToLower()
            if ($key -and -not $masterIndex.ContainsKey($key)) { $masterIndex[$key] = $m }
        }
    }
    Write-Host "  $uniqueMasters unique masters across $($allStencils.Count) stencil(s)."

    function Find-Master([string]$name) {
        $k = $name.ToLower()
        if ($masterIndex.ContainsKey($k)) { return $masterIndex[$k] }
        return $null
    }

    # ---------------------------------------------------------------------------------------
    # Rack elevation pages ("type": "rack"). Cisco product stencils carry front/rear panel
    # masters drawn at real size (19 in wide, 1.75 in per RU) under a 1:10 drawing scale, with
    # Height guarded to Width (aspect locked) and the pin at bottom-centre. Each item is resized
    # to 19 in x page scale and bottom-aligned on its lowest U. Rack frame, rails, U numbers,
    # labels and generic items (patch panels, blanks, PDUs ...) are plain shapes.
    # ---------------------------------------------------------------------------------------
    $rackGenericStyle = @{
        'patch-panel'   = @{ fill = '#262626'; text = '#FFFFFF'; name = 'Patch panel' }
        'fiber-panel'   = @{ fill = '#1F4E79'; text = '#FFFFFF'; name = 'Fiber panel' }
        'cable-manager' = @{ fill = '#595959'; text = '#FFFFFF'; name = 'Cable manager' }
        'blank'         = @{ fill = '#D0D0D0'; text = '#595959'; name = 'Blank' }
        'shelf'         = @{ fill = '#BFBFBF'; text = '#262626'; name = 'Shelf' }
        'pdu'           = @{ fill = '#7F6000'; text = '#FFFFFF'; name = 'PDU' }
        'ups'           = @{ fill = '#375623'; text = '#FFFFFF'; name = 'UPS' }
        'generic'       = @{ fill = '#A6A6A6'; text = '#000000'; name = 'Equipment' }
    }

    function Get-Prop($obj, [string]$name, $default) {
        if ($null -ne $obj -and $obj.PSObject.Properties[$name] -and $null -ne $obj.PSObject.Properties[$name].Value) {
            return $obj.PSObject.Properties[$name].Value
        }
        return $default
    }

    # Shape data for a rack item: Rack / U / RU / Face, then every field of item.data. A field
    # whose name mentions a date or expiry (or that dataTypes marks "date") is stored as a Visio
    # date; "number" stores a number; everything else is text. Rows the master already has
    # (e.g. F5's Prop.SerialNumber) are reused. Blank values leave the field empty.
    $rackDateFormats = [string[]]@('yyyy-MM-dd', 'yyyy/MM/dd', 'yyyy-MM-ddTHH:mm:ss', 'yyyy-MM-dd HH:mm:ss', 'yyyyMMdd',
                                   'M/d/yyyy', 'MM/dd/yyyy', 'M/d/yy', 'd-MMM-yyyy', 'dd-MMM-yyyy', 'd MMM yyyy',
                                   'MMM d, yyyy', 'MMMM d, yyyy', 'M/d/yyyy H:mm', 'M/d/yyyy h:mm tt')
    function Set-RackShapeData($sh, [System.Collections.Specialized.OrderedDictionary]$fields, $types, [string]$pgName, [string]$who) {
        $bad = 0
        foreach ($name in $fields.Keys) {
            $val = "$($fields[$name])".Trim()
            $row = ($name -replace '[^A-Za-z0-9_]', '')
            if (-not $row) { continue }
            if ($row -match '^[0-9]') { $row = "F$row" }
            $kind = 'string'
            $tp = Get-Prop $types $name $null
            if ($tp) { $kind = "$tp".ToLower() }
            elseif ($name -match '(?i)date|expir') { $kind = 'date' }
            if (-not $sh.CellExistsU("Prop.$row", 0)) {
                [void]$sh.AddNamedRow(243, $row, 0)      # visSectionProp
                $sh.CellsU("Prop.$row.Label").FormulaU = '"' + ($name -replace '"', '""') + '"'
            }
            $typeCell = $sh.CellsU("Prop.$row.Type"); $valCell = $sh.CellsU("Prop.$row.Value")
            $formula = '""'; $t = 0
            if ($kind -eq 'date') {
                $t = 5
                if ($val) {
                    $dt = [datetime]::MinValue
                    if ([datetime]::TryParseExact($val, $rackDateFormats, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::AllowWhiteSpaces, [ref]$dt)) {
                        $formula = "DATE($($dt.Year),$($dt.Month),$($dt.Day))"
                    } else {
                        Write-Warning "  [$pgName] $who '$name' = '$val' is not a date (use yyyy-mm-dd) - stored as text"; $bad++
                        $t = 0; $formula = '"' + ($val -replace '"', '""') + '"'
                    }
                }
            } elseif ($kind -eq 'number' -and $val) {
                $num = 0.0
                if ([double]::TryParse($val, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$num)) { $t = 2; $formula = $num.ToString([Globalization.CultureInfo]::InvariantCulture) }
                else { $formula = '"' + ($val -replace '"', '""') + '"' }
            } elseif ($val) {
                $formula = '"' + ($val -replace '"', '""') + '"'
            }
            try { $typeCell.FormulaU = "$t" } catch { }
            try { $valCell.FormulaU = $formula } catch { Write-Warning "  [$pgName] $who '$name': $($_.Exception.Message)"; $bad++ }
        }
        return $bad
    }

    # Borderless, fill-less text shape with zero margins. Nothing is returned (COM shape
    # references returned from functions have been observed to go null on this machine).
    function Add-RackText($page, [string]$name, [double]$l, [double]$t, [double]$r, [double]$b,
                          [string]$text, [double]$pt, [string]$color, [int]$hAlign, [bool]$bold) {
        $s = $page.DrawRectangle($l, $t, $r, $b)
        $s.Name = $name
        $s.Text = $text
        $s.CellsU('LinePattern').FormulaU    = '0'
        $s.CellsU('FillPattern').FormulaU    = '0'
        $s.CellsU('Char.Size').FormulaU      = "$pt pt"
        $s.CellsU('Char.Color').FormulaU     = "THEMEGUARD($(To-VisBgr $color))"
        $s.CellsU('Char.Style').FormulaU     = if ($bold) { '1' } else { '0' }
        $s.CellsU('Para.HorzAlign').FormulaU = "$hAlign"
        $s.CellsU('VerticalAlign').FormulaU  = '1'
        foreach ($mg in 'TopMargin','BottomMargin','LeftMargin','RightMargin') { $s.CellsU($mg).FormulaU = '0 pt' }
        $s.CellsU('ObjType').FormulaU = '4'
    }

    # Draws every rack on a rack page. Returns the number of rack items placed.
    function Add-RackPage($page, $ps, $racks, [double]$pgW, [double]$pgH, [bool]$footerOn, [string]$pgName) {
        $dg     = $ps.diagram
        $uIn    = 1.75                                     # one rack unit, real inches
        $railW  = [double](Get-Prop $dg 'rackRailIn' 0.16)  # rail width on the page
        $capH   = 0.10                                     # top/bottom frame cap on the page
        $lblGap = 0.08
        $lblW   = [double](Get-Prop $dg 'rackLabelWidthIn' 2.2)
        $gapX   = [double](Get-Prop $dg 'rackGapIn' 0.35)
        $fontPt = [double](Get-Prop $dg 'rackFontSize' 6)
        $pageFace = "$(Get-Prop $ps 'face' 'front')".ToLower()

        # Vertical band between the title and the footer; every rack stands on the same floor line.
        $topIn = [double](Get-Prop $dg 'rackTopIn' 1.0)
        $botIn = [double](Get-Prop $dg 'rackBottomIn' $(if ($footerOn) { 1.85 } else { 0.6 }))
        $maxU  = ($racks | ForEach-Object { [int](Get-Prop $_ 'uHeight' 42) } | Measure-Object -Maximum).Maximum
        $scale = ($pgH - $topIn - $botIn - 2 * $capH) / ($maxU * $uIn)
        # Also fit the width when the racks are auto-placed side by side (short racks would
        # otherwise scale up past the page edge)
        $autoX = @($racks | Where-Object { -not $_.PSObject.Properties['x'] }).Count -eq $racks.Count
        if ($autoX) {
            $n = $racks.Count
            $startX = [double](Get-Prop $dg 'rackStartX' 0.4)
            $fixedW = $n * (2 * $railW + $lblGap + $lblW) + ($n - 1) * $gapX
            $wScale = ($pgW - 0.15 - $startX - $fixedW) / (19 * $n)
            if ($wScale -gt 0) { $scale = [math]::Min($scale, $wScale) }
        }
        if ($dg.PSObject.Properties['rackScale']) { $scale = [math]::Min($scale, [double]$dg.rackScale) }
        $scale  = [math]::Floor($scale * 10000) / 10000
        $innerW = 19 * $scale
        $uH     = $uIn * $scale
        $floor  = $botIn + $capH                           # bottom edge of U1
        Write-Host "  [$pgName] Rack scale $scale ($([math]::Round($uH,3)) in per RU), $($racks.Count) rack(s)"

        $placed = 0
        $nextX  = [double](Get-Prop $dg 'rackStartX' 0.4)
        foreach ($rack in $racks) {
            $rid   = "$(Get-Prop $rack 'id' "rack$placed")" -replace '[^A-Za-z0-9]','_'
            $rName = "$(Get-Prop $rack 'name' $rid)"
            $units = [int](Get-Prop $rack 'uHeight' 42)
            $face  = "$(Get-Prop $rack 'face' $pageFace)".ToLower()
            $fl    = [double](Get-Prop $rack 'x' $nextX)    # frame left
            $il    = $fl + $railW
            $ir    = $il + $innerW
            $fr    = $ir + $railW
            $ib    = $floor
            $it    = $ib + $units * $uH
            $nextX = $fr + $lblGap + $lblW + $gapX
            if ($fr + $lblGap + $lblW -gt $pgW - 0.1) { Write-Warning "  [$pgName] Rack '$rName' (with labels) runs past the right page edge" }

            # Frame and opening
            $frame = $page.DrawRectangle($fl, ($it + $capH), $fr, ($ib - $capH))
            $frame.Name = "rack_${rid}_frame"
            $frame.CellsU('FillForegnd').FormulaU = "THEMEGUARD($(To-VisBgr '#404040'))"
            $frame.CellsU('LineColor').FormulaU   = "THEMEGUARD($(To-VisBgr '#1A1A1A'))"
            $frame.CellsU('ObjType').FormulaU     = '4'
            $open = $page.DrawRectangle($il, $it, $ir, $ib)
            $open.Name = "rack_${rid}_opening"
            $open.CellsU('FillForegnd').FormulaU = "THEMEGUARD($(To-VisBgr '#FFFFFF'))"
            $open.CellsU('LinePattern').FormulaU = '0'
            $open.CellsU('ObjType').FormulaU     = '4'

            # U lines across the opening, U numbers on the left rail (every U when it fits, else every 5th)
            $numPt   = [math]::Min(5, [math]::Max(3.5, [math]::Round($uH * 72 * 0.6, 1)))
            $numStep = if ($uH -ge 0.09) { 1 } else { 5 }
            for ($u = 1; $u -le $units; $u++) {
                $yb = $ib + ($u - 1) * $uH
                if ($u -gt 1) {
                    $ln = $page.DrawLine($il, $yb, $ir, $yb)
                    $ln.Name = "rack_${rid}_u$u"
                    $ln.CellsU('LineColor').FormulaU  = "THEMEGUARD($(To-VisBgr '#E3E3E3'))"
                    $ln.CellsU('LineWeight').FormulaU = '0.25 pt'
                    $ln.CellsU('ObjType').FormulaU    = '4'
                }
                if ($u % $numStep -eq 0 -or $u -eq 1) {
                    Add-RackText $page "rack_${rid}_n$u" $fl ($yb + $uH) $il $yb "$u" $numPt '#FFFFFF' 1 $false
                }
            }

            # Captions: name above, summary below (filled in after the items are counted)
            Add-RackText $page "rack_${rid}_name" $fl ($it + $capH + 0.30) ($fr + $lblGap + $lblW) ($it + $capH + 0.04) $rName 9 '#000000' 0 $true

            # Items
            $occupied = @{}
            $warnings = 0
            $items = @(Get-Prop $rack 'items' @())
            for ($ix = 0; $ix -lt $items.Count; $ix++) {
                $item = $items[$ix]
                if (-not $item.PSObject.Properties['u']) { Write-Warning "  [$pgName] $rName item $ix has no 'u' - skipped"; $warnings++; continue }
                $u      = [int]$item.u
                $label  = "$(Get-Prop $item 'label' '')"
                $detail = "$(Get-Prop $item 'detail' '')"
                $type   = "$(Get-Prop $item 'type' '')".ToLower()
                $mName  = "$(Get-Prop $item 'master' '')"
                $ru     = if ($item.PSObject.Properties['ru']) { [int]$item.ru } else { 0 }
                $iname  = "rackitem_${rid}_$ix"
                $model  = "$(Get-Prop $item 'model' '')"
                $modelText = ''
                if (-not $mName -and -not $type -and $model) {
                    # CSV "Model": try "<Model> Front", then "<Model>"; else a labelled block
                    foreach ($cand in @("$model Front", $model)) { if (Find-Master $cand) { $mName = $cand; break } }
                    if (-not $mName) {
                        $type = 'generic'; $modelText = $model
                        Write-Host "  [$pgName] $rName '$label': no master for model '$model' - drawn as a block (set Master)"
                    }
                }
                if (-not $detail -and $model) { $detail = $model }

                $master = $null
                $showBack = $false
                if ($mName) {
                    $master = Find-Master $mName
                    if (-not $master) { Write-Warning "  [$pgName] Master '$mName' not found - drawing a placeholder for '$label'"; $warnings++ }
                    elseif ($face -eq 'rear' -and -not "$(Get-Prop $item 'masterRear' '')" -and
                            $master.Shapes.Item(1).CellExistsU('User.ShowBack', 0)) {
                        $showBack = $true   # F5 smart shapes carry their own rear view
                    }
                    elseif ($face -eq 'rear') {
                        # Rear view: "masterRear" if given, else the master name with " Front" -> " Rear"
                        $rearName = "$(Get-Prop $item 'masterRear' '')"
                        if (-not $rearName -and $mName -match '(?i) Front$') { $rearName = $mName -replace '(?i) Front$', ' Rear' }
                        $rearMaster = if ($rearName) { Find-Master $rearName } else { $null }
                        if ($rearMaster) { $master = $rearMaster; $mName = $rearName }
                        elseif ($rearName) { Write-Warning "  [$pgName] No rear view '$rearName' for '$label' - using the front view (set masterRear)"; $warnings++ }
                        else { Write-Warning "  [$pgName] '$mName' has no rear view (name doesn't end in ' Front') - using it as is; set masterRear if a rear master exists"; $warnings++ }
                    }
                }

                $yb = $ib + ($u - 1) * $uH
                if ($master) {
                    # Real width from the master (its own page is real size): 16 in or more is a
                    # 19-in chassis and fills the rack; narrower desktop chassis (ISR 4221/4321)
                    # keep their true width, centred, as on a shelf or rack-mount kit.
                    $realW = 19.0
                    try { $realW = [double]$master.Shapes.Item(1).CellsU('Width').ResultIU } catch { }
                    if ($realW -le 0) { $realW = 19.0 }
                    $fullWidth = $realW -ge 16
                    $targetW = if ($fullWidth) { $innerW } else { $realW * $scale }
                    $sh = $page.Drop($master, ($il + $innerW / 2), ($yb + 0.5))
                    if ($showBack) { $sh.CellsU('User.ShowBack').FormulaU = '1' }
                    $ruGiven = $ru -gt 0
                    $is1D = [bool]$sh.OneD
                    if ($is1D) {
                        # 1-D rack smart shapes (F5 stencils): Width is the Begin-End line, the
                        # faceplate hangs above it, and the master scale varies. Treat as 19 in,
                        # take the RU from the drawn outline, stretch the line to the rack width and
                        # scale Height by the same factor (never change the aspect ratio: a guarded
                        # Height already follows Width), then align the outline on U$u.
                        $fullWidth = $true; $targetW = $innerW
                        $bl = 0.0; $bb = 0.0; $br = 0.0; $bt = 0.0
                        [void]$sh.BoundingBox(1, [ref]$bl, [ref]$bb, [ref]$br, [ref]$bt)
                        $ratio = if (($br - $bl) -gt 0) { ($bt - $bb) / ($br - $bl) } else { $uIn / 19 }
                        $natRu = $ratio * 19 / $uIn
                        if (-not $ruGiven) { $ru = [math]::Max(1, [int][math]::Round($natRu)) }
                        $w0 = $sh.CellsU('Width').ResultIU; $h0 = $sh.CellsU('Height').ResultIU
                        $sh.CellsU('BeginX').FormulaU = "$il"; $sh.CellsU('EndX').FormulaU = "$($il + $innerW)"
                        $sh.CellsU('BeginY').FormulaU = "$yb"; $sh.CellsU('EndY').FormulaU = "$yb"
                        if ($w0 -gt 0 -and $sh.CellsU('Height').FormulaU -notmatch '(?i)GUARD') {
                            try { $sh.CellsU('Height').FormulaU = "$($h0 * $innerW / $w0)" } catch { }
                        }
                        [void]$sh.BoundingBox(1, [ref]$bl, [ref]$bb, [ref]$br, [ref]$bt)
                        $dx = $il - $bl; $dy = $yb - $bb
                        $sh.CellsU('BeginX').FormulaU = "$($il + $dx)"; $sh.CellsU('EndX').FormulaU = "$($il + $innerW + $dx)"
                        $sh.CellsU('BeginY').FormulaU = "$($yb + $dy)"; $sh.CellsU('EndY').FormulaU = "$($yb + $dy)"
                        $drawnRu = ($bt - $bb) / $uH
                    } else {
                        $ratio = $sh.CellsU('Height').ResultIU / $sh.CellsU('Width').ResultIU
                        $natRu = $ratio * $(if ($fullWidth) { 19 } else { $realW }) / $uIn
                        if (-not $ruGiven) { $ru = [math]::Max(1, [int][math]::Round($natRu)) }
                        $sh.CellsU('Width').FormulaU = "$targetW"
                        # Keep the drawn aspect ratio (Cisco masters guard Height; images and
                        # F5 2-D shapes don't): never stretch a faceplate to fit 'ru'.
                        try { $sh.CellsU('Height').FormulaU = "$($targetW * $ratio)" } catch { }   # guarded = follows width
                        $drawnRu = $sh.CellsU('Height').ResultIU / $uH
                    }
                    if ($ruGiven -and [math]::Abs($drawnRu - $ru) -gt 0.3) {
                        Write-Warning ("  [$pgName] '$mName' is drawn {0:N1} RU tall but placed as $ru RU (e.g. antennas or modules) - check U$u" -f $drawnRu); $warnings++
                    } elseif (-not $ruGiven -and [math]::Abs($natRu - [math]::Round($natRu)) -gt 0.15) {
                        # A drawn height that isn't close to whole RUs usually means antennas, handles or modules
                        Write-Warning ("  [$pgName] '$mName' is drawn {0:N1} RU tall, so U$u-U$($u + $ru - 1) ($ru RU) is reserved - set 'ru' if the chassis is shorter" -f $natRu); $warnings++
                    }
                    if (-not $is1D) {
                        $sh.CellsU('PinX').FormulaU = "$($il + ($innerW - $targetW) / 2 + $sh.CellsU('LocPinX').ResultIU)"
                        $sh.CellsU('PinY').FormulaU = "$($yb + $sh.CellsU('LocPinY').ResultIU)"
                    }
                    $sh.Name = $iname
                } else {
                    if ($ru -le 0) { $ru = 1 }
                    $st = if ($rackGenericStyle.ContainsKey($type)) { $rackGenericStyle[$type] } else { $rackGenericStyle['generic'] }
                    $inner = "$(Get-Prop $item 'text' $(if ($mName) { $mName } elseif ($modelText) { $modelText } else { $st.name }))"
                    $sh = $page.DrawRectangle(($il + 0.01), ($yb + $ru * $uH - 0.006), ($ir - 0.01), ($yb + 0.006))
                    $sh.Name = $iname
                    $sh.Text = $inner
                    $sh.CellsU('FillForegnd').FormulaU   = "THEMEGUARD($(To-VisBgr $st.fill))"
                    $sh.CellsU('LineColor').FormulaU     = "THEMEGUARD($(To-VisBgr '#1A1A1A'))"
                    $sh.CellsU('LineWeight').FormulaU    = '0.25 pt'
                    $sh.CellsU('Char.Size').FormulaU     = "$([math]::Min($fontPt, [math]::Max(4, [math]::Round($uH * 72 * 0.55, 1)))) pt"
                    $sh.CellsU('Char.Color').FormulaU    = "THEMEGUARD($(To-VisBgr $st.text))"
                    foreach ($mg in 'TopMargin','BottomMargin') { $sh.CellsU($mg).FormulaU = '0 pt' }
                    if ($mName) { $sh.CellsU('LineColor').FormulaU = "THEMEGUARD($(To-VisBgr '#C00000'))"; $sh.CellsU('LineWeight').FormulaU = '1 pt' }
                }
                # Shape data: position first, then the device's data fields (CSV or spec)
                $fields = [ordered]@{ 'Rack' = $rName; 'U Position' = "$u"; 'Rack Units' = "$(if ($ru -gt 0) { $ru } else { 1 })"; 'Face' = $face }
                if ($label) { $fields['Label'] = $label }
                $itemData = Get-Prop $item 'data' $null
                if ($null -ne $itemData) { foreach ($p in $itemData.PSObject.Properties) { $fields[$p.Name] = $p.Value } }
                $dTypes = Get-Prop $ps 'dataTypes' (Get-Prop $dg 'dataTypes' $null)
                $types = [pscustomobject]@{ 'U Position' = 'number'; 'Rack Units' = 'number' }
                if ($null -ne $dTypes) { foreach ($p in $dTypes.PSObject.Properties) { $types | Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value -Force } }
                $warnings += (Set-RackShapeData $sh $fields $types $pgName "$rName '$(if ($label) { $label } else { $iname })'")
                # Chosen data fields printed after the detail text (rackLabelFields)
                foreach ($lf in @(Get-Prop $ps 'rackLabelFields' (Get-Prop $dg 'rackLabelFields' @()))) {
                    if ($fields.Contains("$lf") -and "$($fields["$lf"])".Trim()) { $detail = "$detail  $($fields["$lf"])".Trim() }
                }
                $placed++

                # Range checks: inside the rack, no two items sharing a U
                $top = $u + $ru - 1
                if ($u -lt 1 -or $top -gt $units) { Write-Warning "  [$pgName] $rName '$label' U$u-U$top is outside the ${units}U rack"; $warnings++ }
                for ($k = $u; $k -le $top; $k++) {
                    if ($occupied.ContainsKey($k)) { Write-Warning "  [$pgName] $rName U$k is used by both '$($occupied[$k])' and '$(if ($label) { $label } else { $mName })'"; $warnings++ }
                    else { $occupied[$k] = if ($label) { $label } elseif ($mName) { $mName } else { $type } }
                }

                # Side label, vertically centred on the item
                if ($label -or $detail) {
                    $txt = if ($detail -and $ru -ge 2) { "$label`n$detail" } elseif ($detail) { "$label   $detail".Trim() } else { $label }
                    $lPt = [double](Get-Prop $item 'fontSize' $fontPt)
                    $lH  = [math]::Max($ru * $uH, 0.16)
                    $cy  = $yb + $ru * $uH / 2
                    Add-RackText $page "rackLabel_${rid}_$ix" ($fr + $lblGap) ($cy + $lH / 2) ($fr + $lblGap + $lblW) ($cy - $lH / 2) $txt $lPt '#000000' 0 $false
                }
            }

            $used = @($occupied.Keys | Where-Object { $_ -ge 1 -and $_ -le $units }).Count
            $faceTxt = (Get-Culture).TextInfo.ToTitleCase($face)
            $summary = "${units}U  |  $used U used  |  $($units - $used) U free  |  $faceTxt view"
            Add-RackText $page "rack_${rid}_summary" $fl ($ib - $capH - 0.04) ($fr + $lblGap + $lblW) ($ib - $capH - 0.24) $summary 6 '#404040' 0 $false
            Write-Host "  [$pgName] Rack '$rName': $($items.Count) items, $used/$units U used, $warnings warning(s)"
        }
        return $placed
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

    $doc = $visioDocs.Add('')
    $firstVPage      = $true
    $previewExported = $false
    $firstPageSpec   = $null
    $rackItemsPlaced = 0

    foreach ($ps in $pageSpecs) {
        # Skip pages flagged with "skip": true in the JSON
        if ($ps.PSObject.Properties['skip'] -and [bool]$ps.skip) {
            $skipName = if ($ps.PSObject.Properties['diagram'] -and $ps.diagram.PSObject.Properties['pageName']) { $ps.diagram.pageName } else { '(unnamed)' }
            Write-Host "  Skipping page: $skipName"
            continue
        }

        # Rack elevation page: no nodes/connectors (normalised to empty so StrictMode is happy).
        # "racksFrom": "<pageName>" reuses another page's racks, e.g. a rear view of the same racks.
        $isRackPage = $ps.PSObject.Properties['type'] -and "$($ps.type)".ToLower() -eq 'rack'
        if (-not $ps.PSObject.Properties['nodes'])      { $ps | Add-Member -NotePropertyName nodes      -NotePropertyValue @() }
        if (-not $ps.PSObject.Properties['connectors']) { $ps | Add-Member -NotePropertyName connectors -NotePropertyValue @() }
        $pageRacks = @()
        if ($isRackPage) {
            if ($ps.PSObject.Properties['racks']) { $pageRacks = @($ps.racks) }
            elseif ($ps.PSObject.Properties['racksFrom']) {
                $srcPage = $pageSpecs | Where-Object { $_.PSObject.Properties['diagram'] -and $_.diagram.PSObject.Properties['pageName'] -and $_.diagram.pageName -eq $ps.racksFrom -and $_.PSObject.Properties['racks'] } | Select-Object -First 1
                if ($srcPage) { $pageRacks = @($srcPage.racks) } else { Write-Warning "racksFrom '$($ps.racksFrom)': no page with that pageName and racks[]" }
            }
        }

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
        if ($Fast) {
            foreach ($kv in @(@('ScreenUpdating', 0), @('EventsEnabled', 0), @('ShowChanges', $false), @('UndoEnabled', $false))) {
                try {
                    $old = Get-VisioAppProp $visio $kv[0]
                    Set-VisioAppProp $visio $kv[0] $kv[1]
                    $fastSaved.Push(@($kv[0], $old))
                } catch { Write-Warning "-Fast: could not set $($kv[0]): $($_.Exception.Message)" }
            }
        }
        $page.Name = $pgName

        $page.PageSheet.CellsU('PageWidth').FormulaU  = "$pgW"
        $page.PageSheet.CellsU('PageHeight').FormulaU = "$pgH"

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
            if ($psFitX -gt 0 -or $psFitY -gt 0) {
                $page.PageSheet.CellsU('OnPage').FormulaU = "TRUE"
            }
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
            if ($isRackPage -and $key -eq 'legend') { return $false }   # no links on a rack page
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

        if ($isRackPage) {
            if ($pageRacks.Count -eq 0) { Write-Warning "  [$pgName] Rack page has no racks[]" }
            else { $rackItemsPlaced += (Add-RackPage $page $ps $pageRacks $pgW $pgH (Get-ShowVal 'footer') $pgName) }
        }

        # Tier auto-layout: nodes with 'tier' but no 'y' are centred in one horizontal band per
        # tier used on the page (diagram.tierOrder, default wan > dmz > core > distribution >
        # access > datacenter > management; unknown tiers last). The bands fill contentStartY ..
        # contentEndY (default 0.8 in to just above the footer). A tier-placed node with no 'x'
        # and no 'row' joins the row layout below as row "tier:<tier>", spreading it across its band.
        $tierNodes = @($ps.nodes | Where-Object { $_.PSObject.Properties['tier'] -and "$($_.tier)" -and -not $_.PSObject.Properties['y'] })
        if ($tierNodes.Count -gt 0) {
            $order = if ($ps.diagram.PSObject.Properties['tierOrder']) { @($ps.diagram.tierOrder | ForEach-Object { "$_".ToLower() }) }
                     else { @('wan','dmz','core','distribution','access','datacenter','management') }
            $used = [System.Collections.ArrayList]@()
            foreach ($t in $order) { if (@($tierNodes | Where-Object { "$($_.tier)".ToLower() -eq $t }).Count -gt 0) { [void]$used.Add($t) } }
            foreach ($n in $tierNodes) { $t = "$($n.tier)".ToLower(); if (-not $used.Contains($t)) { [void]$used.Add($t) } }
            $yTop = if ($ps.diagram.PSObject.Properties['contentStartY']) { [double]$ps.diagram.contentStartY } else { 0.8 }
            $yBot = if ($ps.diagram.PSObject.Properties['contentEndY'])   { [double]$ps.diagram.contentEndY }
                    elseif (Get-ShowVal 'footer') { $pgH - (Get-LyVal 'footer' 'bottomMargin' 0.20) - (Get-LyVal 'footer' 'height' 1.10) - 0.2 }
                    else { $pgH - 0.4 }
            $bandH = ($yBot - $yTop) / $used.Count
            foreach ($n in $tierNodes) {
                $i = $used.IndexOf("$($n.tier)".ToLower())
                $n | Add-Member -NotePropertyName 'y' -NotePropertyValue ([math]::Round($yTop + $bandH * ($i + 0.5) - $n.height / 2, 3)) -Force
                if (-not $n.PSObject.Properties['x'] -and -not $n.PSObject.Properties['row']) {
                    $n | Add-Member -NotePropertyName 'row' -NotePropertyValue "tier:$("$($n.tier)".ToLower())" -Force
                }
            }
            Write-Host "  [$pgName] Tier layout: $($tierNodes.Count) node(s) in $($used.Count) band(s) ($($used -join ', '))"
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

            # Label placement: "labelSide": outer (default) | left | right | below | inside.
            # outer = left for nodes in the left half of the page, right otherwise (away from links).
            # Legacy "labelInside": true still means inside.
            $labelSide = if ($node.PSObject.Properties['labelSide']) { "$($node.labelSide)".ToLower() } else { 'outer' }
            if ($node.PSObject.Properties['labelInside'] -and [bool]$node.labelInside) { $labelSide = 'inside' }
            if ($labelSide -eq 'outer') { $labelSide = if ($cx -lt $pgW / 2) { 'left' } else { 'right' } }
            $labelInside = $labelSide -eq 'inside'

            # Default colour: black below the icon, white on it. Override with "labelColor": "#RRGGBB" or named color.
            $defColor = if ($labelInside) { '#FFFFFF' } else { '#000000' }
            $rawColor = if ($node.PSObject.Properties['labelColor']) { $node.labelColor } else { $defColor }
            if ($rawColor -match '^#([0-9A-Fa-f]{6})$') {
                $r = [Convert]::ToInt32($Matches[1].Substring(0,2),16)
                $g = [Convert]::ToInt32($Matches[1].Substring(2,2),16)
                $b = [Convert]::ToInt32($Matches[1].Substring(4,2),16)
                $visioRgb = "RGB($r,$g,$b)"
            } elseif ($rawColor -eq 'black') { $visioRgb = 'RGB(0,0,0)'
            } elseif ($rawColor -eq 'auto')   { $visioRgb = $null
            } else { $visioRgb = 'RGB(255,255,255)' }
            if ($visioRgb) { $shape.CellsU('Char.Color').FormulaU = $visioRgb }

            if (-not $labelInside) {
                # Outside labels are a separate text shape, not the node's own text block:
                # dynamic connectors route around a node's text block, so an offset text block
                # bends every link into it. The label shape follows the node via formulas and is
                # marked "do not lay out or route around" (ObjType 4) so connectors ignore it.
                $sn     = $shape.Name
                $lines  = ($nodeLabel -split "`n").Count
                $lblH   = [math]::Round($lines * $nodeFontSize * 1.25 / 72 + 0.04, 3)
                $lbl    = $page.DrawRectangle(0, 0, 1, $lblH)
                $lbl.Name = "label_$($node.id -replace '-','_')"
                $lbl.CellsU('FillPattern').FormulaU = '0'
                $lbl.CellsU('LinePattern').FormulaU = '0'
                $lbl.CellsU('ObjType').FormulaU     = '4'
                $lbl.CellsU('Height').FormulaU      = "$lblH in"
                if ($labelSide -in 'below','above') {
                    $lbl.CellsU('Width').FormulaU = "MAX($sn!Width*1.6,1.3 in)"
                    $lbl.CellsU('PinX').FormulaU  = "$sn!PinX"
                    $lbl.CellsU('PinY').FormulaU  = if ($labelSide -eq 'below') { "$sn!PinY-$sn!Height*0.5-0.02 in-Height*0.5" }
                                                    else                        { "$sn!PinY+$sn!Height*0.5+0.02 in+Height*0.5" }
                    $lbl.CellsU('Para.HorzAlign').FormulaU = '1'
                } else {
                    $left = $labelSide -eq 'left'
                    $lbl.CellsU('Width').FormulaU = '1.3 in'
                    $lbl.CellsU('PinX').FormulaU  = if ($left) { "$sn!PinX-$sn!Width*0.5-0.05 in-Width*0.5" }
                                                    else       { "$sn!PinX+$sn!Width*0.5+0.05 in+Width*0.5" }
                    $lbl.CellsU('PinY').FormulaU  = "$sn!PinY+$sn!Height*0.5-Height*0.5"
                    $lbl.CellsU('Para.HorzAlign').FormulaU = if ($left) { '2' } else { '0' }
                }
                $lbl.CellsU('LeftMargin').FormulaU   = '0 pt'
                $lbl.CellsU('RightMargin').FormulaU  = '0 pt'
                $lbl.CellsU('TopMargin').FormulaU    = '0 pt'
                $lbl.CellsU('BottomMargin').FormulaU = '0 pt'
                $lbl.CellsU('VerticalAlign').FormulaU = '0'
                $lbl.Text = $nodeLabel
                $lbl.CellsU('Char.Size').FormulaU = "$nodeFontSize pt"
                if ($visioRgb) { $lbl.CellsU('Char.Color').FormulaU = $visioRgb }
                $shape.Text = ''
            } else {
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
            # Optional per-node "data" object: any field name/value becomes shape data (e.g. Room, Floor, Rack, U Position)
            if ($node.PSObject.Properties['data']) {
                foreach ($dp in $node.data.PSObject.Properties) { $nodeMeta[$dp.Name] = "$($dp.Value)" }
            }
            foreach ($kv in $nodeMeta.GetEnumerator()) {
                if ($kv.Value -ne '') {
                    # Visio Prop row names cannot contain spaces: the row name drops them, the Label keeps the field name
                    $pn = $kv.Key -replace ' ', ''
                    try {
                        $shape.AddNamedRow(243, $pn, 0) 2>$null | Out-Null
                        $shape.CellsU("Prop.$pn").FormulaU       = """$($kv.Value -replace '"',"'")"""
                        $shape.CellsU("Prop.$pn.Label").FormulaU = """$($kv.Key)"""
                    } catch [System.Runtime.InteropServices.COMException] {
                        # Row may already exist — try updating in place
                        try { $shape.CellsU("Prop.$pn").FormulaU = """$($kv.Value -replace '"',"'")""" } catch {}
                    } catch {}
                }
            }

            # Alt text (accessibility)
            $altParts = @("Hostname: $nodeHostname")
            if ($nodeIPAddress)                                                        { $altParts += "IP: $nodeIPAddress" }
            if ($node.PSObject.Properties['master'] -and $node.master)                { $altParts += "Type: $($node.master)" }
            if ($node.PSObject.Properties['tier']   -and $node.tier)                  { $altParts += "Tier: $($node.tier)" }
            if ($node.PSObject.Properties['model']  -and $node.model)                 { $altParts += "Model: $($node.model)" }
            if ($node.PSObject.Properties['poeW']   -and [double]$node.poeW -gt 0)    { $altParts += "PoE: $($node.poeW)W" }
            $altText = $altParts -join ', '
            try { $shape.AlternativeText = $altText } catch {}
            try { $shape.CellsU('Comment').FormulaU = """$($altText -replace '"', "'")""" } catch {}

            $shapeMap[$node.id] = $shape
            Write-Host "    Placed: $($node.id)"
        }

        # Draw connectors
        if ($Fast) { Set-VisioAppProp $visio 'ShowChanges' $true }   # with this off, Visio misplaces link ends and link labels
        Write-Host "  [$pgName] Drawing $($ps.connectors.Count) connectors..."
        $connIdx = 1
        # Inline InvokeMember (not the Get-VisioAppProp wrapper) — same COM-object-reference-
        # through-a-function-return issue as $visioDocs above.
        $connectorTool = $visio.GetType().InvokeMember('ConnectorToolDataObject', [System.Reflection.BindingFlags]::GetProperty, $null, $visio, @())

        $nodeBoxes = @{}
        foreach ($k in $shapeMap.Keys) {
            $nodeBoxes[$k] = @('PinX', 'PinY', 'Width', 'Height' | ForEach-Object { $shapeMap[$k].CellsU($_).Result('in') })
        }
        $zoneEntries = Get-ZoneEntries $ps $nodeBoxes
        $specIdx = -1
        foreach ($conn in $ps.connectors) {
            $specIdx++
            if (-not $shapeMap.ContainsKey($conn.from)) { Write-Warning "Unknown node '$($conn.from)' - skipping"; continue }
            if (-not $shapeMap.ContainsKey($conn.to))   { Write-Warning "Unknown node '$($conn.to)' - skipping";   continue }

            $fromShape = $shapeMap[$conn.from]
            $toShape   = $shapeMap[$conn.to]

            $connector = $page.Drop($connectorTool, 0, 0)
            $connector.Name = "connector_$('{0:D3}' -f $connIdx)"
            $connIdx++

            $connector.CellsU('BeginX').GlueTo($fromShape.CellsU('PinX'))
            $connector.CellsU('BeginY').GlueTo($fromShape.CellsU('PinY'))
            $connector.CellsU('EndX').GlueTo($toShape.CellsU('PinX'))
            $connector.CellsU('EndY').GlueTo($toShape.CellsU('PinY'))

            # Point a link end at a device's pin plus an offset such as "+0.30 in". LOCTOPAR keeps it right when
            # the device is inside a group, where PinX/PinY are group coordinates. Its last argument only
            # names the link itself; any of its cells that no end depends on will do.
            function Get-PagePoint([string]$dev, [string]$dx = '', [string]$dy = '') {
                $p = "LOCTOPAR(PNT($dev!LocPinX$dx,$dev!LocPinY$dy),$dev!Width,LineWeight)"
                @("PNTX($p)", "PNTY($p)")
            }
            $fn = $fromShape.Name; $tn = $toShape.Name; $bottom = "-$fn!Height*0.5"
            $beginAt = $null; $endAt = $null   # formulas (x, y); $null leaves Visio's glue

            $fromSideVal = if ($conn.PSObject.Properties['fromSide']) { $conn.fromSide } else { '' }
            if ($fromSideVal -eq 'left') {
                $beginAt = Get-PagePoint $fn '-0.30 in' $bottom
            } elseif ($fromSideVal -eq 'right') {
                $beginAt = Get-PagePoint $fn '+0.30 in' $bottom
            } elseif ($fromSideVal -eq 'middle') {
                # Start at the shape's centre; the connector sits behind the node, so the line
                # appears to come out of the shape (use on Cloud shapes whose outline doesn't fill the frame).
                $beginAt = Get-PagePoint $fn
            } elseif ($fromSideVal -eq 'center') {
                $beginAt = Get-PagePoint $fn '' $bottom   # both cells: writing one of them unglues the other
            }

            $isDiagonal = $conn.PSObject.Properties['diagonal'] -and $conn.diagonal
            if ($isDiagonal) {
                # Aim at the device centres. The connector sits behind the icons, so the line meets each
                # icon's visible outline (Visio's own glue stops at frame corners, short of round icons).
                # An explicit fromSide keeps its A-end attachment.
                if (-not $fromSideVal) { $beginAt = Get-PagePoint $fn }
                $endAt = Get-PagePoint $tn
                try { $connector.CellsU('ShapeRouteStyle').FormulaU = '2' } catch {}
            }
            if ($zoneEntries.ContainsKey($specIdx) -and $zoneEntries[$specIdx].ContainsKey('side')) {
                $connector.CellsU('ShapeRouteStyle').FormulaU = if ($zoneEntries[$specIdx].side) { '4' } else { '3' }
            } elseif ($zoneEntries.ContainsKey($specIdx)) {
                $ze = $zoneEntries[$specIdx]
                if ($ze.b) { $beginAt = Get-PagePoint $fn "+$($ze.b[0]) in" "+$($ze.b[1]) in" }
                $endAt = Get-PagePoint $tn "+$($ze.e[0]) in" "+$($ze.e[1]) in"
            }
            if ($beginAt) {
                $connector.CellsU('BeginX').FormulaU = $beginAt[0]
                $connector.CellsU('BeginY').FormulaU = $beginAt[1]
            }
            if ($endAt) {
                $connector.CellsU('EndX').FormulaU = $endAt[0]
                $connector.CellsU('EndY').FormulaU = $endAt[1]
            }

            $connector.SendToBack()

            $lt = if ($conn.PSObject.Properties['linkType']) { $conn.linkType.ToLower() } else { 'default' }
            $ls = if ($linkStyle.ContainsKey($lt)) { $linkStyle[$lt] } else { $linkStyle['default'] }

            # Colour: linkType default, then the TLOC transport colour ("tloc"), then an explicit "color"
            $lineColor = $ls.color
            if ($conn.PSObject.Properties['tloc'] -and $conn.tloc) {
                $tk = "$($conn.tloc)".ToLower()
                $lineColor = if ($tlocStyle.Contains($tk)) { To-VisBgr $tlocStyle[$tk].hex } else { To-VisBgr '#808080' }
            }
            if ($conn.PSObject.Properties['color'] -and $conn.color) { $lineColor = To-VisBgr $conn.color }
            $connector.CellsU('LineColor').FormulaU  = "THEMEGUARD($lineColor)"
            $connector.CellsU('LineWeight').FormulaU = $ls.weight
            if ($ls.ContainsKey('pattern') -and $ls.pattern) { $connector.CellsU('LinePattern').FormulaU = $ls.pattern }
            elseif ($ls.dash) { $connector.CellsU('LinePattern').FormulaU = '2' }

            # "labelStack": true keeps A above Z even on a horizontal link (for short horizontal gaps)
            $isHoriz = [math]::Abs($connector.CellsU('BeginY').Result('in') - $connector.CellsU('EndY').Result('in')) -lt 0.05
            if ($conn.PSObject.Properties['labelStack'] -and [bool]$conn.labelStack) { $isHoriz = $false }
            $connLabel = Build-ConnLabel $conn $isHoriz
            if ($connLabel) {
                $connector.Text = $connLabel
                $connector.CellsU('Char.Size').FormulaU = "$(Get-StVal 'connector' 'labelFontSize' 5) pt"
            }

            # Default label sits at the connector midpoint (driven by the master's draggable
            # "TextPosition" control, not a plain TxtPinX formula — TxtPinX is SETATREF-bound to
            # Controls.TextPosition and silently ignores direct writes). When two connectors
            # cross (e.g. an X formed by a diagonal mesh), override with "labelPos" (0-1 fraction
            # of the connector's length) by moving that control, so the two labels land on either
            # side of the crossing instead of stacking on top of each other — e.g. 0.33 / 0.67.
            if ($isDiagonal) {
                $p0 = @('BeginX', 'BeginY' | ForEach-Object { $connector.CellsU($_).Result('in') })
                $p1 = @('EndX', 'EndY'     | ForEach-Object { $connector.CellsU($_).Result('in') })
                $fb = @('PinX', 'PinY', 'Width', 'Height' | ForEach-Object { $fromShape.CellsU($_).Result('in') })
                $tb = @('PinX', 'PinY', 'Width', 'Height' | ForEach-Object { $toShape.CellsU($_).Result('in') })
                $lp = if ($conn.PSObject.Properties['labelPos']) { [double]$conn.labelPos } else { 0.5 }
                if ($p1[0] -lt $p0[0]) { $lp = 1 - $lp }
                $lp = Get-VisibleLabelPos $lp $p0 $p1 $fb $tb
                if ([math]::Abs($p1[0] - $p0[0]) -gt 0.05) { $connector.CellsU('Controls.TextPosition.X').FormulaU = "Width*$lp" }
                if ([math]::Abs($p1[1] - $p0[1]) -gt 0.05) { $connector.CellsU('Controls.TextPosition.Y').FormulaU = "Height*$lp" }
            } elseif ($conn.PSObject.Properties['labelPos']) {
                $labelPos = [double]$conn.labelPos
                try {
                    # Width is signed (EndX - BeginX in the connector's local frame), so the same
                    # labelPos authored for two mirrored crossing connectors (from/to reversed
                    # left-right) would otherwise resolve to the *same* absolute X and still
                    # overlap. Normalize against Width's sign so labelPos always reads as "fraction
                    # from the geometrically left/top end", regardless of which node is from/to.
                    $connWidth    = $connector.CellsU('Width').Result('in')
                    $effectivePos = if ($connWidth -lt 0) { 1 - $labelPos } else { $labelPos }
                    $connector.CellsU('Controls.TextPosition.X').FormulaU = "Width*$effectivePos"
                } catch {}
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
                'Bandwidth' = if ($conn.PSObject.Properties['bandwidth']) { "$($conn.bandwidth)" } else { '' }
                'TLOC'      = if ($conn.PSObject.Properties['tloc'])   { "$($conn.tloc)" } else { '' }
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

            # Alt text on connector
            $cAltParts = @("$($conn.from) to $($conn.to)", "Type: $lt")
            if ($conn.PSObject.Properties['aPort'] -and $conn.aPort) { $cAltParts += "A-Port: $($conn.aPort)" }
            if ($conn.PSObject.Properties['aIp']   -and $conn.aIp)   { $cAltParts += "A-IP: $($conn.aIp)" }
            if ($conn.PSObject.Properties['zPort'] -and $conn.zPort) { $cAltParts += "Z-Port: $($conn.zPort)" }
            if ($conn.PSObject.Properties['zIp']   -and $conn.zIp)   { $cAltParts += "Z-IP: $($conn.zIp)" }
            if ($conn.PSObject.Properties['bandwidth'] -and $conn.bandwidth) { $cAltParts += "Bandwidth: $($conn.bandwidth)" }
            if ($connLabel)                                           { $cAltParts += "Label: $connLabel" }
            try { $connector.AlternativeText = $cAltParts -join ', ' } catch {}

            Write-Host "    Connected: $($conn.from) -> $($conn.to)"
        }

        if ($Fast) { Set-VisioAppProp $visio 'ShowChanges' $false }

        # PoE budget per switch (sum of downstream poeW), shown in the switch's name label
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
                Add-NodeLabelLine $page $shapeMap $swId "PoE $($totalPoe.ToString('F1'))W"
            }
        }
        Write-Host "  [$pgName] Added PoE budgets to switch labels."

        # FHRP (HSRP / VRRP / GLBP) groups: role line on each member's label, then a dashed
        # ring around the members (icons + labels) with a caption listing the groups.
        if ($ps.PSObject.Properties['fhrp']) {
            $fIdx = 1
            foreach ($fg in $ps.fhrp) {
                $proto   = if ($fg.PSObject.Properties['protocol']) { "$($fg.protocol)".ToUpper() } else { 'HSRP' }
                $members = @($fg.members | Where-Object { $_.node })
                $known   = @($members | Where-Object { $shapeMap.ContainsKey($_.node) })
                foreach ($m in $members) { if (-not $shapeMap.ContainsKey($m.node)) { Write-Warning "  FHRP: unknown node '$($m.node)' - skipping member" } }
                if ($known.Count -lt 1) { $fIdx++; continue }

                # Role line, e.g. "HSRP Active (110)"
                foreach ($m in $known) {
                    if ($m.PSObject.Properties['role'] -and $m.role) {
                        $role = (Get-Culture).TextInfo.ToTitleCase("$($m.role)".ToLower())
                        $line = "$proto $role"
                        if ($m.PSObject.Properties['priority'] -and "$($m.priority)") { $line += " ($($m.priority))" }
                        Add-NodeLabelLine $page $shapeMap $m.node $line
                    }
                }

                # Ring bounds: every member icon and its outside label shape (Visio coords, inches)
                $L = [double]::MaxValue; $R = [double]::MinValue; $B = [double]::MaxValue; $T = [double]::MinValue
                foreach ($m in $known) {
                    $shps = @($shapeMap[$m.node])
                    try { $shps += $page.Shapes.ItemU("label_$($m.node -replace '-','_')") } catch {}
                    foreach ($s in $shps) {
                        $px = $s.CellsU('PinX').Result('in'); $py = $s.CellsU('PinY').Result('in')
                        $hw = $s.CellsU('Width').Result('in') / 2; $hh = $s.CellsU('Height').Result('in') / 2
                        $L = [math]::Min($L, $px - $hw); $R = [math]::Max($R, $px + $hw)
                        $B = [math]::Min($B, $py - $hh); $T = [math]::Max($T, $py + $hh)
                    }
                }
                $pad = if ($fg.PSObject.Properties['padding']) { [double]$fg.padding } else { 0.08 }
                $L -= $pad; $R += $pad; $B -= $pad; $T += $pad
                $ringHex = if ($fg.PSObject.Properties['color']) { $fg.color } else { '#2E75B6' }

                $ring = $page.DrawRectangle($L, $T, $R, $B)
                $ring.Name = "fhrp_ring_$fIdx"
                $ring.CellsU('ObjType').FormulaU     = '4'
                $ring.CellsU('FillPattern').FormulaU = '0'
                $ring.CellsU('LinePattern').FormulaU = '2'
                $ring.CellsU('LineWeight').FormulaU  = '1.25 pt'
                $ring.CellsU('LineColor').FormulaU   = "THEMEGUARD($(To-VisBgr $ringHex))"
                $ring.CellsU('Rounding').FormulaU    = '0.15 in'

                # Caption: one group -> "HSRP 10 · VIP 10.10.10.1"; several -> "HSRP groups 10, 20, 30 +4"
                $groups = @($fg.groups | Where-Object { $_ })
                $caption = if ($fg.PSObject.Properties['label'] -and $fg.label) { $fg.label }
                           elseif ($groups.Count -eq 1) { "$proto $($groups[0].id)" + $(if ($groups[0].vip) { " · VIP $($groups[0].vip)" } else { '' }) }
                           elseif ($groups.Count -gt 1) {
                               $maxShow = 3
                               $ids = ($groups | Select-Object -First $maxShow | ForEach-Object { $_.id }) -join ', '
                               "$proto groups $ids" + $(if ($groups.Count -gt $maxShow) { " +$($groups.Count - $maxShow)" } else { '' })
                           } else { $proto }
                $capFs  = if ($fg.PSObject.Properties['fontSize']) { [double]$fg.fontSize } else { 7 }
                $capH   = [math]::Round($capFs * 1.25 / 72 + 0.04, 3)
                $capW   = 2.6
                $cx     = ($L + $R) / 2
                $capTop = if ($fg.PSObject.Properties['captionPos'] -and $fg.captionPos -eq 'top') { $T + 0.02 + $capH } else { $B - 0.02 }
                $cap = $page.DrawRectangle(($cx - $capW / 2), $capTop, ($cx + $capW / 2), ($capTop - $capH))
                $cap.Name = "fhrp_caption_$fIdx"
                $cap.CellsU('ObjType').FormulaU     = '4'
                $cap.CellsU('FillPattern').FormulaU = '0'
                $cap.CellsU('LinePattern').FormulaU = '0'
                foreach ($mg in 'LeftMargin','RightMargin','TopMargin','BottomMargin') { $cap.CellsU($mg).FormulaU = '0 pt' }
                $cap.Text = $caption
                $cap.CellsU('Char.Size').FormulaU      = "$capFs pt"
                $cap.CellsU('Char.Style').FormulaU     = '1'
                $cap.CellsU('Char.Color').FormulaU     = "THEMEGUARD($(To-VisBgr $ringHex))"
                $cap.CellsU('Para.HorzAlign').FormulaU = '1'
                $cap.CellsU('VerticalAlign').FormulaU  = '1'

                Write-Host "  [$pgName] FHRP ring $fIdx`: $caption ($($known.node -join ', '))"
                $fIdx++
            }
        }

        # Node notes: "notes" (string or array of lines) becomes a callout box with a dashed leader
        # glued to the node. notesSide below (default) | above | left | right places it outside the
        # icon and its label; notesOffset [dx, dy] nudges it; notesWidth (1.8 in), notesFontSize (6 pt).
        $noteNodes = @($ps.nodes | Where-Object { $_.PSObject.Properties['notes'] -and $_.notes -and $shapeMap.ContainsKey($_.id) })
        if ($noteNodes.Count -gt 0) {
            $noteFont = $null
            try { $noteFont = $doc.Fonts.Item('Consolas').ID } catch { Write-Warning "Font 'Consolas' not available - notes keep the default font" }
            foreach ($n in $noteNodes) {
                $text = if ($n.notes -is [array]) { (@($n.notes) | ForEach-Object { "$_" }) -join "`n" } else { "$($n.notes)" }
                $nFs  = if ($n.PSObject.Properties['notesFontSize']) { [double]$n.notesFontSize } else { 6 }
                $nW   = if ($n.PSObject.Properties['notesWidth'])    { [double]$n.notesWidth }    else { 1.8 }
                $nH   = [math]::Round(($text -split "`n").Count * $nFs * 1.25 / 72 + 0.08, 3)
                $side = if ($n.PSObject.Properties['notesSide']) { "$($n.notesSide)".ToLower() } else { 'below' }
                $gap  = 0.2
                $L = [double]::MaxValue; $R = [double]::MinValue; $B = [double]::MaxValue; $T = [double]::MinValue
                $shps = @($shapeMap[$n.id])
                try { $shps += $page.Shapes.ItemU("label_$($n.id -replace '-','_')") } catch {}
                foreach ($s in $shps) {
                    $px = $s.CellsU('PinX').Result('in'); $py = $s.CellsU('PinY').Result('in')
                    $hw = $s.CellsU('Width').Result('in') / 2; $hh = $s.CellsU('Height').Result('in') / 2
                    $L = [math]::Min($L, $px - $hw); $R = [math]::Max($R, $px + $hw)
                    $B = [math]::Min($B, $py - $hh); $T = [math]::Max($T, $py + $hh)
                }
                $ncx = ($L + $R) / 2
                switch ($side) {
                    'above' { $nL = $ncx - $nW / 2; $nT = $T + $gap + $nH }
                    'left'  { $nL = $L - $gap - $nW; $nT = $T }
                    'right' { $nL = $R + $gap; $nT = $T }
                    default { $nL = $ncx - $nW / 2; $nT = $B - $gap }
                }
                if ($n.PSObject.Properties['notesOffset'] -and @($n.notesOffset).Count -eq 2) {
                    $nL += [double]$n.notesOffset[0]; $nT -= [double]$n.notesOffset[1]   # dy is downward, like y
                }
                if ($nL -lt 0 -or $nL + $nW -gt $pgW -or $nT - $nH -lt 0 -or $nT -gt $pgH) {
                    Write-Warning "  [$pgName] notes for '$($n.id)' run off the page - set notesSide or notesOffset"
                }
                $sid = $n.id -replace '-','_'
                $box = $page.DrawRectangle($nL, $nT, ($nL + $nW), ($nT - $nH))
                $box.Name = "note_$sid"
                $box.Text = $text
                $box.CellsU('FillForegnd').FormulaU    = "THEMEGUARD($(To-VisBgr '#FFF9DB'))"
                $box.CellsU('LineColor').FormulaU      = "THEMEGUARD($(To-VisBgr '#BF9000'))"
                $box.CellsU('LineWeight').FormulaU     = '0.5 pt'
                $box.CellsU('Char.Size').FormulaU      = "$nFs pt"
                $box.CellsU('Para.HorzAlign').FormulaU = '0'
                $box.CellsU('VerticalAlign').FormulaU  = '1'
                $box.CellsU('LeftMargin').FormulaU     = '3 pt'
                $box.CellsU('RightMargin').FormulaU    = '3 pt'
                $box.CellsU('TopMargin').FormulaU      = '2 pt'
                $box.CellsU('BottomMargin').FormulaU   = '2 pt'
                $box.CellsU('ObjType').FormulaU        = '4'
                if ($null -ne $noteFont) { $box.CellsU('Char.Font').FormulaU = "$noteFont" }

                $lead = $page.Drop($connectorTool, 0, 0)
                $lead.Name = "note_${sid}_leader"
                # Box end by formula: Visio won't glue to an ObjType 4 shape, and the formula still follows the box
                $lead.CellsU('BeginX').FormulaU = "$($box.Name)!PinX"
                $lead.CellsU('BeginY').FormulaU = "$($box.Name)!PinY"
                $lead.CellsU('EndX').GlueTo($shapeMap[$n.id].CellsU('PinX'))
                $lead.CellsU('EndY').GlueTo($shapeMap[$n.id].CellsU('PinY'))
                $lead.CellsU('ShapeRouteStyle').FormulaU = '2'
                $lead.CellsU('LineColor').FormulaU       = "THEMEGUARD($(To-VisBgr '#BF9000'))"
                $lead.CellsU('LineWeight').FormulaU      = '0.5 pt'
                $lead.CellsU('LinePattern').FormulaU     = '2'
                $lead.SendToBack()

                $nd = $shapeMap[$n.id]; $nv = """$(($text -replace "`n", ' | ') -replace '"',"'")"""
                try {
                    $nd.AddNamedRow(243, 'Notes', 0) 2>$null | Out-Null
                    $nd.CellsU('Prop.Notes').FormulaU = $nv
                    $nd.CellsU('Prop.Notes.Label').FormulaU = '"Notes"'
                } catch [System.Runtime.InteropServices.COMException] {
                    try { $nd.CellsU('Prop.Notes').FormulaU = $nv } catch {}
                } catch {}
                Write-Host "    Note: $($n.id) ($side)"
            }
        }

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

                # "fontName" (e.g. "Consolas") - a monospace font keeps space-padded table columns aligned
                if ($tb.PSObject.Properties['fontName'] -and $tb.fontName) {
                    try { $tbShape.CellsU('Char.Font').FormulaU = "$($doc.Fonts.Item([string]$tb.fontName).ID)" }
                    catch { Write-Warning "Font '$($tb.fontName)' not available - keeping default" }
                }

                $align = if ($tb.PSObject.Properties['align']) { $tb.align } else { 'left' }
                $tbShape.CellsU('Para.HorzAlign').FormulaU  = switch ($align) { 'center' { '1' } 'right' { '2' } default { '0' } }
                $vaVal = if ($tb.PSObject.Properties['verticalAlign']) { switch ($tb.verticalAlign) { 'middle' { '1' } 'bottom' { '2' } default { '0' } } } else { '0' }
                $tbShape.CellsU('VerticalAlign').FormulaU   = $vaVal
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
        $fPath = $OutputPath
        if ($PublicPaths) {
            # Content for publishing: hide the real user folder in the footer
            $fPath = [regex]::Replace($fPath, '^' + [regex]::Escape($env:USERPROFILE), "C:\Users\$PublicUser", 'IgnoreCase')
            $fPath = [regex]::Replace($fPath, [regex]::Escape($env:USERNAME), $PublicUser, 'IgnoreCase')
        }
        $fDoc.Text = "Document: $pgTitle`nFile: $fFileName`nPath: $fPath`nCreated: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  |  Draw time: $([math]::Round($elapsed.TotalSeconds,1))s"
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
            @{ type = 'wan';         name = 'WAN Uplink';       color = '#C00000'; weight = '2 pt';    dash = $false }
            @{ type = 'routed';      name = 'Routed L3';        color = '#003087'; weight = '2 pt';    dash = $false }
            @{ type = 'trunk';       name = '802.1Q Trunk';     color = '#E07000'; weight = '1.5 pt';  dash = $false }
            @{ type = 'access';      name = 'Access Port';      color = '#808080'; weight = '1 pt';    dash = $false }
            @{ type = 'wireless';    name = 'Wireless/CAPWAP';  color = '#00B0F0'; weight = '1 pt';    dash = $false }
            @{ type = 'management';  name = 'Management';       color = '#7030A0'; weight = '0.75 pt'; dash = $true  }
            @{ type = 'portchannel'; name = 'Port-Channel';     color = '#C55A11'; weight = '1.5 pt';  dash = $false }
        )
        # Link types (and TLOC colours) actually used on this page
        $usedTypes = @{}; $usedTlocs = [ordered]@{}
        foreach ($c in $ps.connectors) {
            $t = if ($c.PSObject.Properties['linkType'] -and $c.linkType) { "$($c.linkType)".ToLower() } else { 'default' }
            if ($c.PSObject.Properties['tloc'] -and $c.tloc) { $usedTlocs["$($c.tloc)".ToLower()] = $t }
            else { $usedTypes[$t] = $true }
        }
        # "legendUsedOnly": true drops default rows for link types the page does not use
        if ($ps.diagram.PSObject.Properties['legendUsedOnly'] -and $ps.diagram.legendUsedOnly) {
            $lgndDefs = @($lgndDefs | Where-Object { $usedTypes.ContainsKey($_.type) })
        }
        # HA / SD-WAN rows only when the page uses them, so the default legend still fits its 1.2in box
        if ($usedTypes.ContainsKey('ha')) {
            $lgndDefs += @{ type = 'ha'; name = 'HA / Failover'; color = '#00A651'; weight = '1.5 pt'; dash = $true }
        }
        foreach ($tk in $usedTlocs.Keys) {
            $tw = if ($linkStyle.ContainsKey($usedTlocs[$tk])) { $linkStyle[$usedTlocs[$tk]].weight } else { '2 pt' }
            if ($tlocStyle.Contains($tk)) {
                $lgndDefs += @{ type = "tloc:$tk"; name = "Underlay: $($tlocStyle[$tk].name) ($tk)"; color = $tlocStyle[$tk].hex; weight = $tw; dash = $false }
            } else {
                $lgndDefs += @{ type = "tloc:$tk"; name = "Underlay: $tk"; color = '#808080'; weight = $tw; dash = $false }
            }
        }
        if ($usedTypes.ContainsKey('overlay')) {
            $lgndDefs += @{ type = 'overlay'; name = 'Overlay IPsec tunnel'; color = '#008B8B'; weight = '1.5 pt'; dash = $true; pattern = '2' }
        }
        if ($usedTypes.ContainsKey('control')) {
            $lgndDefs += @{ type = 'control'; name = 'Control plane (DTLS/TLS)'; color = '#7F7F7F'; weight = '1 pt'; dash = $true; pattern = '3' }
        }
        # Override default entries if diagram.legendEntries is provided
        if ($ps.diagram.PSObject.Properties['legendEntries']) {
            $lgndDefs = @()
            foreach ($le in $ps.diagram.legendEntries) {
                $lgndDefs += @{
                    name   = $le.name
                    color  = $le.color
                    weight = if ($le.PSObject.Properties['weight']) { $le.weight } else { '1 pt' }
                    dash   = if ($le.PSObject.Properties['dash'])   { [bool]$le.dash } else { $false }
                    pattern = if ($le.PSObject.Properties['pattern']) { "$($le.pattern)" } else { $null }
                }
            }
        }
        # legend defaults: xFromRight=0.15, yFromTop=4.40, width=2.70, height=1.20
        $lgXR   = Get-LyVal 'legend' 'xFromRight'  0.15
        $lgYTop = if ($ps.diagram.PSObject.Properties['legendYTop']) { [double]$ps.diagram.legendYTop } `
                  else { Get-LyVal 'legend' 'yFromTop' 4.40 }
        $lgW    = Get-LyVal 'legend' 'width'  2.70
        $lgH    = Get-LyVal 'legend' 'height' 1.20
        $lgPad  = 0.08
        $lgRowH = Get-LyVal 'legend' 'rowHeight'    0.115
        # Grow the box to fit every row (pad + header + gap + rows + pad)
        $lgNeed = $lgPad + 0.12 + 0.06 + $lgndDefs.Count * $lgRowH + $lgPad
        if ($lgH -lt $lgNeed) { $lgH = [math]::Round($lgNeed, 3) }
        # Keep the legend clear of the footer on short pages (e.g. 9x6.5 branch pages)
        if (Get-ShowVal 'footer') {
            $lgMaxTop = $pgH - (Get-LyVal 'footer' 'bottomMargin' 0.20) - (Get-LyVal 'footer' 'height' 1.10) - $lgH - 0.05
            if ($lgYTop -gt $lgMaxTop) { $lgYTop = $lgMaxTop }
        }
        $lgX    = $pgW - $lgW - $lgXR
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
                                     ($lgX + $lgW - $lgPad), ($pgH - $lgYTop - $lgPad - 0.12))
        $lgHdr.Name = 'legend_header'
        # Zero margins: Visio's default 4pt top/bottom margins exceed this 0.12in box and
        # push the header text down onto the first legend row.
        foreach ($m in 'LeftMargin','RightMargin','TopMargin','BottomMargin') { $lgHdr.CellsU($m).FormulaU = '0 pt' }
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
            $rowYtop = $lgYTop + $lgPad + 0.12 + 0.06 + $li * $lgRowH   # pad + header + gap
            $lineY   = $pgH - $rowYtop - ($lgRowH / 2)

            $lLine = $page.DrawLine(($lgX + $lgPad), $lineY, ($lgX + $lgPad + $lgSwW), $lineY)
            $lLine.Name = "legend_line_$li"
            $lLine.CellsU('LineColor').FormulaU  = "THEMEGUARD($(To-VisBgr $ld.color))"
            $lLine.CellsU('LineWeight').FormulaU = $ld.weight
            if ($ld.ContainsKey('pattern') -and $ld.pattern) { $lLine.CellsU('LinePattern').FormulaU = $ld.pattern }
            elseif ($ld.dash) { $lLine.CellsU('LinePattern').FormulaU = '2' }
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

        # Final z-order: tables and their boxes go behind devices, links and labels, and
        # tier bands go behind everything. Their own text (legend rows, footer text) is drawn
        # as separate shapes, which stay in front of the box behind them.
        $names = @(foreach ($s in $page.Shapes) { $s.Name })
        $tableBoxes = $names | Where-Object { $_ -match '^(textbox_|legend_bg$|branch_info$|footer_bg$)' -and $_ -notmatch '^textbox_tier_' }
        $tierBands  = $names | Where-Object { $_ -match '^textbox_tier_' }
        foreach ($n in $tableBoxes) { $page.Shapes.ItemU($n).SendToBack() }
        foreach ($n in $tierBands)  { $page.Shapes.ItemU($n).SendToBack() }

        if ($Fast) { Set-VisioAppProp $visio 'ShowChanges' $true }   # Visio refuses to group shapes while this is off

        # Group each device icon with its name label and its note box and leader, as group_device_<id>.
        # Labels and leaders are placed by formula from the icon (or note box). Visio overwrites or misplaces
        # those while grouping, so labels are fixed in place first and the formulas are put back afterwards:
        # icon and label then share the group's coordinates, so the same formulas hold. Links to the device
        # use Get-PagePoint, which works from outside the group.
        Set-VisioAppProp $visio 'AlertResponse' 2
        try {
            $byName = [ordered]@{}
            foreach ($sh in @($page.Shapes)) { $byName[$sh.Name] = $sh.ID }
            $grouped = 0
            foreach ($nodeName in @($byName.Keys | Where-Object { $_ -like 'node_*' })) {
                $sid = $nodeName.Substring(5)
                $mem = @($nodeName, "label_$sid", "note_$sid", "note_${sid}_leader" | Where-Object { $byName.Contains($_) })
                if ($mem.Count -lt 2) { continue }
                $keep = @()
                foreach ($k in @(@{ N = "label_$sid"; C = 'PinX', 'PinY', 'Width', 'Height' }, @{ N = "note_${sid}_leader"; C = 'BeginX', 'BeginY' })) {
                    if (-not $byName.Contains($k.N)) { continue }
                    $sh = $page.Shapes.ItemFromID($byName[$k.N])
                    foreach ($c in $k.C) { $keep += , @($sh, $c, $sh.CellsU($c).FormulaU) }
                }
                foreach ($k in $keep) { if ($k[0].Name -like 'label_*') { $k[0].CellsU($k[1]).ResultIU = $k[0].CellsU($k[1]).ResultIU } }
                try {
                    $win = $visio.ActiveWindow
                    $win.DeselectAll()
                    foreach ($m in $mem) { [void]$win.Select($page.Shapes.ItemFromID($byName[$m]), 2) }
                    $grp = $win.Selection.Group()
                    $win.DeselectAll()
                    $grp.Name = "group_device_$sid"
                    # ObjType 4 = connectors route around the icon, not the group; 8 = holds placeable shapes, without which
                    # glued links stop following the group once the file is reopened
                    $grp.CellsU('ObjType').FormulaU = '12'
                    $grouped++
                } catch {
                    Write-Warning "  [$pgName] Could not group device ${sid}: $($_.Exception.Message)"
                } finally {
                    foreach ($k in $keep) { $k[0].CellsU($k[1]).FormulaU = $k[2] }
                }
            }
            if ($grouped) { Write-Host "  [$pgName] Grouped $grouped device(s) with their labels and notes" }
        } finally {
            Set-VisioAppProp $visio 'AlertResponse' 0
        }

        # diagram.groupRows: devices of one tier standing in one horizontal row (centres within 0.1 in of the
        # next) also become one group, group_row_<tier>_<n>, numbered top to bottom per tier
        if ($ps.diagram.PSObject.Properties['groupRows'] -and $ps.diagram.groupRows) {
            Set-VisioAppProp $visio 'AlertResponse' 2
            try {
                $tierDevs = [ordered]@{}
                foreach ($n in $ps.nodes) {
                    $tk = if ($n.PSObject.Properties['tier'] -and $n.tier) { "$($n.tier)".ToLower() } else { 'default' }
                    if (-not $tierDevs.Contains($tk)) { $tierDevs[$tk] = @() }
                    $tierDevs[$tk] += [pscustomobject]@{ Y = [double]$n.y + [double]$n.height / 2; Sid = ($n.id -replace '-','_'); Ix = $tierDevs[$tk].Count }
                }
                foreach ($tk in @($tierDevs.Keys)) {
                    $rowOf = @{}; $rowNo = 0; $last = $null
                    foreach ($dv in @($tierDevs[$tk] | Sort-Object Y, Ix)) {
                        if ($null -eq $last -or $dv.Y - $last -gt 0.1) { $rowNo++; $rowOf[$rowNo] = @() }
                        $rowOf[$rowNo] += $dv.Sid
                        $last = $dv.Y
                    }
                    for ($ri = 1; $ri -le $rowNo; $ri++) {
                        $rowName = "group_row_$($tk -replace '-','_')_$ri"
                        $idOf = @{}
                        foreach ($sh in @($page.Shapes)) { $idOf[$sh.Name] = $sh.ID }
                        $ids = @(foreach ($sid in $rowOf[$ri]) {
                            if ($idOf.ContainsKey("group_device_$sid")) { $idOf["group_device_$sid"] }
                            elseif ($idOf.ContainsKey("node_$sid")) { $idOf["node_$sid"] }
                        })
                        if ($ids.Count -lt 2) { continue }
                        try {
                            $win = $visio.ActiveWindow
                            $win.DeselectAll()
                            foreach ($id in $ids) { [void]$win.Select($page.Shapes.ItemFromID($id), 2) }
                            $grp = $win.Selection.Group()
                            $win.DeselectAll()
                            $grp.Name = $rowName
                            $grp.CellsU('ObjType').FormulaU = '12'   # as for group_device_<id>
                            Write-Host "  [$pgName] Grouped row $rowName ($($ids.Count) devices)"
                        } catch {
                            Write-Warning "  [$pgName] Could not group row ${rowName}: $($_.Exception.Message)"
                        }
                    }
                }
            } finally {
                Set-VisioAppProp $visio 'AlertResponse' 0
            }
        }

        # Each rack's shell, equipment and labels become one group, group_rack_<id>. LockAspect keeps
        # faceplates from being stretched when the group is resized. Longer ids are matched first, so rack
        # "a" does not take the shapes of rack "a_1".
        $rackShapes = [ordered]@{}
        foreach ($sh in @($page.Shapes)) { if ($sh.Name -match '^rack(item|Label)?_') { $rackShapes[$sh.Name] = $sh.ID } }
        $rackIds = @($rackShapes.Keys | Where-Object { $_ -match '^rack_.+_frame$' } | ForEach-Object { $_ -replace '^rack_(.+)_frame$', '$1' })
        if ($rackIds.Count) {
            Set-VisioAppProp $visio 'AlertResponse' 2
            try {
                foreach ($rkId in @($rackIds | Sort-Object Length -Descending)) {
                    $mem = @($rackShapes.Keys | Where-Object { $_.StartsWith("rack_${rkId}_") -or $_.StartsWith("rackitem_${rkId}_") -or $_.StartsWith("rackLabel_${rkId}_") })
                    try {
                        $win = $visio.ActiveWindow
                        $win.DeselectAll()
                        foreach ($m in $mem) { [void]$win.Select($page.Shapes.ItemFromID($rackShapes[$m]), 2) }
                        $grp = $win.Selection.Group()
                        $win.DeselectAll()
                        $grp.Name = "group_rack_$rkId"
                        $grp.CellsU('ObjType').FormulaU = '12'   # as for group_device_<id>
                        $grp.CellsU('LockAspect').FormulaU = '1'
                        # 1-D faceplates (F5) follow the group's width only; tie Height to Width. Set after
                        # grouping, because Group() replaces the formula with a fixed height.
                        foreach ($k in @($grp.Shapes)) {
                            if ($k.OneD -and $k.Name.StartsWith('rackitem_') -and $k.CellsU('Height').FormulaU -notmatch '(?i)GUARD') {
                                $k.CellsU('Height').FormulaU = "Width*$($k.CellsU('Height').ResultIU / $k.CellsU('Width').ResultIU)"
                            }
                        }
                        Write-Host "  [$pgName] Grouped rack $rkId ($($mem.Count) shapes)"
                    } catch {
                        Write-Warning "  [$pgName] Could not group rack ${rkId}: $($_.Exception.Message)"
                    }
                    foreach ($m in $mem) { $rackShapes.Remove($m) }
                }
            } finally {
                Set-VisioAppProp $visio 'AlertResponse' 0
            }
        }

        # Group non-connector shapes by class: each class (zones, tables, ...) becomes one
        # group, so a bordered box and the text inside it move together. Connectors stay ungrouped so
        # they keep their glue and routing. Zones are grouped first so their names are not caught by the
        # Tables pattern. Alerts are suppressed while grouping so Visio cannot stop the build on a dialog.
        Set-VisioAppProp $visio 'AlertResponse' 2
        try {
            foreach ($cg in @(
                @{ Name = 'Zones';   Pattern = '^textbox_tier_' },
                @{ Name = 'Tables';  Pattern = '^(textbox_|branch_info$)' },
                @{ Name = 'FHRP';    Pattern = '^fhrp_' },
                @{ Name = 'Legend';  Pattern = '^legend_' },
                @{ Name = 'Footer';  Pattern = '^footer_' }
            )) {
                $ids = @()
                foreach ($sh in @($page.Shapes)) { if ($sh.Name -match $cg.Pattern) { $ids += $sh.ID } }
                if ($ids.Count -ge 2) {
                    try {
                        # Group() lives on the window selection, not on the Shapes.Range result
                        $win = $visio.ActiveWindow
                        $win.DeselectAll()
                        foreach ($id in $ids) { [void]$win.Select($page.Shapes.ItemFromID($id), 2) }
                        $grp = $win.Selection.Group()
                        $win.DeselectAll()
                        $grp.Name = "group_$($cg.Name)"
                        Write-Host "  [$pgName] Grouped $($ids.Count) $($cg.Name) shape(s)"
                    } catch {
                        Write-Warning "  [$pgName] Could not group $($cg.Name): $($_.Exception.Message)"
                    }
                }
            }
            # Keep table boxes / tier bands at the back after grouping
            foreach ($gn in @('group_Tables', 'group_Zones')) {
                try { $page.Shapes.ItemU($gn).SendToBack() } catch {}
            }
        } finally {
            Set-VisioAppProp $visio 'AlertResponse' 0
        }

        Restore-FastSettings   # before the export
    }

    # Every page is drawn: put the final draw time in each footer (it was first written mid-page).
    # It runs from the start of the script and leaves out the export and save.
    $createdLine = "Created: $(Get-Date -Format 'yyyy-MM-dd HH:mm:ss')  |  Draw time: $([math]::Round(((Get-Date) - $scriptStart).TotalSeconds,1))s"
    foreach ($page in @($doc.Pages)) {
        foreach ($sh in @($page.Shapes)) {
            $box = $null
            if ($sh.Name -eq 'footer_doc') { $box = $sh }
            elseif ($sh.Name -eq 'group_Footer') { foreach ($c in @($sh.Shapes)) { if ($c.Name -eq 'footer_doc') { $box = $c } } }
            if ($box) { $box.Text = $box.Text -replace 'Created: [^\r\n]*$', $createdLine }
        }
    }

    # Export PNG for every page — first page uses PreviewPath, others get -PageName suffix
    foreach ($page in @($doc.Pages)) {
        $pagePng = if (-not $previewExported) {
            $PreviewPath
        } else {
            [System.IO.Path]::ChangeExtension($PreviewPath, $null).TrimEnd('.') + "-$($page.Name).png"
        }
        Write-Host "Exporting preview: $pagePng"
        $page.Export($pagePng)
        if (-not $previewExported) { $previewExported = $true }
    }

    Set-VisioAppProp $visio 'AlertResponse' 1
    Write-Host "Saving: $OutputPath"
    $doc.SaveAs($OutputPath)
    Write-Host "Closing doc..."
    $doc.Close()
    $doc = $null

    Write-Host ""
    Write-Host "Done in $([math]::Round(((Get-Date) - $scriptStart).TotalSeconds,1))s, including export and save." -ForegroundColor Green
    Write-Host "  Diagram : $OutputPath"
    Write-Host "  Preview : $PreviewPath"

    # Verify first page node count
    $verDoc   = $visioDocs.Open($OutputPath)
    $verPage  = $verDoc.Pages.Item(1)
    # Count recursively: shapes sit inside groups (group_device_<id>, group_rack_<id> etc.)
    function Count-ShapesDeep($shapes, [string]$pattern) {
        $n = 0
        foreach ($sh in @($shapes)) {
            if ($sh.Name -match $pattern) { $n++ }
            if ($sh.Shapes.Count -gt 0) { $n += (Count-ShapesDeep $sh.Shapes $pattern) }
        }
        return $n
    }
    $placed   = Count-ShapesDeep $verPage.Shapes '^node_'
    $expected = if ($firstPageSpec) { $firstPageSpec.nodes.Count } else { 0 }
    if ($placed -lt $expected) {
        Write-Warning "Verification: expected $expected nodes on page 1, found $placed"
    } else {
        Write-Host "Verification passed: $placed/$expected nodes on page 1." -ForegroundColor Green
    }
    if ($rackItemsPlaced -gt 0) {
        $rackFound = 0
        foreach ($vp in $verDoc.Pages) { $rackFound += (Count-ShapesDeep $vp.Shapes '^rackitem_') }
        if ($rackFound -lt $rackItemsPlaced) {
            Write-Warning "Verification: placed $rackItemsPlaced rack items, found $rackFound after reopening"
        } else {
            Write-Host "Verification passed: $rackFound/$rackItemsPlaced rack items." -ForegroundColor Green
        }
    }
    $totalPages = $verDoc.Pages.Count
    Write-Host "Total pages in document: $totalPages" -ForegroundColor Cyan
    $verDoc.Close()
    $verDoc = $null

    # Post-render OOXML defect validation (cv-06) when Python is available
    if (-not $NoValidate) {
        $pyExe = $null
        foreach ($cand in @(
            (Join-Path $PSScriptRoot '..\.venv\Scripts\python.exe'),
            (Join-Path $PSScriptRoot '..\..\..\..\.venv\Scripts\python.exe')
        )) {
            if (Test-Path $cand) { $pyExe = (Resolve-Path $cand).Path; break }
        }
        if (-not $pyExe) {
            $cmd = Get-Command python -ErrorAction SilentlyContinue
            if ($cmd) { $pyExe = $cmd.Source }
        }
        if ($pyExe) {
            $oldPyPath = $env:PYTHONPATH
            try {
                $env:PYTHONPATH = $PSScriptRoot
                & $pyExe -m cisco_visio.validate $OutputPath
            } finally {
                $env:PYTHONPATH = $oldPyPath
            }
        }
    }

} finally {
    Restore-FastSettings
    if ($doc -ne $null)   { try { $doc.Saved = $true; $doc.Close() } catch {} }   # no save prompt after a failed build
    if ($allStencils)     { foreach ($st in $allStencils) { try { $st.Close() } catch {} } }
    if ($visio -ne $null) {
        # Quit, unless a drawing this script did not open is in this Visio (Windows can open a
        # double-clicked file here while a build is running)
        try {
            if (@($visioDocs | Where-Object { $_.Type -eq 1 }).Count -eq 0) {   # 1 = drawing
                 Invoke-VisioAppMethod $visio 'Quit'
            } else { Set-VisioAppProp $visio 'AlertResponse' 0; Write-Host "  Left Visio running: another drawing is open in it." }
        } catch {}
    }
    if ($visio -ne $null) { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($visio) | Out-Null }
    [GC]::Collect()
    [GC]::WaitForPendingFinalizers()
}
