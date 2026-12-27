#Requires -Version 5.1
<#
.SYNOPSIS
    Installs the bundled grouped & locked rack resource stencils (.vssx) into Visio's
    My Shapes folder, verifies prerequisites, and optionally sets up a local Python .venv.

.DESCRIPTION
    Safe, idempotent setup script for fresh clones of cisco-visio-diagram-generator:
      1. Copies resources\*.vssx (Rack-Frames.vssx, Rack-Components.vssx, Sample-Racks.vssx)
         into %USERPROFILE%\Documents\My Shapes\Cisco\Rack-Resources\ so they appear in Visio
         under More Shapes -> My Shapes -> Cisco -> Rack-Resources.
      2. Verifies PowerShell, Microsoft Visio built-in Cisco stencil, and Python availability.
      3. With -SetupPython, creates a local virtual environment (.venv) and installs
         requirements.txt (vsdx + pywin32) inside the venv without modifying global Python.

.PARAMETER StencilDir
    Target folder for installed rack resource stencils.
    Defaults to "$env:USERPROFILE\Documents\My Shapes\Cisco\Rack-Resources".

.PARAMETER SetupPython
    Create a local Python virtual environment and install requirements.txt into it.

.PARAMETER VenvPath
    Path for the Python virtual environment when -SetupPython is passed.
    Defaults to "<repo>\.venv".

.PARAMETER SkipStencils
    Skip copying .vssx resource stencils (run prerequisite checks and/or -SetupPython only).

.EXAMPLE
    .\scripts\Install-CiscoVisio.ps1
    Installs the bundled rack .vssx stencils into My Shapes and checks prerequisites.

.EXAMPLE
    .\scripts\Install-CiscoVisio.ps1 -SetupPython
    Installs the rack .vssx stencils AND creates a local .venv with vsdx + pywin32.
#>
[CmdletBinding()]
param(
    [string]$StencilDir = (Join-Path $env:USERPROFILE "Documents\My Shapes\Cisco\Rack-Resources"),
    [switch]$SetupPython,
    [string]$VenvPath,
    [switch]$SkipStencils
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

$repoRoot    = Split-Path -Parent $PSScriptRoot
$resDir      = Join-Path $repoRoot "resources"
$reqFile     = Join-Path $repoRoot "requirements.txt"
$defaultVenv = Join-Path $repoRoot ".venv"
if (-not $VenvPath) { $VenvPath = $defaultVenv }

Write-Host "=== Cisco Visio Diagram Generator — Setup ===" -ForegroundColor Cyan
Write-Host "Repo root : $repoRoot"
Write-Host "PowerShell: $($PSVersionTable.PSVersion)"

# 1. Install bundled grouped & locked rack resource stencils (.vssx)
if (-not $SkipStencils) {
    if (-not (Test-Path -LiteralPath $resDir)) {
        Write-Warning "Resources directory not found: $resDir"
    } else {
        $stencils = @(Get-ChildItem -LiteralPath $resDir -Filter "*.vssx" -File)
        if ($stencils.Count -eq 0) {
            Write-Warning "No .vssx files found in $resDir"
        } else {
            New-Item -ItemType Directory -Force -Path $StencilDir | Out-Null
            Write-Host "`nInstalling rack resource stencils -> $StencilDir" -ForegroundColor Green
            foreach ($st in $stencils) {
                $dst = Join-Path $StencilDir $st.Name
                Copy-Item -LiteralPath $st.FullName -Destination $dst -Force
                $kb = [math]::Round($st.Length / 1KB, 1)
                Write-Host ("  [OK] {0,-24} ({1} KB)" -f $st.Name, $kb)
            }
            Write-Host "Visio menu: More Shapes -> My Shapes -> Cisco -> Rack-Resources"
        }
    }
}

# 2. Check Visio built-in Cisco stencil & optional vendor stencils
Write-Host "`nChecking stencils..." -ForegroundColor Green
$builtinCandidates = @(
    "C:\Program Files\Microsoft Office\root\Office16\Visio Content\1033\CISCONETWORKSHAPES_M.VSSX",
    (Join-Path $env:USERPROFILE "Documents\My Shapes\Cisco\CISCONETWORKSHAPES_M.VSSX")
)
$builtinFound = $builtinCandidates | Where-Object { Test-Path -LiteralPath $_ } | Select-Object -First 1
if ($builtinFound) {
    Write-Host "  [OK] Built-in Cisco stencil : $builtinFound"
} else {
    Write-Warning "Built-in Cisco stencil (CISCONETWORKSHAPES_M.VSSX) not found in default paths."
}

$f5Path = Join-Path $env:USERPROFILE "Documents\My Shapes\F5\F5_Hardware_Stencils_v2.2\F5_Hardware_Stencils_v2.2.vssx"
if (Test-Path -LiteralPath $f5Path) {
    Write-Host "  [OK] F5 Hardware Stencils   : $f5Path"
} else {
    Write-Host "  [--] F5 Hardware Stencils   : not installed (optional; needed for F5 rack items)"
}

# 3. Optional local Python .venv setup (never runs global pip install)
$pyCmd = Get-Command python -ErrorAction SilentlyContinue
if ($pyCmd) {
    $pyVer = (& $pyCmd.Source --version 2>&1) -join ' '
    Write-Host "`nPython detected: $pyVer ($($pyCmd.Source))"
} else {
    Write-Host "`nPython not found on PATH (optional — PowerShell COM generator works without Python)."
}

if ($SetupPython) {
    if (-not $pyCmd) {
        throw "Python 3.10+ is required for -SetupPython but 'python' was not found on PATH."
    }
    if (-not (Test-Path -LiteralPath $reqFile)) {
        throw "requirements.txt not found at $reqFile"
    }
    Write-Host "`nSetting up Python virtual environment -> $VenvPath" -ForegroundColor Green
    if (-not (Test-Path -LiteralPath (Join-Path $VenvPath "Scripts\python.exe"))) {
        & $pyCmd.Source -m venv $VenvPath
        if ($LASTEXITCODE -ne 0) { throw "Failed to create virtual environment at $VenvPath" }
    }
    $venvPip = Join-Path $VenvPath "Scripts\pip.exe"
    $venvPy  = Join-Path $VenvPath "Scripts\python.exe"
    & $venvPip install -r $reqFile
    if ($LASTEXITCODE -ne 0) { throw "pip install -r requirements.txt failed" }
    & $venvPy -c "import vsdx, win32com.client; print('  [OK] Verified imports: vsdx', vsdx.__version__, '+ pywin32')"
    if ($LASTEXITCODE -ne 0) { throw "Verification import failed in $VenvPath" }
}

Write-Host "`nSetup complete." -ForegroundColor Cyan
Write-Host "Quick test (non-COM OOXML, ~0.1s):"
Write-Host "  `$env:PYTHONPATH = `"$repoRoot\scripts`""
Write-Host "  python -m cisco_visio.build_ooxml --spec `"$repoRoot\samples\SD-WAN-Overlay.json`" --output `"$repoRoot\output\sdwan.vsdx`" --public-paths"
