<#
.SYNOPSIS
    Interactive installer for the Investor Shortlist Claude Code skill.
.DESCRIPTION
    Copies the skill files into ~/.claude/skills/investor-shortlist, installs
    Python dependencies, and walks you through filling in config.yaml.

    Prerequisites:
    - Windows 10/11 (macOS works too — the Outlook scan is auto-disabled)
    - Python 3.9+ on PATH
    - Claude Code installed (https://claude.com/claude-code)

.EXAMPLE
    Right-click install.ps1 -> "Run with PowerShell"
.NOTES
    Uninstall : Remove-Item -Recurse -Force "$env:USERPROFILE\.claude\skills\investor-shortlist"
#>

$ErrorActionPreference = "Stop"
$here = Split-Path -Parent $MyInvocation.MyCommand.Path

Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  Investor Shortlist - Interactive installer" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "Repository: https://github.com/hectelion-sa/claude-investor-shortlist"
Write-Host ""

# ============================================================
# 1) Check Python + dependencies
# ============================================================
Write-Host "[1/5] Checking Python..." -ForegroundColor Yellow
$pyCmd = Get-Command python -ErrorAction SilentlyContinue
if (-not $pyCmd) {
    Write-Host "  ERROR: Python not found on PATH." -ForegroundColor Red
    Write-Host "  Install Python 3.9+ from https://python.org (check 'Add Python to PATH') and retry."
    exit 1
}
$pyVersion = & python --version 2>&1
Write-Host "  Found: $pyVersion ($($pyCmd.Source))" -ForegroundColor Green

Write-Host "[2/5] Installing Python packages (openpyxl, pyyaml, pywin32, requests)..." -ForegroundColor Yellow
& python -m pip install --quiet openpyxl pyyaml requests
if ($LASTEXITCODE -ne 0) {
    Write-Host "  ERROR: pip install failed for core packages." -ForegroundColor Red
    Write-Host "  Run manually: python -m pip install openpyxl pyyaml requests"
    exit 1
}
# pywin32 only on Windows
if ($IsWindows -or $PSVersionTable.Platform -ne "Unix") {
    & python -m pip install --quiet pywin32
}
Write-Host "  All packages OK." -ForegroundColor Green

# ============================================================
# 3) Copy skill files into ~/.claude/skills/investor-shortlist/
# ============================================================
Write-Host "[3/5] Installing skill into Claude Code skills folder..." -ForegroundColor Yellow

$skillsRoot = Join-Path $env:USERPROFILE ".claude\skills"
$skillDest = Join-Path $skillsRoot "investor-shortlist"

if (-not (Test-Path $skillsRoot)) {
    New-Item -ItemType Directory -Path $skillsRoot -Force | Out-Null
    Write-Host "  Created: $skillsRoot" -ForegroundColor Gray
}

if (Test-Path $skillDest) {
    $ans = Read-Host "  Folder $skillDest already exists. Overwrite skill files? (y/N)"
    if ($ans -ne "y" -and $ans -ne "Y") {
        Write-Host "  Aborted by user." -ForegroundColor Yellow
        exit 0
    }
} else {
    New-Item -ItemType Directory -Path $skillDest -Force | Out-Null
}

# Copy skill/SKILL.md and skill/build_shortlist.py
Copy-Item -Path (Join-Path $here "skill\SKILL.md") -Destination $skillDest -Force
Copy-Item -Path (Join-Path $here "skill\build_shortlist.py") -Destination $skillDest -Force
Copy-Item -Path (Join-Path $here "config.example.yaml") -Destination $skillDest -Force

Write-Host "  Copied to: $skillDest" -ForegroundColor Green

# ============================================================
# 4) Interactive config.yaml setup
# ============================================================
Write-Host ""
Write-Host "[4/5] Configuration prompts..." -ForegroundColor Yellow
Write-Host ""

# Q1 — Dropcontact API key
Write-Host "  Dropcontact API key (optional — leave empty to skip email enrichment)"
Write-Host "  Get a key at https://www.dropcontact.com — free trial available."
$dropcontactKey = Read-Host "  API key (or Enter to skip)"

# Q2 — Local databases
Write-Host ""
Write-Host "  Local investor Excel databases to scan (optional)"
Write-Host "  Paste absolute paths separated by commas, or Enter to skip."
Write-Host "  Example: C:\Investors\PE-funds.xlsx, C:\Investors\Family-offices.xlsx"
$dbInput = Read-Host "  Paths"

# Q3 — Output folder
Write-Host ""
Write-Host "  Default save folder for generated shortlists"
$defaultOutput = Join-Path $env:USERPROFILE "Documents\Shortlists"
$outFolder = Read-Host "  Folder (default: $defaultOutput)"
if ([string]::IsNullOrWhiteSpace($outFolder)) { $outFolder = $defaultOutput }

# Q4 — Branding
Write-Host ""
Write-Host "  Branding for cover page + table header"
Write-Host "  Type 'default' for Hectelion SA styling (navy #182E4E + Cardo),"
Write-Host "  or provide your own: firm name, primary hex color (no #), font family."
Write-Host "  Example: Smith Partners, 1A3258, Calibri"
$brandInput = Read-Host "  Branding"

# ============================================================
# 5) Write config.yaml
# ============================================================
Write-Host ""
Write-Host "[5/5] Writing config.yaml..." -ForegroundColor Yellow
$configPath = Join-Path $skillDest "config.yaml"

# Parse local databases
$dbLines = ""
if (-not [string]::IsNullOrWhiteSpace($dbInput)) {
    $paths = $dbInput.Split(",") | ForEach-Object { $_.Trim() } | Where-Object { $_ }
    foreach ($p in $paths) {
        $label = [System.IO.Path]::GetFileNameWithoutExtension($p)
        $escaped = $p -replace '\\', '\\'
        $dbLines += "  - path: `"$escaped`"`n    label: `"$label`"`n"
    }
}
if ([string]::IsNullOrWhiteSpace($dbLines)) { $dbLines = "  # (none configured)`n" }

# Parse branding
$brandFirm = "Hectelion SA"
$brandPrimary = "182E4E"
$brandFont = "Cardo"
if ($brandInput -and $brandInput.ToLower() -ne "default") {
    $parts = $brandInput.Split(",") | ForEach-Object { $_.Trim() }
    if ($parts.Count -ge 1 -and $parts[0]) { $brandFirm = $parts[0] }
    if ($parts.Count -ge 2 -and $parts[1]) { $brandPrimary = ($parts[1] -replace "^#", "") }
    if ($parts.Count -ge 3 -and $parts[2]) { $brandFont = $parts[2] }
}

$outFolderEscaped = $outFolder -replace '\\', '\\'

$yamlBody = @"
# Auto-generated by install.ps1 on $(Get-Date -Format "yyyy-MM-dd HH:mm")
# See config.example.yaml for the full schema and comments.

dropcontact:
  api_key: "$dropcontactKey"
  poll_interval_seconds: 15
  max_poll_attempts: 40

local_databases:
$dbLines
outlook:
  scan_contacts: true
  extra_contact_folders: []

output:
  default_folder: "$outFolderEscaped"
  filename_template: "{client} - Investisseurs - Shortlist - {mandate} - Draft - {date}.xlsx"

brand:
  firm_name: "$brandFirm"
  firm_tagline: "Independent M&A advisory"
  primary_color: "$brandPrimary"
  secondary_color: "0E2841"
  accent_pale: "DCEAF7"
  accent_green: "6FCF9A"
  accent_orange: "FFC000"
  accent_grey: "F2F2F2"
  alert_red: "C00000"
  border_grey: "D9D9D9"
  font_family: "$brandFont"
  logo_path: ""

defaults:
  prepared_by_initials: ""
  default_target_country: "Switzerland"
  default_currency: "CHF"
"@

$yamlBody | Out-File -FilePath $configPath -Encoding utf8
Write-Host "  Saved: $configPath" -ForegroundColor Green

# Smoke test
Write-Host ""
Write-Host "Running smoke test..." -ForegroundColor Yellow
$smokeResult = & python (Join-Path $skillDest "build_shortlist.py") 2>&1
Write-Host $smokeResult
if ($LASTEXITCODE -ne 0) {
    Write-Host "  Smoke test failed — check the error above." -ForegroundColor Red
} else {
    Write-Host "  Smoke test OK." -ForegroundColor Green
}

Write-Host ""
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "  Installation complete!" -ForegroundColor Green
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""
Write-Host "From any Claude Code project, run:"
Write-Host "  /investor-shortlist" -ForegroundColor White
Write-Host ""
Write-Host "Edit config later at:"
Write-Host "  $configPath" -ForegroundColor White
Write-Host ""
Write-Host "Uninstall:"
Write-Host "  Remove-Item -Recurse -Force `"$skillDest`"" -ForegroundColor White
Write-Host ""
