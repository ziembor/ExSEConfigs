#Requires -Version 5.1
<#
.SYNOPSIS
    Stub: builds a prompt / checklist for a TOM generator from an Exchange export.

.DESCRIPTION
    Does not generate a full Technical Operational Manual.
    Reads meta/manifest.json (+ INDEX.json) and emits:
    - list of sections ready for consumption
    - gaps (error / dry-run)
    - a text prompt for an LLM agent (mapping aligned with TOM-OUTLINE.md)

.PARAMETER ExportRoot
    Path to the export-YYYYMMDD-HHMMSS directory

.PARAMETER OutputPromptPath
    Optional .txt/.md file for the prompt

.EXAMPLE
    .\New-TomPrompt.ps1 -ExportRoot C:\ExchangeExports\export-20260115-120000
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)]
    [string]$ExportRoot,

    [Parameter()]
    [string]$OutputPromptPath
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'

$manifestPath = Join-Path $ExportRoot 'meta\manifest.json'
$indexPath = Join-Path $ExportRoot 'INDEX.json'

if (-not (Test-Path -LiteralPath $manifestPath)) {
    throw "Manifest missing: $manifestPath. Run Export-ExchangeConfig.ps1 first."
}

$manifest = Get-Content -LiteralPath $manifestPath -Raw -Encoding UTF8 | ConvertFrom-Json
$index = $null
if (Test-Path -LiteralPath $indexPath) {
    $index = Get-Content -LiteralPath $indexPath -Raw -Encoding UTF8 | ConvertFrom-Json
}

$ok = @($manifest.Sections | Where-Object { $_.Status -eq 'ok' })
$err = @($manifest.Sections | Where-Object { $_.Status -eq 'error' })
$dry = @($manifest.Sections | Where-Object { $_.Status -eq 'dry-run' })

$prompt = @"
# Task: Generate a TOM draft (Technical Operational Manual) for Microsoft Exchange

## Context
You are working from an Export-ExchangeConfig.ps1 configuration dump.
Directory: $ExportRoot
Collected (UTC): $($manifest.CollectedAtUtc)
DryRun: $($manifest.IsDryRun)

## Rules
- Document language: English.
- Rely ONLY on JSON files for sections with status ok.
- Do not invent missing values; mark gaps.
- Do not reconstruct secrets ([REDACTED]).
- Section structure follows TOM-OUTLINE.md in the repository.

## OK sections (use as sources)
$(($ok | ForEach-Object { "- [$($_.Category)] $($_.Id): $($_.Description)" }) -join "`n")

## Error sections (describe as gaps in the TOM)
$(($err | ForEach-Object { "- [$($_.Category)] $($_.Id): $($_.Error)" }) -join "`n")
$(if ($err.Count -eq 0) { '(none)' })

## Dry-run sections (ignore or mark incomplete)
$(($dry | ForEach-Object { "- $($_.Id)" }) -join "`n")
$(if ($dry.Count -eq 0) { '(none)' })

## Expected output
Markdown TOM with sections 1–13 (metadata, architecture, org, transport, GAL, hybrid, certificates, retention, mailbox, CAS, edge, HA/DR, runbooks).
"@

Write-Host "OK sections: $($ok.Count); Error: $($err.Count); DryRun: $($dry.Count)" -ForegroundColor Cyan
Write-Host ""
Write-Output $prompt

if ($OutputPromptPath) {
    $dir = Split-Path -Parent $OutputPromptPath
    if ($dir -and -not (Test-Path -LiteralPath $dir)) {
        New-Item -ItemType Directory -Path $dir -Force | Out-Null
    }
    $utf8 = New-Object System.Text.UTF8Encoding $false
    [System.IO.File]::WriteAllText($OutputPromptPath, $prompt, $utf8)
    Write-Host "Prompt saved: $OutputPromptPath" -ForegroundColor Green
}
