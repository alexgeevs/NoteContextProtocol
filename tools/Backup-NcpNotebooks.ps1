# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Full local backup: publishes every open notebook as a OneNote package (.onepkg).
# Run in Windows PowerShell 5.1:  powershell.exe -NoProfile -STA -File tools\Backup-NcpNotebooks.ps1 [-OutDir <folder>]
# Restore: double-click a .onepkg (OneNote opens it as a separate local notebook copy).
param([string]$OutDir = (Join-Path (Split-Path $PSScriptRoot -Parent) ('backups\full-' + (Get-Date -Format 'yyyyMMdd-HHmmss'))))
$ErrorActionPreference = 'Stop'
[void][IO.Directory]::CreateDirectory($OutDir)
$app = New-Object -ComObject OneNote.Application
$x = ''; $app.GetHierarchy('', 2, [ref]$x, 2); [xml]$h = $x
$report = @()
foreach ($nb in $h.Notebooks.Notebook) {
    $safe = ($nb.name -replace '[\\/:*?"<>|'']', '_')
    $target = Join-Path $OutDir "$safe.onepkg"
    $t0 = Get-Date
    try { $app.SyncHierarchy($nb.ID) } catch { }
    try {
        $app.Publish($nb.ID, $target, 1, '')   # 1 = pfOneNotePackage; written asynchronously
        # Wait until the file exists and its size has stopped changing for 3 s (max 10 min).
        $len = -1; $stable = 0; $deadline = (Get-Date).AddMinutes(10)
        while ((Get-Date) -lt $deadline -and $stable -lt 3) {
            Start-Sleep -Seconds 1
            $now = if (Test-Path -LiteralPath $target) { (Get-Item -LiteralPath $target).Length } else { -1 }
            if ($now -gt 0 -and $now -eq $len) { $stable++ } else { $stable = 0 }
            $len = $now
        }
        if ($len -le 0) { throw 'package was not written' }
        # A .onepkg is a CAB archive: list it to check it is complete and readable.
        $listing = & expand.exe -D $target 2>&1 | Out-String
        $sections = ([regex]::Matches($listing, '\.one\b')).Count
        if ($sections -eq 0) { throw "package unreadable: $listing" }
        $report += [pscustomobject]@{ notebook = $nb.name; file = $target; bytes = $len; sectionFiles = $sections; seconds = [int]((Get-Date) - $t0).TotalSeconds; ok = $true }
    } catch {
        $report += [pscustomobject]@{ notebook = $nb.name; file = $target; bytes = 0; seconds = [int]((Get-Date) - $t0).TotalSeconds; ok = $false; error = $_.Exception.Message }
    }
}
$report | ConvertTo-Json | Set-Content -Encoding UTF8 (Join-Path $OutDir 'backup-report.json')
$report | Format-Table -AutoSize | Out-String -Width 200
