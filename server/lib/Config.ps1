# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Configuration: output location, render settings, and per-notebook/section permissions.

$script:NcpDefaultConfig = @{
    outputDir   = (Join-Path $env:LOCALAPPDATA 'NCP\out')
    backupDir   = (Join-Path $env:LOCALAPPDATA 'NCP\backups')
    logDir      = (Join-Path $env:LOCALAPPDATA 'NCP\logs')
    syncOnFirstUse = $true
    render      = @{
        maxImageEdge   = 1568   # px; long edge of any image returned to a model
        minStrokePx    = 2.0    # thinnest ink stroke must be at least this wide in tiles
        minDpi         = 150
        maxDpi         = 600
        tileOverlapPt  = 36     # overlap between neighbouring tiles, in page points
        gridStepPt     = 50     # grid line spacing; labels every 2 steps
        marginPt       = 18     # blank margin around page content
    }
    # Rules are matched against "Notebook/Section" with -like wildcards. The LAST matching rule wins.
    # read=false hides the notebook/section entirely. write lists allowed operations (or "*").
    permissions = @(
        @{ scope = '*'; read = $true; write = @() }
    )
}

function Merge-NcpHashtable($Base, $Overlay) {
    $result = @{}
    foreach ($k in $Base.Keys) { $result[$k] = $Base[$k] }
    if ($null -eq $Overlay) { return $result }
    foreach ($k in $Overlay.Keys) {
        if ($result[$k] -is [hashtable] -and $Overlay[$k] -is [System.Collections.IDictionary]) {
            $result[$k] = Merge-NcpHashtable $result[$k] $Overlay[$k]
        } else { $result[$k] = $Overlay[$k] }
    }
    return $result
}

function Import-NcpConfig([string]$Path) {
    $overlay = $null
    if ($Path -and (Test-Path -LiteralPath $Path)) {
        $overlay = ConvertFrom-NcpJson ([IO.File]::ReadAllText($Path))
    }
    $cfg = Merge-NcpHashtable $script:NcpDefaultConfig $overlay
    foreach ($key in 'outputDir', 'backupDir', 'logDir') {
        $cfg[$key] = [Environment]::ExpandEnvironmentVariables([string]$cfg[$key])
        [void][IO.Directory]::CreateDirectory($cfg[$key])
    }
    $cfg.configPath = $Path
    return $cfg
}

function Update-NcpConfigIfChanged {
    # Re-reads the config file when it has changed (e.g. saved by tools\NcpSettings.ps1), so
    # permission changes apply without restarting the MCP client. A broken file keeps the old config.
    $p = $script:Config.configPath
    if (-not $p -or -not (Test-Path -LiteralPath $p)) { return }
    $stamp = (Get-Item -LiteralPath $p).LastWriteTimeUtc
    if ($null -eq $script:ConfigStamp) { $script:ConfigStamp = $stamp; return }
    if ($stamp -eq $script:ConfigStamp) { return }
    $extra = @{}; if (Get-Variable -Name Remote -Scope Script -ValueOnly -ErrorAction SilentlyContinue) { $extra.RemotePolicy = $true }
    try { $script:Config = Import-NcpConfig $p @extra; $script:ConfigStamp = $stamp; if (Get-Command Write-NcpLog -ErrorAction SilentlyContinue) { Write-NcpLog 'config reloaded' } }
    catch { if (Get-Command Write-NcpLog -ErrorAction SilentlyContinue) { Write-NcpLog "config reload failed, keeping previous: $_" } }
}

function Get-NcpPermission($Config, [string]$Notebook, [string]$Section) {
    # Returns @{ read = bool; write = string[] } for the given location. Section may be '' for notebook level.
    $scopePath = if ($Section) { "$Notebook/$Section" } else { $Notebook }
    $perm = @{ read = $false; write = @() }
    foreach ($rule in $Config.permissions) {
        $pattern = [string]$rule['scope']
        $matched = ($scopePath -like $pattern) -or (-not $Section -and ("$Notebook/*" -like $pattern) -and $pattern -ne '*')
        if ($matched) {
            $perm.read = [bool]$rule['read']
            $perm.write = @($rule['write'])
        }
    }
    return $perm
}

function Test-NcpWriteAllowed($Config, [string]$Notebook, [string]$Section, [string]$Operation) {
    $perm = Get-NcpPermission $Config $Notebook $Section
    if (-not $perm.read) { return $false }
    return ($perm.write -contains '*') -or ($perm.write -contains $Operation)
}
