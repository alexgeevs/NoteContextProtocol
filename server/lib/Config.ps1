# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Configuration: output location, render settings, and per-notebook/section permissions.

$script:NcpDefaultConfig = @{
    outputDir   = (Join-Path $env:LOCALAPPDATA 'NCP\out')
    backupDir   = (Join-Path $env:LOCALAPPDATA 'NCP\backups')
    logDir      = (Join-Path $env:LOCALAPPDATA 'NCP\logs')
    syncOnFirstUse = $true
    # insert_file / insert_image / insert_pdf only accept files inside these folders.
    # (Not AppData, .ssh and the like, and never network paths.) Add more in the config file.
    importFolders = @('%USERPROFILE%\Downloads', '%USERPROFILE%\Desktop', '%USERPROFILE%\Documents', '%USERPROFILE%\Pictures', '%LOCALAPPDATA%\NCP\inbox')
    maxImportMB = 200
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

function Resolve-NcpConfigPath([string]$Explicit, [string]$RepoRoot) {
    # Where the settings live. New installs keep them in %LOCALAPPDATA%\NCP, outside the code folder,
    # so a coding agent working in the repository cannot edit its own permissions. Installs that
    # already have config\ncp.config.json in the repository keep using it until it is moved.
    if ($Explicit) { return $Explicit }
    if ($env:NCP_CONFIG) { return $env:NCP_CONFIG }
    $user = Join-Path $env:LOCALAPPDATA 'NCP\ncp.config.json'
    if (Test-Path -LiteralPath $user) { return $user }
    $legacy = Join-Path $RepoRoot 'config\ncp.config.json'
    if (Test-Path -LiteralPath $legacy) { return $legacy }
    return $user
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
    if ($Path -and -not (Test-Path -LiteralPath $Path)) {
        # Fail closed: a missing config file hides everything rather than exposing every notebook.
        $cfg.permissions = @(); $cfg.configMissing = $true
    }
    foreach ($r in @($cfg.permissions)) {
        if ($r['read'] -isnot [bool]) { throw "Config error: 'read' must be true or false (scope '$($r['scope'])')." }
    }
    foreach ($key in 'outputDir', 'backupDir', 'logDir') {
        $cfg[$key] = [Environment]::ExpandEnvironmentVariables([string]$cfg[$key])
        [void][IO.Directory]::CreateDirectory($cfg[$key])
    }
    [void][IO.Directory]::CreateDirectory((Join-Path $env:LOCALAPPDATA 'NCP\inbox'))
    $cfg.configPath = $Path
    return $cfg
}

function Update-NcpConfigIfChanged {
    # Re-reads the config file when it has changed (e.g. saved by tools\NcpSettings.ps1), so
    # permission changes apply without restarting the MCP client. A broken file keeps the old config.
    $p = $script:Config.configPath
    if (-not $p) { return }
    $stamp = if (Test-Path -LiteralPath $p) { [string](Get-Item -LiteralPath $p).LastWriteTimeUtc.Ticks } else { 'missing' }
    if ($null -eq $script:ConfigStamp) { $script:ConfigStamp = $stamp; return }   # startup: just loaded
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
    # "*" means every ordinary write. Deleting existing content ('delete') must always be listed
    # explicitly, so it is never granted by accident.
    if ($Operation -eq 'delete') { return $perm.write -contains 'delete' }
    return ($perm.write -contains '*') -or ($perm.write -contains $Operation)
}
