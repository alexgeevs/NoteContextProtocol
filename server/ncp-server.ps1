# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# NCP — OneNote MCP server (stdio). Run with Windows PowerShell 5.1:
#   powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File ncp-server.ps1 [-ConfigPath path]
# Protocol: newline-delimited JSON-RPC 2.0 on stdin/stdout. Nothing else may be written to stdout.
param([string]$ConfigPath = $env:NCP_CONFIG)
$ErrorActionPreference = 'Stop'
Set-StrictMode -Off

$here = Split-Path -Parent $MyInvocation.MyCommand.Path
. (Join-Path $here 'lib\Json.ps1')
. (Join-Path $here 'lib\Config.ps1')
. (Join-Path $here 'lib\OneNoteCom.ps1')
. (Join-Path $here 'lib\Render.ps1')
. (Join-Path $here 'lib\PageModel.ps1')
. (Join-Path $here 'lib\Tools.ps1')
. (Join-Path $here 'lib\Write.ps1')
$script:NcpTools = @($script:NcpTools) + @($script:NcpWriteTools)
# MCP tool annotations, so clients can auto-approve reads and flag writes.
foreach ($t in $script:NcpTools) {
    $write = $script:NcpWriteTools -contains $t
    $t.annotations = [ordered]@{
        readOnlyHint = (-not $write) -or $t.name -eq 'list_changes'
        destructiveHint = ($t.name -in 'delete_inserted', 'delete_content')
        idempotentHint = (-not $write)
        openWorldHint = $false
    }
}

if (-not $ConfigPath) { $ConfigPath = Join-Path (Split-Path -Parent $here) 'config\ncp.config.json' }
$script:Config = Import-NcpConfig $ConfigPath
$script:ConfigStamp = $null; Update-NcpConfigIfChanged   # remember the config file's timestamp for live reload
$script:LogPath = Join-Path $script:Config.logDir ('server-{0}.log' -f (Get-Date -Format 'yyyyMMdd'))
$script:ServerVersion = '0.2.0'

function Write-NcpLog([string]$Message) {
    try { [IO.File]::AppendAllText($script:LogPath, ('{0:o} {1}{2}' -f [DateTime]::UtcNow, $Message, [Environment]::NewLine)) } catch { }
}

if ([Threading.Thread]::CurrentThread.GetApartmentState() -ne 'STA') { Write-NcpLog 'WARNING: not running in STA; COM/WPF may fail. Launch with -STA.' }

$utf8 = New-Object Text.UTF8Encoding($false)
$stdin = New-Object IO.StreamReader([Console]::OpenStandardInput(), $utf8)
$stdout = New-Object IO.StreamWriter([Console]::OpenStandardOutput(), $utf8)
$stdout.AutoFlush = $true
$stdout.NewLine = "`n"

function Send-NcpMessage($Message) { $stdout.WriteLine((ConvertTo-NcpJson $Message)) }

function Send-NcpResult($Id, $Result) { Send-NcpMessage ([ordered]@{ jsonrpc = '2.0'; id = $Id; result = $Result }) }

function Send-NcpError($Id, [int]$Code, [string]$Text) { Send-NcpMessage ([ordered]@{ jsonrpc = '2.0'; id = $Id; error = [ordered]@{ code = $Code; message = $Text } }) }

function Invoke-NcpRequest($Request) {
    $method = [string]$Request['method']
    $params = $Request['params']
    switch ($method) {
        'initialize' {
            $requested = if ($params) { [string]$params['protocolVersion'] } else { '' }
            $supported = @('2025-06-18', '2025-03-26', '2024-11-05')
            $version = if ($supported -contains $requested) { $requested } else { $supported[0] }
            return [ordered]@{
                protocolVersion = $version
                capabilities = [ordered]@{ tools = [ordered]@{ listChanged = $false } }
                serverInfo = [ordered]@{ name = 'ncp-onenote'; version = $script:ServerVersion }
                instructions = 'OneNote access through the desktop app, including handwriting. Coordinates are page points (1/72 inch) from the page top-left. Typical flow: list_notebooks -> list_pages -> read_page -> print_page -> render_area for detail. Writing: follow the user''s existing notebook structure and naming; look at the page (print_page) before choosing coordinates; check the before/after images each write returns. Handwriting is never written or moved; covering or deleting it needs the user''s agreement and their confirmation in a window on their PC. delete_inserted removes only unchanged content this server inserted; delete_content works only where the user switched on deleting.'
            }
        }
        'ping' { return @{} }
        'tools/list' { return [ordered]@{ tools = $script:NcpTools } }
        'tools/call' {
            $name = [string]$params['name']; $arguments = $params['arguments']
            $started = [DateTime]::UtcNow
            try {
                $out = Invoke-NcpTool $name $arguments
                $content = @([ordered]@{ type = 'text'; text = [string]$out.text })
                foreach ($img in @($out.images)) { if ($img) { $content += New-NcpImageContent $img } }
                Write-NcpLog ("tool {0} ok in {1:N1}s" -f $name, ([DateTime]::UtcNow - $started).TotalSeconds)
                return [ordered]@{ content = $content; isError = $false }
            } catch {
                Write-NcpLog ("tool {0} failed: {1} {2}" -f $name, $_.Exception.Message, $_.ScriptStackTrace)
                return [ordered]@{ content = @([ordered]@{ type = 'text'; text = "Error: $($_.Exception.Message)" }); isError = $true }
            }
        }
        default { throw [System.MissingMethodException]::new("Method not found: $method") }
    }
}

Write-NcpLog "server start (config: $ConfigPath)"
while ($true) {
    $line = $stdin.ReadLine()
    if ($null -eq $line) { break }
    if (-not $line.Trim()) { continue }
    $request = $null
    try { $request = ConvertFrom-NcpJson $line } catch { Send-NcpError $null -32700 'Parse error'; continue }
    if ($request -isnot [Collections.IDictionary]) { Send-NcpError $null -32600 'Invalid Request'; continue }
    $hasId = $request.ContainsKey('id')
    $id = if ($hasId) { $request['id'] } else { $null }
    if (-not $request.ContainsKey('method')) { continue }   # a response to us; we send no requests
    try {
        $result = Invoke-NcpRequest $request
        if ($hasId) { Send-NcpResult $id $result }
    } catch [System.MissingMethodException] {
        if ($hasId) { Send-NcpError $id -32601 $_.Exception.Message }
    } catch {
        Write-NcpLog "request failed: $($_.Exception.Message)"
        if ($hasId) { Send-NcpError $id -32603 $_.Exception.Message }
    }
}
Write-NcpLog 'server stop'
