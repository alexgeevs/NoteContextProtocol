# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Starts the server as a child process and drives it over stdio like an MCP client would.
# Usage: powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Invoke-NcpSmoke.ps1 -Calls calls.json
#   calls.json: [ { "name": "list_notebooks", "arguments": {} }, ... ]
param([string]$Calls, [string]$CallJson, [int]$TimeoutSec = 300)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $MyInvocation.MyCommand.Path)
. (Join-Path $root 'server\lib\Json.ps1')

$psi = New-Object Diagnostics.ProcessStartInfo
$psi.FileName = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
$psi.Arguments = "-NoProfile -ExecutionPolicy Bypass -STA -File `"$root\server\ncp-server.ps1`""
$psi.UseShellExecute = $false; $psi.RedirectStandardInput = $true; $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
$psi.StandardOutputEncoding = New-Object Text.UTF8Encoding($false)
$p = [Diagnostics.Process]::Start($psi)
$errTask = $p.StandardError.ReadToEndAsync()
$utf8 = New-Object Text.UTF8Encoding($false)
$writer = New-Object IO.StreamWriter($p.StandardInput.BaseStream, $utf8); $writer.AutoFlush = $true; $writer.NewLine = "`n"

$script:nextId = 0
function Send-Rpc([string]$Method, $Params) {
    $script:nextId++
    $writer.WriteLine((ConvertTo-NcpJson ([ordered]@{ jsonrpc = '2.0'; id = $script:nextId; method = $Method; params = $Params })))
    $task = $p.StandardOutput.ReadLineAsync()
    if (-not $task.Wait($TimeoutSec * 1000)) { throw "Timeout waiting for $Method" }
    if ($null -eq $task.Result) { throw "Server closed stdout. stderr: $($errTask.Result)" }
    return ConvertFrom-NcpJson $task.Result
}

$init = Send-Rpc 'initialize' @{ protocolVersion = '2025-06-18'; capabilities = @{}; clientInfo = @{ name = 'smoke'; version = '1' } }
"initialize -> $($init.result.serverInfo.name) $($init.result.protocolVersion)"
$writer.WriteLine('{"jsonrpc":"2.0","method":"notifications/initialized"}')
$tools = Send-Rpc 'tools/list' @{}
"tools: " + (($tools.result.tools | ForEach-Object { $_.name }) -join ', ')

$list = if ($CallJson) { ConvertFrom-NcpJson $CallJson } elseif ($Calls) { ConvertFrom-NcpJson ([IO.File]::ReadAllText($Calls)) } else { @() }
foreach ($c in $list) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    $r = Send-Rpc 'tools/call' @{ name = $c.name; arguments = $c.arguments }
    "=== $($c.name) ($([Math]::Round($sw.Elapsed.TotalSeconds,1))s) isError=$($r.result.isError) $($r.error.message)"
    foreach ($part in $r.result.content) {
        if ($part.type -eq 'text') { $part.text }
        else { "[image $($part.mimeType), $([int]($part.data.Length * 3 / 4 / 1024)) KB]" }
    }
}
$writer.Close()
if (-not $p.WaitForExit(15000)) { $p.Kill() }
$stderr = $errTask.Result
if ($stderr) { "--- server stderr ---"; $stderr }
