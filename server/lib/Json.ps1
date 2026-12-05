# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# JSON helpers built on .NET Framework's JavaScriptSerializer.
# PowerShell 5.1's ConvertTo-Json/ConvertFrom-Json unwrap single-element arrays and are slow,
# so the server uses dictionaries/arrays end-to-end instead.
Add-Type -AssemblyName System.Web.Extensions

$script:JsonSerializer = New-Object System.Web.Script.Serialization.JavaScriptSerializer
$script:JsonSerializer.MaxJsonLength = [int]::MaxValue
$script:JsonSerializer.RecursionLimit = 256

function ConvertFrom-NcpJson([string]$Text) {
    # Returns Dictionary[string,object] / object[] / primitives.
    return , $script:JsonSerializer.DeserializeObject($Text)
}

function ConvertTo-NcpJson($Value) {
    return $script:JsonSerializer.Serialize((ConvertTo-NcpPlain $Value))
}

function Get-NcpBase($Value) {
    # Strips PowerShell's PSObject wrapper, which JavaScriptSerializer cannot serialise.
    if ($null -eq $Value) { return $null }
    return , $Value.PSObject.BaseObject
}

function ConvertTo-NcpPlain($Value) {
    # Normalises PowerShell objects (hashtables, ordered dictionaries, PSCustomObject, lists)
    # into Dictionary[string,object] / object[] of unwrapped .NET values so the serializer emits clean JSON.
    if ($null -eq $Value) { return $null }
    $Value = Get-NcpBase $Value
    if ($Value -is [string] -or $Value -is [ValueType]) { return , $Value }
    if ($Value -is [System.Collections.IDictionary]) {
        $d = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($k in @($Value.Keys)) { $d[[string]$k] = Get-NcpBase (ConvertTo-NcpPlain $Value[$k]) }
        return , $d
    }
    if ($Value -is [System.Management.Automation.PSCustomObject]) {
        $d = New-Object 'System.Collections.Generic.Dictionary[string,object]'
        foreach ($p in $Value.PSObject.Properties) { $d[$p.Name] = Get-NcpBase (ConvertTo-NcpPlain $p.Value) }
        return , $d
    }
    if ($Value -is [System.Collections.IEnumerable]) {
        $list = New-Object 'System.Collections.Generic.List[object]'
        foreach ($item in $Value) { $list.Add((Get-NcpBase (ConvertTo-NcpPlain $item))) }
        return , $list.ToArray()
    }
    return [string]$Value
}

function Get-NcpArg($Arguments, [string]$Name, $Default = $null) {
    if ($null -ne $Arguments -and $Arguments.ContainsKey($Name) -and $null -ne $Arguments[$Name]) { return $Arguments[$Name] }
    return $Default
}

function Get-NcpBool($Arguments, [string]$Name, [bool]$Default = $false) {
    # Strict: only a JSON true/false counts. Strings such as "false" or "yes" are rejected, so a
    # sloppy or hostile caller cannot turn a safety switch on by accident.
    $v = Get-NcpArg $Arguments $Name $null
    if ($null -eq $v) { return $Default }
    if ($v -is [bool]) { return $v }
    throw "$Name must be true or false (got $($v.GetType().Name))."
}