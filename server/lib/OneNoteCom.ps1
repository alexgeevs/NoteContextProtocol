# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Thin wrapper over the OneNote desktop COM API (OneNote.Application, xs2013 schema).
# Must run in Windows PowerShell 5.1 (STA). See docs/findings-desktop-com.md for why.

$script:OneNoteApp = $null
$script:OneNoteNs = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
$script:SyncedIds = @{}

$script:OneNoteErrors = @{
    '0x80042000' = 'Malformed XML'; '0x80042001' = 'XML does not match the OneNote schema'
    '0x80042002' = 'Error creating section'; '0x80042003' = 'Error opening section'
    '0x80042004' = 'Section does not exist'; '0x80042005' = 'Page does not exist'
    '0x80042006' = 'File does not exist'; '0x80042007' = 'Error inserting image'
    '0x80042008' = 'Error inserting ink'; '0x80042009' = 'Error inserting HTML'
    '0x8004200A' = 'Error navigating to page'; '0x8004200B' = 'Section is read-only'
    '0x8004200C' = 'Page is read-only'; '0x8004200D' = 'Error inserting outline text'
    '0x8004200E' = 'Page object does not exist'
    '0x8004200F' = 'Binary object not available locally (not downloaded yet; sync pending)'
    '0x80042010' = 'Page changed since it was read (lastModified mismatch)'
    '0x80042014' = 'Object does not exist'
}

function Get-NcpOneNote {
    if ($null -eq $script:OneNoteApp) { $script:OneNoteApp = New-Object -ComObject OneNote.Application }
    return $script:OneNoteApp
}

function Get-NcpComError($ErrorRecord) {
    $e = $ErrorRecord.Exception
    while ($e.InnerException) { $e = $e.InnerException }
    $code = [int64]$e.HResult
    if ($code -lt 0) { $code += 4294967296 }
    $hex = '0x{0:X8}' -f $code
    $text = $script:OneNoteErrors[$hex]
    if (-not $text) { $text = $e.Message }
    return @{ hresult = $hex; message = $text }
}

function Invoke-NcpCom([scriptblock]$Call) {
    # Retries when OneNote is busy (RPC_E_CALL_REJECTED / RPC_E_SERVERCALL_RETRYLATER).
    for ($attempt = 1; ; $attempt++) {
        try { return & $Call }
        catch {
            $err = Get-NcpComError $_
            if ($attempt -lt 6 -and $err.hresult -in '0x80010001', '0x8001010A') { Start-Sleep -Milliseconds (250 * $attempt); continue }
            throw ("OneNote COM error {0}: {1}" -f $err.hresult, $err.message)
        }
    }
}

function Read-NcpXml([string]$Text) {
    $settings = New-Object Xml.XmlReaderSettings
    $settings.DtdProcessing = [Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [Xml.XmlReader]::Create((New-Object IO.StringReader($Text)), $settings)
    try { $doc = New-Object Xml.XmlDocument; $doc.XmlResolver = $null; $doc.Load($reader); return , $doc }
    finally { $reader.Dispose() }
}

function New-NcpNs([Xml.XmlDocument]$Doc) {
    $ns = New-Object Xml.XmlNamespaceManager($Doc.NameTable)
    $ns.AddNamespace('one', $script:OneNoteNs)
    return , $ns
}

function Get-NcpHierarchyXml([string]$StartId = '', [int]$Scope = 4) {
    # Scope: 0 self, 1 children, 2 notebooks, 3 sections, 4 pages
    $app = Get-NcpOneNote; $xml = ''
    Invoke-NcpCom { $app.GetHierarchy($StartId, $Scope, [ref]$xml, 2) } | Out-Null
    return , (Read-NcpXml $xml)
}

function Get-NcpPageXml([string]$PageId) {
    $app = Get-NcpOneNote; $xml = ''
    Invoke-NcpCom { $app.GetPageContent($PageId, [ref]$xml, 0, 2) } | Out-Null
    return , (Read-NcpXml $xml)
}

function Get-NcpBinary([string]$PageId, [string]$CallbackId) {
    # Returns @{ bytes = byte[] } or @{ error = ... } (never throws for a missing binary).
    $app = Get-NcpOneNote; $b64 = ''
    try {
        $app.GetBinaryPageContent($PageId, $CallbackId, [ref]$b64)
        return @{ bytes = [Convert]::FromBase64String($b64) }
    } catch {
        return @{ error = (Get-NcpComError $_) }
    }
}

function Invoke-NcpSync([string]$Id) {
    $app = Get-NcpOneNote
    Invoke-NcpCom { $app.SyncHierarchy($Id) } | Out-Null
    $script:SyncedIds[$Id] = [DateTime]::UtcNow
}

function Find-NcpPagesXml([string]$StartId, [string]$Query) {
    $app = Get-NcpOneNote; $xml = ''
    Invoke-NcpCom { $app.FindPages($StartId, $Query, [ref]$xml, $false, $false, 2) } | Out-Null
    return , (Read-NcpXml $xml)
}

function Get-NcpLocationIndex {
    # Flattens the hierarchy into id -> @{ kind; name; notebook; section; sectionPath; ... }.
    $doc = Get-NcpHierarchyXml '' 4
    $ns = New-NcpNs $doc
    $index = @{}
    foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
        $index[$nb.ID] = @{ kind = 'notebook'; id = $nb.ID; name = $nb.name; notebook = $nb.name; section = ''; node = $nb }
        foreach ($sec in $nb.SelectNodes('.//one:Section', $ns)) {
            # Deleted content (OneNote's recycle bin) is invisible to every tool, so it cannot escape
            # the rules that hid it, nor be deleted for good.
            if ($sec.isInRecycleBin -eq 'true' -or $sec.isDeletedPages -eq 'true' -or $sec.SelectSingleNode('ancestor::one:SectionGroup[@isRecycleBin=''true'' or @name=''OneNote_RecycleBin'']', $ns)) { continue }
            $groups = @(); $p = $sec.ParentNode
            while ($p -and $p.LocalName -eq 'SectionGroup') { $groups = , $p.name + $groups; $p = $p.ParentNode }
            $secPath = (@($groups) + $sec.name) -join '/'
            $index[$sec.ID] = @{ kind = 'section'; id = $sec.ID; name = $sec.name; notebook = $nb.name; section = $secPath; notebookId = $nb.ID; node = $sec }
            $order = 0
            foreach ($pg in $sec.SelectNodes('one:Page', $ns)) {
                if ($pg.isInRecycleBin -eq 'true') { continue }
                $index[$pg.ID] = @{ kind = 'page'; id = $pg.ID; name = $pg.name; notebook = $nb.name; section = $secPath; notebookId = $nb.ID; sectionId = $sec.ID; order = $order; level = [int]$pg.pageLevel; node = $pg }
                $order++
            }
        }
    }
    return $index
}
