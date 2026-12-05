# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
$ErrorActionPreference = 'Stop'
$app = New-Object -ComObject OneNote.Application
$xml = ''
$app.GetHierarchy('', 2, [ref]$xml, 2)
[xml]$h = $xml
$h.Notebooks.Notebook | % { "name=$($_.name) path=$($_.path) lastModified=$($_.lastModifiedTime)" }
$h.Notebooks.Notebook.Section | % { "section=$($_.name) path=$($_.path) id=$($_.ID)" }
"Unfiled notes location: " + ($(try { $loc=''; $app.GetSpecialLocation(2,[ref]$loc); $loc } catch { $_.Exception.Message }))
"Windows count: " + $app.Windows.Count
# Is SyncHierarchy available? (only report method presence, do not call)
"Methods: " + (($app | Get-Member -MemberType Method | % Name) -join ', ')
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
