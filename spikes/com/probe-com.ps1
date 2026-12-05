# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
param([string]$Out = "$PSScriptRoot\probe")
# READ-ONLY probe of the OneNote desktop COM API. Only GetHierarchy and GetPageContent are called.
$ErrorActionPreference = 'Stop'
New-Item -ItemType Directory -Force $Out | Out-Null
$app = New-Object -ComObject OneNote.Application
$xml = ''
$app.GetHierarchy('', 4, [ref]$xml, 2)   # hsPages, xs2013
[xml]$h = $xml
$ns = New-Object Xml.XmlNamespaceManager($h.NameTable); $ns.AddNamespace('one', $h.DocumentElement.NamespaceURI)
"Notebooks: " + (($h.SelectNodes('//one:Notebook', $ns) | % { $_.name }) -join ' | ')
$nb = $h.SelectSingleNode("//one:Notebook[@name=""Alex's Notebook""]", $ns)
if (-not $nb) { throw "Alex's Notebook not found" }
"Alex's Notebook sections: " + (($nb.SelectNodes('.//one:Section', $ns) | % { $_.name }) -join ' | ')
$sec = $nb.SelectSingleNode(".//one:Section[@name='Quick Notes']", $ns)
if (-not $sec) { throw 'Quick Notes not found' }
$pages = $sec.SelectNodes('one:Page', $ns)
"Quick Notes pages: " + $pages.Count
$i = 0
foreach ($p in $pages) {
  $i++; if ($i -gt 6) { break }
  $c = ''
  $app.GetPageContent($p.ID, [ref]$c, 1, 2)   # piBinaryData, xs2013
  $file = Join-Path $Out ("page{0:D2}.xml" -f $i)
  [IO.File]::WriteAllText($file, $c)
  [xml]$px = $c
  $counts = $px.SelectNodes('//*') | Group-Object LocalName | Sort-Object Count -Descending | % { "$($_.Name)=$($_.Count)" }
  "[$i] '$($p.name)' lvl=$($p.pageLevel) bytes=$($c.Length) :: " + ($counts -join ', ')
}
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
