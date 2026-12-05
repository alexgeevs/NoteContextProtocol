# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# READ-ONLY: GetHierarchy + GetPageContent + GetBinaryPageContent only. Never writes to OneNote.
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'stat'; New-Item -ItemType Directory -Force $out | Out-Null
$app = New-Object -ComObject OneNote.Application
$xml = ''; $app.GetHierarchy('', 4, [ref]$xml, 2); [xml]$h = $xml
$ns = New-Object Xml.XmlNamespaceManager($h.NameTable); $ns.AddNamespace('one', $h.DocumentElement.NamespaceURI)
foreach ($nb in $h.SelectNodes('//one:Notebook', $ns)) { "NB: $($nb.name)  path=$($nb.path)" }
$nb = $h.SelectSingleNode("//one:Notebook[contains(@name,'STAT0004')]", $ns)
if (-not $nb) { throw 'STAT0004 not open' }
foreach ($s in $nb.SelectNodes('.//one:Section', $ns)) {
  "  SECTION $($s.name)"
  foreach ($p in $s.SelectNodes('one:Page', $ns)) { "    [$($p.pageLevel)] $($p.name)" }
}
foreach ($pat in @('Plots challenge')) {
  $p = $nb.SelectSingleNode(".//one:Page[contains(@name,'$pat')]", $ns)
  if ($p) { $c=''; $app.GetPageContent($p.ID, [ref]$c, 0, 2); [IO.File]::WriteAllText((Join-Path $out 'plots-challenge.xml'), $c); "saved plots-challenge ($($c.Length))" }
}
$wk7 = $nb.SelectSingleNode(".//one:Section[contains(@name,'7')]", $ns)
if ($wk7) {
  $i=0; foreach ($p in $wk7.SelectNodes('one:Page', $ns)) { $i++; $c=''; $app.GetPageContent($p.ID, [ref]$c, 0, 2); [IO.File]::WriteAllText((Join-Path $out "week7-$i.xml"), $c)
    [xml]$px = $c; $g = $px.SelectNodes('//*') | Group-Object LocalName | Sort-Object Count -Descending | select -First 12 | % { "$($_.Name)=$($_.Count)" }
    "week7-$i '$($p.name)': " + ($g -join ', ') }
}
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
