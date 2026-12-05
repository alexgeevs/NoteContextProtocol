# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# READ-ONLY: compares displayed Size with stored binary pixel dimensions for every image on a page.
param([string]$PageXml)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Drawing
$app = New-Object -ComObject OneNote.Application
[xml]$p = [IO.File]::ReadAllText($PageXml)
$ns = New-Object Xml.XmlNamespaceManager($p.NameTable); $ns.AddNamespace('one', $p.DocumentElement.NamespaceURI)
foreach ($img in $p.SelectNodes('//one:Image', $ns)) {
  $pos = $img.SelectSingleNode('one:Position', $ns); $sz = $img.SelectSingleNode('one:Size', $ns); $cb = $img.SelectSingleNode('one:CallbackID', $ns)
  $b64=''; try { $app.GetBinaryPageContent($p.Page.ID, $cb.callbackID, [ref]$b64) } catch { 'IMG at ({0},{1}) shown {2}x{3} printout={4}: binary unavailable {5}' -f $pos.x,$pos.y,$sz.width,$sz.height,$img.isPrintOut,$_.Exception.HResult; continue }; $bytes=[Convert]::FromBase64String($b64)
  $ms = New-Object IO.MemoryStream(,$bytes); $bm=[Drawing.Image]::FromStream($ms)
  $dispR = [double]$sz.width/[double]$sz.height; $natR = $bm.Width/$bm.Height
  '{0,-5} pg={1,-3} at({2,6:N0},{3,6:N0}) shown {4,6:N1}x{5,6:N1} r={6:N3} | stored {7}x{8}px r={9:N3} {10}KB setByUser={11}' -f $img.isPrintOut, $img.originalPageNumber, [double]$pos.x, [double]$pos.y, [double]$sz.width, [double]$sz.height, $dispR, $bm.Width, $bm.Height, $natR, [int]($bytes.Length/1KB), $sz.isSetByUser
  $bm.Dispose()
}
foreach ($f in $p.SelectNodes('//one:InsertedFile', $ns)) { "FILE $($f.preferredName) at ($($f.Position.x),$($f.Position.y))" }
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null

