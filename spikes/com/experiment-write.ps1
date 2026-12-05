# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Experiment: create "NCP Test" section in Alex's Notebook ONLY, write positioned content, publish in several formats.
$ErrorActionPreference = 'Stop'
$root = $PSScriptRoot; $fx = Join-Path $root 'fixtures'; $out = Join-Path $root 'exp1'; New-Item -ItemType Directory -Force $out | Out-Null
$app = New-Object -ComObject OneNote.Application
$xml = ''; $app.GetHierarchy('', 2, [ref]$xml, 2); [xml]$h = $xml
$nb = $h.Notebooks.Notebook | ? { $_.name -eq "Alex's Notebook" }
if (-not $nb) { throw 'Alex notebook missing' }
$secId = ''; $app.OpenHierarchy('NCP Test.one', $nb.ID, [ref]$secId, 3)   # cftSection: creates if missing
"section: $secId"
$pageId = ''; $app.CreateNewPage($secId, [ref]$pageId, 0)
"page: $pageId"

# Render the PDF pages ourselves at 300 dpi for the printout images
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null=[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null=[Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]
$null=[Windows.Data.Pdf.PdfPageRenderOptions,Windows.Data.Pdf,ContentType=WindowsRuntime]
$null=[Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
$null=[Windows.Storage.Streams.DataReader,Windows.Storage.Streams,ContentType=WindowsRuntime]
$asTask=[System.WindowsRuntimeSystemExtensions].GetMethods()|?{$_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'}|select -First 1
$asAction=[System.WindowsRuntimeSystemExtensions].GetMethods()|?{$_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'}|select -First 1
function W($op,[Type]$t){ if($t){$k=$asTask.MakeGenericMethod($t).Invoke($null,@($op))}else{$k=$asAction.Invoke($null,@($op))}; [void]$k.Wait(30000); if($t){$k.Result} }
$pdfPath = Join-Path $fx 'test-doc.pdf'
$f = W ([Windows.Storage.StorageFile]::GetFileFromPathAsync($pdfPath)) ([Windows.Storage.StorageFile])
$doc = W ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
$printB64 = @()
for ($i = 0; $i -lt $doc.PageCount; $i++) {
  $pg = $doc.GetPage($i); $st = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
  $o = New-Object Windows.Data.Pdf.PdfPageRenderOptions; $o.DestinationWidth = [uint32]([Math]::Round($pg.Size.Width / 96 * 300))
  W ($pg.RenderToStreamAsync($st, $o)) $null
  $rd = New-Object Windows.Storage.Streams.DataReader($st.GetInputStreamAt(0)); $n = W ($rd.LoadAsync([uint32]$st.Size)) ([uint32])
  $b = New-Object byte[] $n; $rd.ReadBytes($b); [IO.File]::WriteAllBytes((Join-Path $out "printout-p$($i+1).png"), $b)
  $printB64 += [Convert]::ToBase64String($b); "printout p$($i+1): $($o.DestinationWidth)px wide, $n bytes"
}
$imgB64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes((Join-Path $fx 'test-image.png')))
$ns = 'http://schemas.microsoft.com/office/onenote/2013/onenote'
# A4 at 72pt/inch = 595x842 pt; display printout pages at 595 pt wide
$printXml = ''
for ($i = 0; $i -lt $printB64.Count; $i++) {
  $y = 420 + $i * 850
  $printXml += "<one:Image format=`"png`" isPrintOut=`"true`" originalPageNumber=`"$i`"><one:Position x=`"36`" y=`"$y`" z=`"$(10+$i)`"/><one:Size width=`"595`" height=`"842`" isSetByUser=`"true`"/><one:Data>$($printB64[$i])</one:Data></one:Image>"
}
$page = @"
<one:Page xmlns:one="$ns" ID="$pageId">
  <one:Title><one:OE><one:T><![CDATA[NCP experiment 1]]></one:T></one:OE></one:Title>
  <one:Outline><one:Position x="36" y="90" z="0"/><one:Size width="300" height="30"/><one:OEChildren>
    <one:OE><one:T><![CDATA[Typed text at x=36 y=90. <b>bold</b> and <i>italic</i>]]></one:T></one:OE>
    <one:OE><one:List><one:Bullet bullet="2"/></one:List><one:T><![CDATA[bullet item]]></one:T></one:OE>
  </one:OEChildren></one:Outline>
  <one:Image format="png"><one:Position x="400" y="90" z="1"/><one:Size width="300" height="187.5" isSetByUser="true"/><one:Data>$imgB64</one:Data></one:Image>
  <one:InsertedFile pathSource="$pdfPath" preferredName="test-doc.pdf"><one:Position x="36" y="330" z="2"/></one:InsertedFile>
  <one:InsertedFile pathSource="$(Join-Path $fx 'notes.txt')" preferredName="notes.txt"><one:Position x="200" y="330" z="3"/></one:InsertedFile>
  $printXml
</one:Page>
"@
try { $app.UpdatePageContent($page, [DateTime]::MinValue, 2, $true); 'UpdatePageContent OK (with isPrintOut)' }
catch { "UpdatePageContent failed: $($_.Exception.Message)"; throw }
$c = ''; $app.GetPageContent($pageId, [ref]$c, 0, 2); [IO.File]::WriteAllText((Join-Path $out 'readback.xml'), $c)
foreach ($fmt in @(@{n='pdf';v=3}, @{n='xps';v=4}, @{n='emf';v=6}, @{n='mht';v=2})) {
  $target = Join-Path $out ("page." + $fmt.n)
  if (Test-Path $target) { Remove-Item $target }
  try { $app.Publish($pageId, $target, $fmt.v, ''); "publish $($fmt.n): $((Get-Item $target).Length) bytes" } catch { "publish $($fmt.n) failed: $($_.Exception.Message)" }
}
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
