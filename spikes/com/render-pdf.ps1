# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
param([string]$Pdf, [int]$Width = 1200, [string]$OutPrefix)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.Runtime.WindowsRuntime
$null=[Windows.Storage.StorageFile,Windows.Storage,ContentType=WindowsRuntime]
$null=[Windows.Data.Pdf.PdfDocument,Windows.Data.Pdf,ContentType=WindowsRuntime]
$null=[Windows.Data.Pdf.PdfPageRenderOptions,Windows.Data.Pdf,ContentType=WindowsRuntime]
$null=[Windows.Storage.Streams.InMemoryRandomAccessStream,Windows.Storage.Streams,ContentType=WindowsRuntime]
$null=[Windows.Storage.Streams.DataReader,Windows.Storage.Streams,ContentType=WindowsRuntime]
$asTask=[System.WindowsRuntimeSystemExtensions].GetMethods()|?{$_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1'}|select -First 1
$asAction=[System.WindowsRuntimeSystemExtensions].GetMethods()|?{$_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction'}|select -First 1
function W($op,[Type]$t){ if($t){$k=$asTask.MakeGenericMethod($t).Invoke($null,@($op))}else{$k=$asAction.Invoke($null,@($op))}; [void]$k.Wait(30000); if($t){$k.Result} }
$f = W ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Pdf)) ([Windows.Storage.StorageFile])
$doc = W ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument])
for ($i = 0; $i -lt $doc.PageCount; $i++) {
  $pg = $doc.GetPage($i); $st = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
  $o = New-Object Windows.Data.Pdf.PdfPageRenderOptions; $o.DestinationWidth = [uint32]$Width
  W ($pg.RenderToStreamAsync($st, $o)) $null
  $rd = New-Object Windows.Storage.Streams.DataReader($st.GetInputStreamAt(0)); $n = W ($rd.LoadAsync([uint32]$st.Size)) ([uint32])
  $b = New-Object byte[] $n; $rd.ReadBytes($b); [IO.File]::WriteAllBytes("$OutPrefix-$($i+1).png", $b); "$OutPrefix-$($i+1).png"
}
