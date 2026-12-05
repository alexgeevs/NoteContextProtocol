# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
$ErrorActionPreference = 'Stop'
$out = Join-Path $PSScriptRoot 'exp1'
$app = New-Object -ComObject OneNote.Application
[xml]$p = [IO.File]::ReadAllText((Join-Path $out 'readback.xml'))
$pageId = $p.Page.ID
foreach ($img in $p.Page.Image) {
  $b64 = ''; $app.GetBinaryPageContent($pageId, $img.CallbackID.callbackID, [ref]$b64)
  $bytes = [Convert]::FromBase64String($b64)
  Add-Type -AssemblyName System.Drawing
  $ms = New-Object IO.MemoryStream(,$bytes); $bm = [Drawing.Image]::FromStream($ms)
  "image printout=$($img.isPrintOut) stored=$($bytes.Length) bytes, $($bm.Width)x$($bm.Height)px, fmt=$($bm.RawFormat.Guid)"
  $bm.Dispose()
}
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
# Render published PDF page 1 at 2x for inspection, and EMF via GDI+
Add-Type -AssemblyName System.Drawing
$emf = New-Object Drawing.Imaging.Metafile (Join-Path $out 'page.emf')
"EMF bounds: $($emf.Width)x$($emf.Height) @ $($emf.HorizontalResolution) dpi; header frame: $($emf.GetMetafileHeader().Bounds)"
$scale = 2
$bmp = New-Object Drawing.Bitmap ([int]($emf.Width*$scale)), ([int]($emf.Height*$scale))
$g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White); $g.DrawImage($emf, 0, 0, $bmp.Width, $bmp.Height); $g.Dispose()
$bmp.Save((Join-Path $out 'emf-render.png')); "emf render: $($bmp.Width)x$($bmp.Height)"; $bmp.Dispose(); $emf.Dispose()
