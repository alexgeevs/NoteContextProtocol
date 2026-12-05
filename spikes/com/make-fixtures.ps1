# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Builds local test fixtures: a PNG with fine lines, and a 2-page vector PDF with hairlines/small text.
$ErrorActionPreference = 'Stop'
$dir = Join-Path $PSScriptRoot 'fixtures'; New-Item -ItemType Directory -Force $dir | Out-Null
Add-Type -AssemblyName System.Drawing
$bmp = New-Object Drawing.Bitmap 800, 500
$g = [Drawing.Graphics]::FromImage($bmp); $g.Clear([Drawing.Color]::White)
$g.SmoothingMode = 'AntiAlias'
$g.DrawString('NCP test image 800x500', (New-Object Drawing.Font 'Segoe UI', 28), [Drawing.Brushes]::Navy, 20, 20)
for ($i = 0; $i -lt 10; $i++) { $g.DrawLine((New-Object Drawing.Pen ([Drawing.Color]::DarkRed), 1), 20, 100 + $i * 8, 780, 100 + $i * 8) }
$g.DrawString('tiny 7px text: the quick brown fox', (New-Object Drawing.Font 'Segoe UI', 7), [Drawing.Brushes]::Black, 20, 200)
$g.Dispose(); $bmp.Save((Join-Path $dir 'test-image.png'), [Drawing.Imaging.ImageFormat]::Png); $bmp.Dispose()

function New-Pdf([string]$path, [string[]]$pageStreams) {
  $objs = New-Object System.Collections.Generic.List[string]
  $n = $pageStreams.Count
  $kids = (0..($n - 1) | % { "$(3 + 2 * $_) 0 R" }) -join ' '
  $objs.Add('<< /Type /Catalog /Pages 2 0 R >>')
  $objs.Add("<< /Type /Pages /Kids [$kids] /Count $n >>")
  $fontObj = 3 + 2 * $n
  for ($i = 0; $i -lt $n; $i++) {
    $objs.Add("<< /Type /Page /Parent 2 0 R /MediaBox [0 0 595 842] /Resources << /Font << /F1 $fontObj 0 R >> >> /Contents $(4 + 2 * $i) 0 R >>")
    $s = $pageStreams[$i]
    $objs.Add("<< /Length $($s.Length) >>`nstream`n$s`nendstream")
  }
  $objs.Add('<< /Type /Font /Subtype /Type1 /BaseFont /Helvetica >>')
  $sb = New-Object Text.StringBuilder; [void]$sb.Append("%PDF-1.4`n")
  $offsets = @()
  for ($i = 0; $i -lt $objs.Count; $i++) { $offsets += $sb.Length; [void]$sb.Append("$($i + 1) 0 obj`n$($objs[$i])`nendobj`n") }
  $xref = $sb.Length
  [void]$sb.Append("xref`n0 $($objs.Count + 1)`n0000000000 65535 f `n")
  foreach ($o in $offsets) { [void]$sb.Append(('{0:D10} 00000 n ' -f $o) + "`n") }
  [void]$sb.Append("trailer`n<< /Size $($objs.Count + 1) /Root 1 0 R >>`nstartxref`n$xref`n%%EOF`n")
  [IO.File]::WriteAllText($path, $sb.ToString(), [Text.Encoding]::ASCII)
}
$pages = @()
foreach ($p in 1, 2) {
  $lines = "BT /F1 28 Tf 60 760 Td (NCP test PDF page $p) Tj ET`nBT /F1 4 Tf 60 720 Td (4pt text: resolution check abcdefghijklmnopqrstuvwxyz 0123456789) Tj ET`n0.1 w`n"
  for ($i = 0; $i -lt 20; $i++) { $y = 700 - $i * 3; $lines += "60 $y m 535 $y l S`n" }
  $pages += $lines
}
New-Pdf (Join-Path $dir 'test-doc.pdf') $pages
Set-Content (Join-Path $dir 'notes.txt') 'Plain text attachment for NCP testing.' -Encoding ascii
Get-ChildItem $dir | select Name, Length
