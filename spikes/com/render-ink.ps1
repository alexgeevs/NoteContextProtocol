# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# READ-ONLY: fetches InkDrawing binaries and renders them with WPF at page coordinates.
param([string]$PageXml, [double]$Dpi = 300, [string]$OutPng)
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName PresentationCore, WindowsBase
$app = New-Object -ComObject OneNote.Application
[xml]$p = [IO.File]::ReadAllText($PageXml)
$ns = New-Object Xml.XmlNamespaceManager($p.NameTable); $ns.AddNamespace('one', $p.DocumentElement.NamespaceURI)
$inks = $p.SelectNodes('//one:InkDrawing', $ns)
$first = $inks[0]; "first InkDrawing attrs: " + (($first.Attributes | % { "$($_.Name)=$($_.Value)" }) -join ' ')
$items = @(); $minX=1e9;$minY=1e9;$maxX=0;$maxY=0
foreach ($ink in $inks) {
  $b64=''; $app.GetBinaryPageContent($p.Page.ID, $ink.CallbackID.callbackID, [ref]$b64); $bytes=[Convert]::FromBase64String($b64)
  if ($items.Count -eq 0) { 'first ink binary: {0} bytes, head={1}' -f $bytes.Length, (($bytes[0..15] | % { $_.ToString('X2') }) -join ' ') }
  $sc = New-Object Windows.Ink.StrokeCollection (,(New-Object IO.MemoryStream(,$bytes)))
  $items += [pscustomobject]@{ x=[double]$ink.Position.x; y=[double]$ink.Position.y; w=[double]$ink.Size.width; h=[double]$ink.Size.height; sc=$sc }
  $minX=[Math]::Min($minX,[double]$ink.Position.x); $minY=[Math]::Min($minY,[double]$ink.Position.y)
  $maxX=[Math]::Max($maxX,[double]$ink.Position.x+[double]$ink.Size.width); $maxY=[Math]::Max($maxY,[double]$ink.Position.y+[double]$ink.Size.height)
}
$s0 = $items[0].sc; $b0 = $s0.GetBounds(); $da = $s0[0].DrawingAttributes
"first ink: XML pos=($($items[0].x),$($items[0].y)) size=$($items[0].w)x$($items[0].h); strokes=$($s0.Count) WPF bounds=$b0; color=$($da.Color) w=$($da.Width) h=$($da.Height) highlighter=$($da.IsHighlighter) tip=$($da.StylusTip)"
# Units: WPF loads ISF into 1/96 in (DIP). Page units are pt (1/72 in). Place each drawing so its stroke bounds fill its XML box.
$scale = $Dpi / 72.0
$W = [int](($maxX - $minX + 20) * $scale); $H = [int](($maxY - $minY + 20) * $scale)
$dv = New-Object Windows.Media.DrawingVisual; $dc = $dv.RenderOpen()
$dc.DrawRectangle([Windows.Media.Brushes]::White, $null, (New-Object Windows.Rect 0,0,$W,$H))
$ratios = @()
foreach ($it in $items) {
  $b = $it.sc.GetBounds(); if ($b.IsEmpty) { continue }
  # ISF stroke bounds include pen width; compare to XML box to learn the unit mapping
  if ($b.Width -gt 5) { $ratios += $it.w / ($b.Width * 72/96) }
  $tg = New-Object Windows.Media.TransformGroup
  $tg.Children.Add((New-Object Windows.Media.TranslateTransform (-$b.X), (-$b.Y)))
  $tg.Children.Add((New-Object Windows.Media.ScaleTransform (72/96*$scale), (72/96*$scale)))
  $tg.Children.Add((New-Object Windows.Media.TranslateTransform (($it.x - $minX + 10)*$scale), (($it.y - $minY + 10)*$scale)))
  $dc.PushTransform($tg); $it.sc.Draw($dc); $dc.Pop()
}
$dc.Close()
$rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap $W, $H, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
$rtb.Render($dv)
$enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
$fs = [IO.File]::Create($OutPng); $enc.Save($fs); $fs.Close()
"rendered $W x $H px -> $OutPng"
"XML-box / WPF-bounds(pt) ratio: min=$(($ratios|measure -Min).Minimum) max=$(($ratios|measure -Max).Maximum) avg=$(($ratios|measure -Average).Average)"
"colors: " + (($items | % { $_.sc } | % { $_ } | % { "$($_.DrawingAttributes.Color)/w$([Math]::Round($_.DrawingAttributes.Width,1))/hl$($_.DrawingAttributes.IsHighlighter)" } | Group-Object | Sort Count -Desc | % { "$($_.Name)x$($_.Count)" }) -join ', ')
[Runtime.InteropServices.Marshal]::ReleaseComObject($app) | Out-Null
