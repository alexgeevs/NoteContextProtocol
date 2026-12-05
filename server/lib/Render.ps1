# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Page compositor (WPF). Draws a page model in page points at a chosen DPI.
# Ink comes from ISF via System.Windows.Ink; images use the full-resolution stored binaries.
Add-Type -AssemblyName PresentationCore, WindowsBase, PresentationFramework

$script:BinaryCache = @{}   # "pageId|callbackId|lastModified" -> @{ bytes | error }
$script:InkCache = @{}      # same key -> StrokeCollection (ISF coordinates, DIP)
$script:Typefaces = @{}

function Get-NcpTypeface([string]$Family, [bool]$Bold, [bool]$Italic) {
    $key = "$Family|$Bold|$Italic"
    if (-not $script:Typefaces.ContainsKey($key)) {
        $weight = if ($Bold) { [Windows.FontWeights]::Bold } else { [Windows.FontWeights]::Normal }
        $style = if ($Italic) { [Windows.FontStyles]::Italic } else { [Windows.FontStyles]::Normal }
        $script:Typefaces[$key] = New-Object Windows.Media.Typeface((New-Object Windows.Media.FontFamily("$(($Family -replace '[^\p{L}\p{N} \-]', '').Trim()), Segoe UI")), $style, $weight, [Windows.FontStretches]::Normal)
    }
    return $script:Typefaces[$key]
}

function New-NcpFormattedText([string]$Text, $Font, [double]$MaxWidth, [string]$Html = '') {
    if (-not $Text) { $Text = ' ' }
    $brush = [Windows.Media.Brushes]::Black
    if ($Font.color) { try { $brush = New-Object Windows.Media.SolidColorBrush([Windows.Media.ColorConverter]::ConvertFromString($Font.color)) } catch { } }
    $ft = New-Object Windows.Media.FormattedText($Text, [Globalization.CultureInfo]::InvariantCulture,
        [Windows.FlowDirection]::LeftToRight, (Get-NcpTypeface $Font.font $Font.bold $false), [Math]::Max(1.0, [double]$Font.size), $brush, 1.0)
    $ft.MaxTextWidth = [Math]::Max(1.0, $MaxWidth)
    if ($Html) { Set-NcpRunFormatting $ft $Html }
    return , $ft
}

function Set-NcpRunFormatting($Ft, [string]$Html) {
    # Applies bold/italic/underline/colour from OneNote's <span style=...> runs.
    $pos = 0
    $tokens = [regex]::Matches($Html, "(?is)<span\s+style=['""]([^'""]*)['""][^>]*>(.*?)</span>|<br\s*/?>|<[^>]+>|[^<]+")
    foreach ($m in $tokens) {
        if ($m.Groups[1].Success) {
            $inner = [System.Web.HttpUtility]::HtmlDecode(($m.Groups[2].Value -replace '<[^>]+>', ''))
            $len = $inner.Length; $style = $m.Groups[1].Value
            if ($len -gt 0 -and $pos + $len -le $Ft.Text.Length) {
                if ($style -match '(?i)font-weight:\s*bold') { $Ft.SetFontWeight([Windows.FontWeights]::Bold, $pos, $len) }
                if ($style -match '(?i)font-style:\s*italic') { $Ft.SetFontStyle([Windows.FontStyles]::Italic, $pos, $len) }
                if ($style -match '(?i)text-decoration:\s*underline') { $Ft.SetTextDecorations([Windows.TextDecorations]::Underline, $pos, $len) }
                if ($style -match '(?i)(^|;)\s*color:\s*([^;]+)') { try { $Ft.SetForegroundBrush((New-Object Windows.Media.SolidColorBrush([Windows.Media.ColorConverter]::ConvertFromString($Matches[2].Trim()))), $pos, $len) } catch { } }
                if ($style -match '(?i)font-size:\s*([0-9.]+)pt') { $Ft.SetFontSize([double]$Matches[1], $pos, $len) }
            }
            $pos += $len
        } elseif ($m.Value -match '^(?i)<br') { $pos += 1 }
        elseif ($m.Value -notmatch '^<') { $pos += ([System.Web.HttpUtility]::HtmlDecode($m.Value)).Length }
    }
}

function Measure-NcpText([string]$Text, $Font, [double]$MaxWidth) {
    $ft = New-NcpFormattedText $Text $Font $MaxWidth
    return @{ width = [Math]::Min($MaxWidth, $ft.WidthIncludingTrailingWhitespace); height = $ft.Height }
}

function Get-NcpItemBinary([string]$PageId, $Item) {
    $key = "$PageId|$($Item.callbackId)|$($Item.lastModified)"
    if (-not $script:BinaryCache.ContainsKey($key)) { $script:BinaryCache[$key] = Get-NcpBinary $PageId $Item.callbackId }
    return $script:BinaryCache[$key]
}

function Get-NcpInk([string]$PageId, $Item) {
    $key = "$PageId|$($Item.callbackId)|$($Item.lastModified)"
    if (-not $script:InkCache.ContainsKey($key)) {
        $bin = Get-NcpItemBinary $PageId $Item
        if ($bin.error) { $script:InkCache[$key] = $null }
        else {
            $ms = New-Object IO.MemoryStream(, $bin.bytes)
            $script:InkCache[$key] = New-Object Windows.Ink.StrokeCollection(, $ms)
        }
    }
    return $script:InkCache[$key]
}

function Get-NcpInkTransform($Strokes, $Item) {
    # ISF from OneNote is in absolute page coordinates (DIP). Inline ink words may be local,
    # in which case we move the stroke bounds onto the item's box.
    $k = 72.0 / 96.0
    $b = $Strokes.GetBounds()
    $tg = New-Object Windows.Media.TransformGroup
    $tg.Children.Add((New-Object Windows.Media.ScaleTransform($k, $k)))
    if (-not $b.IsEmpty) {
        $bx = $b.X * $k; $by = $b.Y * $k
        $tolerance = 6 + 0.25 * [Math]::Max($Item.w, $Item.h)
        if ([Math]::Abs($bx - $Item.x) -gt $tolerance -or [Math]::Abs($by - $Item.y) -gt $tolerance) {
            $tg.Children.Add((New-Object Windows.Media.TranslateTransform(($Item.x - $bx), ($Item.y - $by))))
        }
    }
    return , $tg
}

function Get-NcpInkStats([string]$PageId, $Model) {
    # Thinnest stroke width (pt), colours, highlighter rectangles.
    $min = [double]::MaxValue; $colors = @{}; $highlights = @()
    foreach ($it in $Model.items) {
        if ($it.kind -ne 'ink') { continue }
        $sc = Get-NcpInk $PageId $it
        if (-not $sc) { continue }
        foreach ($s in $sc) {
            $da = $s.DrawingAttributes
            $wPt = [Math]::Min($da.Width, $da.Height) * 0.75
            if ($wPt -gt 0 -and -not $da.IsHighlighter) { $min = [Math]::Min($min, $wPt) }
            $c = $da.Color.ToString(); $colors[$c] = 1 + [int]$colors[$c]
            if ($da.IsHighlighter) {
                $b = $s.GetBounds()
                $highlights += [ordered]@{ inkId = $it.id; color = $c; x = [Math]::Round($b.X * 0.75, 1); y = [Math]::Round($b.Y * 0.75, 1); w = [Math]::Round($b.Width * 0.75, 1); h = [Math]::Round($b.Height * 0.75, 1); rectangular = (Test-NcpRectangularStroke $s) }
            }
        }
    }
    if ($min -eq [double]::MaxValue) { $min = $null }
    return @{ minStrokePt = $min; colors = $colors; highlights = $highlights }
}

function Test-NcpRectangularStroke($Stroke) {
    # A highlighter stroke is "approximately a rectangle" when its points stay inside a thin band
    # along one direction (a straight swipe), so its bounding box is a fair description.
    $pts = $Stroke.StylusPoints
    if ($pts.Count -lt 2) { return $true }
    $b = $Stroke.GetBounds(); $pen = [Math]::Max($Stroke.DrawingAttributes.Width, $Stroke.DrawingAttributes.Height)
    $span = [Math]::Max($b.Width, $b.Height); $thin = [Math]::Min($b.Width, $b.Height)
    return ($thin -le 1.6 * $pen) -or ($span -gt 0 -and $thin / $span -lt 0.25)
}

function New-NcpBitmapFromBytes([byte[]]$Bytes) {
    $bi = New-Object Windows.Media.Imaging.BitmapImage
    $bi.BeginInit(); $bi.CacheOption = [Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    $bi.StreamSource = New-Object IO.MemoryStream(, $Bytes); $bi.EndInit(); $bi.Freeze()
    return , $bi
}

function Invoke-NcpRender {
    param(
        [string]$PageId, $Model, $Rect, [double]$Dpi, [string]$OutPath,
        [switch]$InkOnly, [switch]$Grid, [switch]$Boxes, [double]$GridStep = 50
    )
    $s = $Dpi / 72.0
    $W = [int][Math]::Ceiling($Rect.w * $s); $H = [int][Math]::Ceiling($Rect.h * $s)
    if ($W -lt 1 -or $H -lt 1) { throw 'Render area is empty.' }
    if ([double]$W * $H -gt 120e6) { throw "Render too large ($W x $H px). Use a smaller area or lower dpi." }
    $missing = @()
    $dv = New-Object Windows.Media.DrawingVisual
    $dc = $dv.RenderOpen()
    $dc.DrawRectangle([Windows.Media.Brushes]::White, $null, (New-Object Windows.Rect(0, 0, $W, $H)))
    $tg = New-Object Windows.Media.TransformGroup
    $tg.Children.Add((New-Object Windows.Media.TranslateTransform(-$Rect.x, -$Rect.y)))
    $tg.Children.Add((New-Object Windows.Media.ScaleTransform($s, $s)))
    $dc.PushTransform($tg)
    $dc.PushClip((New-Object Windows.Media.RectangleGeometry((New-Object Windows.Rect($Rect.x, $Rect.y, $Rect.w, $Rect.h)))))

    $ordered = @($Model.items | Sort-Object @{ e = { $_.z } }, @{ e = { if ($_.kind -eq 'ink') { 1 } else { 0 } } })
    foreach ($it in $ordered) {
        if ($it.x -gt $Rect.x + $Rect.w -or $it.y -gt $Rect.y + $Rect.h -or $it.x + $it.w -lt $Rect.x -or $it.y + $it.h -lt $Rect.y) {
            if ($it.kind -ne 'ink') { continue }
        }
        if ($InkOnly -and $it.kind -ne 'ink') { continue }
        $box = New-Object Windows.Rect($it.x, $it.y, [Math]::Max(0.01, $it.w), [Math]::Max(0.01, $it.h))
        switch ($it.kind) {
            { $_ -in 'image', 'printout' } {
                $bin = Get-NcpItemBinary $PageId $it
                if ($bin.error) {
                    $missing += $it.id
                    $dc.DrawRectangle((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromRgb(235, 235, 235))), (New-Object Windows.Media.Pen([Windows.Media.Brushes]::Gray, 1)), $box)
                    $ft = New-NcpFormattedText "[image not available locally: $($bin.error.message)]" @{ font = 'Segoe UI'; size = 9; bold = $false } ($it.w - 8)
                    $dc.DrawText($ft, (New-Object Windows.Point(($it.x + 4), ($it.y + 4))))
                } else {
                    try { $dc.DrawImage((New-NcpBitmapFromBytes $bin.bytes), $box) } catch { $missing += $it.id }
                }
            }
            'text' {
                $ft = New-NcpFormattedText $it.text $it.font ([Math]::Max(20, $it.w + 1)) $it.html
                $dc.DrawText($ft, (New-Object Windows.Point($it.x, $it.y)))
                if ($it.listMarker) {
                    $mk = New-NcpFormattedText $it.listMarker $it.font 40
                    $dc.DrawText($mk, (New-Object Windows.Point(($it.x - 16), $it.y)))
                }
            }
            'title' {
                $f = $it.font.Clone(); if (-not $f.size -or $f.size -lt 14) { $f.size = 20 }
                $dc.DrawText((New-NcpFormattedText $it.text $f 900), (New-Object Windows.Point($it.x, $it.y)))
            }
            { $_ -in 'file', 'media' } {
                $pen = New-Object Windows.Media.Pen([Windows.Media.Brushes]::SteelBlue, 0.75)
                $icon = New-Object Windows.Rect(($it.x + 14), ($it.y + 4), 26, 32)
                $dc.DrawRectangle((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromRgb(232, 241, 252))), $pen, $icon)
                $label = New-NcpFormattedText ([string]$it.fileName) @{ font = 'Segoe UI'; size = 8; bold = $false } 120
                $dc.DrawText($label, (New-Object Windows.Point($it.x, ($it.y + 40))))
            }
            'table' {
                if ($it.borders) {
                    $pen = New-Object Windows.Media.Pen([Windows.Media.Brushes]::Gray, 0.5)
                    $dc.DrawRectangle($null, $pen, $box)
                    $cx = $it.x; foreach ($cw in $it.columns) { $cx += $cw; $dc.DrawLine($pen, (New-Object Windows.Point($cx, $it.y)), (New-Object Windows.Point($cx, ($it.y + $it.h)))) }
                }
            }
            'ink' {
                $sc = Get-NcpInk $PageId $it
                if (-not $sc) { $missing += $it.id; continue }
                $dc.PushTransform((Get-NcpInkTransform $sc $it)); $sc.Draw($dc); $dc.Pop()
            }
        }
    }
    if ($Boxes) {
        $n = 0
        foreach ($it in $Model.items) {
            $n++
            if ($it.kind -in 'outline', 'ink', 'title') { continue }
            $pen = New-Object Windows.Media.Pen((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromArgb(170, 230, 120, 0))), (1.2 / $s))
            $pen.DashStyle = [Windows.Media.DashStyles]::Dash
            $dc.DrawRectangle($null, $pen, (New-Object Windows.Rect($it.x, $it.y, [Math]::Max(0.5, $it.w), [Math]::Max(0.5, $it.h))))
            $tag = New-NcpFormattedText "#$n $($it.kind)" @{ font = 'Segoe UI'; size = (9 / $s * 1.0); bold = $true; color = '#E67800' } 400
            $dc.DrawText($tag, (New-Object Windows.Point(($it.x + 1 / $s), ($it.y - 11 / $s))))
        }
    }
    $dc.Pop(); $dc.Pop()

    if ($Grid) { Add-NcpGrid $dc $Rect $s $W $H $GridStep }
    $dc.Close()
    $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap($W, $H, 96, 96, [Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($dv)
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    [void][IO.Directory]::CreateDirectory([IO.Path]::GetDirectoryName($OutPath))
    $fs = [IO.File]::Create($OutPath); try { $enc.Save($fs) } finally { $fs.Close() }
    return [ordered]@{ path = $OutPath; widthPx = $W; heightPx = $H; dpi = [Math]::Round($Dpi, 1); pxPerPt = [Math]::Round($s, 4)
        area = [ordered]@{ x = [Math]::Round($Rect.x, 2); y = [Math]::Round($Rect.y, 2); w = [Math]::Round($Rect.w, 2); h = [Math]::Round($Rect.h, 2) }
        missingItems = $missing }
}

function Add-NcpGrid($Dc, $Rect, [double]$S, [int]$W, [int]$H, [double]$Step) {
    # Light grid in page points, labelled every second line along the top and left edges.
    $minor = New-Object Windows.Media.Pen((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromArgb(70, 0, 120, 215))), 1)
    $major = New-Object Windows.Media.Pen((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromArgb(120, 0, 120, 215))), 1)
    $labelBrush = New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromArgb(230, 0, 90, 180))
    $bg = New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromArgb(200, 255, 255, 255))
    $tf = Get-NcpTypeface 'Segoe UI' $true $false
    $startX = [Math]::Ceiling($Rect.x / $Step) * $Step
    for ($gx = $startX; $gx -le $Rect.x + $Rect.w; $gx += $Step) {
        $px = [Math]::Round(($gx - $Rect.x) * $S) + 0.5
        $isMajor = ([Math]::Round($gx / $Step) % 2) -eq 0
        $Dc.DrawLine($(if ($isMajor) { $major } else { $minor }), (New-Object Windows.Point($px, 0)), (New-Object Windows.Point($px, $H)))
        if ($isMajor) {
            $ft = New-Object Windows.Media.FormattedText(([string][int]$gx), [Globalization.CultureInfo]::InvariantCulture, 'LeftToRight', $tf, 11, $labelBrush, 1.0)
            $Dc.DrawRectangle($bg, $null, (New-Object Windows.Rect(($px + 2), 1, ($ft.Width + 2), $ft.Height)))
            $Dc.DrawText($ft, (New-Object Windows.Point(($px + 3), 1)))
        }
    }
    $startY = [Math]::Ceiling($Rect.y / $Step) * $Step
    for ($gy = $startY; $gy -le $Rect.y + $Rect.h; $gy += $Step) {
        $py = [Math]::Round(($gy - $Rect.y) * $S) + 0.5
        $isMajor = ([Math]::Round($gy / $Step) % 2) -eq 0
        $Dc.DrawLine($(if ($isMajor) { $major } else { $minor }), (New-Object Windows.Point(0, $py)), (New-Object Windows.Point($W, $py)))
        if ($isMajor) {
            $ft = New-Object Windows.Media.FormattedText(([string][int]$gy), [Globalization.CultureInfo]::InvariantCulture, 'LeftToRight', $tf, 11, $labelBrush, 1.0)
            $Dc.DrawRectangle($bg, $null, (New-Object Windows.Rect(1, ($py + 1), ($ft.Width + 2), $ft.Height)))
            $Dc.DrawText($ft, (New-Object Windows.Point(2, ($py + 1))))
        }
    }
}
