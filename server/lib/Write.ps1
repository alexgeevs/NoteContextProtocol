# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Write side: create sections/pages, insert PDFs (attachment + printout), files, images and text
# at chosen coordinates. Every write: permission check -> overlap/duplicate checks -> page backup
# -> write -> read back and verify -> change log entry -> before/after images of the change area.
# Handwriting is never written or moved. By default only objects this server inserted can be deleted;
# delete_content deletes other content only where the user switched on the separate 'delete'
# permission, and handwriting additionally needs user_approved.

$script:NcpWriteOps = @('create_section', 'create_page', 'insert', 'delete_inserted')

# ---------- registry and log ----------

function Get-NcpRegistryPath { return (Join-Path $script:Config.logDir 'inserted-objects.json') }

function Get-NcpRegistry {
    $p = Get-NcpRegistryPath
    if (Test-Path -LiteralPath $p) {
        $r = ConvertFrom-NcpJson ([IO.File]::ReadAllText($p))
        if ($r) {
            foreach ($k in 'objects', 'pages', 'sections', 'files') { if (-not $r.ContainsKey($k) -or $null -eq $r[$k]) { $r[$k] = @{} } }
            return $r
        }
    }
    return @{ objects = @{}; pages = @{}; sections = @{}; files = @{} }
}

function Save-NcpRegistry($Registry) {
    $p = Get-NcpRegistryPath
    $tmp = "$p.tmp"
    [IO.File]::WriteAllText($tmp, (ConvertTo-NcpJson $Registry))
    [IO.File]::Copy($tmp, $p, $true); [IO.File]::Delete($tmp)
}

function Write-NcpChange($Entry) {
    $Entry['at'] = [DateTime]::UtcNow.ToString('o')
    $p = Join-Path $script:Config.logDir 'changes.jsonl'
    [IO.File]::AppendAllText($p, (ConvertTo-NcpJson $Entry) + [Environment]::NewLine)
}

function Backup-NcpPage([string]$PageId, [string]$Reason) {
    # Full page XML including binaries (images, ink, files) so the page can be inspected or restored.
    $app = Get-NcpOneNote; $xml = ''
    Invoke-NcpCom { $app.GetPageContent($PageId, [ref]$xml, 7, 2) } | Out-Null   # 7 = piAll
    $dir = Join-Path $script:Config.backupDir (Get-Date -Format 'yyyyMMdd')
    [void][IO.Directory]::CreateDirectory($dir)
    $sha = [Security.Cryptography.SHA1]::Create()
    $h = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($PageId)) | Select-Object -First 4 | ForEach-Object { $_.ToString('x2') }) -join '')
    $path = Join-Path $dir ('{0}-{1}-{2}-{3}.xml' -f (Get-Date -Format 'HHmmss-fff'), $Reason, $h, [Guid]::NewGuid().ToString('N').Substring(0, 6))
    [IO.File]::WriteAllText($path, $xml, [Text.Encoding]::UTF8)
    return $path
}

function Get-NcpFileSha256([string]$Path) {
    $s = [Security.Cryptography.SHA256]::Create()
    $fs = [IO.File]::OpenRead($Path)
    try { return (($s.ComputeHash($fs) | ForEach-Object { $_.ToString('x2') }) -join '') } finally { $fs.Close() }
}

# ---------- page object helpers ----------

function Get-NcpTopNode([Xml.XmlDocument]$Doc, [string]$Id) {
    foreach ($c in $Doc.DocumentElement.ChildNodes) { if ($c -is [Xml.XmlElement] -and $c.GetAttribute('objectID') -eq $Id) { return $c } }
    return $null
}

function Test-NcpHasInk([Xml.XmlNode]$Node) {
    return ($Node.LocalName -like 'Ink*') -or ($null -ne $Node.SelectSingleNode('.//*[starts-with(local-name(), ''Ink'')]'))
}

function Get-NcpFingerprint([Xml.XmlNode]$Node) {
    # Content of an object, ignoring where it sits and OneNote's volatile bookkeeping, so a later
    # edit by the user (typing, ink, resizing contents) is detected before delete_inserted.
    $c = $Node.CloneNode($true)
    foreach ($n in @($c.SelectNodes('.//*[local-name()=''Position'' or local-name()=''Size'' or local-name()=''CallbackID'']'))) { [void]$n.ParentNode.RemoveChild($n) }
    foreach ($n in @($c.SelectNodes('descendant-or-self::*'))) { foreach ($a in 'lastModifiedTime', 'creationTime', 'lastModifiedBy', 'author', 'authorInitials', 'lastModifiedByInitials', 'selected', 'pathCache') { [void]$n.RemoveAttribute($a) } }
    $sha = [Security.Cryptography.SHA256]::Create()
    return (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($c.OuterXml)) | ForEach-Object { $_.ToString('x2') }) -join '')
}

# ---------- user consent ----------

function Confirm-NcpUser([string]$Action, [string]$Where, [string]$Details) {
    # Asks the person at this PC in a desktop window, which the model cannot answer for them.
    # The model's own user_approved flag is necessary but never sufficient. No answer within
    # 2 minutes, or no desktop, means no.
    if ($script:NcpConsentOverride) { return (& $script:NcpConsentOverride $Action $Where $Details) }   # tests only
    try {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $w = New-Object Windows.Window
        $w.Title = 'NCP: an AI wants to change your handwriting'; $w.Width = 520; $w.SizeToContent = 'Height'
        $w.WindowStartupLocation = 'CenterScreen'; $w.Topmost = $true; $w.ResizeMode = 'NoResize'
        $w.FontFamily = 'Segoe UI'; $w.FontSize = 13
        $sp = New-Object Windows.Controls.StackPanel; $sp.Margin = '18'
        $h = New-Object Windows.Controls.TextBlock; $h.Text = $Action; $h.FontSize = 16; $h.FontWeight = 'SemiBold'; $h.Foreground = '#B3261E'; $h.TextWrapping = 'Wrap'
        $b = New-Object Windows.Controls.TextBlock; $b.TextWrapping = 'Wrap'; $b.Margin = '0,8,0,0'
        $b.Text = "Where: $Where`n$Details`n`nOnly allow this if you asked the AI to do it. A backup is taken first. This window closes as 'Deny' after 2 minutes."
        $row = New-Object Windows.Controls.StackPanel; $row.Orientation = 'Horizontal'; $row.HorizontalAlignment = 'Right'; $row.Margin = '0,14,0,0'
        $allow = New-Object Windows.Controls.Button; $allow.Content = 'Allow once'; $allow.Padding = '14,5'; $allow.Margin = '0,0,8,0'
        $deny = New-Object Windows.Controls.Button; $deny.Content = 'Deny'; $deny.Padding = '14,5'; $deny.IsDefault = $true; $deny.IsCancel = $true
        $allow.add_Click({ $w.DialogResult = $true }.GetNewClosure())
        [void]$row.Children.Add($allow); [void]$row.Children.Add($deny)
        [void]$sp.Children.Add($h); [void]$sp.Children.Add($b); [void]$sp.Children.Add($row); $w.Content = $sp
        $timer = New-Object Windows.Threading.DispatcherTimer; $timer.Interval = [TimeSpan]::FromMinutes(2)
        $timer.add_Tick({ $timer.Stop(); $w.Close() }.GetNewClosure()); $timer.Start()
        $ok = [bool]$w.ShowDialog(); $timer.Stop()
    } catch { Write-NcpLog "consent window failed: $_"; $ok = $false }
    Write-NcpChange ([ordered]@{ op = 'consent'; action = $Action; where = $Where; allowed = $ok })
    return $ok
}

function Assert-NcpHandwritingConsent($Arguments, [string]$Action, [string]$Where, [string]$Details) {
    if (-not (Get-NcpBool $Arguments 'user_approved' $false)) {
        throw "$Action affects handwriting. Ask the user first; if they agree, retry with user_approved: true, and they will then be asked to confirm in a window on their PC."
    }
    if (-not (Confirm-NcpUser $Action $Where $Details)) { throw 'The user did not confirm this in the NCP window on their PC (denied or no answer within 2 minutes). Nothing was changed.' }
}

# ---------- location / permission helpers ----------

function Get-NcpWritablePage([string]$PageId, [string]$Operation = 'insert') {
    $loc = Get-NcpAccessiblePage $PageId
    if (-not (Test-NcpWriteAllowed $script:Config $loc.notebook $loc.section $Operation)) {
        throw "Writing ($Operation) is not allowed in '$($loc.notebook)/$($loc.section)' by the configuration. Ask the user to allow it in the NCP settings window (tools\NcpSettings.ps1)."
    }
    if ($loc.node.ParentNode -and $loc.node.ParentNode.GetAttribute('readOnly') -eq 'true') { throw 'This section is read-only in OneNote.' }
    return $loc
}

function Get-NcpTopIds([Xml.XmlDocument]$Doc) {
    $ids = @{}
    foreach ($n in $Doc.DocumentElement.ChildNodes) {
        if ($n.NodeType -eq 'Element' -and $n.GetAttribute('objectID')) { $ids[$n.GetAttribute('objectID')] = $n.LocalName }
    }
    return $ids
}

function Get-NcpFreeY($Model) {
    # First y below all existing content (title excluded), for placing new content without overlap.
    $maxY = 0.0
    foreach ($it in $Model.items) { if ($it.kind -notin 'title', 'outline') { $maxY = [Math]::Max($maxY, $it.y + $it.h) } }
    if ($maxY -lt 80) { return 90.0 }
    return [Math]::Ceiling($maxY + 24)
}

function Resolve-NcpPlacement($Arguments, $Model) {
    $x = Get-NcpArg $Arguments 'x' $null; $y = Get-NcpArg $Arguments 'y' $null
    $x = if ($null -eq $x) { 36.0 } else { [double]$x }
    $y = if ($null -eq $y) { Get-NcpFreeY $Model } else { [double]$y }
    if ($x -lt 0 -or $y -lt 0 -or $x -gt 20000 -or $y -gt 200000) { throw 'x must be 0-20000 and y 0-200000 (page points from the top-left).' }
    return @{ x = $x; y = $y }
}

function Test-NcpPlacement($Model, $Rect, $Arguments) {
    # Refuses overlaps unless explicitly allowed. Ink (handwriting) overlap needs the user's approval.
    $hits = @(Get-NcpOverlaps $Model.items $Rect)
    $ink = @($hits | Where-Object { $_.kind -eq 'ink' })
    $other = @($hits | Where-Object { $_.kind -ne 'ink' })
    $free = Get-NcpFreeY $Model
    if ($ink.Count -and -not (Get-NcpBool $Arguments 'user_approved' $false)) {
        throw ("The target area ({0:N0},{1:N0} {2:N0}x{3:N0} pt) overlaps {4} handwriting drawing(s). Handwriting must not be covered without the user's explicit permission: ask the user, then retry with user_approved=true (they will be asked to confirm on their PC), or choose a free area (free space starts at y={5})." -f $Rect.x, $Rect.y, $Rect.w, $Rect.h, $ink.Count, $free)
    }
    if ($ink.Count -and -not (Get-NcpBool $Arguments 'dry_run' $false)) {
        Assert-NcpHandwritingConsent $Arguments 'Cover handwriting with new content' "page '$($Model.title)'" ("Area: x {0:N0}, y {1:N0}, {2:N0} x {3:N0} pt, over {4} handwriting drawing(s)." -f $Rect.x, $Rect.y, $Rect.w, $Rect.h, $ink.Count)
        $script:NcpInkConsent = $true
    }
    if ($other.Count -and -not (Get-NcpBool $Arguments 'allow_overlap' $false)) {
        $list = ($other | Select-Object -First 6 | ForEach-Object { "$($_.kind) at $([int]$_.x),$([int]$_.y) $([int]$_.w)x$([int]$_.h)" }) -join '; '
        throw ("The target area overlaps existing content: {0}. Choose another position (free space starts at y={1}) or pass allow_overlap=true if the overlap is intended." -f $list, $free)
    }
    $warnings = @()
    if ($other.Count) { $warnings += "Overlaps $($other.Count) existing item(s) (allowed by allow_overlap)." }
    if ($ink.Count) { $warnings += "Overlaps $($ink.Count) handwriting drawing(s) (user approved)." }
    return $warnings
}

function Get-NcpSheetLayout($View) {
    # Splits a tall change area into roughly page-shaped segments laid out in a grid, so the
    # WHOLE change fits one image (e.g. an 8-page printout becomes 4 x 2 columns).
    $maxEdge = [double]$script:Config.render.maxImageEdge
    $segH = [Math]::Max(300.0, [Math]::Min($View.h, $View.w * 1.45))
    $n = [int][Math]::Max(1, [Math]::Ceiling($View.h / $segH - 0.001))
    $cols = [int][Math]::Min($n, [Math]::Max(1, [Math]::Ceiling([Math]::Sqrt($n * $segH / $View.w))))
    $rows = [int][Math]::Ceiling($n / $cols)
    $gap = 16.0
    $dpi = [Math]::Min(150.0, $maxEdge * 72.0 / [Math]::Max($cols * $View.w + ($cols - 1) * $gap, $rows * $segH + ($rows - 1) * $gap))
    return @{ segH = $segH; n = $n; cols = $cols; rows = $rows; gap = $gap; dpi = $dpi }
}

function New-NcpChangeSheet([string]$PageId, $Model, $View, $Layout, [string]$OutPath, [switch]$Boxes) {
    $L = $Layout; $s = $L.dpi / 72.0
    $segDir = Join-Path ([IO.Path]::GetDirectoryName($OutPath)) 'segments'
    $name = [IO.Path]::GetFileNameWithoutExtension($OutPath)
    $parts = @(); $missing = @()
    for ($i = 0; $i -lt $L.n; $i++) {
        $r = @{ x = $View.x; y = $View.y + $i * $L.segH; w = $View.w; h = [Math]::Min($L.segH, $View.y + $View.h - ($View.y + $i * $L.segH)) }
        $res = Invoke-NcpRender -PageId $PageId -Model $Model -Rect $r -Dpi $L.dpi -OutPath (Join-Path $segDir ('{0}-{1:D2}.png' -f $name, ($i + 1))) -Grid -Boxes:$Boxes -GridStep $script:Config.render.gridStepPt
        $parts += $res; $missing += @($res.missingItems)
    }
    if ($L.n -eq 1) { Copy-Item -LiteralPath $parts[0].path -Destination $OutPath -Force; $parts[0].path = $OutPath; $parts[0].segments = 1; return $parts[0] }
    $cellW = [int][Math]::Ceiling($View.w * $s); $cellH = [int][Math]::Ceiling($L.segH * $s); $g = [int][Math]::Ceiling($L.gap * $s)
    $W = $L.cols * $cellW + ($L.cols - 1) * $g; $H = $L.rows * $cellH + ($L.rows - 1) * $g
    $dv = New-Object Windows.Media.DrawingVisual; $dc = $dv.RenderOpen()
    $dc.DrawRectangle((New-Object Windows.Media.SolidColorBrush([Windows.Media.Color]::FromRgb(90, 90, 90))), $null, (New-Object Windows.Rect(0, 0, $W, $H)))
    for ($i = 0; $i -lt $parts.Count; $i++) {
        $c = $i % $L.cols; $rw = [Math]::Floor($i / $L.cols)
        $bmp = New-NcpBitmapFromBytes ([IO.File]::ReadAllBytes($parts[$i].path))
        $dc.DrawImage($bmp, (New-Object Windows.Rect(($c * ($cellW + $g)), ($rw * ($cellH + $g)), $parts[$i].widthPx, $parts[$i].heightPx)))
    }
    $dc.Close()
    $rtb = New-Object Windows.Media.Imaging.RenderTargetBitmap($W, $H, 96, 96, [Windows.Media.PixelFormats]::Pbgra32); $rtb.Render($dv)
    $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($rtb))
    $fs = [IO.File]::Create($OutPath); try { $enc.Save($fs) } finally { $fs.Close() }
    return [ordered]@{ path = $OutPath; widthPx = $W; heightPx = $H; dpi = [Math]::Round($L.dpi, 1); segments = $L.n
        layout = "$($L.cols) columns x $($L.rows) rows, read left to right then down; each column continues the previous one (y increases)"
        area = [ordered]@{ x = [Math]::Round($View.x, 2); y = [Math]::Round($View.y, 2); w = [Math]::Round($View.w, 2); h = [Math]::Round($View.h, 2) }
        missingItems = @($missing | Select-Object -Unique) }
}

function Invoke-NcpBeforeAfter([string]$PageId, $Loc, $ModelBefore, $ModelAfter, $Rect, [string]$Purpose) {
    # The view covers the WHOLE change plus some context above it (what it was placed next to).
    $dir = Get-NcpOutFolder $Loc $Purpose
    $m = 24.0; $above = 120.0
    $x1 = [Math]::Max(0, $Rect.x - $m); $y1 = [Math]::Max(0, $Rect.y - $above)
    $view = @{ x = $x1; y = $y1; w = [Math]::Max(200, $Rect.w + ($Rect.x - $x1) + $m); h = ($Rect.y + $Rect.h + $m) - $y1 }
    $layout = Get-NcpSheetLayout $view
    $script:BinaryCache = @{}; $script:InkCache = @{}
    $before = New-NcpChangeSheet $PageId $ModelBefore $view $layout (Join-Path $dir 'before.png')
    $after = New-NcpChangeSheet $PageId $ModelAfter $view $layout (Join-Path $dir 'after.png') -Boxes
    return @{ folder = $dir; before = $before; after = $after }
}

function Update-NcpPage([string]$PageId, [string]$InnerXml) {
    $app = Get-NcpOneNote
    $xml = "<one:Page xmlns:one=`"$script:OneNoteNs`" ID=`"$PageId`">$InnerXml</one:Page>"
    Invoke-NcpCom { $app.UpdatePageContent($xml, [DateTime]::MinValue, 2, $true) } | Out-Null
}

function ConvertTo-NcpXmlAttr([string]$s) { return [Security.SecurityElement]::Escape($s) }

function ConvertTo-NcpHtmlText([string]$s) { return $s.Replace('&', '&amp;').Replace('<', '&lt;').Replace('>', '&gt;').Replace(']]>', ']]&gt;') }

function Get-NcpNextZ($Model) {
    $z = 0; foreach ($it in $Model.items) { if ($it.z -gt $z) { $z = [int]$it.z } }
    return $z + 1
}

# ---------- PDF rendering (Windows.Data.Pdf, built into Windows) ----------

$script:PdfReady = $false
function Initialize-NcpPdf {
    if ($script:PdfReady) { return }
    Add-Type -AssemblyName System.Runtime.WindowsRuntime
    $null = [Windows.Storage.StorageFile, Windows.Storage, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfDocument, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Data.Pdf.PdfPageRenderOptions, Windows.Data.Pdf, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.InMemoryRandomAccessStream, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $null = [Windows.Storage.Streams.DataReader, Windows.Storage.Streams, ContentType = WindowsRuntime]
    $m = [System.WindowsRuntimeSystemExtensions].GetMethods()
    $script:AsTaskOp = $m | Where-Object { $_.Name -eq 'AsTask' -and $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncOperation`1' } | Select-Object -First 1
    $script:AsTaskAction = $m | Where-Object { $_.Name -eq 'AsTask' -and -not $_.IsGenericMethod -and $_.GetParameters().Count -eq 1 -and $_.GetParameters()[0].ParameterType.Name -eq 'IAsyncAction' } | Select-Object -First 1
    $script:PdfReady = $true
}

function Wait-NcpWinRt($Op, [Type]$ResultType) {
    if ($ResultType) { $t = $script:AsTaskOp.MakeGenericMethod($ResultType).Invoke($null, @($Op)) } else { $t = $script:AsTaskAction.Invoke($null, @($Op)) }
    try { if (-not $t.Wait(120000)) { throw 'PDF operation timed out.' } }
    catch { $e = $_.Exception; while ($e.InnerException) { $e = $e.InnerException }; throw "PDF error: $($e.Message)" }
    if ($ResultType) { return $t.Result }
}

function Open-NcpPdf([string]$Path) {
    Initialize-NcpPdf
    $f = Wait-NcpWinRt ([Windows.Storage.StorageFile]::GetFileFromPathAsync($Path)) ([Windows.Storage.StorageFile])
    return (Wait-NcpWinRt ([Windows.Data.Pdf.PdfDocument]::LoadFromFileAsync($f)) ([Windows.Data.Pdf.PdfDocument]))
}

function Get-NcpPdfPagePng($Doc, [int]$Index, [double]$Dpi) {
    # Renders one page at exactly $Dpi. Returns @{ bytes; widthPx; heightPx; widthPt; heightPt }.
    # DestinationWidth is in DIPs and is multiplied by the display scale (e.g. 150%), so the
    # real pixel size is measured from the PNG and the scale corrected for.
    $pg = $Doc.GetPage([uint32]$Index)
    $wPt = $pg.Size.Width * 0.75; $hPt = $pg.Size.Height * 0.75   # Size is in DIPs (1/96 inch)
    $wantW = [Math]::Round($wPt / 72.0 * $Dpi); $wantH = [Math]::Round($hPt / 72.0 * $Dpi)
    if ($null -eq $script:PdfScale) { $script:PdfScale = 1.0 }
    for ($attempt = 0; $attempt -lt 3; $attempt++) {
        $o = New-Object Windows.Data.Pdf.PdfPageRenderOptions
        $o.DestinationWidth = [uint32][Math]::Max(1, [Math]::Round($wantW / $script:PdfScale))
        $o.DestinationHeight = [uint32][Math]::Max(1, [Math]::Round($wantH / $script:PdfScale))
        $st = New-Object Windows.Storage.Streams.InMemoryRandomAccessStream
        Wait-NcpWinRt ($pg.RenderToStreamAsync($st, $o)) $null
        $rd = New-Object Windows.Storage.Streams.DataReader($st.GetInputStreamAt(0))
        $n = Wait-NcpWinRt ($rd.LoadAsync([uint32]$st.Size)) ([uint32])
        $b = New-Object byte[] $n; $rd.ReadBytes($b)
        $rd.Dispose(); $st.Dispose()
        $realW = ([int]$b[16] -shl 24) -bor ([int]$b[17] -shl 16) -bor ([int]$b[18] -shl 8) -bor [int]$b[19]   # PNG IHDR
        $realH = ([int]$b[20] -shl 24) -bor ([int]$b[21] -shl 16) -bor ([int]$b[22] -shl 8) -bor [int]$b[23]
        if ([Math]::Abs($realW - $wantW) -le 2) { break }
        $script:PdfScale = $realW / [double]$o.DestinationWidth   # output pixels per requested unit
    }
    $pg.Dispose()
    return @{ bytes = $b; widthPx = $realW; heightPx = $realH; widthPt = $wPt; heightPt = $hPt }
}

function ConvertTo-NcpJpeg([byte[]]$Png, [int]$Quality = 92) {
    $bmp = New-NcpBitmapFromBytes $Png
    $enc = New-Object Windows.Media.Imaging.JpegBitmapEncoder; $enc.QualityLevel = $Quality
    $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $ms = New-Object IO.MemoryStream; $enc.Save($ms); return , $ms.ToArray()
}

function ConvertFrom-NcpPageRange([string]$Spec, [int]$Count) {
    if (-not $Spec -or $Spec.Trim() -eq '' -or $Spec.Trim() -eq 'all') { return @(0..($Count - 1)) }
    $pages = New-Object System.Collections.Generic.List[int]
    foreach ($part in $Spec -split ',') {
        $p = $part.Trim(); if (-not $p) { continue }
        if ($p -match '^(\d+)\s*-\s*(\d+)$') { $a = [int]$Matches[1]; $b = [int]$Matches[2] }
        elseif ($p -match '^\d+$') { $a = [int]$p; $b = $a }
        else { throw "Bad page range '$p'. Use e.g. '1-3,5'." }
        if ($a -lt 1 -or $b -gt $Count -or $a -gt $b) { throw "Page range '$p' is outside 1-$Count." }
        for ($i = $a; $i -le $b; $i++) { if (-not $pages.Contains($i - 1)) { $pages.Add($i - 1) } }
    }
    return $pages.ToArray()
}

# ---------- verification ----------

function Test-NcpInsertedImages([string]$PageId, $ModelAfter, $NewIds, [double]$ExpectDpi) {
    $checks = @()
    foreach ($it in $ModelAfter.items) {
        if ($it.kind -notin 'image', 'printout' -or -not $NewIds.ContainsKey($it.id)) { continue }
        $bin = Get-NcpBinary $PageId $it.callbackId
        if ($bin.error) { $checks += [ordered]@{ id = $it.id; ok = $false; problem = $bin.error.message }; continue }
        $bmp = New-NcpBitmapFromBytes $bin.bytes
        $boxAspect = $it.w / [Math]::Max(0.01, $it.h); $pxAspect = $bmp.PixelWidth / [double][Math]::Max(1, $bmp.PixelHeight)
        $dpi = $bmp.PixelWidth / [Math]::Max(0.01, $it.w) * 72
        $aspectOk = [Math]::Abs($boxAspect / $pxAspect - 1) -lt 0.01
        $dpiOk = ($ExpectDpi -le 0) -or ($dpi -ge $ExpectDpi * 0.97)
        $checks += [ordered]@{ id = $it.id; kind = $it.kind; page = $it.printoutPage; pixels = "$($bmp.PixelWidth)x$($bmp.PixelHeight)"; box = "$($it.w)x$($it.h) pt"; effectiveDpi = [Math]::Round($dpi); aspectOk = $aspectOk; dpiOk = $dpiOk; ok = ($aspectOk -and $dpiOk) }
    }
    return , $checks
}

# ---------- common insert pipeline ----------

function Invoke-NcpInsert([string]$PageId, $Arguments, [string]$Kind, [scriptblock]$Build) {
    # $Build receives ($Model, $Placement, $Z) and returns @{ rect; chunks = string[] (XML fragments, one UpdatePageContent each); details; expectDpi; sources }
    $loc = Get-NcpWritablePage $PageId 'insert'
    $script:NcpInkConsent = $false
    $docBefore = Get-NcpPageXml $PageId
    $modelBefore = Get-NcpPageModel $docBefore
    $place = Resolve-NcpPlacement $Arguments $modelBefore
    $plan = & $Build $modelBefore $place (Get-NcpNextZ $modelBefore)
    $warnings = @(Test-NcpPlacement $modelBefore $plan.rect $Arguments)
    if ((Get-NcpBool $Arguments 'dry_run' $false)) {
        return @{ text = (ConvertTo-NcpJson ([ordered]@{ dryRun = $true; page = $modelBefore.title; wouldOccupy = $plan.rect; details = $plan.details; warnings = $warnings })) }
    }
    $backup = Backup-NcpPage $PageId "before-$Kind"
    $idsBefore = Get-NcpTopIds $docBefore
    foreach ($chunk in $plan.chunks) { Update-NcpPage $PageId $chunk }
    $docAfter = Get-NcpPageXml $PageId
    $modelAfter = Get-NcpPageModel $docAfter
    $idsAfter = Get-NcpTopIds $docAfter
    $new = @{}; foreach ($k in $idsAfter.Keys) { if (-not $idsBefore.ContainsKey($k)) { $new[$k] = $idsAfter[$k] } }
    # What actually landed may be bigger than planned (e.g. HTML font sizes). If it covers
    # handwriting without the user's confirmation, take it out again.
    $inkBefore = @($modelBefore.items | Where-Object { $_.kind -eq 'ink' })
    if ($inkBefore.Count -and -not $script:NcpInkConsent) {
        foreach ($it in @($modelAfter.items | Where-Object { $new.ContainsKey($_.id) })) {
            if (@(Get-NcpOverlaps $inkBefore @{ x = $it.x; y = $it.y; w = $it.w; h = $it.h }).Count) {
                foreach ($k in $new.Keys) { try { Invoke-NcpCom { (Get-NcpOneNote).DeletePageContent($PageId, $k, [DateTime]::MinValue, $true) } | Out-Null } catch { } }
                Write-NcpChange ([ordered]@{ op = "insert_$Kind"; pageId = $PageId; notebook = $loc.notebook; section = $loc.section; page = $modelBefore.title; reverted = 'covered handwriting'; backup = $backup })
                throw 'The inserted content turned out larger than planned and covered handwriting, so it was removed again. Use a smaller size or a free area.'
            }
        }
    }
    $checks = Test-NcpInsertedImages $PageId $modelAfter $new $plan.expectDpi
    # Registry: only these objects may later be deleted by delete_inserted.
    $reg = Get-NcpRegistry
    foreach ($k in $new.Keys) {
        $node = Get-NcpTopNode $docAfter $k
        if (-not $node -or (Test-NcpHasInk $node)) { continue }
        $reg.objects[$k] = [ordered]@{ pageId = $PageId; element = $new[$k]; kind = $Kind; fingerprint = (Get-NcpFingerprint $node); at = [DateTime]::UtcNow.ToString('o') }
    }
    foreach ($s in @($plan.sources)) {
        if (-not $s) { continue }
        $list = @(); if ($reg.files.ContainsKey($s.sha256)) { $list = @($reg.files[$s.sha256]) }
        $list += [ordered]@{ pageId = $PageId; notebook = $loc.notebook; section = $loc.section; page = $modelBefore.title; name = $s.name; at = [DateTime]::UtcNow.ToString('o') }
        $reg.files[$s.sha256] = $list
    }
    Save-NcpRegistry $reg
    $ba = Invoke-NcpBeforeAfter $PageId $loc $modelBefore $modelAfter $plan.rect "write-$Kind"
    Write-NcpChange ([ordered]@{ op = "insert_$Kind"; pageId = $PageId; notebook = $loc.notebook; section = $loc.section; page = $modelBefore.title; rect = $plan.rect; newObjects = @($new.Keys); backup = $backup; details = $plan.details; images = @($ba.before.path, $ba.after.path) })
    $failed = @($checks | Where-Object { -not $_.ok })
    $result = [ordered]@{
        page = $modelBefore.title; notebook = $loc.notebook; section = $loc.section
        inserted = $plan.details; occupies = $plan.rect; newObjectIds = @($new.Keys)
        verification = $checks; verified = ($failed.Count -eq 0)
        warnings = $warnings; backup = $backup; images = [ordered]@{ before = $ba.before.path; after = $ba.after.path; area = $ba.after.area; dpi = $ba.after.dpi; layout = $ba.after.layout }
        notes = @('The two images show the whole change area (plus context above it) before and after: grid in page points, new items boxed. Tall changes are split into columns read left to right. Check the after image before continuing; use render_area for detail.')
    }
    if ($failed.Count) { $result.notes += 'Verification failed for some images: see verification.' }
    return @{ text = (ConvertTo-NcpJson $result); images = @($ba.before.path, $ba.after.path) }
}

function Test-NcpDuplicateFile([string]$Path, $Arguments, [string]$PageId) {
    $sha = Get-NcpFileSha256 $Path
    $name = [IO.Path]::GetFileName($Path)
    if (-not (Get-NcpBool $Arguments 'allow_duplicate' $false)) {
        $reg = Get-NcpRegistry
        if ($reg.files.ContainsKey($sha)) {
            $seen = @(@($reg.files[$sha]) | Where-Object { (Get-NcpPermission $script:Config $_.notebook $_.section).read })
            $where = if ($seen.Count) { ($seen | ForEach-Object { "$($_.notebook)/$($_.section) > '$($_.page)'" }) -join '; ' } else { 'a location you cannot see' }
            throw "This exact file was already inserted by this server at: $where. Not inserting a duplicate (pass allow_duplicate=true only if the user wants a second copy)."
        }
        $model = Get-NcpModelFor $PageId
        $same = @($model.items | Where-Object { $_.kind -in 'file', 'media' -and $_.fileName -eq $name })
        if ($same.Count) { throw "The page already has an attachment named '$name'. Not inserting a duplicate (pass allow_duplicate=true if intended)." }
    }
    return @{ sha256 = $sha; name = $name }
}

function Get-NcpImportRoots {
    # Folders files may be inserted from (config importFolders), plus the remote inbox if any.
    $roots = @(@($script:Config.importFolders) | Where-Object { $_ } | ForEach-Object { [IO.Path]::GetFullPath([Environment]::ExpandEnvironmentVariables([string]$_)).TrimEnd('\') })
    if ($script:RemoteInbox) { $roots += [IO.Path]::GetFullPath($script:RemoteInbox).TrimEnd('\') }
    return $roots
}

function Resolve-NcpLocalFile([string]$Path) {
    # Only files inside the configured import folders can be inserted, so a model (or a prompt
    # injection) cannot copy arbitrary local files (keys, browser data, documents) into a notebook
    # that syncs to the cloud. Model-supplied paths are not environment-expanded.
    if (-not $Path) { throw 'path is required.' }
    $roots = @(Get-NcpImportRoots)
    $allowed = "Files can only be inserted from these folders: $($roots -join '; '). Ask the user to put the file there, or to add a folder (importFolders in the NCP config)."
    if ($Path -match '^(\\\\|//)' -or $Path -notmatch '^[A-Za-z]:[\\/]' -or $Path.Contains('%')) { throw "Give the file's absolute local path (C:\...). $allowed" }
    $full = [IO.Path]::GetFullPath($Path)
    $root = $roots | Where-Object { $full.StartsWith($_ + '\', [StringComparison]::OrdinalIgnoreCase) } | Select-Object -First 1
    if (-not $root) { throw $allowed }
    $file = [IO.FileInfo]::new($full)
    if (-not $file.Exists) { throw "File not found in the import folder: $full" }
    # No links out of the folder: the file and every folder between it and the root must be real.
    if ($file.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Links are not accepted: $full" }
    $d = $file.Directory
    while ($d -and $d.FullName.TrimEnd('\').Length -ge $root.Length) {
        if ($d.Attributes -band [IO.FileAttributes]::ReparsePoint) { throw "Links are not accepted: $($d.FullName)" }
        $d = $d.Parent
    }
    $maxMb = [double]$script:Config.maxImportMB
    if ($maxMb -gt 0 -and $file.Length -gt $maxMb * 1MB) { throw ("The file is {0:N0} MB; the limit is {1} MB (maxImportMB in the config)." -f ($file.Length / 1MB), $maxMb) }
    return $full
}

# ---------- tools ----------

function Invoke-NcpInsertPdf($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $path = Resolve-NcpLocalFile (Get-NcpArg $Arguments 'path')
    if ([IO.Path]::GetExtension($path) -ne '.pdf') { throw 'insert_pdf needs a .pdf file; use insert_file for other types.' }
    $attach = (Get-NcpBool $Arguments 'attach' $true)
    $printout = (Get-NcpBool $Arguments 'printout' $true)
    if (-not $attach -and -not $printout) { throw 'Nothing to insert: attach and printout are both false.' }
    $dpi = [double](Get-NcpArg $Arguments 'dpi' 300)
    if ($dpi -lt 150 -or $dpi -gt 600) { throw 'dpi must be between 150 and 600.' }
    $fmt = [string](Get-NcpArg $Arguments 'image_format' 'png')
    $widthArg = [double](Get-NcpArg $Arguments 'width' 0)
    $gap = [double](Get-NcpArg $Arguments 'page_gap' 12)
    if ($gap -lt 0 -or $gap -gt 500) { throw 'page_gap must be between 0 and 500 points.' }
    if ($widthArg -lt 0 -or $widthArg -gt 2000) { throw 'width must be between 0 and 2000 points.' }
    $source = $null
    $null = Get-NcpWritablePage $pageId 'insert'
    $source = Test-NcpDuplicateFile $path $Arguments $pageId
    $pdf = Open-NcpPdf $path
    $pages = ConvertFrom-NcpPageRange ([string](Get-NcpArg $Arguments 'pages' '')) ([int]$pdf.PageCount)
    $build = {
        param($Model, $Place, $Z)
        $chunks = @(); $details = @(); $y = $Place.y; $maxW = 54.0
        if ($attach) {
            $chunks += "<one:InsertedFile pathSource=`"$(ConvertTo-NcpXmlAttr $path)`" preferredName=`"$(ConvertTo-NcpXmlAttr $source.name)`"><one:Position x=`"$($Place.x)`" y=`"$y`" z=`"$Z`"/></one:InsertedFile>"
            $details += [ordered]@{ kind = 'attachment'; name = $source.name; x = $Place.x; y = $y; w = 54; h = 65 }
            $Z++; $y += 65 + $gap
        }
        if ($printout) {
            $buf = ''; $n = 0
            foreach ($i in $pages) {
                $r = Get-NcpPdfPagePng $pdf $i $dpi
                $bytes = $r.bytes; $f = 'png'
                if ($fmt -eq 'jpeg') { $bytes = ConvertTo-NcpJpeg $r.bytes; $f = 'jpg' }
                # Display box keeps the PDF page's own aspect ratio (never squashed).
                $w = if ($widthArg -gt 0) { $widthArg } else { $r.widthPt }
                $h = $w * $r.heightPx / $r.widthPx
                $buf += "<one:Image format=`"$f`" isPrintOut=`"true`" originalPageNumber=`"$i`"><one:Position x=`"$($Place.x)`" y=`"$([Math]::Round($y,2))`" z=`"$Z`"/><one:Size width=`"$([Math]::Round($w,3))`" height=`"$([Math]::Round($h,3))`" isSetByUser=`"true`"/><one:Data>$([Convert]::ToBase64String($bytes))</one:Data></one:Image>"
                $details += [ordered]@{ kind = 'printout'; pdfPage = $i + 1; x = $Place.x; y = [Math]::Round($y, 1); w = [Math]::Round($w, 1); h = [Math]::Round($h, 1); pixels = "$($r.widthPx)x$($r.heightPx)"; dpi = [Math]::Round($r.widthPx / $w * 72) }
                $maxW = [Math]::Max($maxW, $w)
                $Z++; $y += $h + $gap; $n++
                if ($n % 4 -eq 0) { $chunks += $buf; $buf = '' }
            }
            if ($buf) { $chunks += $buf }
        }
        $expect = if ($widthArg -gt 0) { 0 } else { $dpi }
        return @{ rect = @{ x = $Place.x; y = $Place.y; w = $maxW; h = ($y - $gap - $Place.y) }; chunks = $chunks; details = $details; expectDpi = $expect; sources = @($source) }
    }
    return Invoke-NcpInsert $pageId $Arguments 'pdf' $build
}

function Invoke-NcpInsertFile($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $path = Resolve-NcpLocalFile (Get-NcpArg $Arguments 'path')
    $null = Get-NcpWritablePage $pageId 'insert'
    $source = Test-NcpDuplicateFile $path $Arguments $pageId
    $build = {
        param($Model, $Place, $Z)
        $chunk = "<one:InsertedFile pathSource=`"$(ConvertTo-NcpXmlAttr $path)`" preferredName=`"$(ConvertTo-NcpXmlAttr $source.name)`"><one:Position x=`"$($Place.x)`" y=`"$($Place.y)`" z=`"$Z`"/></one:InsertedFile>"
        return @{ rect = @{ x = $Place.x; y = $Place.y; w = 54; h = 65 }; chunks = @($chunk); details = @([ordered]@{ kind = 'attachment'; name = $source.name; x = $Place.x; y = $Place.y }); expectDpi = 0; sources = @($source) }
    }
    return Invoke-NcpInsert $pageId $Arguments 'file' $build
}

function Invoke-NcpInsertImage($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $path = Resolve-NcpLocalFile (Get-NcpArg $Arguments 'path')
    $bytes = [IO.File]::ReadAllBytes($path)
    $bmp = New-NcpBitmapFromBytes $bytes
    $ext = [IO.Path]::GetExtension($path).TrimStart('.').ToLowerInvariant()
    $fmt = switch ($ext) { 'jpeg' { 'jpg' } 'jpg' { 'jpg' } 'png' { 'png' } 'gif' { 'gif' } 'bmp' { 'bmp' } default { 'png' } }
    if ($ext -notin 'png', 'jpg', 'jpeg', 'gif', 'bmp') { $enc = New-Object Windows.Media.Imaging.PngBitmapEncoder; $enc.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($bmp)); $ms = New-Object IO.MemoryStream; $enc.Save($ms); $bytes = $ms.ToArray() }
    $null = Get-NcpWritablePage $pageId 'insert'
    $source = Test-NcpDuplicateFile $path $Arguments $pageId
    $w = [double](Get-NcpArg $Arguments 'width' 0)
    if ($w -lt 0 -or $w -gt 2000) { throw 'width must be between 0 and 2000 points.' }
    if ($w -le 0) {
        # Native size from the image's own dpi, capped to a sensible page width.
        $nativeDpi = if ($bmp.DpiX -gt 1) { $bmp.DpiX } else { 96 }
        $w = [Math]::Min(720, $bmp.PixelWidth / $nativeDpi * 72)
    }
    $h = $w * $bmp.PixelHeight / $bmp.PixelWidth
    $alt = [string](Get-NcpArg $Arguments 'alt' '')
    $build = {
        param($Model, $Place, $Z)
        $altAttr = if ($alt) { " alt=`"$(ConvertTo-NcpXmlAttr $alt)`"" } else { '' }
        $chunk = "<one:Image format=`"$fmt`"$altAttr><one:Position x=`"$($Place.x)`" y=`"$($Place.y)`" z=`"$Z`"/><one:Size width=`"$([Math]::Round($w,3))`" height=`"$([Math]::Round($h,3))`" isSetByUser=`"true`"/><one:Data>$([Convert]::ToBase64String($bytes))</one:Data></one:Image>"
        return @{ rect = @{ x = $Place.x; y = $Place.y; w = $w; h = $h }; chunks = @($chunk); details = @([ordered]@{ kind = 'image'; name = $source.name; pixels = "$($bmp.PixelWidth)x$($bmp.PixelHeight)"; x = $Place.x; y = $Place.y; w = [Math]::Round($w, 1); h = [Math]::Round($h, 1) }); expectDpi = 0; sources = @($source) }
    }
    return Invoke-NcpInsert $pageId $Arguments 'image' $build
}

function ConvertTo-NcpOeXml([string]$Text) {
    # Plain text: one paragraph per line. "- " or "* " -> bullet, "1. " -> numbered, leading
    # two-space groups -> indent. **bold**, *italic* and `code` are converted to OneNote HTML.
    $out = ''
    $lines = $Text -replace "`r`n", "`n" -split "`n"
    $stack = New-Object System.Collections.Generic.List[string]
    $root = New-Object System.Collections.ArrayList
    $nodes = @()
    foreach ($line in $lines) {
        $indent = 0; if ($line -match '^( +)') { $indent = [int][Math]::Floor($Matches[1].Length / 2) }
        $t = $line.Trim(); $list = ''
        if ($t -match '^[-*]\s+(.*)$') { $t = $Matches[1]; $list = '<one:List><one:Bullet bullet="2"/></one:List>' }
        elseif ($t -match '^\d+[.)]\s+(.*)$') { $t = $Matches[1]; $list = '<one:List><one:Number numberSequence="0" numberFormat="##."/></one:List>' }
        $h = ConvertTo-NcpHtmlText $t
        $h = [regex]::Replace($h, '\*\*(.+?)\*\*', '<span style=''font-weight:bold''>$1</span>')
        $h = [regex]::Replace($h, '(?<![\w*])\*(?!\s)(.+?)(?<!\s)\*(?![\w*])', '<span style=''font-style:italic''>$1</span>')
        $h = [regex]::Replace($h, '`(.+?)`', '<span style=''font-family:Consolas''>$1</span>')
        $nodes += @{ indent = $indent; xml = "<one:OE>$list<one:T><![CDATA[$h]]></one:T>" }
    }
    # Build nesting by indent level.
    $sb = New-Object Text.StringBuilder; $level = 0
    for ($i = 0; $i -lt $nodes.Count; $i++) {
        $n = $nodes[$i]; $target = [Math]::Min($n.indent, $level + 1)
        if ($i -gt 0) {
            if ($target -gt $level) { [void]$sb.Append('<one:OEChildren>') }
            else { [void]$sb.Append('</one:OE>'); for ($k = $level; $k -gt $target; $k--) { [void]$sb.Append('</one:OEChildren></one:OE>') } }
        }
        [void]$sb.Append($n.xml); $level = $target
    }
    if ($nodes.Count) { [void]$sb.Append('</one:OE>'); for ($k = $level; $k -gt 0; $k--) { [void]$sb.Append('</one:OEChildren></one:OE>') } }
    return $sb.ToString()
}

function Invoke-NcpInsertText($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $text = [string](Get-NcpArg $Arguments 'text' '')
    $html = [string](Get-NcpArg $Arguments 'html' '')
    if (-not $text -and -not $html) { throw 'Give text (plain, with optional - bullets and **bold**) or html.' }
    $w = [double](Get-NcpArg $Arguments 'width' 480)
    $fontSize = [double](Get-NcpArg $Arguments 'font_size' 11)
    if ($w -lt 40 -or $w -gt 2000 -or $fontSize -lt 4 -or $fontSize -gt 96) { throw 'width must be 40-2000 points and font_size 4-96.' }
    if (([string](Get-NcpArg $Arguments 'text' '')).Length + ([string](Get-NcpArg $Arguments 'html' '')).Length -gt 100000) { throw 'Text is limited to 100,000 characters per insert.' }
    if ($html) {
        $oes = (($html -replace "`r`n", "`n") -split "`n" | ForEach-Object { "<one:OE><one:T><![CDATA[$($_ -replace ']]>', ']]&gt;')]]></one:T></one:OE>" }) -join ''
        $plain = ConvertFrom-NcpOneNoteHtml $html
    } else { $oes = ConvertTo-NcpOeXml $text; $plain = $text }
    $font = @{ font = 'Calibri'; size = $fontSize; bold = $false }
    $lineCount = 0; foreach ($l in ($plain -split "`n")) { $lineCount++ }
    $hEst = [Math]::Max($fontSize * 1.6, (Measure-NcpText $plain $font $w).height + 6)
    $build = {
        param($Model, $Place, $Z)
        $chunk = "<one:Outline><one:Position x=`"$($Place.x)`" y=`"$($Place.y)`" z=`"$Z`"/><one:Size width=`"$w`" height=`"$([Math]::Round($hEst,1))`" isSetByUser=`"true`"/><one:OEChildren>$oes</one:OEChildren></one:Outline>"
        return @{ rect = @{ x = $Place.x; y = $Place.y; w = $w; h = $hEst }; chunks = @($chunk); details = @([ordered]@{ kind = 'text'; x = $Place.x; y = $Place.y; w = $w; estimatedHeight = [Math]::Round($hEst, 1); lines = $lineCount }); expectDpi = 0; sources = @() }
    }
    return Invoke-NcpInsert $pageId $Arguments 'text' $build
}

function Invoke-NcpCreateSection($Arguments) {
    $parentId = [string](Get-NcpArg $Arguments 'parent_id')
    $name = ([string](Get-NcpArg $Arguments 'name')).Trim()
    if (-not $name -or $name -match '[\\/:*?"<>|#%]') { throw 'Give a section name without \ / : * ? " < > | # %.' }
    $doc = Get-NcpHierarchyXml '' 3
    $ns = New-NcpNs $doc
    $parent = $null; foreach ($n in $doc.SelectNodes('//*[@ID]')) { if ($n.GetAttribute('ID') -ceq $parentId) { $parent = $n; break } }
    if (-not $parent -or $parent.LocalName -notin 'Notebook', 'SectionGroup') { throw 'parent_id must be a notebook or section group ID (see list_notebooks).' }
    $nb = $parent; while ($nb.LocalName -ne 'Notebook') { $nb = $nb.ParentNode }
    $groups = @(); $p = $parent; while ($p.LocalName -eq 'SectionGroup') { $groups = , $p.name + $groups; $p = $p.ParentNode }
    $path = (@($groups) + $name) -join '/'
    if (-not (Test-NcpWriteAllowed $script:Config $nb.name $path 'create_section')) { throw "Creating sections in '$($nb.name)/$path' is not allowed by the configuration." }
    foreach ($s in $parent.SelectNodes('one:Section', $ns)) {
        if ($s.name -ieq $name -and $s.isInRecycleBin -ne 'true') { throw "A section named '$($s.name)' already exists here (id $($s.ID)). Use it instead of creating a duplicate." }
    }
    $app = Get-NcpOneNote; $id = ''
    Invoke-NcpCom { $app.OpenHierarchy("$name.one", $parentId, [ref]$id, 3) } | Out-Null   # 3 = cftSection
    $reg = Get-NcpRegistry; $reg.sections[$id] = [ordered]@{ notebook = $nb.name; path = $path; at = [DateTime]::UtcNow.ToString('o') }; Save-NcpRegistry $reg
    Write-NcpChange ([ordered]@{ op = 'create_section'; id = $id; notebook = $nb.name; path = $path })
    return @{ text = (ConvertTo-NcpJson ([ordered]@{ created = $id; notebook = $nb.name; path = $path })) }
}

function Invoke-NcpCreatePage($Arguments) {
    $sectionId = [string](Get-NcpArg $Arguments 'section_id')
    $title = ([string](Get-NcpArg $Arguments 'title')).Trim()
    $afterId = [string](Get-NcpArg $Arguments 'after_page_id' '')
    $level = [int](Get-NcpArg $Arguments 'level' 0)
    if (-not $title) { throw 'title is required.' }
    $index = Get-NcpLocationIndex
    $sec = $index[$sectionId]
    if (-not $sec -or $sec.kind -ne 'section') { throw "Section not found: $sectionId" }
    if (-not (Test-NcpWriteAllowed $script:Config $sec.notebook $sec.section 'create_page')) { throw "Creating pages in '$($sec.notebook)/$($sec.section)' is not allowed by the configuration." }
    if ($sec.node.GetAttribute('readOnly') -eq 'true') { throw 'This section is read-only in OneNote.' }
    Invoke-NcpAutoSync $sec.notebookId
    $siblings = @($index.Values | Where-Object { $_.kind -eq 'page' -and $_.sectionId -eq $sectionId })
    $dup = @($siblings | Where-Object { $_.name.Trim() -ieq $title })
    if ($dup.Count -and -not (Get-NcpBool $Arguments 'allow_duplicate' $false)) { throw "A page titled '$title' already exists in this section (id $($dup[0].id)). Use it, or pass allow_duplicate=true if the user wants a second page." }
    if ($afterId -and -not ($siblings | Where-Object { $_.id -eq $afterId })) { throw 'after_page_id must be a page in the same section.' }
    if ($level -lt 0 -or $level -gt 3) { throw 'level must be 1, 2 or 3 (0 = same as the page it follows, or 1).' }
    $app = Get-NcpOneNote; $pageId = ''
    Invoke-NcpCom { $app.CreateNewPage($sectionId, [ref]$pageId, 0) } | Out-Null
    Update-NcpPage $pageId "<one:Title><one:OE><one:T><![CDATA[$(ConvertTo-NcpHtmlText $title)]]></one:T></one:OE></one:Title>"
    $placed = 'end of section'
    if ($afterId -or $level -gt 0) {
        $x = ''; Invoke-NcpCom { $app.GetHierarchy($sectionId, 1, [ref]$x, 2) } | Out-Null
        $h = Read-NcpXml $x; $ns = New-NcpNs $h
        $mine = $h.SelectSingleNode("//one:Page[@ID='$pageId']", $ns)
        if ($afterId) {
            $anchor = $h.SelectSingleNode("//one:Page[@ID='$afterId']", $ns)
            # Insert after the anchor and after any subpages that belong to it.
            $ref = $anchor; $aLevel = [int]$anchor.pageLevel
            $next = $ref.NextSibling
            while ($next -and $next.LocalName -eq 'Page' -and [int]$next.pageLevel -gt $aLevel -and $next.ID -ne $pageId) { $ref = $next; $next = $ref.NextSibling }
            [void]$mine.ParentNode.RemoveChild($mine)
            [void]$ref.ParentNode.InsertAfter($mine, $ref)
            if ($level -eq 0) { $level = $aLevel }
            $placed = "after '$($anchor.name)'"
        }
        if ($level -gt 0) { $mine.SetAttribute('pageLevel', [string]$level) }
        Invoke-NcpCom { $app.UpdateHierarchy($h.OuterXml, 2) } | Out-Null
    }
    $reg = Get-NcpRegistry; $reg.pages[$pageId] = [ordered]@{ sectionId = $sectionId; title = $title; at = [DateTime]::UtcNow.ToString('o') }; Save-NcpRegistry $reg
    Write-NcpChange ([ordered]@{ op = 'create_page'; pageId = $pageId; notebook = $sec.notebook; section = $sec.section; title = $title; placed = $placed; level = $level })
    $final = (Get-NcpLocationIndex)[$pageId]
    return @{ text = (ConvertTo-NcpJson ([ordered]@{ created = $pageId; title = $title; notebook = $sec.notebook; section = $sec.section; placed = $placed; level = $final.level; order = $final.order })) }
}

function Invoke-NcpDeleteInserted($Arguments) {
    $pageId = [string](Get-NcpArg $Arguments 'page_id')
    $objectId = [string](Get-NcpArg $Arguments 'object_id' '')
    $reg = Get-NcpRegistry
    $app = Get-NcpOneNote
    if (-not $objectId) {
        # Delete a whole page: only if this server created it.
        if (-not $reg.pages.ContainsKey($pageId)) { throw 'Only pages created by this server can be deleted. This page was not.' }
        $loc = Get-NcpWritablePage $pageId 'delete_inserted'
        $doc = Get-NcpPageXml $pageId
        $foreign = 0
        foreach ($c in $doc.DocumentElement.ChildNodes) {
            if ($c -isnot [Xml.XmlElement] -or -not $c.GetAttribute('objectID') -or $c.LocalName -eq 'Title') { continue }
            $id = $c.GetAttribute('objectID')
            if (-not $reg.objects.ContainsKey($id) -or (Test-NcpHasInk $c) -or ($reg.objects[$id].fingerprint -and $reg.objects[$id].fingerprint -ne (Get-NcpFingerprint $c))) { $foreign++ }
        }
        if ($foreign) { throw "The page now holds $foreign item(s) not inserted by this server or changed since (for example the user's typing or handwriting); not deleting it." }
        $backup = Backup-NcpPage $pageId 'before-delete-page'
        Invoke-NcpCom { $app.DeleteHierarchy($pageId, [DateTime]::MinValue, $false) } | Out-Null   # to the notebook recycle bin
        $reg.pages.Remove($pageId); Save-NcpRegistry $reg
        Write-NcpChange ([ordered]@{ op = 'delete_page'; pageId = $pageId; notebook = $loc.notebook; section = $loc.section; backup = $backup })
        return @{ text = (ConvertTo-NcpJson ([ordered]@{ deleted = $pageId; backup = $backup; note = 'Moved to the notebook recycle bin.' })) }
    }
    if (-not $reg.objects.ContainsKey($objectId)) { throw 'Only objects inserted by this server can be deleted. This object was not (or was already deleted).' }
    if ($reg.objects[$objectId].pageId -ne $pageId) { throw 'That object belongs to a different page.' }
    $loc = Get-NcpWritablePage $pageId 'delete_inserted'
    $node = Get-NcpTopNode (Get-NcpPageXml $pageId) $objectId
    if (-not $node) { throw 'That object is no longer on the page.' }
    if (Test-NcpHasInk $node) { throw 'That object now contains handwriting, so delete_inserted will not remove it.' }
    $fp = $reg.objects[$objectId].fingerprint
    if ($fp -and $fp -ne (Get-NcpFingerprint $node)) { throw 'That object has been changed since this server inserted it (probably by the user), so delete_inserted will not remove it.' }
    $modelBefore = Get-NcpModelFor $pageId
    $obj = $modelBefore.items | Where-Object { $_.id -eq $objectId } | Select-Object -First 1
    $backup = Backup-NcpPage $pageId 'before-delete'
    Invoke-NcpCom { $app.DeletePageContent($pageId, $objectId, [DateTime]::MinValue, $true) } | Out-Null
    $reg.objects.Remove($objectId)
    Save-NcpRegistry $reg
    $modelAfter = Get-NcpModelFor $pageId
    $rect = if ($obj) { @{ x = $obj.x; y = $obj.y; w = [Math]::Max(20, $obj.w); h = [Math]::Max(20, $obj.h) } } else { @{ x = 0; y = 0; w = 600; h = 400 } }
    $ba = Invoke-NcpBeforeAfter $pageId $loc $modelBefore $modelAfter $rect 'delete'
    Write-NcpChange ([ordered]@{ op = 'delete_inserted'; pageId = $pageId; objectId = $objectId; notebook = $loc.notebook; section = $loc.section; backup = $backup })
    return @{ text = (ConvertTo-NcpJson ([ordered]@{ deleted = $objectId; backup = $backup; images = [ordered]@{ before = $ba.before.path; after = $ba.after.path } })); images = @($ba.before.path, $ba.after.path) }
}

function Invoke-NcpDeleteContent($Arguments) {
    # Deletes existing content, whoever made it. Needs the 'delete' permission, which is never
    # implied by "*". Pages and sections go to the notebook's recycle bin; page objects are backed
    # up first. Handwriting additionally needs user_approved. Names must be confirmed for pages
    # and sections so a wrong ID cannot delete the wrong thing.
    $app = Get-NcpOneNote
    $sectionId = [string](Get-NcpArg $Arguments 'section_id' '')
    $pageId = [string](Get-NcpArg $Arguments 'page_id' '')
    $objectIds = @(@(Get-NcpArg $Arguments 'object_ids' @()) | ForEach-Object { [string]$_ } | Where-Object { $_ })
    $confirm = [string](Get-NcpArg $Arguments 'confirm_name' '')
    $dry = (Get-NcpBool $Arguments 'dry_run' $false)
    $inkXPath = './/*[starts-with(local-name(), ''Ink'')]'
    $denied = { param($loc) "Deleting is not allowed in '$($loc.notebook)/$($loc.section)'. It must be switched on by the user in the NCP settings window." }

    if ($sectionId) {
        if ($pageId -or $objectIds.Count) { throw 'Give section_id alone, or page_id (with optional object_ids).' }
        $loc = (Get-NcpLocationIndex)[$sectionId]
        if (-not $loc -or $loc.kind -ne 'section') { throw "Section not found: $sectionId" }
        if (-not (Get-NcpPermission $script:Config $loc.notebook $loc.section).read) { throw 'This location is not readable under the current configuration.' }
        if (-not (Test-NcpWriteAllowed $script:Config $loc.notebook $loc.section 'delete')) { throw (& $denied $loc) }
        # Every page in it must also be deletable (a section never spans scopes, but be explicit).
        if ($confirm -cne $loc.name) { throw "To delete a section, set confirm_name to its exact name ('$($loc.name)')." }
        $pages = @((Get-NcpLocationIndex).Values | Where-Object { $_.kind -eq 'page' -and $_.sectionId -eq $sectionId })
        $inkPages = @($pages | Where-Object { $null -ne (Get-NcpPageXml $_.id).DocumentElement.SelectSingleNode($inkXPath) })
        if ($dry) { return @{ text = (ConvertTo-NcpJson ([ordered]@{ dryRun = $true; wouldDelete = 'section'; name = $loc.name; pages = $pages.Count; pagesWithHandwriting = $inkPages.Count })) } }
        if ($inkPages.Count) { Assert-NcpHandwritingConsent $Arguments 'Delete a section with handwriting' "$($loc.notebook)/$($loc.section)" "$($pages.Count) page(s), $($inkPages.Count) with handwriting, go to the OneNote recycle bin." }
        $backups = @(foreach ($p in $pages) { Backup-NcpPage $p.id 'before-delete-section' })
        Invoke-NcpCom { $app.DeleteHierarchy($sectionId, [DateTime]::MinValue, $false) } | Out-Null   # to the recycle bin
        Write-NcpChange ([ordered]@{ op = 'delete_section'; sectionId = $sectionId; notebook = $loc.notebook; section = $loc.section; pages = $pages.Count; backups = $backups })
        return @{ text = (ConvertTo-NcpJson ([ordered]@{ deleted = 'section'; name = $loc.name; pages = $pages.Count; backups = $backups; note = 'Moved to the notebook recycle bin; it can be restored from OneNote (Deleted Notes) for 60 days.' })) }
    }

    if (-not $pageId) { throw 'Give page_id (and object_ids to delete parts of the page), or section_id.' }
    $loc = Get-NcpAccessiblePage $pageId
    if (-not (Test-NcpWriteAllowed $script:Config $loc.notebook $loc.section 'delete')) { throw (& $denied $loc) }
    if ($loc.node.ParentNode -and $loc.node.ParentNode.GetAttribute('readOnly') -eq 'true') { throw 'This section is read-only in OneNote.' }
    $doc = Get-NcpPageXml $pageId
    $ns = New-NcpNs $doc
    $inkXPath = './/*[starts-with(local-name(), ''Ink'')]'

    if (-not $objectIds.Count) {
        if ($confirm -cne $loc.name) { throw "To delete a whole page, set confirm_name to its exact title ('$($loc.name)')." }
        $hasInk = $null -ne $doc.DocumentElement.SelectSingleNode($inkXPath)
        if ($dry) { return @{ text = (ConvertTo-NcpJson ([ordered]@{ dryRun = $true; wouldDelete = 'page'; title = $loc.name; hasHandwriting = $hasInk })) } }
        if ($hasInk) { Assert-NcpHandwritingConsent $Arguments 'Delete a page with handwriting' "$($loc.notebook)/$($loc.section) > '$($loc.name)'" 'The whole page goes to the OneNote recycle bin.' }
        $backup = Backup-NcpPage $pageId 'before-delete-page'
        Invoke-NcpCom { $app.DeleteHierarchy($pageId, [DateTime]::MinValue, $false) } | Out-Null
        Write-NcpChange ([ordered]@{ op = 'delete_page'; pageId = $pageId; page = $loc.name; notebook = $loc.notebook; section = $loc.section; backup = $backup })
        return @{ text = (ConvertTo-NcpJson ([ordered]@{ deleted = 'page'; title = $loc.name; backup = $backup; note = 'Moved to the notebook recycle bin; it can be restored from OneNote (Deleted Notes).' })) }
    }

    # Parts of a page: only whole top-level objects (text boxes, images, printouts, files, drawings).
    $targets = @()
    foreach ($id in $objectIds) {
        $node = $null
        foreach ($c in $doc.DocumentElement.ChildNodes) { if ($c -is [Xml.XmlElement] -and $c.GetAttribute('objectID') -eq $id) { $node = $c } }
        if (-not $node) { throw "Object $id is not a top-level object on this page (use read_page for IDs; titles cannot be deleted)." }
        if ($node.LocalName -eq 'Title') { throw 'The page title cannot be deleted.' }
        $isInk = $node.LocalName -like 'Ink*' -or $null -ne $node.SelectSingleNode($inkXPath)
        $targets += @{ id = $id; kind = $node.LocalName; ink = $isInk }
    }
    $inkTargets = @($targets | Where-Object { $_.ink })
    if ($dry) { return @{ text = (ConvertTo-NcpJson ([ordered]@{ dryRun = $true; wouldDelete = @($targets | ForEach-Object { [ordered]@{ id = $_.id; kind = $_.kind; handwriting = $_.ink } }) })) } }
    if ($inkTargets.Count) { Assert-NcpHandwritingConsent $Arguments 'Delete handwriting' "$($loc.notebook)/$($loc.section) > '$($loc.name)'" "$($inkTargets.Count) of $($targets.Count) selected object(s) contain handwriting." }
    $modelBefore = Get-NcpModelFor $pageId
    $boxes = @($modelBefore.items | Where-Object { $_.id -in $objectIds })
    $backup = Backup-NcpPage $pageId 'before-delete'
    foreach ($t in $targets) { Invoke-NcpCom { $app.DeletePageContent($pageId, $t.id, [DateTime]::MinValue, $true) } | Out-Null }
    $reg = Get-NcpRegistry; foreach ($t in $targets) { [void]$reg.objects.Remove($t.id) }; Save-NcpRegistry $reg
    $modelAfter = Get-NcpModelFor $pageId
    $rect = @{ x = 0; y = 0; w = 600; h = 400 }
    if ($boxes.Count) {
        $x0 = ($boxes | ForEach-Object { [double]$_.x } | Measure-Object -Minimum).Minimum; $y0 = ($boxes | ForEach-Object { [double]$_.y } | Measure-Object -Minimum).Minimum
        $x1 = ($boxes | ForEach-Object { $_.x + $_.w } | Measure-Object -Maximum).Maximum; $y1 = ($boxes | ForEach-Object { $_.y + $_.h } | Measure-Object -Maximum).Maximum
        $rect = @{ x = $x0; y = $y0; w = [Math]::Max(20, $x1 - $x0); h = [Math]::Max(20, $y1 - $y0) }
    }
    $ba = Invoke-NcpBeforeAfter $pageId $loc $modelBefore $modelAfter $rect 'delete'
    Write-NcpChange ([ordered]@{ op = 'delete_content'; pageId = $pageId; page = $loc.name; notebook = $loc.notebook; section = $loc.section; objects = @($targets | ForEach-Object { [ordered]@{ id = $_.id; kind = $_.kind; handwriting = $_.ink } }); backup = $backup; rect = $rect; images = @($ba.before.path, $ba.after.path) })
    return @{ text = (ConvertTo-NcpJson ([ordered]@{ deleted = @($targets | ForEach-Object { $_.id }); backup = $backup; images = [ordered]@{ before = $ba.before.path; after = $ba.after.path } })); images = @($ba.before.path, $ba.after.path) }
}

function Invoke-NcpListChanges($Arguments) {
    $n = [int](Get-NcpArg $Arguments 'limit' 20)
    $p = Join-Path $script:Config.logDir 'changes.jsonl'
    $lines = @(); if (Test-Path -LiteralPath $p) { $lines = @(Get-Content -LiteralPath $p -Tail $n -Encoding UTF8) }
    $entries = @($lines | Where-Object { $_ } | ForEach-Object { ConvertFrom-NcpJson $_ } | Where-Object { -not $_['notebook'] -or (Get-NcpPermission $script:Config ([string]$_['notebook']) ([string]$(if ($_['section']) { $_['section'] } else { $_['path'] }))).read })
    return @{ text = (ConvertTo-NcpJson ([ordered]@{ log = $p; changes = $entries })) }
}

# ---------- schemas ----------

$script:NcpPlacementProps = [ordered]@{
    x = @{ type = 'number'; description = 'Left edge in page points. Default 36.' }
    y = @{ type = 'number'; description = 'Top edge in page points. Default: just below all existing content.' }
    allow_overlap = @{ type = 'boolean'; description = 'Allow covering existing typed text/images/files (default false: refused with a suggested free position).' }
    user_approved = @{ type = 'boolean'; description = 'Set only after the user has explicitly agreed to place content over their handwriting. They will then also be asked to confirm in a window on their PC.' }
    allow_duplicate = @{ type = 'boolean'; description = 'Insert even if this exact file was inserted before (default false).' }
    dry_run = @{ type = 'boolean'; description = 'Check permissions, placement and overlaps without writing.' }
}

function New-NcpPlacementSchema($Extra, [string[]]$Required) {
    $p = [ordered]@{}; foreach ($k in $Extra.Keys) { $p[$k] = $Extra[$k] }; foreach ($k in $script:NcpPlacementProps.Keys) { $p[$k] = $script:NcpPlacementProps[$k] }
    return New-NcpSchema $p $Required
}

$script:NcpWriteTools = @(
    [ordered]@{
        name = 'create_section'
        description = 'Create a section in a notebook or section group. Refuses if a section with that name already exists (use it instead). Follow the user''s existing naming pattern.'
        inputSchema = New-NcpSchema ([ordered]@{ parent_id = @{ type = 'string'; description = 'Notebook or section group ID.' }; name = @{ type = 'string' } }) @('parent_id', 'name')
    },
    [ordered]@{
        name = 'create_page'
        description = 'Create a page with a title in a section. By default it goes at the end of the section; after_page_id places it right after that page (and its subpages); level makes it a subpage (2) or sub-subpage (3). Refuses a duplicate title in the same section.'
        inputSchema = New-NcpSchema ([ordered]@{
            section_id = @{ type = 'string' }; title = @{ type = 'string' }
            after_page_id = @{ type = 'string'; description = 'Place the new page after this page.' }
            level = @{ type = 'integer'; description = '1 = top level, 2 = subpage, 3 = sub-subpage. Default: same level as after_page_id, else 1.' }
            allow_duplicate = @{ type = 'boolean' }
        }) @('section_id', 'title')
    },
    [ordered]@{
        name = 'insert_pdf'
        description = 'Insert a local PDF at chosen coordinates: by default BOTH the PDF as an attachment (icon at x,y) and its pages as high-resolution printout images below it (300 dpi, each sized from the PDF page''s own dimensions so it is never squashed). Choose pages with a range like "1-3,5". Returns before/after images of the change area and verifies the stored resolution and aspect ratio. Refuses duplicates and overlaps by default.'
        inputSchema = New-NcpPlacementSchema ([ordered]@{
            page_id = @{ type = 'string' }; path = @{ type = 'string'; description = 'Absolute path of the PDF on this computer.' }
            attach = @{ type = 'boolean'; description = 'Insert the PDF file itself (default true).' }
            printout = @{ type = 'boolean'; description = 'Insert the pages as printout images (default true).' }
            pages = @{ type = 'string'; description = 'Page range, e.g. "1-3,5" (default all).' }
            dpi = @{ type = 'number'; description = 'Printout resolution, 150-600 (default 300).' }
            width = @{ type = 'number'; description = 'Display width of each printout page in points (default: the PDF page''s own width, e.g. 595 for A4).' }
            image_format = @{ type = 'string'; enum = @('png', 'jpeg'); description = 'png (default, lossless) or jpeg (smaller, for large scans).' }
            page_gap = @{ type = 'number'; description = 'Vertical gap between printout pages in points (default 12).' }
        }) @('page_id', 'path')
    },
    [ordered]@{
        name = 'insert_file'
        description = 'Attach a local file (shown as an icon) at chosen coordinates. Files must be in an allowed folder (Downloads, Desktop, Documents, Pictures or the NCP inbox by default). For PDFs prefer insert_pdf.'
        inputSchema = New-NcpPlacementSchema ([ordered]@{ page_id = @{ type = 'string' }; path = @{ type = 'string' } }) @('page_id', 'path')
    },
    [ordered]@{
        name = 'insert_image'
        description = 'Insert a local image (png, jpg, gif, bmp, tiff) at chosen coordinates, stored byte-for-byte without recompression. width in points (height follows the aspect ratio).'
        inputSchema = New-NcpPlacementSchema ([ordered]@{ page_id = @{ type = 'string' }; path = @{ type = 'string' }; width = @{ type = 'number' }; alt = @{ type = 'string' } }) @('page_id', 'path')
    },
    [ordered]@{
        name = 'insert_text'
        description = 'Insert typed text as a OneNote text box at chosen coordinates. text: one paragraph per line, "- " bullets, "1. " numbering, two-space indents nest, **bold**, *italic*, `code`. Or html: OneNote inline HTML per line (span styles, b, i, a).'
        inputSchema = New-NcpPlacementSchema ([ordered]@{ page_id = @{ type = 'string' }; text = @{ type = 'string' }; html = @{ type = 'string' }; width = @{ type = 'number'; description = 'Text box width in points (default 480).' }; font_size = @{ type = 'number' } }) @('page_id')
    },
    [ordered]@{
        name = 'delete_inserted'
        description = 'Delete something THIS SERVER inserted: an object (object_id from an insert result) or, with no object_id, a page this server created (only if it holds nothing else). Anything else, including all handwriting, cannot be deleted.'
        inputSchema = New-NcpSchema ([ordered]@{ page_id = @{ type = 'string' }; object_id = @{ type = 'string' } }) @('page_id')
    },
    [ordered]@{
        name = 'delete_content'
        description = 'Delete EXISTING content, whoever made it: top-level objects on a page (object_ids), a whole page (page_id + confirm_name = its title) or a section (section_id + confirm_name = its name). Off unless the user has switched on "Delete anything" for that location. Pages and sections go to the OneNote recycle bin; a backup is always taken first. Anything containing handwriting also needs user_approved (only after the user explicitly agreed) and the user''s confirmation in a window on their PC. Use dry_run first and tell the user exactly what will be deleted.'
        inputSchema = New-NcpSchema ([ordered]@{
            page_id = @{ type = 'string' }; section_id = @{ type = 'string' }
            object_ids = @{ type = 'array'; items = @{ type = 'string' }; description = 'Top-level object IDs from read_page. Omit to delete the whole page.' }
            confirm_name = @{ type = 'string'; description = 'Exact page title or section name, required to delete a whole page or section.' }
            user_approved = @{ type = 'boolean'; description = 'Required when anything to be deleted contains handwriting; only after the user explicitly agreed. They will then also be asked to confirm in a window on their PC.' }
            dry_run = @{ type = 'boolean'; description = 'Report what would be deleted without deleting.' }
        })
    },
    [ordered]@{
        name = 'list_changes'
        description = 'Recent writes made through this server (what, where, backup file), newest last.'
        inputSchema = New-NcpSchema ([ordered]@{ limit = @{ type = 'integer' } })
    }
)
