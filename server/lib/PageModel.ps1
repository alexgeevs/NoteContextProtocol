# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# Turns OneNote page XML into a flat list of positioned items (page points, origin top-left).
# Absolute items (page-level Outline/Image/InkDrawing/InsertedFile) use OneNote's own Position/Size.
# Content flowed inside an Outline has no Position; its position is estimated by a simple
# layout pass and marked layout='flow-estimated'.

Add-Type -AssemblyName System.Web

function ConvertFrom-NcpOneNoteHtml([string]$Html) {
    if (-not $Html) { return '' }
    $t = $Html -replace '(?i)<br\s*/?>', "`n"
    $t = $t -replace '<[^>]+>', ''
    return [System.Web.HttpUtility]::HtmlDecode($t)
}

function Get-NcpStyleValue([string]$Style, [string]$Name) {
    if ($Style -and $Style -match "(?i)(^|;)\s*$([regex]::Escape($Name))\s*:\s*([^;]+)") { return $Matches[2].Trim() }
    return $null
}

function Get-NcpFont($Oe, $QuickStyles, [string]$Html) {
    $font = 'Calibri'; $size = 11.0; $bold = $false; $before = 0.0; $after = 0.0; $color = $null
    $qi = $Oe.GetAttribute('quickStyleIndex')
    if ($qi -and $QuickStyles.ContainsKey($qi)) {
        $q = $QuickStyles[$qi]
        if ($q.font) { $font = $q.font }; if ($q.fontSize) { $size = [double]$q.fontSize }
        $bold = $q.bold -eq 'true'; $before = [double]$q.spaceBefore; $after = [double]$q.spaceAfter
        if ($q.fontColor -and $q.fontColor -ne 'automatic') { $color = $q.fontColor }
    }
    $style = $Oe.GetAttribute('style')
    $f = Get-NcpStyleValue $style 'font-family'; if ($f) { $font = $f.Trim("'", '"') }
    $s = Get-NcpStyleValue $style 'font-size'; if ($s) { $size = [double]($s -replace 'pt', '') }
    $c = Get-NcpStyleValue $style 'color'; if ($c) { $color = $c }
    # The first span with an explicit size wins (good enough for line-height estimation).
    if ($Html -match "(?i)font-size:\s*([0-9.]+)pt") { $size = [double]$Matches[1] }
    if ($Html -match "(?i)font-family:\s*'?([^;']+)") { $font = $Matches[1].Trim() }
    if ($Html -match "(?i)font-weight:\s*bold") { $bold = $true }
    return @{ font = $font; size = $size; bold = $bold; spaceBefore = $before; spaceAfter = $after; color = $color }
}

function New-NcpItem([string]$Kind, $Node, [double]$X, [double]$Y, [double]$W, [double]$H, [string]$Layout) {
    $item = [ordered]@{
        id = $Node.GetAttribute('objectID'); kind = $Kind
        x = [Math]::Round($X, 2); y = [Math]::Round($Y, 2); w = [Math]::Round($W, 2); h = [Math]::Round($H, 2)
        z = 0; layout = $Layout
        author = $Node.GetAttribute('author'); lastModified = $Node.GetAttribute('lastModifiedTime')
    }
    $cb = $Node.SelectSingleNode('one:CallbackID', $script:PageNs)
    if ($cb) { $item.callbackId = $cb.GetAttribute('callbackID') }
    # Objects flowed inside a text box may lack objectID; fall back to the binary's callback ID.
    if (-not $item.id -and $item.callbackId) { $item.id = $item.callbackId }
    return $item
}

function Get-NcpPageModel([Xml.XmlDocument]$Doc) {
    $ns = New-NcpNs $Doc; $script:PageNs = $ns
    $page = $Doc.DocumentElement
    $quick = @{}
    foreach ($q in $page.SelectNodes('one:QuickStyleDef', $ns)) {
        $quick[$q.index] = @{ name = $q.name; font = $q.font; fontSize = $q.fontSize; bold = $q.bold; spaceBefore = $q.spaceBefore; spaceAfter = $q.spaceAfter; fontColor = $q.fontColor }
    }
    $items = New-Object System.Collections.Generic.List[object]
    $script:FlowItems = $items

    # Title (OneNote does not report its position; it sits at the top-left margin).
    $title = $page.SelectSingleNode('one:Title', $ns)
    if ($title) {
        $oe = $title.SelectSingleNode('.//one:OE', $ns)
        $t = $oe.SelectSingleNode('one:T', $ns)
        $text = if ($t) { ConvertFrom-NcpOneNoteHtml $t.InnerText } else { '' }
        $font = Get-NcpFont $oe $quick ''
        $it = New-NcpItem 'title' $oe 36 22 500 ($font.size * 1.6) 'flow-estimated'
        $it.text = $text; $it.font = $font
        $items.Add($it)
    }

    foreach ($node in $page.ChildNodes) {
        if ($node.NodeType -ne 'Element') { continue }
        $pos = $node.SelectSingleNode('one:Position', $ns); $size = $node.SelectSingleNode('one:Size', $ns)
        if (-not $pos) { continue }
        $x = [double]$pos.x; $y = [double]$pos.y; $z = [int]$pos.z
        $w = if ($size) { [double]$size.width } else { 0 }; $h = if ($size) { [double]$size.height } else { 0 }
        switch ($node.LocalName) {
            'Outline' {
                $it = New-NcpItem 'outline' $node $x $y $w $h 'absolute'; $it.z = $z
                $items.Add($it)
                $startIndex = $items.Count
                $children = $node.SelectSingleNode('one:OEChildren', $ns)
                $indents = @{}
                foreach ($ind in $node.SelectNodes('one:Indents/one:Indent', $ns)) { $indents[[int]$ind.level] = [double]$ind.indent }
                $endY = $y
                if ($children) { $endY = Add-NcpFlowChildren $children $x $y $w 1 $indents $quick $it.id $z }
                Repair-NcpFlowHeights $items $startIndex ($endY - $y) $h
                $it.text = (@($items | Select-Object -Skip $startIndex | Where-Object { $_.kind -eq 'text' } | ForEach-Object { $_.text }) -join "`n")
            }
            'Image' {
                $kind = if ($node.GetAttribute('isPrintOut') -eq 'true') { 'printout' } else { 'image' }
                $it = New-NcpItem $kind $node $x $y $w $h 'absolute'; $it.z = $z
                $it.alt = $node.GetAttribute('alt'); $it.format = $node.GetAttribute('format')
                if ($kind -eq 'printout') { $it.printoutPage = $node.GetAttribute('originalPageNumber') }
                $items.Add($it)
            }
            'InkDrawing' { $it = New-NcpItem 'ink' $node $x $y $w $h 'absolute'; $it.z = $z; $items.Add($it) }
            'InsertedFile' {
                $it = New-NcpItem 'file' $node $x $y $w $h 'absolute'; $it.z = $z
                $it.fileName = $node.GetAttribute('preferredName'); $it.pathCache = $node.GetAttribute('pathCache')
                $items.Add($it)
            }
            'MediaFile' {
                $it = New-NcpItem 'media' $node $x $y $w $h 'absolute'; $it.z = $z
                $it.fileName = $node.GetAttribute('preferredName'); $it.pathCache = $node.GetAttribute('pathCache')
                $items.Add($it)
            }
        }
    }
    Set-NcpPrintoutSources $items
    $bounds = Get-NcpBounds $items
    return [ordered]@{
        pageId = $page.ID; title = $page.name; lastModified = $page.lastModifiedTime
        units = 'pt (1/72 inch), origin = page top-left, y downwards'
        bounds = $bounds; items = $items.ToArray()
    }
}

function Add-NcpFlowChildren($Container, [double]$X, [double]$Y, [double]$Width, [int]$Level, $Indents, $Quick, [string]$ParentId, [int]$Z) {
    $ns = $script:PageNs
    $cursor = $Y
    $indentStep = if ($Indents.ContainsKey($Level)) { $Indents[$Level] } else { 0 }
    foreach ($oe in $Container.SelectNodes('one:OE', $ns)) {
        $x = $X + $indentStep
        $t = $oe.SelectSingleNode('one:T', $ns)
        $html = if ($t) { $t.InnerText } else { '' }
        $font = Get-NcpFont $oe $Quick $html
        $cursor += $font.spaceBefore
        $list = $oe.SelectSingleNode('one:List', $ns)
        $marker = ''
        if ($list) {
            $num = $list.SelectSingleNode('one:Number', $ns)
            $marker = if ($num) { $num.GetAttribute('text') } else { [string][char]0x2022 }
            if (-not $marker) { $marker = [string][char]0x2022 }
        }
        foreach ($child in $oe.ChildNodes) {
            if ($child.NodeType -ne 'Element') { continue }
            switch ($child.LocalName) {
                'T' {
                    $text = ConvertFrom-NcpOneNoteHtml $child.InnerText
                    $textX = $x + $(if ($marker) { 18 } else { 0 })
                    $m = Measure-NcpText $text $font ([Math]::Max(20, $Width - ($textX - $X)))
                    $it = New-NcpItem 'text' $oe $textX $cursor $m.width $m.height 'flow-estimated'
                    $it.text = $text; $it.html = $child.InnerText; $it.font = $font; $it.parentId = $ParentId; $it.z = $Z
                    if ($marker) { $it.listMarker = $marker }
                    $script:FlowItems.Add($it); $cursor += $m.height
                }
                'Image' {
                    $sz = $child.SelectSingleNode('one:Size', $ns)
                    $w = [double]$sz.width; $h = [double]$sz.height
                    $kind = if ($child.GetAttribute('isPrintOut') -eq 'true') { 'printout' } else { 'image' }
                    $it = New-NcpItem $kind $child $x $cursor $w $h 'flow-estimated'
                    $it.alt = $child.GetAttribute('alt'); $it.parentId = $ParentId; $it.z = $Z
                    if ($kind -eq 'printout') { $it.printoutPage = $child.GetAttribute('originalPageNumber') }
                    $script:FlowItems.Add($it); $cursor += $h
                }
                'InsertedFile' {
                    $it = New-NcpItem 'file' $child $x $cursor 54 64.8 'flow-estimated'
                    $it.fileName = $child.GetAttribute('preferredName'); $it.pathCache = $child.GetAttribute('pathCache'); $it.parentId = $ParentId; $it.z = $Z
                    $script:FlowItems.Add($it); $cursor += 64.8
                }
                'InkDrawing' {
                    $sz = $child.SelectSingleNode('one:Size', $ns)
                    $w = if ($sz) { [double]$sz.width } else { 100 }; $h = if ($sz) { [double]$sz.height } else { 20 }
                    $it = New-NcpItem 'ink' $child $x $cursor $w $h 'flow-estimated'; $it.parentId = $ParentId; $it.z = $Z
                    $script:FlowItems.Add($it); $cursor += $h
                }
                { $_ -in 'InkParagraph', 'InkWord' } {
                    $it = New-NcpItem 'ink' $child $x $cursor $Width ($font.size * 1.8) 'flow-estimated'; $it.parentId = $ParentId; $it.z = $Z
                    $it.inline = $true; $it.recognizedText = $child.GetAttribute('recognizedText')
                    $script:FlowItems.Add($it); $cursor += $font.size * 1.8
                }
                'Table' { $cursor = Add-NcpFlowTable $child $x $cursor $Quick $ParentId $Z }
                'OEChildren' { $cursor = Add-NcpFlowChildren $child $X $cursor $Width ($Level + 1) $Indents $Quick $ParentId $Z }
            }
        }
        $cursor += $font.spaceAfter
    }
    return $cursor
}

function Add-NcpFlowTable($Table, [double]$X, [double]$Y, $Quick, [string]$ParentId, [int]$Z) {
    $ns = $script:PageNs
    $widths = @($Table.SelectNodes('one:Columns/one:Column', $ns) | ForEach-Object { [double]$_.width })
    $tableItem = New-NcpItem 'table' $Table $X $Y (($widths | Measure-Object -Sum).Sum) 0 'flow-estimated'
    $tableItem.parentId = $ParentId; $tableItem.z = $Z
    $tableItem.borders = $Table.GetAttribute('bordersVisible') -eq 'true'
    $script:FlowItems.Add($tableItem)
    $cursor = $Y
    foreach ($row in $Table.SelectNodes('one:Row', $ns)) {
        $cx = $X; $rowBottom = $cursor + 14; $ci = 0
        foreach ($cell in $row.SelectNodes('one:Cell', $ns)) {
            $cw = if ($ci -lt $widths.Count) { $widths[$ci] } else { 72 }
            $kids = $cell.SelectSingleNode('one:OEChildren', $ns)
            $end = if ($kids) { Add-NcpFlowChildren $kids ($cx + 3) ($cursor + 2) ($cw - 6) 1 @{} $Quick $tableItem.id $Z } else { $cursor + 14 }
            $rowBottom = [Math]::Max($rowBottom, $end + 2)
            $cx += $cw; $ci++
        }
        $cursor = $rowBottom
    }
    $tableItem.h = [Math]::Round($cursor - $Y, 2)
    $tableItem.columns = $widths
    return $cursor
}

function Repair-NcpFlowHeights($Items, [int]$StartIndex, [double]$Computed, [double]$Declared) {
    # OneNote reports the outline's true height. If our estimate is short, spread the
    # difference evenly between the flowed blocks so later blocks land closer to reality.
    $n = $Items.Count - $StartIndex
    if ($n -lt 2 -or $Declared -le 0 -or $Computed -le 0) { return }
    $gap = ($Declared - $Computed) / ($n - 1)
    if ([Math]::Abs($gap) -lt 0.01) { return }
    if ($gap -lt 0) { $gap = [Math]::Max($gap, -2) }
    for ($i = 1; $i -lt $n; $i++) { $Items[$StartIndex + $i].y = [Math]::Round($Items[$StartIndex + $i].y + $gap * $i, 2) }
}

function Set-NcpPrintoutSources($Items) {
    # OneNote stores no explicit link between a printout and its attachment. A printout normally
    # follows the document it was printed from, so link it to the nearest preceding printable
    # attachment (document order) and label the link as inferred.
    $printable = '\.(pdf|xps|oxps|docx?|pptx?|xlsx?|rtf|odt|odp)$'
    $lastFile = $null
    foreach ($it in $Items) {
        if ($it.kind -eq 'file' -and [string]$it.fileName -match $printable) { $lastFile = $it }
        elseif ($it.kind -eq 'printout' -and $lastFile) { $it.likelySourceFileId = $lastFile.id; $it.likelySourceFileName = $lastFile.fileName }
    }
}

function Get-NcpBounds($Items) {
    $minX = 0.0; $minY = 0.0; $maxX = 0.0; $maxY = 0.0
    foreach ($it in $Items) {
        if ($it.kind -eq 'outline') { continue }
        $minX = [Math]::Min($minX, $it.x); $minY = [Math]::Min($minY, $it.y)
        $maxX = [Math]::Max($maxX, $it.x + $it.w); $maxY = [Math]::Max($maxY, $it.y + $it.h)
    }
    return [ordered]@{ x = $minX; y = $minY; w = [Math]::Round($maxX - $minX, 2); h = [Math]::Round($maxY - $minY, 2) }
}

function Get-NcpOverlaps($Items, $Rect) {
    # Items whose box intersects $Rect (@{x,y,w,h}).
    $hits = @()
    foreach ($it in $Items) {
        if ($it.kind -in 'outline', 'title') { continue }
        if ($it.x -lt $Rect.x + $Rect.w -and $it.x + $it.w -gt $Rect.x -and $it.y -lt $Rect.y + $Rect.h -and $it.y + $it.h -gt $Rect.y) { $hits += $it }
    }
    return $hits   # unrolled on purpose: callers wrap with @() and pipe item by item
}
