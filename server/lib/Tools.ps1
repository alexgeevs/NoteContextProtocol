# Copyright (C) 2026 Alex Sergeev
# SPDX-License-Identifier: AGPL-3.0-or-later
# MCP tool definitions and handlers (read side).

function New-NcpSchema($Properties, [string[]]$Required = @()) {
    return [ordered]@{ type = 'object'; properties = $Properties; required = $Required; additionalProperties = $false }
}

$script:NcpTools = @(
    [ordered]@{
        name = 'list_notebooks'
        description = 'List open OneNote notebooks with their section groups and sections (IDs, names, paths). Only locations the configuration allows are shown. Use the IDs with list_pages, search_pages and sync.'
        inputSchema = New-NcpSchema ([ordered]@{})
    },
    [ordered]@{
        name = 'list_pages'
        description = 'List the pages of one section in order, with page level (1 = top level, 2+ = subpage), last-modified time and IDs.'
        inputSchema = New-NcpSchema ([ordered]@{ section_id = @{ type = 'string'; description = 'Section ID from list_notebooks.' } }) @('section_id')
    },
    [ordered]@{
        name = 'search_pages'
        description = "Search page text using OneNote's own index (typed text, OCR of images and, where OneNote has recognised it, handwriting). By default the words may appear anywhere on a page, so multi-word searches over a whole notebook can hit unrelated pages: narrow with scope_id (notebook, section group or section) and/or match='phrase' (the exact words together). Each hit includes a snippet showing where it matched."
        inputSchema = New-NcpSchema ([ordered]@{
            query = @{ type = 'string' }
            scope_id = @{ type = 'string'; description = 'Notebook, section group or section ID to search within (default: everything readable).' }
            match = @{ type = 'string'; enum = @('all_words', 'phrase', 'any_word'); description = 'all_words (default, OneNote''s behaviour: every word somewhere on the page), phrase (the words next to each other, in order), any_word (at least one word).' }
        }) @('query')
    },
    [ordered]@{
        name = 'sync'
        description = 'Ask OneNote to sync a notebook, section or page with the cloud now (for example after the user wrote on another device). Syncing also happens automatically the first time a notebook is used in a session.'
        inputSchema = New-NcpSchema ([ordered]@{ id = @{ type = 'string'; description = 'Notebook, section or page ID.' } }) @('id')
    },
    [ordered]@{
        name = 'read_page'
        description = 'Page manifest: every item on the page (typed text boxes, images, PDF printout pages, attachments, ink drawings, tables) with its position and size in page points (1/72 inch, origin top-left). Includes ink statistics (colours, thinnest pen width, highlighter rectangles) and which items overlap ink. Content flowed inside a text box is marked layout="flow-estimated". Start here, then use print_page, render_area, export_page_files or get_page_text.'
        inputSchema = New-NcpSchema ([ordered]@{ page_id = @{ type = 'string' }; include_ink_items = @{ type = 'boolean'; description = 'List every ink drawing individually (default false: summarised).' } }) @('page_id')
    },
    [ordered]@{
        name = 'get_page_text'
        description = 'Typed text of the page as plain text, ordered top to bottom by the y coordinate of each text box (then left to right). Does not include handwriting; use print_page/render_area to read ink.'
        inputSchema = New-NcpSchema ([ordered]@{ page_id = @{ type = 'string' } }) @('page_id')
    },
    [ordered]@{
        name = 'export_page_files'
        description = 'Save the page attachments (original files such as PDFs), images and PDF printout page images to a local folder, with each one''s position on the page. Files that are not yet downloaded to this computer are reported as unavailable.'
        inputSchema = New-NcpSchema ([ordered]@{ page_id = @{ type = 'string' }; kinds = @{ type = 'array'; items = @{ type = 'string'; enum = @('file', 'image', 'printout') }; description = 'Default: all three.' } }) @('page_id')
    },
    [ordered]@{
        name = 'print_page'
        description = 'Render the whole page as the user sees it (images, printouts, typed text, attachments and handwriting in its real colours and pen widths). Returns an overview image with a coordinate grid (page points) and item boxes, plus overlapping high-resolution tiles sized so the thinnest pen stroke stays legible. Use the grid to choose coordinates for render_area or for writing.'
        inputSchema = New-NcpSchema ([ordered]@{
            page_id = @{ type = 'string' }
            grid = @{ type = 'boolean'; description = 'Draw coordinate grid (default true).' }
            boxes = @{ type = 'boolean'; description = 'Outline and number non-ink items on the overview (default true).' }
            inline = @{ type = 'string'; enum = @('overview', 'all', 'none'); description = 'Which images to return inline (default overview; all files are always saved to disk).' }
        }) @('page_id')
    },
    [ordered]@{
        name = 'render_area'
        description = 'Render one rectangle of the page (page points). Returns two images: everything in the area, and ink only (handwriting and highlighter, real colours and widths, white background). Choose dpi or zoom for more detail; by default the long edge is fitted to the model image limit.'
        inputSchema = New-NcpSchema ([ordered]@{
            page_id = @{ type = 'string' }
            x = @{ type = 'number' }; y = @{ type = 'number' }; w = @{ type = 'number' }; h = @{ type = 'number' }
            dpi = @{ type = 'number'; description = 'Explicit resolution (overrides zoom).' }
            zoom = @{ type = 'number'; description = 'Multiplier on the automatic resolution (default 1).' }
            grid = @{ type = 'boolean'; description = 'Draw coordinate grid (default true).' }
            inline = @{ type = 'boolean'; description = 'Return the images inline (default true).' }
        }) @('page_id', 'x', 'y', 'w', 'h')
    }
)

# ---------- helpers ----------

function Get-NcpAccessiblePage([string]$PageId) {
    $index = Get-NcpLocationIndex
    $loc = $index[$PageId]
    if (-not $loc -or $loc.kind -ne 'page') { throw "Page not found: $PageId (use list_pages to get page IDs)." }
    $perm = Get-NcpPermission $script:Config $loc.notebook $loc.section
    if (-not $perm.read) { throw 'This location is not readable under the current configuration.' }
    Invoke-NcpAutoSync $loc.notebookId
    return $loc
}

function Invoke-NcpAutoSync([string]$NotebookId) {
    if ($script:Config.syncOnFirstUse -and -not $script:SyncedIds.ContainsKey($NotebookId)) {
        try { Invoke-NcpSync $NotebookId } catch { Write-NcpLog "auto-sync failed: $_" }
    }
}

function Get-NcpOutFolder($Loc, [string]$Purpose) {
    $safe = ($Loc.name -replace '[^\w\- ]', '_').Trim(); if (-not $safe) { $safe = 'page' }
    if ($safe.Length -gt 40) { $safe = $safe.Substring(0, 40) }
    $sha = [Security.Cryptography.SHA1]::Create()
    $hash = (($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Loc.id)) | Select-Object -First 4 | ForEach-Object { $_.ToString('x2') }) -join '')
    $dir = Join-Path $script:Config.outputDir ("{0}-{1}\{2}-{3}" -f $safe, $hash, $Purpose, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    [void][IO.Directory]::CreateDirectory($dir)
    return $dir
}

function Get-NcpItemSummary($Item) {
    $o = [ordered]@{}
    foreach ($k in 'id', 'kind', 'x', 'y', 'w', 'h', 'z', 'layout', 'fileName', 'printoutPage', 'likelySourceFileName', 'alt', 'listMarker', 'parentId', 'recognizedText', 'lastModified', 'author') {
        if ($Item.Contains($k) -and $null -ne $Item[$k] -and "$($Item[$k])" -ne '') { $o[$k] = $Item[$k] }
    }
    if ($Item.kind -in 'text', 'title') { $t = [string]$Item.text; $o.text = if ($t.Length -gt 300) { $t.Substring(0, 300) + '...' } else { $t } }
    if ($o.Contains('alt') -and $o.alt.Length -gt 160) { $o.alt = $o.alt.Substring(0, 160) + '...' }
    return $o
}

function Get-NcpTileDpi($Stats) {
    $r = $script:Config.render
    $dpi = 200.0
    if ($Stats.minStrokePt) { $dpi = [double]$r.minStrokePx * 72.0 / [double]$Stats.minStrokePt }
    return [Math]::Min([double]$r.maxDpi, [Math]::Max([double]$r.minDpi, [Math]::Max(200.0, $dpi)))
}

function Get-NcpPageRect($Model) {
    $m = [double]$script:Config.render.marginPt
    $b = $Model.bounds
    return @{ x = [Math]::Min(0, $b.x - $m); y = [Math]::Min(0, $b.y - $m); w = $b.w + 2 * $m + [Math]::Max(0, $b.x); h = $b.h + 2 * $m + [Math]::Max(0, $b.y) }
}

function New-NcpImageContent([string]$Path) {
    return [ordered]@{ type = 'image'; mimeType = 'image/png'; data = [Convert]::ToBase64String([IO.File]::ReadAllBytes($Path)) }
}

# ---------- handlers ----------

function Invoke-NcpTool([string]$Name, $Arguments) {
    Update-NcpConfigIfChanged
    switch ($Name) {
        'list_notebooks' { return Invoke-NcpListNotebooks }
        'list_pages' { return Invoke-NcpListPages (Get-NcpArg $Arguments 'section_id') }
        'search_pages' { return Invoke-NcpSearch (Get-NcpArg $Arguments 'query') (Get-NcpArg $Arguments 'scope_id' '') ([string](Get-NcpArg $Arguments 'match' 'all_words')) }
        'sync' { $id = [string](Get-NcpArg $Arguments 'id'); $l = (Get-NcpLocationIndex)[$id]; $ok = $l -and ((Get-NcpPermission $script:Config $l.notebook $l.section).read -or ($l.kind -eq 'notebook' -and @((Get-NcpLocationIndex).Values | Where-Object { $_.kind -eq 'section' -and $_.notebook -eq $l.notebook -and (Get-NcpPermission $script:Config $_.notebook $_.section).read }).Count)); if (-not $ok) { throw 'Unknown or hidden location id.' }; Invoke-NcpSync $id; return @{ text = (ConvertTo-NcpJson @{ synced = $id; note = 'OneNote syncs in the background; large changes may take a moment to arrive.' }) } }
        'read_page' { return Invoke-NcpReadPage (Get-NcpArg $Arguments 'page_id') ((Get-NcpBool $Arguments 'include_ink_items' $false)) }
        'get_page_text' { return Invoke-NcpPageText (Get-NcpArg $Arguments 'page_id') }
        'export_page_files' { return Invoke-NcpExportFiles (Get-NcpArg $Arguments 'page_id') (Get-NcpArg $Arguments 'kinds' @('file', 'image', 'printout')) }
        'print_page' { return Invoke-NcpPrintPage $Arguments }
        'render_area' { return Invoke-NcpRenderArea $Arguments }
        'create_section' { return Invoke-NcpCreateSection $Arguments }
        'create_page' { return Invoke-NcpCreatePage $Arguments }
        'insert_pdf' { return Invoke-NcpInsertPdf $Arguments }
        'insert_file' { return Invoke-NcpInsertFile $Arguments }
        'insert_image' { return Invoke-NcpInsertImage $Arguments }
        'insert_text' { return Invoke-NcpInsertText $Arguments }
        'delete_inserted' { return Invoke-NcpDeleteInserted $Arguments }
        'delete_content' { return Invoke-NcpDeleteContent $Arguments }
        'list_changes' { return Invoke-NcpListChanges $Arguments }
        default { throw "Unknown tool: $Name" }
    }
}

function Invoke-NcpListNotebooks {
    $doc = Get-NcpHierarchyXml '' 3
    $ns = New-NcpNs $doc
    $result = @()
    foreach ($nb in $doc.SelectNodes('//one:Notebook', $ns)) {
        $nbPerm = Get-NcpPermission $script:Config $nb.name ''
        $sections = @()
        foreach ($sec in $nb.SelectNodes('.//one:Section', $ns)) {
            if ($sec.isInRecycleBin -eq 'true') { continue }
            $groups = @(); $p = $sec.ParentNode
            while ($p -and $p.LocalName -eq 'SectionGroup') { $groups = , $p.name + $groups; $p = $p.ParentNode }
            if ($groups -contains 'OneNote_RecycleBin') { continue }
            $path = (@($groups) + $sec.name) -join '/'
            $perm = Get-NcpPermission $script:Config $nb.name $path
            if (-not $perm.read) { continue }
            $sections += [ordered]@{ id = $sec.ID; name = $sec.name; path = $path; writeOperations = @($perm.write); readOnly = ($sec.readOnly -eq 'true'); locked = ($sec.locked -eq 'true') }
        }
        if (-not $nbPerm.read -and $sections.Count -eq 0) { continue }
        $result += [ordered]@{ id = $nb.ID; name = $nb.name; location = $nb.path; sections = $sections }
    }
    return @{ text = (ConvertTo-NcpJson @{ notebooks = $result }) }
}

function Invoke-NcpListPages([string]$SectionId) {
    $index = Get-NcpLocationIndex
    $sec = $index[$SectionId]
    if (-not $sec -or $sec.kind -ne 'section') { throw "Section not found: $SectionId" }
    if (-not (Get-NcpPermission $script:Config $sec.notebook $sec.section).read) { throw 'This section is not readable under the current configuration.' }
    Invoke-NcpAutoSync $sec.notebookId
    $pages = @($index.Values | Where-Object { $_.kind -eq 'page' -and $_.sectionId -eq $SectionId } | Sort-Object { $_.order } | ForEach-Object {
            [ordered]@{ id = $_.id; title = $_.name; level = $_.level; order = $_.order; created = $_.node.dateTime; lastModified = $_.node.lastModifiedTime }
        })
    return @{ text = (ConvertTo-NcpJson @{ section = $sec.section; notebook = $sec.notebook; pages = $pages }) }
}

function Get-NcpSearchableText([string]$PageId) {
    # Typed text, image OCR text and recognised handwriting of a page, as one plain string.
    $doc = Get-NcpPageXml $PageId
    $ns = New-NcpNs $doc
    $parts = New-Object System.Collections.Generic.List[string]
    $t = $doc.DocumentElement.GetAttribute('name'); if ($t) { $parts.Add($t) }
    foreach ($n in $doc.SelectNodes('//one:T', $ns)) { $parts.Add((ConvertFrom-NcpOneNoteHtml $n.InnerText)) }
    foreach ($n in $doc.SelectNodes('//one:OCRText', $ns)) { $parts.Add($n.InnerText) }
    foreach ($n in $doc.SelectNodes('//*[@recognizedText]')) { $parts.Add($n.GetAttribute('recognizedText')) }
    return (($parts -join ' ') -replace '\s+', ' ')
}

function Get-NcpSnippet([string]$Text, [string[]]$Terms) {
    foreach ($term in $Terms) {
        $i = $Text.IndexOf($term, [StringComparison]::OrdinalIgnoreCase)
        if ($i -ge 0) {
            $a = [Math]::Max(0, $i - 60); $b = [Math]::Min($Text.Length, $i + $term.Length + 60)
            return ($(if ($a -gt 0) { '...' } else { '' }) + $Text.Substring($a, $b - $a) + $(if ($b -lt $Text.Length) { '...' } else { '' }))
        }
    }
    return $null
}

function Invoke-NcpSearch([string]$Query, [string]$ScopeId, [string]$Match = 'all_words') {
    if ($Match -notin 'all_words', 'phrase', 'any_word') { throw "match must be all_words, phrase or any_word." }
    $words = @($Query -split '\s+' | Where-Object { $_ })
    if (-not $words.Count) { throw 'query is empty.' }
    # OneNote's FindPages matches pages containing all the words anywhere. any_word unions one
    # search per word; phrase post-filters on the page's own text (typed, OCR, recognised ink).
    $queries = if ($Match -eq 'any_word') { $words } else { @($Query) }
    $index = Get-NcpLocationIndex
    $found = [ordered]@{}
    foreach ($q in $queries) {
        $doc = Find-NcpPagesXml $ScopeId $q
        $ns = New-NcpNs $doc
        foreach ($pg in $doc.SelectNodes('//one:Page', $ns)) {
            if ($found.Contains($pg.ID)) { continue }
            $loc = $index[$pg.ID]
            if (-not $loc) { continue }
            if (-not (Get-NcpPermission $script:Config $loc.notebook $loc.section).read) { continue }
            $found[$pg.ID] = [ordered]@{ id = $pg.ID; title = $pg.name; notebook = $loc.notebook; section = $loc.section; lastModified = $pg.lastModifiedTime }
        }
    }
    $hits = @(); $dropped = 0
    foreach ($h in $found.Values) {
        $text = ''; try { $text = Get-NcpSearchableText $h.id } catch { }
        if ($Match -eq 'phrase') {
            $norm = ($Query -replace '\s+', ' ').Trim()
            if ($text.IndexOf($norm, [StringComparison]::OrdinalIgnoreCase) -lt 0) { $dropped++; continue }
            $h.snippet = Get-NcpSnippet $text @($norm)
        } else {
            $h.snippet = Get-NcpSnippet $text $words
            if (-not $h.snippet) { $h.snippet = '(matched in content this server cannot read as text, e.g. OneNote''s own ink recognition)' }
        }
        $hits += $h
    }
    $result = [ordered]@{ query = $Query; match = $Match; scope = $(if ($ScopeId) { $ScopeId } else { 'all readable notebooks' }); results = $hits
        note = "OneNote's index covers typed text and OCR; handwriting is only found where OneNote recognised it." }
    if ($dropped) { $result.phraseFilteredOut = "$dropped page(s) had all the words but not together as a phrase." }
    return @{ text = (ConvertTo-NcpJson $result) }
}

function Get-NcpModelFor([string]$PageId) {
    $doc = Get-NcpPageXml $PageId
    return Get-NcpPageModel $doc
}

function Invoke-NcpReadPage([string]$PageId, [bool]$IncludeInk) {
    $loc = Get-NcpAccessiblePage $PageId
    $model = Get-NcpModelFor $PageId
    $stats = Get-NcpInkStats $PageId $model
    $items = @(); $inkCount = 0; $inkBox = $null
    foreach ($it in $model.items) {
        if ($it.kind -eq 'ink') {
            $inkCount++
            if ($null -eq $inkBox) { $inkBox = @{ x1 = $it.x; y1 = $it.y; x2 = $it.x + $it.w; y2 = $it.y + $it.h } }
            else { $inkBox.x1 = [Math]::Min($inkBox.x1, $it.x); $inkBox.y1 = [Math]::Min($inkBox.y1, $it.y); $inkBox.x2 = [Math]::Max($inkBox.x2, $it.x + $it.w); $inkBox.y2 = [Math]::Max($inkBox.y2, $it.y + $it.h) }
            if (-not $IncludeInk) { continue }
        }
        $sum = Get-NcpItemSummary $it
        if ($it.kind -in 'image', 'printout', 'table', 'text', 'file') {
            $under = @(Get-NcpOverlaps $model.items $it | Where-Object { $_.kind -eq 'ink' })
            if ($under.Count) { $sum.inkOverlapping = $under.Count }
        }
        $items += $sum
    }
    $inkSummary = [ordered]@{ drawings = $inkCount; thinnestPenPt = $(if ($stats.minStrokePt) { [Math]::Round($stats.minStrokePt, 3) } else { $null }); colors = $stats.colors; highlights = $stats.highlights }
    if ($inkBox) { $inkSummary.area = [ordered]@{ x = [Math]::Round($inkBox.x1, 1); y = [Math]::Round($inkBox.y1, 1); w = [Math]::Round($inkBox.x2 - $inkBox.x1, 1); h = [Math]::Round($inkBox.y2 - $inkBox.y1, 1) } }
    $result = [ordered]@{
        page = [ordered]@{ id = $PageId; title = $model.title; notebook = $loc.notebook; section = $loc.section; level = $loc.level; lastModified = $model.lastModified }
        units = $model.units; contentBounds = $model.bounds; ink = $inkSummary; items = $items
        notes = @('Positions marked flow-estimated are computed from text-box flow and may be a few points off; absolute positions are exact.')
    }
    return @{ text = (ConvertTo-NcpJson $result) }
}

function Invoke-NcpPageText([string]$PageId) {
    $loc = Get-NcpAccessiblePage $PageId
    $model = Get-NcpModelFor $PageId
    $blocks = @($model.items | Where-Object { $_.kind -in 'outline', 'title' -and $_.text } | Sort-Object @{ e = { [Math]::Round($_.y) } }, @{ e = { $_.x } })
    $out = @(); foreach ($b in $blocks) { $out += [ordered]@{ id = $b.id; kind = $b.kind; x = $b.x; y = $b.y; text = $b.text } }
    $plain = ($out | ForEach-Object { $_.text }) -join "`n`n"
    return @{ text = (ConvertTo-NcpJson @{ page = $model.title; blocks = $out; text = $plain }) }
}

function Invoke-NcpExportFiles([string]$PageId, $Kinds) {
    $loc = Get-NcpAccessiblePage $PageId
    $model = Get-NcpModelFor $PageId
    $dir = Get-NcpOutFolder $loc 'files'
    $files = @(); $n = 0
    foreach ($it in $model.items) {
        if ($Kinds -notcontains $it.kind -and -not ($it.kind -eq 'media' -and $Kinds -contains 'file')) { continue }
        $n++
        $entry = Get-NcpItemSummary $it
        if ($it.kind -in 'file', 'media') {
            $name = '{0:D3}-{1}' -f $n, ($it.fileName -replace '[\\/:*?"<>|]', '_')
            if ($it.pathCache -and (Test-Path -LiteralPath $it.pathCache)) {
                Copy-Item -LiteralPath $it.pathCache -Destination (Join-Path $dir $name)
                $entry.path = Join-Path $dir $name; $entry.bytes = (Get-Item -LiteralPath $entry.path).Length
            } else { $entry.unavailable = 'Attachment not downloaded to this computer yet (sync pending).' }
        } else {
            $bin = Get-NcpItemBinary $PageId $it
            if ($bin.error) { $entry.unavailable = $bin.error.message }
            else {
                $ext = if ($bin.bytes.Length -gt 3 -and $bin.bytes[0] -eq 0xFF -and $bin.bytes[1] -eq 0xD8) { 'jpg' } elseif ($bin.bytes[0] -eq 0x89) { 'png' } else { 'bin' }
                $name = '{0:D3}-{1}{2}.{3}' -f $n, $it.kind, $(if ($it.printoutPage) { "-p$([int]$it.printoutPage + 1)" } else { '' }), $ext
                [IO.File]::WriteAllBytes((Join-Path $dir $name), $bin.bytes)
                $entry.path = Join-Path $dir $name; $entry.bytes = $bin.bytes.Length
                try { $bmp = New-NcpBitmapFromBytes $bin.bytes; $entry.pixels = "$($bmp.PixelWidth)x$($bmp.PixelHeight)"; if ($it.w -gt 0) { $entry.effectiveDpi = [Math]::Round($bmp.PixelWidth / $it.w * 72) } } catch { }
            }
        }
        $files += $entry
    }
    return @{ text = (ConvertTo-NcpJson @{ page = $model.title; folder = $dir; files = $files }) }
}

function Invoke-NcpPrintPage($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $grid = (Get-NcpBool $Arguments 'grid' $true); $boxes = (Get-NcpBool $Arguments 'boxes' $true)
    $inline = [string](Get-NcpArg $Arguments 'inline' 'overview')
    $loc = Get-NcpAccessiblePage $pageId
    $model = Get-NcpModelFor $pageId
    $stats = Get-NcpInkStats $pageId $model
    $r = $script:Config.render
    $rect = Get-NcpPageRect $model
    $dir = Get-NcpOutFolder $loc 'print'
    $maxEdge = [double]$r.maxImageEdge
    # Overview: whole page in one image if that stays readable (>= 60 dpi); otherwise
    # full-width horizontal bands, top to bottom.
    $fitDpi = $maxEdge * 72.0 / [Math]::Max($rect.w, $rect.h)
    $overviewDpi = [Math]::Min($maxEdge * 72.0 / $rect.w, [Math]::Max($fitDpi, 60.0))
    $bandPt = $maxEdge * 72.0 / $overviewDpi
    $bands = [Math]::Max(1, [Math]::Ceiling($rect.h / $bandPt - 0.001))
    $overviews = @()
    for ($i = 0; $i -lt $bands; $i++) {
        $band = @{ x = $rect.x; y = $rect.y + $i * $bandPt; w = $rect.w; h = [Math]::Min($bandPt, $rect.y + $rect.h - ($rect.y + $i * $bandPt)) }
        $name = if ($bands -eq 1) { 'overview.png' } else { 'overview-{0}-of-{1}.png' -f ($i + 1), $bands }
        $overviews += Invoke-NcpRender -PageId $pageId -Model $model -Rect $band -Dpi $overviewDpi -OutPath (Join-Path $dir $name) -Grid:$grid -Boxes:$boxes -GridStep $r.gridStepPt
    }
    # Tiles: equal-sized, overlapping, at the resolution the thinnest pen stroke needs.
    $tileDpi = Get-NcpTileDpi $stats
    $tilePt = $maxEdge * 72.0 / $tileDpi
    $overlap = [Math]::Min([double]$r.tileOverlapPt, $tilePt / 4)
    $tiles = @()
    if ($tileDpi -gt $overviewDpi * 1.15) {
        $cols = [Math]::Max(1, [Math]::Ceiling(($rect.w - $overlap) / ($tilePt - $overlap) - 0.001))
        $rows = [Math]::Max(1, [Math]::Ceiling(($rect.h - $overlap) / ($tilePt - $overlap) - 0.001))
        $tw = ($rect.w + ($cols - 1) * $overlap) / $cols; $th = ($rect.h + ($rows - 1) * $overlap) / $rows
        for ($row = 0; $row -lt $rows; $row++) {
            for ($col = 0; $col -lt $cols; $col++) {
                $t = @{ x = $rect.x + $col * ($tw - $overlap); y = $rect.y + $row * ($th - $overlap); w = $tw; h = $th }
                $res = Invoke-NcpRender -PageId $pageId -Model $model -Rect $t -Dpi $tileDpi -OutPath (Join-Path $dir ('tile-r{0:D2}-c{1:D2}.png' -f ($row + 1), ($col + 1))) -Grid:$grid -GridStep $r.gridStepPt
                $res.row = $row + 1; $res.col = $col + 1
                $tiles += $res
            }
        }
    }
    $allMissing = @($overviews | ForEach-Object { $_.missingItems } | Where-Object { $_ } | Select-Object -Unique)
    $overview = @{ missingItems = $allMissing }
    $summary = [ordered]@{
        page = $model.title; folder = $dir; units = $model.units
        overview = $overviews
        tiles = $tiles
        tileDpi = [Math]::Round($tileDpi, 1)
        why = $(if ($stats.minStrokePt) { "Thinnest pen stroke is $([Math]::Round($stats.minStrokePt,2)) pt; tiles render it at >= $($r.minStrokePx) px." } else { 'No ink on this page.' })
        notes = @('Coordinates on the grid are page points. Use render_area for a closer look at any rectangle.')
    }
    if ($overview.missingItems.Count) { $summary.notes += "$($overview.missingItems.Count) item(s) are not downloaded to this computer yet and are drawn as grey placeholders." }
    $images = @()
    if ($inline -in 'overview', 'all') { $images += @($overviews | ForEach-Object { $_.path }) }
    if ($inline -eq 'all') { $images += @($tiles | ForEach-Object { $_.path }) }
    return @{ text = (ConvertTo-NcpJson $summary); images = $images }
}

function Invoke-NcpRenderArea($Arguments) {
    $pageId = Get-NcpArg $Arguments 'page_id'
    $rect = @{ x = [double](Get-NcpArg $Arguments 'x'); y = [double](Get-NcpArg $Arguments 'y'); w = [double](Get-NcpArg $Arguments 'w'); h = [double](Get-NcpArg $Arguments 'h') }
    if ($rect.w -le 0 -or $rect.h -le 0) { throw 'w and h must be positive (page points).' }
    $grid = (Get-NcpBool $Arguments 'grid' $true); $inline = (Get-NcpBool $Arguments 'inline' $true)
    $loc = Get-NcpAccessiblePage $pageId
    $model = Get-NcpModelFor $pageId
    $r = $script:Config.render
    $dpi = [double](Get-NcpArg $Arguments 'dpi' 0)
    if ($dpi -le 0) {
        $dpi = [double]$r.maxImageEdge * 72.0 / [Math]::Max($rect.w, $rect.h)
        $dpi = $dpi * [double](Get-NcpArg $Arguments 'zoom' 1)
    }
    $dpi = [Math]::Min(1200, [Math]::Max(36, $dpi))
    $dir = Get-NcpOutFolder $loc ('area-{0}-{1}-{2}x{3}' -f [int]$rect.x, [int]$rect.y, [int]$rect.w, [int]$rect.h)
    $all = Invoke-NcpRender -PageId $pageId -Model $model -Rect $rect -Dpi $dpi -OutPath (Join-Path $dir 'all.png') -Grid:$grid -GridStep $r.gridStepPt
    $ink = Invoke-NcpRender -PageId $pageId -Model $model -Rect $rect -Dpi $dpi -OutPath (Join-Path $dir 'ink-only.png') -InkOnly -Grid:$grid -GridStep $r.gridStepPt
    $inside = @(Get-NcpOverlaps $model.items $rect | ForEach-Object { Get-NcpItemSummary $_ } | Where-Object { $_.kind -ne 'ink' })
    $inkCount = @(Get-NcpOverlaps $model.items $rect | Where-Object { $_.kind -eq 'ink' }).Count
    $summary = [ordered]@{ page = $model.title; folder = $dir; area = $all.area; dpi = $all.dpi; all = $all; inkOnly = $ink; itemsInArea = $inside; inkDrawingsInArea = $inkCount }
    if ([Math]::Max($all.widthPx, $all.heightPx) -gt [double]$r.maxImageEdge) { $summary.note = 'Images exceed the usual model image size; the client may downscale them. Use a smaller area for more detail.' }
    $images = if ($inline) { @($all.path, $ink.path) } else { @() }
    return @{ text = (ConvertTo-NcpJson $summary); images = $images }
}
