# NCP
A context protocol for OneNote, fixing issues with the official microsoft version.

NCP is an MCP server that reads OneNote through the **desktop app** (COM API), so it sees
what the official connector cannot: **handwriting (ink strokes with real colours and pen
widths), exact positions of every item, and full-resolution images and printouts**.

Status: **read and write sides working** (v0.2). Writes: create sections/pages, insert PDFs (attachment + exact-dpi printouts), files, images and text at chosen coordinates, with page backups, a change log and before/after images of the whole change.

## Requirements
- Windows with OneNote for Microsoft 365 / 2016 desktop, signed in, with the notebooks open.
- Windows PowerShell 5.1 (built into Windows). Nothing to compile or install. This was
  chosen because Smart App Control blocks unsigned compiled code; see `docs/findings-desktop-com.md`.

## Tools
| Tool | What it does |
|---|---|
| `list_notebooks` | Notebooks → section groups → sections, with IDs and allowed write operations |
| `list_pages` | Pages of a section in order, with subpage level |
| `search_pages` | OneNote's own search (typed text, image OCR, recognised handwriting); `scope_id` narrows to a notebook/section, `match` = all_words / phrase / any_word; hits include a snippet |
| `sync` | Sync a notebook/section/page now (also automatic on first use per notebook) |
| `read_page` | Manifest: every item with position/size in page points, ink stats, overlaps |
| `get_page_text` | Typed text ordered top-to-bottom by text-box position |
| `export_page_files` | Save attachments, images and printout page images to disk, with positions |
| `print_page` | Whole page as the user sees it: overview (gridded, items boxed) + sharp tiles sized so the thinnest pen stroke is ≥ 2 px |
| `render_area` | A rectangle of the page: everything, and ink only; choose `dpi` or `zoom` |

Coordinates are OneNote page units: points (1/72 inch) from the page's top-left, y downwards.

## Setup
1. Copy `config/ncp.config.example.json` to `config/ncp.config.json` and edit it
   (output folder; permissions per `Notebook/Section`, last matching rule wins;
   `read: false` hides a location; `write` lists allowed operations, `"*"` for all).
2. Register the server with your MCP client. For Claude Code the repo's `.mcp.json`
   does this; elsewhere use:
   `powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File <repo>\server\ncp-server.ps1`
   (optional `-ConfigPath <file>` or env `NCP_CONFIG`).

## Testing
`tests/Invoke-NcpSmoke.ps1` starts the server and drives it over stdio like a client:
```
powershell.exe -NoProfile -ExecutionPolicy Bypass -File tests\Invoke-NcpSmoke.ps1 -CallJson '[{"name":"list_notebooks","arguments":{}}]'
```

## Docs
- `docs/user-inputs.md`: the user's requirements, verbatim
- `docs/findings-desktop-com.md`: what the desktop COM API can do, with experiments
- `docs/research-unofficial-protocols.md`: Graph InkML, .one file format, FSSHTTP
- `docs/official-onenote-connector-tools.txt`: what the official connector exposes
