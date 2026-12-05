# NoteContextProtocol
A MCP (Model Context Protocol) for OneNote, fixing issues with the official Microsoft version.

NCP is an [MCP](https://modelcontextprotocol.io) server that lets AI models (Claude, ChatGPT/Codex, and
any other MCP client) read and write **OneNote** through the OneNote desktop app on Windows.

The official OneNote connectors go through Microsoft Graph. However, NCP improves the following areas:

- **Handwriting.** Pen strokes with their real colours and widths, rendered sharp enough that the
  thinnest pen stays legible. Highlighter is detected too.
- **Layout.** The exact position of every item on the page, in page points.
- **Full-resolution images and PDF printouts.** No recompression and no squashed slides.
- **Careful writing.** Content goes at coordinates the model chooses. Each write checks for
  overlaps and duplicates, takes a backup first, verifies the result, and returns before and after
  images.

Working as of 05/12/2026, for both reading and writing pages.


####
## What a model can do

### Read
| Tool | What it does |
|---|---|
| `list_notebooks` | Notebooks → section groups → sections, with IDs and the write operations allowed in each |
| `list_pages` | Pages of a section in order, with subpage level |
| `search_pages` | OneNote's own search (typed text, image OCR, recognised handwriting). `scope_id` limits it to a notebook, section group or section. `match` is `all_words`, `phrase` or `any_word`. Each hit includes a snippet |
| `sync` | Sync a notebook, section or page now. This also happens automatically the first time each notebook is used |
| `read_page` | Every item on the page with its position and size, plus pen colours, the thinnest pen width, highlighter, and which items handwriting overlaps |
| `get_page_text` | Typed text in reading order (top to bottom, by text-box position) |
| `export_page_files` | Save attachments, images and printout pages to disk, with their positions |
| `print_page` | The whole page as you see it: a gridded overview plus overlapping high-resolution tiles |
| `render_area` | One rectangle of the page as two images: everything, and handwriting only. Choose `dpi` or `zoom` |

### Write
| Tool | What it does |
|---|---|
| `create_section` | New section. Refuses a name that already exists |
| `create_page` | New page with a title, optionally placed after a given page and/or as a subpage. Refuses duplicate titles |
| `insert_pdf` | The PDF as an attachment **and** its pages as printout images. These default to 300 dpi and keep each PDF page's own shape. Supports page ranges |
| `insert_file` | Attach any file |
| `insert_image` | Insert an image byte-for-byte, with no recompression |
| `insert_text` | A typed text box: paragraphs, bullets, numbering, **bold**, *italic*, `code`, or OneNote HTML |
| `delete_inserted` | Delete only something NCP itself inserted |
| `delete_content` | Delete existing content, pages or sections. **Off unless you switch on *Delete anything*** for that place |
| `list_changes` | The change log |

Coordinates are page points (1/72 inch) measured from the page's top-left corner, with y increasing downwards.

## Safety model
- **Handwriting is never written or moved.** Placing content over ink, or deleting it, needs the
  user's agreement and then a click on *Allow once* in a window on their PC, every time.
- **Files come only from your own folders.** Inserted files must be in Downloads, Desktop,
  Documents, Pictures or NCP's inbox (`importFolders` in the config), never AppData, `.ssh` or
  network paths, so a model cannot copy private files into a synced notebook.
- **Overlaps and duplicates are refused** unless the model says the overlap is intended. It is
  told where free space starts. Files are tracked by SHA-256.
- **Backups.** Every write first saves the page's full XML, including images and ink, then
  records the change in an append-only log. `tools/Backup-NcpNotebooks.ps1` makes a full
  `.onepkg` backup of every open notebook.
- **Deletes are limited to NCP's own insertions,** tracked in a registry, unless you switch on
  *Delete anything* for a notebook or section in the settings window, which asks you to type a
  confirmation. `"*"` never includes it. Deleted pages and sections go to OneNote's recycle bin,
  and whole pages or sections must be named exactly by the model.
- **Permissions per notebook/section** in `config/ncp.config.json`. A location can be hidden,
  read-only, or allow only some write operations.
- **Local only.** The server runs on your PC and talks to its client over stdin/stdout. Nothing
  is exposed to the network.

## Requirements
- Windows with OneNote for Microsoft 365 (desktop), signed in, with your notebooks open.
- Windows PowerShell 5.1, which is built into Windows. There is nothing to install or compile,
  which also keeps it compatible with Smart App Control.

## Setup
You need Windows and the OneNote desktop app, signed in with your notebooks open. Setup takes
about five minutes, and you can ask your AI app to do it for you by pointing it at [AGENTS.md](AGENTS.md).

**1. Download NCP.** Clone this repository, or use *Code → Download ZIP* and extract it somewhere
permanent, such as `C:\Code\NCP`. If you used the ZIP, right-click the ZIP file → *Properties* →
tick *Unblock* before extracting, so that Windows trusts the scripts inside.

**2. About PowerShell's script policy.** Windows blocks PowerShell scripts by default. The commands
below include `-ExecutionPolicy Bypass`, which allows our scripts for that one run only and changes
no setting. (Microsoft does not treat this policy as a security boundary; Smart App Control and
Defender still apply.) If you prefer, turn on *Settings → System → For developers → PowerShell*
once instead, and leave `-ExecutionPolicy Bypass` out.
**3. Choose what the AI may do.** In File Explorer, right-click the NCP folder → *Open in Terminal*,
and run
```
powershell -ExecutionPolicy Bypass -STA -File tools\NcpSettings.ps1
```
A window opens with your notebooks and sections. Set the default (we suggest *Read only*), then
allow writing only where you want it, for example one test section to start with. Press *Save*.
The same window has a *Change log* tab, where you can review everything an AI has changed, with
before and after pictures and the backup taken before each change.

**4. Connect your AI app.**
- **Claude Code:** start Claude Code in the NCP folder. It finds the server by itself
  (`.mcp.json`) and asks you to approve it.
- **Codex app or Codex CLI:** run this once, with your NCP folder in place of `C:\Code\NCP`:
  ```
  codex mcp add onenote -- powershell -NoProfile -ExecutionPolicy Bypass -STA -File "C:\Code\NCP\server\ncp-server.ps1"
  ```
- **Claude Desktop:** *Settings → Developer → Edit Config*, and add:
  ```json
  { "mcpServers": { "onenote": { "command": "powershell",
      "args": ["-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", "C:\\Code\\NCP\\server\\ncp-server.ps1"] } } }
  ```

**5. Try it.** Restart the app and ask: *"List my OneNote notebooks."* Then try *"Print my most
recent page"* to see your handwriting come through.

Something not working? [AGENTS.md](AGENTS.md) has the details and a troubleshooting table.
## How it works
NCP drives the OneNote desktop app's COM API, using the 2013 XML schema. Page XML gives every
item's position. Ink comes as ISF binaries, which are decoded with WPF's `StrokeCollection`. A WPF
compositor redraws the page, including images, printouts, text, attachments and ink. PDFs are
rendered with Windows' built-in `Windows.Data.Pdf`. The `docs/` folder has the research behind
these choices:
- `docs/findings-desktop-com.md`: what the COM API can and cannot do, with experiments.
- `docs/research-unofficial-protocols.md`: Graph InkML, the `.one` file format, and FSSHTTP.
- `docs/official-connector-comparison.md`: what the official connector offers, and what NCP adds.
- `docs/user-inputs.md`: the original requirements.

## Repository layout
```
server/ncp-server.ps1     MCP entry point (stdio JSON-RPC)
server/lib/               COM wrapper, page model, renderer, read tools, write tools
config/                   example configuration (your own config is git-ignored)
tests/                    stdio smoke-test client
tools/                    full-notebook backup script
spikes/                   early experiments, kept for reference
docs/                     research and requirements
```


#####
## Contributing
I do believe that helpful contributions will be beneficial.

## Licence
Copyright (C) 2026 Alex Sergeev. NCP is free software under the
[GNU Affero General Public License v3.0 or later](LICENSE). You may use, study, change and share it.

NCP (not to be confused with MCP, although NCP is an MCP), is an independent project and is not affiliated with or endorsed by Microsoft. OneNote is a
trademark of Microsoft Corporation.
There is ABSOLUTELY NO WARRANTY!!! Be very careful of prompt injection in your notes, as well as elsewhere. Set permissions only as needed, and have it offline unless you know what you are doing.
