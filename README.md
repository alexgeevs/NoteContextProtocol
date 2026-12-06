# NoteContextProtocol
A MCP (Model Context Protocol) for OneNote, fixing issues with the official Microsoft version.

NCP lets AI apps (Claude, ChatGPT/Codex, or any [MCP](https://modelcontextprotocol.io) client) read
and write **OneNote** through the OneNote desktop app on Windows.

The official OneNote connectors go through Microsoft Graph. However, NCP improves the following areas:

- **Handwriting:** real pen colours and widths, sharp enough to read the thinnest pen.
- **Layout:** the exact position of everything on the page.
- **Images and PDFs:** high resolution, not modified.
- **Careful writing:** a backup first, no overlaps or duplicates, and before/after pictures of
  every change.

Working as of 05/12/2026, for both reading and writing pages.

Most of the code is AI GENERATED!!! Be careful. While I can confirm it does work, and that several agents have done a red team pass of it, I cannot guarantee anything.


_Section of README by LLM:_
## What it can do
**Read:** list notebooks, sections and pages; search (typed text, handwriting and text in images);
read a page's text and layout; see a page as pictures, or zoom into any part; save attachments.

**Write:** create sections and pages; insert PDFs (as an attachment and as page images), files,
images and text at chosen positions; remove what it inserted. Deleting anything else is off unless
you allow it.

## Safety
- **You decide** what the AI can see and change, per notebook or section, in the settings window.
- **Handwriting is never moved or changed.** Covering or deleting it needs your OK in a window on
  your PC, every time.
- **Every change is backed up and logged,** with before and after pictures.
- **Deleting is off** except for what NCP itself added, unless you switch on *Delete anything*
  for a place (you type a confirmation). Deleted pages go to OneNote's recycle bin.
- **Files only from your own folders** (Downloads, Desktop, Documents, Pictures, or NCP's inbox),
  so an AI cannot copy private files into a notebook.
- **Local only.** Nothing is opened to the network.

## Setup
You need Windows with the OneNote desktop app (Microsoft 365), signed in. There is nothing to
install. You can also ask your AI app to set it up by pointing it at [AGENTS.md](AGENTS.md).

1. **Download** this repository (*Code → Download ZIP*), for example to `C:\Code\NCP`. Before
   extracting, right-click the ZIP → *Properties* → tick *Unblock*.
2. **Choose what the AI may do.** Open a terminal in the NCP folder and run:
   ```
   powershell -ExecutionPolicy Bypass -STA -File tools\NcpSettings.ps1
   ```
   We suggest *Read only* everywhere, and writing in one test section to start with. The
   *Change log* tab shows everything an AI has changed.
3. **Connect your AI app.**
   - **Claude Code:** start Claude Code in the NCP folder; it finds the server by itself.
   - **Codex app or CLI:**
     ```
     codex mcp add onenote -- powershell -NoProfile -ExecutionPolicy Bypass -STA -File "C:\Code\NCP\server\ncp-server.ps1"
     ```
   - **Claude Desktop:** *Settings → Developer → Edit Config*, and add:
     ```json
     { "mcpServers": { "onenote": { "command": "powershell",
         "args": ["-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", "C:\\Code\\NCP\\server\\ncp-server.ps1"] } } }
     ```
4. **Try it.** Restart the app and ask: *"List my OneNote notebooks."*

`-ExecutionPolicy Bypass` lets Windows run these scripts for that one run only; it changes no
settings. Something not working? See the troubleshooting table in [AGENTS.md](AGENTS.md).

## How it works
NCP is written in Windows PowerShell 5.1 and uses the OneNote desktop app's COM API. It decodes
handwriting with WPF, redraws pages itself, and renders PDFs with Windows' built-in PDF engine.
The research behind it is in `docs/`.

```
server/   the MCP server        tools/   settings window, notebook backup
config/   example settings      tests/   smoke test
docs/     research notes        spikes/  early experiments
```


_End of LLM README section_
#####
## Contributing
I do believe that helpful contributions will be beneficial.

## Licence
Copyright (C) 2026 Alex Sergeev. NCP is free software under the
[GNU Affero General Public License v3.0 or later](LICENSE). You may use, study, change and share it.

NCP (not to be confused with MCP, although NCP is an MCP), is an independent project and is not affiliated with or endorsed by Microsoft. OneNote is a
trademark of Microsoft Corporation.
There is ABSOLUTELY NO WARRANTY!!! Be very careful of prompt injection in your notes, as well as elsewhere. Set permissions only as needed, and have it offline unless you know what you are doing.
