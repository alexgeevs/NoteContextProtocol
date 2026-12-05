# Installing NCP (instructions for AI agents)

You are helping a user install NCP, a local MCP server that gives AI models access to OneNote
(including handwriting) through the OneNote desktop app. Follow these steps in order and confirm
each with the user where noted. Do not change anything in the user's notebooks during
installation.

## 1. Check the requirements
- **Windows only.** NCP drives the OneNote desktop app through COM.
- **OneNote for Microsoft 365 (desktop)** must be installed, signed in, and have the user's
  notebooks open. The Windows 10 "OneNote for Windows 10" app is not supported.
- **Windows PowerShell 5.1** (`C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe`).
  It is built into Windows. Do **not** use PowerShell 7 (`pwsh`): OneNote's COM calls fail there
  (its type library is registered in a way .NET's newer COM binder cannot use).
- Nothing needs to be compiled or installed. Do not build .NET code for this project: Smart App
  Control blocks unsigned binaries on many machines.

Quick check that OneNote is reachable (read-only):
```
powershell.exe -NoProfile -STA -Command "$a = New-Object -ComObject OneNote.Application; $x = ''; $a.GetHierarchy('', 2, [ref]$x, 2); ([xml]$x).Notebooks.Notebook | ForEach-Object name"
```
This should print the names of the open notebooks.

## 2. PowerShell script policy
Windows blocks scripts by default (`Restricted`). All commands here pass `-ExecutionPolicy Bypass`,
which applies to that one process only and changes no setting; keep it in the client
configuration too, or the server will not start. If the user prefers to change the policy
instead (*Settings → System → For developers → PowerShell*, i.e. `RemoteSigned` for the current
user), the flag can be dropped; ask them, and never change the machine-wide policy. Code from a
downloaded ZIP may also need `Unblock-File` under `RemoteSigned`.
## 3. Get the code
Clone or download the repository to a folder the user chooses, for example `C:\Code\NCP`.
Below, `<repo>` means that folder.

## 4. Create the configuration
The settings live in `%LOCALAPPDATA%\NCP\ncp.config.json`, outside the code folder, so that an AI
working in the repository cannot change its own permissions. Do not create a config inside the
repository. **Ask the user** where the model may write, and let them set it in the settings window
(it creates the file on *Save*). Until it exists, NCP hides every notebook. To write it by hand
instead, copy `config\ncp.config.example.json` there.
Settings window: `powershell -ExecutionPolicy Bypass -STA -File <repo>\tools\NcpSettings.ps1`. Recommended starting point: everything readable,
and writes allowed in one test section only.
```json
{
  "permissions": [
    { "scope": "*", "read": true, "write": [] },
    { "scope": "My Notebook/Sandbox", "read": true, "write": ["*"] }
  ]
}
```
- `scope` is matched against `Notebook/Section` (section groups included in the path) with `*`
  wildcards. The **last** matching rule wins.
- `read: false` hides a notebook or section completely.
- `write` lists the allowed operations: `create_section`, `create_page`, `insert`,
  `delete_inserted`, or `"*"` for all of these.
- `delete` (deleting existing content, pages and sections) is separate: `"*"` never includes it.
  **Never add it yourself.** The user switches it on in the settings window, which asks them to type a
  confirmation.
- Optional: `importFolders` (folders that files may be inserted from; default Downloads, Desktop,
  Documents, Pictures and `%LOCALAPPDATA%\NCP\inbox`) and `maxImportMB` (default 200).
- Optional: `outputDir`, `backupDir`, `logDir`. These default to folders under `%LOCALAPPDATA%\NCP`.

## 5. Register the server with the user's MCP client
The server command (stdio transport) is:
```
C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "<repo>\server\ncp-server.ps1"
```
Add `-ConfigPath "<file>"` to use a configuration file somewhere else (or set the `NCP_CONFIG`
environment variable). Older installs that have `config\ncp.config.json` in the repository keep
using it until the user moves it to `%LOCALAPPDATA%\NCP`. `-STA` is required.

- **Claude Code:** the repository's `.mcp.json` already registers the server when Claude Code is
  started in `<repo>`. To use it from other folders:
  `claude mcp add onenote --scope user -- powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "<repo>\server\ncp-server.ps1"`
- **Claude Desktop:** add an entry under `mcpServers` in `claude_desktop_config.json`, with
  `command` set to the PowerShell path and `args` set to the remaining arguments.
- **Codex app / Codex CLI:** `codex mcp add onenote -- <the command above>`, or add to
  `%USERPROFILE%\.codex\config.toml`:
  ```toml
  [mcp_servers.onenote]
  command = 'C:\Windows\System32\WindowsPowerShell\v1.0\powershell.exe'
  args = ["-NoProfile", "-ExecutionPolicy", "Bypass", "-STA", "-File", '<repo>\server\ncp-server.ps1']
  startup_timeout_sec = 60
  tool_timeout_sec = 900
  ```
- **Other MCP clients:** any client that can launch a stdio server with the command above.

Do not expose the server to the network. It is designed to run locally, launched by the client.

## 6. Verify
1. Smoke test without a client (read-only):
   ```
   powershell.exe -NoProfile -ExecutionPolicy Bypass -File "<repo>\tests\Invoke-NcpSmoke.ps1" -CallJson '[{"name":"list_notebooks","arguments":{}}]'
   ```
   You should see `initialize`, the list of tools, and the user's notebooks.
2. Restart the MCP client. Ask it to list the OneNote notebooks.
3. Optionally, test a write in the test section only: `create_page`, then `insert_text`, then
   check the before/after images the tool returns.

## 7. Recommend a backup
Before the user lets a model write to real notes, offer to run the full backup (it writes one
`.onepkg` per open notebook to `<repo>\backups\`):
```
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File "<repo>\tools\Backup-NcpNotebooks.ps1"
```

## Troubleshooting
| Symptom | Cause and fix |
|---|---|
| "Running scripts is disabled on this system" | The execution policy is `Restricted`. See step 2. |
| `0x80004005` or "Unexpected HRESULT" from COM | Running under PowerShell 7 instead of Windows PowerShell 5.1. Use the full path above. |
| `0x8004200F` for an image or ink | That content has not downloaded to this computer yet. Run the `sync` tool, wait, and retry. |
| No notebooks listed | OneNote is not signed in, or the notebooks are not open in the desktop app. |
| A location is missing, or nothing is listed | The configuration hides it (`read: false`), or there is no config yet: open the settings window and press *Save*. |
| "Writing ... is not allowed" | The configuration does not allow that operation there. Ask the user before changing it. |
| Server does not start in the client | Check the absolute path to `ncp-server.ps1`, and that `-STA` is present. Logs are in `%LOCALAPPDATA%\NCP\logs`. |
