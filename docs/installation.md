# Installation

[← README](../README.md)

Requirements and the short version are in the [README](../README.md#quick-start).

## Two ways to reach Outlook

| | **Browser mode** (`navegador`, default) | **Extension mode** (`extensao`) |
|---|---|---|
| What talks to Outlook | A hidden Edge (or Chrome) the server starts, with its own profile | The extension, in the Outlook tab of your browser |
| Setup | Sign in once, in a window that closes by itself | Developer mode, load the folder, paste the token |
| After an update | Reconnect the agent | Reload the extension, reconnect the agent |
| Day to day | Nothing to keep open | Keep the Outlook tab open (browsers may freeze idle tabs) |
| Memory | About 1 GB more: a second browser with Outlook loaded, while an agent is using it | Only your own Outlook tab |

**Change the mode:** `Instalar.cmd -Mode extensao` (or `-Mode navegador`), or `node server\src\index.js --mode extensao`.
The mode is saved in `config.json` and applies to every agent: close or reconnect all of them after changing it.
**Updating from a version before 0.24** without choosing a mode switches to browser mode: the installer asks you to sign
in, and the extension can be removed.

**The sign-in window** shows only the sign-in: no tabs, address bar or menus. It is minimized as soon as you are back at
Outlook (it comes back if Outlook asks for something else) and closes by itself.

**How browser mode behaves:** the first request starts the browser (a few seconds). Several agent sessions share it, and
another takes over if the one that owns it closes. When the sign-in expires, a window opens by itself once; after that, only
on request: the `outlook_login` tool ("open the Outlook login"). If a request hits an expired session the page is reloaded; only reads are
retried.

**More accounts:** the installer signs you in to one account. To use another (work or personal) ask the agent to add it
(`outlook_accounts`: preview and your OK), then `outlook_login account=<id>` opens its own sign-in window. Each account
has its own browser profile, so signing in to one never signs out another. Browser mode only; see
[several accounts](configuration.md#several-accounts).

**When to use extension mode:** your company blocks browser automation or requires a managed device that the separate
profile does not satisfy, or you need the network trace of `outlook_debug_trace`, which exists only there.

## MCP protocols

One server for both MCP protocols; the client picks:

| Connection | Alerts into the conversation | Skills |
|---|---|---|
| **2026-07-28** | `outlook_wait_events` in the background + hook | installed copy + prompt + served by the MCP |
| **2025-11-25** (e.g. Codex today) | Claude Code channels, by themselves; otherwise `outlook_events` | installed copy + prompt |

`--legacy` (or `OUTLOOK_WEB_MCP_LEGACY=1`) serves only the 2025 protocol: use it in Claude Code if you want the alerts
by channel. With channels on, the alerts hook may show the same alert again on your next message. The previous 0.15 line
(2025 protocol only) remains at the tag `v0.15.0`.

## With the installer (recommended)

`Instalar.cmd` ("install") runs `installer/install.ps1` inside the user account:

1. Copies the server, extension and tools to `%USERPROFILE%\outlook-web-mcp`.
2. Checks the dependencies and installs what is missing, all in the user profile:
   | Dependency | Used for | How it is installed |
   |---|---|---|
   | Node.js ≥ 20 | the MCP server | portable LTS from nodejs.org, SHA-256 checked |
   | pdftotext (Poppler) | PDFs: payment slips, invoices | portable, from the poppler-windows releases (digest checked) |
   | uv + Python 3.12 *(optional)* | spreadsheets (`.xlsx`), zips | astral.sh installer, after asking |
   | MarkItDown *(optional)* | Word, Excel, PowerPoint, `.msg` | `uvx`, downloaded once |
   | Claude Code *(only if no agent is installed)* | the agent | official installer, after asking |
3. Runs `npm ci` and creates `~/.outlook-web-mcp/config.json`.
4. Registers the MCP server `outlook-web` in the agents (see below).
5. Opens a window for you to sign in to Outlook; it closes by itself. With `-Mode extensao` it opens the extensions page
   instead and puts the extension folder, then the pairing token, on the clipboard (browsers do not allow loading an
   unpacked extension to be scripted).
6. Runs `--doctor` to show what was found.

**Options** (`Instalar.cmd <option>` or `powershell -ExecutionPolicy Bypass -File installer\install.ps1 <option>`):

| Option | Effect |
|---|---|
| `-Agent auto` | *(default)* Registers in every agent that is installed. If none is, offers to install Claude Code. |
| `-Agent claude` / `-Agent codex` | Registers only in that agent. |
| `-Agent all` | Registers in both (warns about the one that is missing). |
| `-InstallDir D:\folder` | Installs somewhere else. |
| `-Mode navegador` / `-Mode extensao` | Browser mode (default) or extension mode (see above). Empty keeps the current one. |
| `-Yes` | Does not ask; installs whatever is missing. |
| `-SkipOptional` | Skips uv / Python / MarkItDown. |
| `-NoRegister` | Does not register in any agent (tests). |
| `-NoBrowser` | Does not open the browser (tests). |
| `-Portable` | Forces portable Node and pdftotext even if they exist on the system (tests). |

**Update:** run `Instalar.cmd` from the new package (or `Atualizar-ou-reparar.cmd`, "update or repair", in the install folder). The data
and the sign-in in `~/.outlook-web-mcp` are kept. Then reconnect the agent (in extension mode, first reload the extension:
↻ on the extensions page).

**Remove:** `Desinstalar.cmd` ("uninstall") in the install folder. It removes the registration from Claude Code and Codex **only if it
points to that folder** (a development copy stays registered), and deletes the folder. `-RemoveData` also deletes
`~/.outlook-web-mcp`, including the sign-in. If you used the extension, remove it by hand on the extensions page.

**Check:** `node server\src\index.js --doctor` lists every dependency and whether it was found (`--json` for scripts).

## How the agents are registered

**Claude Code**: user scope, same as running:

```
claude mcp add outlook-web --scope user -- "<node>" "<install>\server\src\index.js"
```

**Codex**: `codex mcp add`, which writes to `~/.codex/config.toml` (or `$CODEX_HOME`), and then the installer adds
longer timeouts. Codex's defaults (10 s to start, 60 s per tool call) are too short to sync thousands of emails or
build a report. The result looks like:

```toml
[mcp_servers.outlook-web]
startup_timeout_sec = 30
tool_timeout_sec = 1800
command = 'C:\Users\you\outlook-web-mcp\node\node.exe'
args = ['C:\Users\you\outlook-web-mcp\server\src\index.js']

[mcp_servers.outlook-web.env]          # only when portable dependencies were installed
OUTLOOK_WEB_MCP_PDFTOTEXT = 'C:\Users\you\outlook-web-mcp\poppler\...\pdftotext.exe'
```

Codex starts MCP servers with a reduced environment (no `SystemRoot`, `LOCALAPPDATA`, `ProgramFiles`…). The server
fills in the standard Windows values itself at startup (`server/src/winenv.js`), so PowerShell, `tar.exe`, uv, OCR and
the Edge/Chrome lookup keep working, and it finds Python in the usual install folders even when it is not on `PATH`.

**Both agents at once** work fine. The first server process opens the port; the others relay through it, and one takes
over if the first exits (in extension mode, the extension reconnects within about 30 s).

## From the repository (development)

```
cd server
npm.cmd install        # in PowerShell use npm.cmd (npm.ps1 is blocked by the execution policy)
node src/index.js --login    # browser mode (default): sign in once
```

* **Extension mode instead:** `node src/index.js --mode extensao`, then `edge://extensions` (or `chrome://extensions`) →
  Developer mode → *Load unpacked* → `extension/`. The ID must be `pjfopfpmdjhagemebnkhfpfojehhenjf`: it is fixed by the
  `key` in the manifest, and the server only accepts this ID. Click the extension icon, paste the token
  (`npm.cmd run pair` shows it) and click the save-and-connect button. Keep an **Outlook on the web** tab open.
* **Register:**
  ```
  claude mcp add outlook-web --scope user -- node C:/path/to/outlook-web-mcp/server/src/index.js
  codex mcp add outlook-web -- node C:/path/to/outlook-web-mcp/server/src/index.js
  ```
  For Codex, add `startup_timeout_sec = 30` and `tool_timeout_sec = 1800` under `[mcp_servers.outlook-web]` in
  `~/.codex/config.toml`.

## Troubleshooting

| Symptom | What to do |
|---|---|
| A request says you need to sign in | Ask the agent to open the Outlook login (`outlook_login`; with several accounts, `outlook_login account=<id>`), or run `node server\src\index.js --login` with the agents closed. |
| A request says it needs an `account` | Two or more accounts are registered and none was named: add `account` to the request (`outlook_accounts` lists them). This is deliberate: there is no main account. |
| A new account has no alerts or routines | They start only after the agent session is restarted (and, for alerts, after you turn them on for that account). |
| Browser mode: "could not control the browser" | Another process holds the MCP's profile (close other agents and try again), or the company blocks browser automation: use `-Mode extensao`. |
| Extension mode: extension not connected | Make sure the agent is running (the server starts with it), then wait up to 30 s. Check the port and token in the extension popup (`node server\src\index.js --pair` shows them). |
| Extension mode: no Outlook session | Open or reload `https://outlook.cloud.microsoft` and click any folder. |
| Extension popup says the MCP server is not running | No agent with `outlook-web` is open, the server is in browser mode, or the registration points to a moved folder: run `Atualizar-ou-reparar.cmd`. |
| Codex: tools missing in `/mcp`, or "timed out" on long tools | Run `codex mcp get outlook-web` and check `startup_timeout_sec` / `tool_timeout_sec`; rerun the installer with `-Agent codex`. |
| Claude Code: new tools not visible after an update | `/mcp` → reconnect `outlook-web` (Claude Desktop needs a restart). |
| Spreadsheets/Office files not read | `--doctor` shows `Python` or `uv / MarkItDown` missing: rerun the installer without `-SkipOptional`. |
| A scanned PDF has no text | OCR needs Windows' pt-BR OCR language (`--doctor` lists the languages). |
