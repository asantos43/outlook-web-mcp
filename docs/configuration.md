# Configuration and local data

[← README](../README.md)

Environment variables and what the MCP keeps on your disk.

## Environment variables

Set them in the agent's MCP registration (`claude mcp add -e K=V`, `codex mcp add --env K=V`). The installer sets the
paths of portable dependencies automatically.

| Variable | Default | Purpose |
|---|---|---|
| `OUTLOOK_WEB_MCP_HOME` | `~/.outlook-web-mcp` | Data folder (token, journal, corpus, results…). |
| `OUTLOOK_WEB_MCP_MODE` | from `config.json`, else `navegador` | `navegador` or `extensao`, overriding the saved mode. |
| `OUTLOOK_WEB_MCP_REPORT_TO` | the account in use | The addresses `outlook_send_to_me` writes to: one or several separated by commas, up to 25. Set by `rotina.ps1 -Para` or `/rotinas para`. |
| `OUTLOOK_WEB_MCP_TOOLS` | all tools | Comma-separated list: only these tools exist (used by unattended routines). |
| `OUTLOOK_WEB_MCP_PROFILE` | `<data folder>/edge-profile` | Browser profile used in browser mode (with no accounts registered). |
| `OUTLOOK_WEB_MCP_ACCOUNT` | none | Pins the session to one registered account (see [Several accounts](#several-accounts)). Used by unattended routines. |
| `OUTLOOK_WEB_MCP_PORT` | `47321` | Port shared by the agent sessions (in extension mode, it must match the extension popup). |
| `OUTLOOK_WEB_MCP_PDFTOTEXT` | auto-detected | Path to `pdftotext.exe`. |
| `OUTLOOK_WEB_MCP_PYTHON` | auto-detected | Python for spreadsheets, zips and file checks (standard library only). |
| `OUTLOOK_WEB_MCP_MARKITDOWN` | `uvx … markitdown` | Converter: an executable path or a JSON array `["prog", "arg"]`. |
| `OUTLOOK_WEB_MCP_BROWSER` | Edge, then Chrome | Browser used to print PDFs (headless, throwaway profile). |
| `OUTLOOK_WEB_MCP_OCR` | on | `0` turns Windows OCR off. |
| `OUTLOOK_WEB_MCP_OCR_PAGES` / `_OCR_LANG` | `20` / `pt-BR` | OCR page limit per PDF / language. |
| `OUTLOOK_WEB_MCP_ARCHIVE_MAX_ENTRIES` / `_ARCHIVE_MAX_MB` | `2000` / `300` | Limits for opening compressed attachments. |
| `OUTLOOK_WEB_MCP_BSDTAR` | `System32\tar.exe` | Extractor for archives. |
| `OUTLOOK_WEB_MCP_MPCMDRUN` | auto-detected | Microsoft Defender command line. |
| `OUTLOOK_WEB_MCP_OWN_DOMAINS` | learned | Your company's domains (comma-separated), for "uses your company name" checks. |
| `OUTLOOK_WEB_MCP_SEND_CONFIRM_MS` | `5000` | How long to wait for a sent email to show up in Sent Items. |

## Several accounts

Browser mode can serve several Microsoft accounts at once, work or school (Microsoft 365) and personal (Outlook.com).
There is **no main account**: every account has the same support.

Register them in `config.json` (the `contas` list):

```json
{ "contas": [ { "id": "work" }, { "id": "home", "tipo": "pessoal" } ] }
```

* `id`: lowercase letters, digits, `-` and `_` (up to 32). `tipo`: `corp` (default) or `pessoal`. `perfil`: optional
  browser profile folder; the default is `accounts/<id>/edge-profile`. Each account has its own profile, so sign-ins never mix.
* With **no** account registered, the server works as before (one implicit account).
* With **one** account, it is used without being named. With **two or more**, every tool that talks to a mailbox needs
  `account`, unless the email's `#n` handle already says which account it came from (handles are unique across
  accounts and remember theirs). Naming nothing is an error that lists the accounts: the server never picks "the first".
* A call that mixes handles from different accounts is refused.
* `OUTLOOK_WEB_MCP_ACCOUNT=<id>` pins a session to one account: the others are refused. Unattended routines use it to see
  only their own account.
* Each account keeps its own state in `accounts/<id>/`: browser sign-in, undo journal, sent log, signatures, marks, local mail copy, alerts
  (settings, numbering, lock, events), backup and routines. Several accounts only work in browser mode.
* `outlook_accounts` lists, adds and removes accounts (preview and your OK first); the user signs in with `outlook_login account=<id>`.
* Alerts: one watcher per account; each alert says its account. Wait for alerts once per account (`outlook_wait_events account=<id>`).
* Routines: one set per account (`outlook_routines account=<id>`); each runs pinned to its account and sends to that account's own address.
* Moving an existing single-account setup: `node tools/migrar-conta.mjs --id work` shows what would move; add `--aplicar` (agent sessions closed)
  to move it into `accounts/work/`, register the account, keep the old `#n` handles and recreate the scheduled routines under that account.
* Personal accounts use the same Outlook calls as work accounts. Group mailboxes do not exist there (`outlook_list_mailboxes`
  reports that in `groups_error`).
* A personal account's token does not carry its address, so the page asks Outlook for it (and, failing that, reads the sender
  of the latest sent items when they are all the same). Only a valid email address is accepted; otherwise it shows as `?`.
* `outlook_status` lists every registered account with its browser state (open, sign-in needed); with one account named it
  also shows that account's Outlook session.
* Removing an account only takes it out of `config.json`. Its folder, with the sign-in, stays on disk until you delete
  `accounts/<id>/` yourself.
* Adding or removing an account takes effect for tools at once; its **alerts and routines** start only after the agent
  session is restarted.

## Local data (`~/.outlook-web-mcp/`)

| Path | Content |
|---|---|
| `config.json` | Port, pairing **token** (a secret: don't share it), mode and the `contas` list. |
| `accounts/<id>/` | With accounts registered, one folder per account holding what belongs to that mailbox: sign-in profile, journal, sent and deleted logs, signatures, marks and suppliers (`registry/`), local copy (`corpus/`), backups, `downloads/`, `packages/`, `reports/`, `archives/`, `rotinas/`, alerts (`watch.json`, numbering, `events.jsonl`) and plugin memory. Without accounts, those items sit directly in the data folder, as listed here. `handles.json`, `results/`, `cache/` and your own `plugins/` stay in the data folder and are shared; handles and saved results record their account. |
| `journal.jsonl`, `sent.jsonl`, `deleted.jsonl` | Undo journal and audit logs. |
| `handles.json`, `results/` | Short-id map and saved full results (last 300). |
| `corpus/<mailbox>/` | Local copy for offline analysis (`index.jsonl` + bodies + optional `.eml.gz`). |
| `cache/<sha>/` | Converted documents (`doc.md`, `meta.json`, one CSV per sheet in `abas/`, `preview.jpg`). Safe to delete. |
| `downloads/`, `exports/`, `packages/`, `reports/`, `archives/` | Tool output. After a permanent removal, the folder and zip in `archives/` (with the `.remover.json` beside them) are the only copy you control: back them up. |
| `edge-profile/` | Browser mode only: the hidden browser's profile. **It holds your Outlook sign-in**; deleting it signs out. |
| `rotinas/` | Scheduled routines: `<name>.md` (your own text, if any), `<name>.json` (parameter values, `modelo`, report recipients and the paths the task uses) and `<name>.log`. |
| `signatures.json`, `signatures-history.json` | Signatures used in drafts, per sender, and the earlier versions (for undo). |
| `backups/` (or your `dir`), `backup.json` | Continuous backup and its schedule. The `.eml` files are not encrypted. |
| `selftest.json` | Result of the last daily self-test. |
| `plugins/`, `events.jsonl`, `watch.json` | Your alert plugins, the alerts and the watcher settings. |
| `registry/` | Marks, supplier registry, trusted senders. |
| `quarentena/` | Quarantine: files scanned by Defender (only with `defender: true`). |
| `fixtures/` | Local regression tests with real data (never committed). |
