# Backup, archive and restore

[← README](../README.md)

Your mailbox and your groups, as ordinary `.eml` files on your own disk, that can be put back into Outlook.

## Backup or archive?

| | **Backup** (`outlook_backup`) | **Archive** (`outlook_archive_mail`) |
|---|---|---|
| Goal | Keep a copy that stays up to date | Take a selection out, for example everything older than a date |
| Output | One folder per mailbox that only grows | A new folder and a verified `.zip` per run |
| Removes mail from Outlook | Never | Only if you ask, with a preview and your OK; can also skip the copy ([freeing space](#freeing-space-limpar-caixa)) |

## How the backup works

* **What is copied:** every mail folder of the mailbox, except the system ones (Deleted Items, Junk, Drafts, Outbox).
  `caixas: ["todas"]` means your mailbox and every group you belong to.
* **With several accounts** a backup belongs to one account (`account`): its schedule (`backup.json`) and its default folder
  (`accounts/<id>/backups`) are the account's own, and `todas` means that account's mailbox and groups only. Schedule one per
  account; archives and restores also act on the account you name.
* **Format:** `<mailbox>/<folder>/<month>/<date>_<subject>.eml` (the original message, with attachments) and a
  `manifest.jsonl` with folder, dates, read state, categories and SHA-256.
* **Incremental:** a run downloads only what the folder does not have yet. It lists the period since the last complete run
  (with a one-week overlap), and the whole mailbox once a month or with `completo: true`.
* **Resumable:** each email is recorded as soon as it is saved. If the session closes, the browser sleeps or the time limit
  (`max_minutos`, 30 by default) is reached, the next run continues from there. Emails that fail are retried.
* **Check:** `acao: "conferir"` compares every file with its size and SHA-256; what is missing or changed is downloaded again.
* **Scheduled:** `acao: "agendar", hora: "12:00"` runs it every day. If it fails you get one alert, and another when it works
  again. It runs inside the agent session: if nothing is open at that time, it runs the next time you open one.
* **Where:** `~/.outlook-web-mcp/backups` or the folder you pass in `dir` (an external disk, for example). The files are
  **not encrypted**: keep them somewhere protected.

The first run of a large mailbox takes hours; leave it running or call it again until it reports `completo: true`.

## Restoring

In your own mailbox each email goes back to its original folder. In a group it goes to the Inbox, or to the folder you pass
(groups only have the default folders).

Point `outlook_restore_mail` at a backup folder, at one of its subfolders (a folder or a month), at an archive `.zip` or at
loose `.eml` files. It takes at most 20,000 emails per call, so restore a large backup in parts.

## Freeing space (`/limpar-caixa`)

Type `/limpar-caixa operations@…`, or ask the agent what can be removed from a full mailbox. The skill follows these steps:

1. `outlook_mailbox_usage` measures what takes the space (read-only).
2. The agent proposes groups. Records (confirmations, statements, invoices, contracts, administrator reports) and people's
   conversations are kept by default.
3. `outlook_archive_mail` copies the chosen groups and checks the zip. The copy is the default; if you say you do not want
   it, nothing is downloaded and a permanent removal cannot be undone from here.
4. After your OK to that exact preview, the verified emails go to Deleted Items (reversible, frees nothing until emptied) or
   are deleted for good (frees space; the archive, when you kept one, is then the only copy you control).

## Tools

| Tool | What it does |
|---|---|
| `outlook_backup` | `executar` (default), `status`, `conferir`, `agendar`, `desagendar`. Only reads the mailbox. |
| `outlook_archive_mail` | `.eml` per folder/month + `manifest.jsonl` + verified `.zip` (size + SHA-256 per email); same format as Outlook Email Archiver. Read-only by default; `remove_after` returns a token, and a second call with it moves the verified emails to Deleted Items. `groups` takes several filters in one archive; `permanent: true` makes that second call delete them for good, in batches; `from_archive` issues a new token for an existing archive; `copy: false` skips the `.eml` download and only prepares the removal. |
| `outlook_restore_mail` | Restores `.eml` files, folders or archives as **received** mail, with the original date, folder, read state and categories. Duplicates (same Message-ID) are skipped. Preview + token, then execute; `outlook_undo` reverts. |
