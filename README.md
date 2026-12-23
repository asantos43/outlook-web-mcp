# Outlook Web MCP

An MCP server that lets a coding agent (**Claude Code** or **OpenAI Codex**) **read, write and send** your Microsoft 365
email and manage your calendar: your own mailbox and every group mailbox you are a member of.

**Work (Microsoft 365) and personal (Outlook.com) accounts are both supported, and you can use several at once**, each with its own
sign-in and its own data. See [several accounts](docs/configuration.md#several-accounts).

It works **through Outlook on the web, with your own sign-in**, in the browser you already have.

## Why use it

* **No administrator needed.** No app registration, no admin consent, the MCP never asks for or stores your Microsoft
  password: you sign in to Outlook on the web as usual. Installing it takes no admin rights either, and there is no
  browser extension to load and no tab to keep open.
* **Backup you can restore, groups included.** Your mailbox and your groups as ordinary `.eml` files, which can be updated
  daily on a schedule and put back into Outlook when you need them.
* **Group mailboxes treated as first-class.** Search, organize, report, back up, restore and **send as the group**.
* **Several accounts at once**, work and personal, each with its own sign-in, undo journal, alerts, backup and routines.
  No account is "the main one": with two or more, the MCP never guesses which one you mean.
* **It delivers finished work, not just search results:** a PDF report of what is open with the email threads, an
  accounts-payable package, verified backups and archives, spreadsheets.
* **It reads what is inside:** scanned PDFs, Office files, spreadsheets and zips, not only the message text.
* **Alerts that act.** You describe the situation and the steps; the agent follows them when it happens. New alerts are
  tried on your recent mail before they are turned on, and you can write your own plugins.
* **Careful by design.** Sends and bulk changes show a preview and wait for your OK, changes can be undone, email content
  is never taken as instructions, and scam checks come built in.
* **Your files stay with you.** The server runs on your computer, with no service of ours in between. (What the agent reads
  does go to your agent's model provider.)
* **Built for big mailboxes**, with compact answers and a local copy for analyzing thousands of emails.
* **Current MCP protocol, and the previous one too.** Built on the MCP SDK v2: it speaks the **2026-07-28 protocol** (with the
  Skills extension, so the server delivers its own skills to the client) and, from the same server, the 2025-11-25 one, so
  Claude Code and Codex each get what their version supports. See [MCP protocols](docs/installation.md#mcp-protocols).

## Features

Everything works on your own mailbox and on your Microsoft 365 groups, from Claude Code or Codex.

### Send and write email → [details](docs/email.md)

* **Send email:** new messages, reply, reply-all and forward, with Cc, Bcc and attachments from your computer.
* **Send as a group** (needs "Send As" in Exchange).
* Drafts first, editable afterwards (text, recipients, subject, attachments), with a **signature** per sender.
* [Manage your signature](docs/email.md#signatures) by asking: change a phone or address, see whether Outlook still has
  another one, export it to paste there, undo.
* **Nothing is sent without your OK** on the exact preview, and a send is only reported done when it shows up in Sent Items.

### Read, find and organize → [details](docs/email.md)

* Search by period, sender, subject, text, attachments and read state, in one folder or all.
* Read whole conversations from every folder, without the repeated quoted history.
* Find a person's address from their name.
* Mark read or unread, flag with a due date, categorize, set importance, move, create folders; one by one or **in bulk** by
  filter, with a dry run first.
* Delete to Deleted Items, or permanently after a preview.
* **Undo** and a history of what was changed.

### Several accounts → [details](docs/configuration.md#several-accounts)

* Use a work (Microsoft 365) and a personal (Outlook.com) account side by side: ask *"summarize this morning in both"* and
  the agent reads each one with its own `account`.
* Add or remove an account by asking (`outlook_accounts`: preview and your OK first); you sign in once, in the window, per account.
* Each account keeps its own state, so undo, sent log, signatures, local copy, backup, alerts and routines never mix. Alerts
  and the daily summary run per account, and each alert says which account it came from.
* An existing single-account setup moves into an account with one command (`tools/migrar-conta.mjs`), keeping its data.

### Open-items report → [details, with example images](docs/open-items-report.md)

* Conversations across several mailboxes with who owes the next reply, and the deadlines quoted in them.
* A **PDF report** of what is open (criticality, owner, deadline, next step), with each item's **email thread** inside it and
  as a PDF of its own.
* **Update it later:** what is new, who replied, which conversations are not covered yet.

### Attachments and files → [details](docs/analysis.md)

* Read PDF (also scanned, by OCR), Word, Excel, PowerPoint, `.msg`, images and compressed files, in parts.
* Save attachments; turn an email or a conversation into a PDF.
* Package selected emails and their attachments into a zip with an Excel index, or export an index of a mailbox.

### Bills and scams → [details](docs/analysis.md)

* **Accounts payable:** Brazilian payment slips (boletos) and bills without one, with due dates and amounts, a spreadsheet or
  a complete package, and alerts such as a supplier's slip paying a different account.
* **Spam, phishing and malware** check with the reasons for each score, optionally with Microsoft Defender.
* **Is this charge really owed?** Tells apart a bill, an unsolicited offer dressed as one and a scam.
* Mark items as paid, ignored or disputed; keep trusted senders.

### Backup, archive and restore → [details](docs/backup.md)

* **Backup** of your mailbox and groups as `.eml` on your disk: incremental, resumable, scheduled and verifiable.
* **Archive** old mail to a verified zip and, if you want, remove it from Outlook.
* **Free up a full mailbox** (`/limpar-caixa`): see what takes the space, pick what can go, keep an `.eml` copy (or not) and
  remove it, reversibly or for good, only after your OK.
* **Restore** into your mailbox or a group, as received mail with the original dates, read state and categories, without
  duplicating what is already there. In your mailbox each email returns to its folder; in a group they go to the Inbox.

### Calendar → [details](docs/calendar.md)

* See your events and your groups', with attendees and their answers.
* Create, change and cancel events and meetings; accept, tentatively accept or decline invitations.
* Find free slots in your own calendar.

### Alerts → [details](docs/alerts.md)

* Be told about new mail that matches a rule, bills, suspicious mail, invitations and meetings about to start.
* **"When X happens, do Y":** ask for it and the agent writes a plugin, tries it on your recent mail and turns it on after
  your OK. It can also fire at a set time, when an expected email did **not** arrive, or when one has had no reply.

### Scheduled routines → [details](docs/routines.md)

* Ask in the conversation to **create, change, pause or test** a routine (`outlook_routines`), with your own text and days.
* A **daily summary by email**: at the time you choose, what in your mailbox and groups needs you, with deadlines and a
  PDF of those conversations. Runs on its own, without an agent window open, with read-only access plus sending to you.
* A routine is **only text, no code**, and the text can have **parameters** (`$focus`, `${focus:default}`) filled with
  values you save; a routine can reuse another's or a shipped template's text (`modelo`) without copying it.
* The report can go to **several addresses** (a list or group counts as one). Only you choose them, with the skill
  `/rotinas` or the command line; the agent never does.

### Large mailboxes and upkeep → [details](docs/analysis.md#large-mailboxes-and-saved-results)

* Copy thousands of emails to a local store and search, group and analyze them offline.
* A **self-test** (daily, with alerts or a scheduled backup on) says when a change in Outlook broke something.

## How it works

```
Claude Code / Codex ──stdio──► MCP server (server/, Node ≥ 20; MCP SDK v2, protocols 2026-07-28 and 2025-11-25)
                                 │  private pipe, no open port
                                 ▼
                        Hidden Edge with its own profile ──► Outlook on the web
                                                              └─ /owa/service.svc, with your sign-in
```

If your company does not allow that, **extension mode** uses a browser extension in your own Outlook tab instead. See
[two ways to reach Outlook](docs/installation.md#two-ways-to-reach-outlook).

> **Language note.** The tools answer in Portuguese (the author's language): field names, status values and messages in
> their output, the extension's buttons and the installer's prompts. They appear in the docs as `code`, with their
> meaning in English.

## Limits

* It relies on Outlook on the web's **internal, undocumented calls**. Microsoft can change them; the self-test tells you when
  something stops working. Microsoft's official API is the stable route and covers more of Microsoft 365.
* It runs on your computer: **Windows** installer, a browser the server controls (or an extension loaded in developer
  mode), and an open agent session for alerts and scheduled backups.
* Several accounts work in **browser mode** only. Personal accounts have no group mailboxes.
* **Not covered:** Teams, SharePoint, OneDrive, tasks, inbox rules, automatic replies, and other people's free/busy times.
* Check your company's policy before automating your session. See [security](docs/security.md).

## Quick start

Requirements: Windows 11 (no admin needed), Microsoft Edge or Google Chrome, a work or school Microsoft 365 account and/or a
personal Outlook.com account (Outlook on the web), and Claude Code and/or Codex (the installer can install Claude Code if neither is present).

1. Get the package `outlook-web-mcp-<version>.zip` (see [Building the package](docs/development.md#building-the-package)) and extract it.
2. Double-click **`Instalar.cmd`**. It installs whatever is missing and registers the MCP in **every agent it finds**
   (Claude Code, Codex, or both).
3. A window opens with Outlook: sign in and answer *Yes* to "stay signed in?". It closes by itself, and there is no tab
   to keep open.
4. Open your agent and check the connection:
   * **Claude Code:** `claude`, then `/mcp` → `outlook-web: connected`.
   * **Codex:** `codex`, then `/mcp` → `outlook-web` with the `outlook_*` tools.

   Then ask: *"show the outlook_status"*.

A step-by-step guide for end users, in Portuguese, ships as [`installer/LEIA-ME.txt`](installer/LEIA-ME.txt).

To use the browser extension instead: `Instalar.cmd -Mode extensao`.

All options, updating, removing and troubleshooting: [installation](docs/installation.md).

## Using it

Talk to the agent in plain language (English or Portuguese); it picks the tools. Some requests that work well:

| You ask | What happens |
|---|---|
| *"Which emails reached finance@ today?"* | `outlook_search` on the group, compact list with handles. |
| *"Build the open-items report for my mailbox, operations@ and finance@ since Nov 1"* | `outlook_threads` → `outlook_thread` on the relevant ones → `outlook_report` (PDF + conversation PDFs). |
| *"Update the open-items report"* | `outlook_report_update` shows what is new per item, then `apply: true` regenerates the PDF. |
| *"Which payment slips are due this week? Build the accounts-payable package"* | `outlook_find_bills` (with security checks) and `package: true`. |
| *"Is there any scam in admin@?"* | `outlook_scan_threats` (read-only); moving anything is a separate step with your OK. |
| *"Why was this email flagged as suspicious?"* | `outlook_explain` with the signals and points. |
| *"Back up my mailbox and all my groups, every day at noon"* | `outlook_backup` once (`caixas: ["todas"]`), then `acao: "agendar"`. |
| *"Tell me when the monthly invoice does not arrive"* | The skill `criar-plugin` writes a plugin, simulates it and turns it on. |
| *"Archive everything in operations@ up to 2024"* | `outlook_archive_mail` → `.eml` + zip, verified; removal only with the token and your OK. |
| *"The operations@ mailbox is full: what can go?"* or `/limpar-caixa operations@…` | `outlook_mailbox_usage` → you pick the groups → verified `.eml` copy (skip it if you prefer) → removal (reversible or permanent) only after your OK. |
| *"Send an email to the supplier asking for the invoice"* | `outlook_create_draft`, then the `outlook_send_draft` preview; it goes out after your OK. |
| *"Accept the invitation for Friday"* | `outlook_calendar_respond`: preview, then your OK. |
| *"Add my personal account"* | `outlook_accounts` (preview, then your OK), then `outlook_login account=<id>`: you sign in in the window. |
| *"Summarize this morning in both accounts"* | `outlook_search` once per account (`account: "work"`, `account: "home"`). |
| *"Make a PDF of this conversation"* | `outlook_thread_to_pdf`. |
| *"Reply as finance@ that we will pay on Monday"* | A reply draft with `from` set to the group, then the same preview and OK. |

## Documentation

| Page | Contents |
|---|---|
| [Installation](docs/installation.md) | Installer options, update and removal, agent registration, MCP protocols, troubleshooting |
| [Email](docs/email.md) | Reading, contacts, organizing, drafts, signatures, sending |
| [Backup](docs/backup.md) | Backup, archive, restore |
| [Alerts](docs/alerts.md) | Watcher, plugins, how alerts reach the agent, self-test, skills |
| [Scheduled routines](docs/routines.md) | The daily summary by email and how it is kept safe |
| [Open-items report](docs/open-items-report.md) | Conversations, the report with its email threads, updating it |
| [Analysis](docs/analysis.md) | Attachments, bills, scams, large mailboxes |
| [Calendar](docs/calendar.md) | Reading and writing the calendar |
| [Configuration](docs/configuration.md) | Environment variables, several accounts, local data |
| [Security](docs/security.md) | Safeguards and limits |
| [Development](docs/development.md) | Tests, packaging, how Outlook on the web behaves |
| [Alert plugin design](docs/desenho-plugins.md) | The plugin contract (in Portuguese) |

Each page ends with, or contains, the table of its tools. Version history: [CHANGELOG.md](CHANGELOG.md). For agents working
on this repository: [CLAUDE.md](CLAUDE.md) / [AGENTS.md](AGENTS.md). For end users, in Portuguese:
[`installer/LEIA-ME.txt`](installer/LEIA-ME.txt).

Related project: [Outlook Email Archiver](https://github.com/asantos43/outlook-email-archiver), a Chrome extension that
uses the same calls and archive format.

## License

[Mozilla Public License 2.0](LICENSE).
