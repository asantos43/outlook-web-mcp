# Development

[← README](../README.md)

* Code layout, conventions and known traps: [CLAUDE.md](../CLAUDE.md) (also read by Codex through [AGENTS.md](../AGENTS.md)).
* **Tests:** `cd server && npm.cmd test`. No sign-in needed: a real MCP client runs against a simulated extension and
  mailbox. Every file must end with `TUDO OK` (all OK).

  | File | Covers |
  |---|---|
  | `bridge.test.mjs` | Origin and token checks, errors, relay, hub takeover |
  | `phase2.test.mjs` | Export, attachments via MIME, payment-slip decoding |
  | `phase3.test.mjs` | Updates, moves, bulk token rules, undo (out of order and after id changes), group-folder refusal, partial failure journaled |
  | `phase4.test.mjs` | MIME (accents, inline cid, attachments), reply-all recipients, forward attachments, two-step send, edited draft, silent send failure, deletes |
  | `docs.test.mjs`, `dedupe.test.mjs`, `quotes.test.mjs`, `tools5.test.mjs` | Document conversion (simulated MarkItDown), caching, `strip_quotes`, attachment summaries, `outlook_package` |
  | `v6.test.mjs` | Risk rules, archive limits and zip-slip, OCR and Defender (simulated), archive/restore with tokens |
  | `v7.test.mjs`, `v8.test.mjs` | Bills without a payment slip, alerts, accounts-payable package; corpus, handles, results, explain, fixtures, marks |
  | `pdf.test.mjs`, `v10.test.mjs`, `v11.test.mjs` | PDFs, threads, open-items report and report update, brand-claim and tax-guide scams, no false slips from URLs |
  | `calendar.test.mjs`, `verify.test.mjs` | Calendar reads and writes; checking whether a charge is owed |
  | `watch.test.mjs`, `plugins.test.mjs`, `hooks.test.mjs` | Alerts, the plugin contract, the Claude Code hook |
  | `skills.test.mjs`, `eras.test.mjs`, `extension.test.mjs` | Skills, both MCP protocols, frozen Outlook tabs |
  | `browser.test.mjs` | Browser mode: sign-in window, expired session, sharing between sessions, real pipe control |
  | `backup.test.mjs` | Incremental and resumed backup, check, schedule, self-test |
  | `accounts.test.mjs`, `contas.test.mjs` | Several accounts: resolution rules, per-account browser and bridge routing, handles, state isolation, watcher, routines, migration, the `outlook_accounts` tool |
  | `identity.test.mjs` | Address of a personal account (runs the real page scripts in a simulated window) |
* **After changing code:** bump the version in `server/package.json`, `server/src/index.js` (`VERSION`) and
  `extension/manifest.json`; reconnect the agent (`/mcp`); in extension mode, reload the extension (↻) first.
* `tools/report_senders_topics.py <export.jsonl>` produces a markdown report of senders and topics (`python -I`).

## Building the package

```
powershell -ExecutionPolicy Bypass -File tools\build-release.ps1
```

This writes `dist\outlook-web-mcp-<version>.zip` from the **last commit** (`git archive`), so the private key
`extension-key.pem`, `config.json` and tokens never go in. It warns about uncommitted changes, which are not included.

## Diagnostics

| Tool | What it does |
|---|---|
| `outlook_debug_trace` | The write calls Outlook itself made (page hook, or, in extension mode only, `network: true` for the extension's `webRequest` view, which also sees OWA workers). In memory only, no auth headers. |

## OWA API notes

Validated live; not documented by Microsoft.

**Every request**
* Send `prefer: IdType="EntryId"`.
* For groups, also send `x-owa-explicitlogonuser` and `x-anchormailbox` set to the group address.

**Reading and searching**
* `FindItem` with `Contains` (Substring/IgnoreCase) works server-side on Subject, Body and the sender's extended
  properties (0x0042, 0x0065, 0x5D02, 0x0C1A, 0x5D01).
* `GetItem` with `BodyType: Text` returns the body as text.
* `ParentFolderId` only comes back with `BaseShape: AllProperties`.

**Attachments**
* `GetAttachment` (JSON) returns 400 `OwaMethodArgumentException`. Use `GetItem` with `IncludeMimeContent` and parse it
  on the server (postal-mime).

**Organizing**
* `UpdateItem` with `SetItemField` works for IsRead, Categories, Flag and Importance; empty categories need
  `DeleteItemField`.
* `MoveItem` **changes the item id**.
* Group mailboxes only have the default folders: `CreateFolder` fails with `ErrorInternalServerError … Value cannot be
  null`. In groups, use `archive` or categories.

**Drafts and sending**
* `CreateItem` with `MimeContent`, `MessageDisposition: SaveOnly` and `PR_MESSAGE_FLAGS` (0x0E07) = 9 creates a real
  draft that can be edited in Outlook.
* There is **no** `SendItem` action (HTTP 500 "does not exist in the service method map"), and `UpdateItem` with only
  `MessageDisposition: SendAndSaveCopy` returns Success but **does not send**.
* What works mirrors Outlook's own send: `ComposeOperation: "newMail"`, `OutboundCharset: "AutoDetect"` and an explicit
  `From` on the draft. Outlook issues its send from a worker the page hook cannot see; only `webRequest`
  (`outlook_debug_trace {network: true}`) captures it.
* The send sets `From` again, so it must carry the draft's sender (a group): `send_item_as`. A group sender is written
  to the draft with `UpdateItem` + `SaveOnly` after `CreateItem`.

**Payment slips (boletos)**
* Bank barcode (47 digits): due factor based on 1997-10-07, restarted at 1000 on 2025-02-22.
* Utility barcode (48 digits, starting with 8): the due date is read from the email text.
