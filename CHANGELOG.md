# Changelog

Newest first. "Validated live" means tested against the real Outlook on the web, not only the simulated test suite.

## 0.31.2 (2026-12-23): documentation for several accounts
* The README now says up front that work (Microsoft 365) and personal (Outlook.com) accounts are both supported, and several at once.
  New or updated: README, configuration, alerts, routines, backup, security, installation, email, analysis, development, CLAUDE.md and the
  Portuguese guide (`installer/LEIA-ME.txt`, with the account migration).
* The `/rotinas` skill now tells the agent that, with two or more accounts, a routine belongs to one account and every
  `outlook_routines` call needs `account`: it asks which one instead of picking.
* No change to the tools or to the data.

## 0.31.1 (2026-12-23): address of a personal account
* A personal Outlook.com account's token does not carry its address, so it showed as `?` (also the sender when sending). The page now asks
  Outlook itself (`GetOwaUserConfiguration`), and falls back to the sender of the latest sent items when they are all the same.
  Only a valid email address is accepted; otherwise it stays `?`. Work accounts make no extra call. Validated live on a personal account,
  which also tried drafting, changing an email and undoing it; sending and attachments from a personal account are not tried yet.

## 0.31.0 (2026-12-23): several Microsoft accounts (work and personal), no main account
* Accounts are registered in `config.json` (`contas`) or with the new `outlook_accounts` tool (preview + your OK); each has its own browser
  profile and its own state folder (`accounts/<id>/`). Every tool that talks to a mailbox takes `account`; with two or more
  accounts it is required (or implied by the email's `#n` handle, or by `OUTLOOK_WEB_MCP_ACCOUNT` for a pinned session). Nothing is
  ever sent to "the first" account. With no accounts registered everything works as before. See [configuration](docs/configuration.md#several-accounts).
* Per account: undo journal, sent and deleted logs, signatures, marks and suppliers, local mail copy, backup, alerts (settings,
  numbering, lock, events; each alert names its account), plugin memory, and scheduled routines (`rotina.ps1 -Conta`, pinned to
  the account and sending to its own address). The alerts hook reads every account's folder.
* `#n` handles remember their account; a call mixing handles from two accounts is refused.
* Personal accounts (Outlook.com) use the same page scripts: the token hook accepts the `MSAuth1.0` scheme and `outlook.live.com`
  is an Outlook host. Tried live read-only: status, folders, search, calendar. Writes on a personal account are not tried yet.
* `node tools/migrar-conta.mjs --id <conta>` moves an existing single-account setup into an account (dry run by default).
* Several accounts only work in browser mode.

## 0.30.0 (2026-12-10): manage signatures in the MCP
* The MCP is where a signature is kept and changed; Outlook gets a copy when it changes.
* `outlook_signature acao="trocar"`: replaces pieces of the saved signature (phone, address, role) keeping formatting,
  logo and links; an emptied line is removed; `mailto:` links follow, and other links still holding the old value are
  reported.
* `acao="ver"` compares the saved signature with the one in the last email you wrote in Outlook and says which lines
  differ (read-only; emails written by the MCP, the phone's signature and classic Outlook are not compared).
* `acao="exportar"`: an HTML file, images included, to copy and paste into Outlook's settings.
* `acao="desfazer"`: back to a previous version (the last 5 are kept), also after `remover`.
* `acao="importar"` without `message_id` skips emails written by the MCP.
* `outlook_update_draft signature=true|false`: puts the current signature in an existing draft (replacing the old one,
  images included) or takes it out.
* Validated live: `trocar`, `signature` on a disposable draft (including a signature image added and removed), the
  comparison and the export. Covered only by the simulated tests: `desfazer`.

## 0.29.0 (2026-12-09): free up space in a full mailbox
* New skill `/limpar-caixa`: measure, propose what can go (records and people's conversations are kept by default), copy,
  and only then remove, with your OK to the exact preview.
* New tool `outlook_mailbox_usage`: total size, by year and size band, largest senders and sender + subject patterns.
* `outlook_archive_mail`: `groups` (several filters in one verified archive), `permanent: true` to delete for good, in
  batches, exactly what is in the archive, and `from_archive` to prepare the removal again without downloading.
* The `.eml` copy is optional: `copy: false` removes without downloading, only when you ask for it, with the same preview
  and token.
* Fix: the `rotinas` skill had an invalid frontmatter and was not delivered through the MCP.
* Validated live: `outlook_mailbox_usage` on a very large group mailbox, and the preview of a removal
  without copy (not executed). The permanent removal through `outlook_archive_mail` is covered by the simulated tests; the
  page command it uses removed several thousand emails live.

## 0.28.1 (2026-12-09): routines can read attachments
* In the conversation PDFs the index is clickable: each line jumps to its conversation or message, and the PDF that
  gathers several conversations has a "back to the index" link on each one. Links inside the e-mails are still removed.
* An unattended routine can now open attachments (`outlook_save_attachments`, `outlook_read_attachment`), so reports
  that come only as a PDF or spreadsheet (margin and collateral statements, for example) are checked instead of skipped.
  The shipped `resumo-diario` text asks for only the structure first and then a search for the terms that matter.
  Still no sending to anyone but the configured recipients, no files outside the data folder, no terminal.
* `resumo-diario`: the attached PDF now includes the automated reports behind an item of the summary (the one showing a
  deficit or a failure); before, automated conversations were always left out.

## 0.28.0 (2026-12-09): routine text with parameters
* A routine is plain text with blanks to fill, like a skill: `$foco`, `${foco:padrão}`, `$$`. Values are saved with the
  routine (`outlook_routines criar/gravar` with `parametros`, or `/rotinas ... chave=valor`) and filled in at each run;
  a missing value is refused when creating or testing, not at the unattended run.
* `modelo`: a routine can use the text of another routine or a shipped template without copying it, so template
  improvements reach it. The shipped `resumo-diario` gains the parameter `foco`.
* The same code fills in the text for the server and for the scheduled task (`server/src/routine-text.js`).
* Fix: `rotina.ps1` read its saved settings as ANSI, which would garble accents in saved values.

## 0.27.0 (2026-12-09): reports to several addresses
* `-Para` (and `OUTLOOK_WEB_MCP_REPORT_TO`) accepts several addresses, up to 25; a distribution list or group is one
  address. The saved draft is checked against exactly that set before sending.
* New skill `/rotinas` (typed by the user, never invoked by the agent): list, create, reschedule, pause, resume, test,
  remove and choose recipients with parameters, with a preview of exactly who will receive the report.
* `outlook_routines` still has no recipient.

## 0.26.0 (2026-12-08): routines from the conversation
* New tool `outlook_routines`: list, view, create, edit, reschedule, pause, resume, remove and dry-run routines. Changes
  need a preview and your OK; it cannot set a recipient (new routines send only to your own account).
* `tools/rotina.ps1`: `-Dias`, `-Pausar`, `-Retomar`, `-Estado`.

## 0.25.0 (2026-12-08): daily summary by email
* New tool `outlook_send_to_me`: emails a report only to you (no recipient parameter), without confirmation, rendering
  plain text (no HTML or links), optionally with a PDF of the cited conversations built by the server.
* New `tools/rotina.ps1`: a Windows task that runs Claude Code unattended (default: Monday to Friday, 18:00) with
  read-only tools plus that send, to write the summary of what needs your attention; `-Para` picks your address.
* `OUTLOOK_WEB_MCP_TOOLS` limits which tools exist in a session.

## 0.24.1 (2026-12-08): the sign-in window shows only the sign-in
* New tool `outlook_login`: opens the sign-in window when needed; when access already works it opens nothing.
* No tabs, address bar or browser menus; it is minimized as soon as you are back at Outlook, and closes by itself.
* The browser is tried four times (about 20 s) if it closes while opening, seen once live; the error shows its exit code.
* **Validated live** (window kept off screen): the sign-in page in the new window, and an already signed-in profile being
  recognized and closed. Not yet: a full sign-in through it, including the minimizing.

## 0.24.0 (2026-12-08): browser mode, now the default
* The server runs a hidden Edge with its own profile. You sign in once; no developer mode, no extension, no tab to keep open.
* **This is the new default.** Updating without choosing a mode switches to it and asks you to sign in.
  `Instalar.cmd -Mode extensao` keeps the extension.
* **Validated live:** sign-in with a work account; all self-test checks, including drafts, hidden; two sessions sharing the
  browser; the owner killed and the other taking over. Sending validated later the same day
  (one message, confirmed in Sent Items). Not yet validated: a sign-in that expires, several days of use.

## Documentation (2026-12-08)
* The README lists the features by area, including sending email and the open-items report, and opens with why to use it.
* **Validated live:** restoring into a group mailbox (original dates, attachment, read state and category; a second run
  skips them as duplicates; undo moves them to Deleted Items).

## 0.23.1 (2026-12-08): report fixes
* Conversation PDFs said "quoted history removed" on messages that had none.
* The report's owner card reads "Com <name>", without a gendered article.
* The open-items report and its email threads have their own page, `docs/open-items-report.md`, with example images.

## 0.23.0 (2026-12-08): continuous backup, self-test, documentation
* `outlook_backup`: your mailbox and groups as `.eml`, incremental, resumable, with no per-run cap, a daily schedule that
  alerts on failure, and an integrity check.
* `outlook_selftest`, also run once a day with alerts or a scheduled backup on: says which Outlook functions stopped working.
* `outlook_restore_mail` on a subfolder of a backup keeps the original folder and read state.
* Documentation split into one page per area in `docs/`; the package now includes it.
* **Correction:** free/busy of other people does not work (Outlook refuses the call); the tool and the docs now say so.
* **Validated live:** backup of a group mailbox (second run copies nothing) and its check; the self-test with writes;
  date paging over a mailbox with thousands of emails (listing only, every folder complete). The scheduled run was
  tested only with a simulated mailbox.

## 0.22.0 (2026-12-08): signatures, draft editing, contacts
* `outlook_signature`: a signature per sender, imported from your own draft or sent email or typed; new drafts include it
  (`signature: false` to leave it out).
* `outlook_update_draft`: change subject, recipients, text and attachments of an existing draft.
* `outlook_find_people`: find an address by name.
* Reload the extension after updating.
* **Validated live:** directory lookup, signature import, and editing a new draft and a reply (text, recipients,
  attachments).

## 0.21.0 (2026-12-08): send as a group
* `outlook_create_draft` takes `from`: one of your Microsoft 365 groups, so the email goes out as the group (needs the
  "Send As" permission in Exchange). The draft and send previews show the sender.
* **Fix:** `outlook_send_draft` always sent as you, even a draft whose sender had been set to a group in Outlook. It now
  keeps the draft's sender. Reload the extension: an old one refuses the group send instead of sending as you.

## 0.20.2 (2026-12-08)
* A delay under one hour no longer reads "0 h", and simulating `ausencia` reports how many days it checked.

## 0.20.1 (2026-12-08)
Found by simulating on a real mailbox:
* `demora` now **requires a condition** saying whose emails await a reply. Without one, newsletters and automatic
  notifications made hundreds of "unanswered" emails.
* The time triggers no longer stop at 1,000 emails, and look back less far.

## 0.20.0 (2026-12-08): alerts by time
Three triggers that do not start from something that arrived, closing the plugin design:
* `horario`: at a set time on set days ("every weekday at 8, do this").
* `ausencia`: the expected email did **not** arrive by a set time. It only claims something is missing after a complete
  search.
* `demora`: a received email has had **no reply from your side** for N hours; one alert per conversation.
`outlook_plugins acao=simular` shows when they would have fired and what is pending now; `acao=ligar` says when the first
check is. Weekdays are Monday to Friday (holidays are not known) and the hours of `demora` are clock hours. They only run
while an agent session is open.

## 0.19.1 (2026-12-08)
* Following a meeting now records how it is as soon as the plugin is turned on. Before, a change made in the following
  minutes (up to five) was taken as the starting point and never reported. Found in the first live test.

## 0.19.0 (2026-12-08): alerts the agent acts on
* A plugin can carry **steps** (`SKILL.md`) that the agent runs when it fires: "when X happens, do Y". They arrive in a
  separate `instrucoes` field (on channels and the hook, only the plugin name; read with `outlook_plugins
  acao=instrucoes`), so text inside an email cannot pose as an instruction. Sending, deleting, moving, answering
  invitations and calendar changes still need a preview and the user's OK.
* `outlook_wait_events` now waits up to 24 h (default): the agent is no longer woken every hour just to wait again.
* Extension (reload it once): asks the browser not to discard the Outlook tab, and when a tab stops answering (frozen
  or discarded) says so and reloads it, unless you are looking at it. Seen live: a background tab stopping the alerts
  several times a day.

## 0.18.1 (2026-12-08): stopped watcher warns; no more bills out of spreadsheets
* If the watcher cannot check Outlook for 5 minutes (frozen tab, browser closed), it raises an alert, and another when it
  is back. Until now the silence looked like "nothing arrived". Seen live: a frozen tab stopped the alerts for hours.
* A check that fails halfway keeps what it had already evaluated, so those alerts are not repeated.
* A spreadsheet or CSV full of numbers no longer becomes a payment slip without an amount: digits joined from separate
  fields now need a plausible amount. A slip line written in full is found as before.

## 0.18.0 (2026-12-07): create alerts by asking
Stage 2 of `docs/desenho-plugins.md`. "Tell me when..." now becomes a plugin written by the agent.
* New skill and prompt `criar-plugin`, with all the instructions, and tool `outlook_plugins` (guide, list, view, save,
  simulate, enable, disable, remove). A new plugin starts disabled; `simulate` shows what it would have alerted on the
  last days, without saving anything. Changes apply on the next check, no restart.
* New trigger: a followed calendar item **changes** (rescheduled, cancelled or removed, location, guests, answers).
  Answers from other guests are normally visible only in meetings you organise.
* New fact `anexo.texto` (text of attachments). New shipped plugin `referencia` (disabled), the example to copy.
* `contas-a-pagar` highlights a bill well above what that sender usually charges (`acima_do_habitual_pct`, 30).
* A user version of a shipped plugin keeps the shipped code; if it breaks, the shipped one stays in force.

## 0.17.0 (2026-12-07): alerts as plugins
Stage 1 of `docs/desenho-plugins.md`. Same alerts as 0.16.6 (checked by replaying a day of real mail through both:
147 emails, identical alerts), now decided by plugins.
* The watcher is a core with no subject knowledge (a test checks it): triggers, queue, log and delivery. Three plugins
  ship in `server/plugins/`: `contas-a-pagar` (bills), `seguranca` (suspicious mail) and `agenda` (invitations and
  meetings about to start). A plugin in `~/.outlook-web-mcp/plugins/` with the same name replaces a shipped one.
* A rule is `gatilho` (email or calendar), `condicao` (declarative, facts computed only when needed) and `resultado`
  (alert, highlight or ignore). Plugins can create facts and validators in `plugin.js`; they only read.
* **Fixed along the way:** the old limit of 10 emails per mailbox per minute (the rest were never assessed) is gone: what
  does not fit in a pass waits for the next; an analysis that fails is retried and then reported as an alert, instead of
  being swallowed; a reminder of a bill already marked paid no longer alerts.
* `outlook_watch` lists the plugins. The old options (`bills`, `threats`, `threat_min`, `invites`, `meeting_lead_min`)
  keep working.

## 0.16.6 (2026-12-07)
Two false alarms found by auditing a day of alerts:
* A company's announcement that only mentioned "invoices" in the text raised a bill alert. When the bill word is not in
  the subject and there is no boleto, a newsletter (unsubscribe footer) with no amount and no due date is no longer a
  bill. Checked against a month of bill matches: only that kind of message is dropped.
* An internal system that forwards third-party mail was "suspicious" for speaking in the name of the original sender.
  Add its address to the trusted senders (`outlook_mark` action `trust`): for automatic forwards, trust only excuses
  what forwarding itself causes (brand mentioned, reply address of the original), and nothing at all if there is any
  other signal, so a phishing message relayed through it is still flagged.

## 0.16.5 (2026-12-07)
* **Security fix: the watcher never assessed emails with compressed attachments** (zip, 7z...). It called the risk
  assessment without a work folder, which failed for archives, so a malicious one raised no "suspicious" alert. Found by
  auditing a day of email against the alerts raised.
* The watcher now also passes your own domain to the assessment, so imitations of it are detected in alerts too.

## 0.16.4 (2026-12-07)
* **Bill alerts missed a real charge:** an accounting firm's monthly fee ("Honorário - NFs-e", boleto only in the PDF)
  raised no alert, because only the subject and preview were checked for words like fatura or boleto. Now
  "honorários/mensalidade/anuidade" count, and the watcher also looks for boletos in the attachments (up to 10 emails per
  pass), showing amount and due date in the alert.
* A newer server version now takes over the watcher lease, so a session opened before an upgrade no longer keeps
  checking with the old code.

## 0.16.3 (2026-12-07)
* `outlook_watch` told every client to start Claude Code with the channels flag. It now says how alerts arrive on the
  current connection (`como_chegam`, replaces the `channel` field): `outlook_wait_events` and the hook on 2026-07-28,
  channels or `outlook_events` on 2025.

## 0.16.2 (2026-12-07): the 0.16 line is now the main one
* **Fix:** a client that probes `server/discover` and then falls back to `initialize` got "Method not found": the server
  handed `serveStdio` the same instance every time. Each connection now gets a new instance (registrations are replayed),
  which also removes the use of an internal SDK field to vary the instructions by protocol.
* `test/eras.test.mjs` checks, in raw JSON-RPC, that the default server serves 2025 clients with tools **and channel
  alerts**, with and without the probe first. Connected with Claude Code in both protocols.
* One line from here on: 0.16 serves both protocols. The 0.15 line stays at the tag `v0.15.0`.

## 0.16.1 (2026-12-07)
* **Fix: the alerts hook installed by 0.16.0 never ran on Windows without Git Bash.** Claude Code runs a hook command
  string through PowerShell there, where a command starting with a quoted path is a `ParserError` on every message. The
  hook is now registered in exec form (`command` + `args`, no shell), and the installer replaces the old entry. The
  0.16.0 check had run the script by itself, not inside Claude Code; `test/hooks.test.mjs` now runs what is written in
  `settings.json`.
* **SessionStart hook:** reminds the agent to start `outlook_wait_events` in its first answer (only with the watcher on,
  and only where the server says alerts do not arrive by themselves).
* Headless sessions (`claude -p`, SDK) get no hook output and consume no alerts, and the server instructions tell them
  not to start the wait (it would hold an unattended run).
* A new session now receives the alerts nobody got yet (last 24 h). Before, it started from the latest one, so alerts
  that arrived between sessions were not shown by the hook.

## 0.16.0 (2026-12-07): line for the MCP 2026-07-28 protocol
Two release lines from now on: **0.15.x** stays on the 2025 protocol with channels (alerts pushed into the
conversation); **0.16.x** uses the 2026-07-28 protocol by default, ready for when the 2025 one is retired.
* **2026-07-28 protocol by default** (`serveStdio`, Skills extension). `--legacy` (or `OUTLOOK_WEB_MCP_LEGACY=1`) serves
  only the 2025 protocol, with channels, like the 0.15 line. `--skills` is still accepted and changes nothing.
* **Alerts without channels:** Claude Code has no unsolicited-notification path on 2026-07-28, so:
  * new tool **`outlook_wait_events`**: waits for the next alert and returns when it arrives. Claude Code moves a call
    longer than ~2 min to the background, keeps the conversation free and notifies the agent when it completes. The
    server instructions tell the agent to start it at the beginning of the session and re-arm it after each alert.
    `CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS` (installer `-AlertsBackgroundMs`) shortens that ~2 min, for every MCP tool;
  * **hook** `tools/alerts-hook.mjs` (UserPromptSubmit): injects pending alerts on every message, skipping what
    `outlook_wait_events` already delivered. The installer turns it on in `~/.claude/settings.json` (merged, backed up)
    with `tools/claude-hook.mjs`; the uninstaller removes only that entry.
* Clients still on the 2025 protocol keep working with the 0.16 server (`serveStdio` serves both eras). Codex 0.174
  speaks 2025 by default (its `mcp_2026_07_28` feature is "under development", off). The instruction to run
  `outlook_wait_events` is sent only on 2026-07-28 connections, so a client that does not background long calls is not
  told to block on it.
* The installer registers the server with `--protocol=2026-07-28`: Claude Code remembers "legacy peer" per command line,
  so an upgrade from 0.15 would otherwise stay on the 2025 protocol.
* Validated live: on 2026-07-28, `outlook_wait_events` returned an alert 1.4 s after it was raised; a wait longer than
  2 min went to the background and its completion reached the agent by itself; the hook injected the same alert.
* Not yet: the MCP Tasks extension (`io.modelcontextprotocol/tasks`, supported by Claude Code) would return a task at
  once instead of holding the call; it waits for SDK support.

## 0.15.0 (2026-12-07)
* **MCP TypeScript SDK v2** (`@modelcontextprotocol/server` 2.4.0). Tool schemas are now `z.object`; progress goes
  through `ctx.mcpReq.notify`. The v1 SDK stays only as a test client.
* **Protocol: 2025 by default, 2026-07-28 with `--skills`.** Found live: on the 2026-07-28 revision Claude Code turns
  channels off ("connection negotiated a modern protocol revision with no unsolicited notification path"). That revision
  is stateless and only lets the server push predefined list-changed notifications on `subscriptions/listen`, so there
  is no path for the alerts. The default stays on the 2025 protocol, where alerts reach the conversation as before;
  `--skills` (or `OUTLOOK_WEB_MCP_SKILLS=1`) switches to `serveStdio` with the Skills extension.
* Also found live: Claude Code remembers a server as "legacy" (keyed by its command line) after a connect where
  `server/discover` was not answered, and stops probing; changing the arguments once makes it probe again.
* **Skills** in `server/skills/<name>/SKILL.md`, available three ways: copied by the installer to `~/.claude/skills` /
  `~/.codex/skills` (marked; the uninstaller removes only those), as an MCP prompt, and through the Skills extension
  (SEP-2640) with `--skills`. Validated live: with `--skills`, Claude Code listed and loaded the skill from the server.
* First skill: **`verificar-cobranca`**: is a charge received by email owed, an unsolicited offer dressed up as a bill
  ("boleto-proposta") or a scam.
* **`outlook_verify_charge`**: the automatic part of that check (authentication, unsolicited-offer signals, sender
  history with billing platforms told apart, replies from the company, other suppliers of the same service, proposed
  verdict and possible actions).
* So that the check is not left to memory: server instructions point to it; `find_bills` raises
  `possivelmente_nao_solicitada`; `scan_threats` and `explain` return `verificar_cobranca`; and
  `tools/eval-verificar-cobranca.mjs` checks live that the skill and the tool are used.
* **Fix:** a boleto-proposta is now its own risk signal (`proposal_boleto`) and is not discounted for "known" senders.
  Before, an unsolicited offer whose own reminders made the sender look known dropped to score 5.
* The release package and the installer include `server/skills`.
* Validated live: alerts reach the conversation again on the default protocol; `outlook_verify_charge` judged a real
  boleto-proposta as an unsolicited offer (high certainty) and found the company's actual supplier of that service; the
  behaviour eval passed (a fresh session, not told the skill's name, loaded `verificar-cobranca`, ran
  `outlook_verify_charge`, searched the supplier publicly and recommended not paying, with no action taken).
* Found live and fixed: the history search now includes Junk Email ("all" skips it); the supplier's own advertising
  domain is listed as the same supplier, not a competitor; senders that issued/renewed the service rank before those that
  only mention it; the eval script sends the prompt on stdin (Windows split it into words).

## 0.14.1 (2026-12-07)
* **Fix: `.eml` attachments in drafts.** `outlook_create_draft` sent attached emails (`message/rfc822`) in base64, which
  RFC 2046 forbids. Exchange read the base64 lines as headers: each attached email became an empty item (~1.7 KB, content
  lost) and with ~45 of them CreateItem failed ("Number of Header objects exceeded allowed maximum"). Found live. They now
  go raw (CRLF, 7bit/8bit, bytes preserved), which also fixes forwarding an email that has another email attached.
  Validated live: two attached emails kept their real size in the draft, and once downloaded back had the same subject,
  sender, date, Message-ID, text and attachments (4 PDFs, same content) as the originals.
* Test fix: a pendências test used a fixed "sent" date and started failing once that day passed; it now uses the clock.

## 0.14.0 (2026-12-04)
* **Alerts:** `outlook_watch` checks the Inbox (and chosen groups) and the calendar every minute and raises alerts for
  emails matching your rules (subject, term, sender), bills, suspicious emails (risk score), new invitations with
  conflicts and meetings starting soon (with the Teams link). Alerts go to `events.jsonl` (`outlook_events`) and, when
  Claude Code loads the server as a channel (`--dangerously-load-development-channels server:outlook-web`, research
  preview), straight into the conversation. Only one MCP process checks at a time (lease file).
* Found live: the `claude/channel` capability was not actually declared (Claude Code's debug log: "server did not declare
  claude/channel capability"), so alerts were dropped; fixed and covered by a test. Delivery verified with
  `--debug-file`. When the process holding the lease has exited, another process takes over immediately.
* Validated live end to end: an email matching a rule raised an alert that arrived by itself in the Claude Code
  conversation as `<channel source="outlook-web">`; bill alerts raised from real mail.

## 0.13.0 (2026-12-04)
* **Calendar, write:** `outlook_calendar_create`, `outlook_calendar_update`, `outlook_calendar_delete` and
  `outlook_calendar_respond`. Invitations, meeting updates, cancellations and replies need a preview + `confirm_token`
  and are never retried automatically; changes to events only in your calendar are journaled and `outlook_undo` reverts them.
* Validated live on an event without attendees: create, change time, undo, delete (to Deleted Items), undo back to the
  calendar, set location. Found live: the OWA JSON calls the update attribute `SendCalendarInvitationsOrCancellations`;
  time-zone ids are not accepted on the item (the request header's time zone applies); the location format varies, so
  the extension tries several and keeps the one that works, and reads it from `Location`, `EnhancedLocation` or `Locations`.
* Validated live with an external attendee: invitation sent (preview + token), the attendee's acceptance shows in the
  event detail, meeting update (new time, old time struck through, location included), cancellation with a message,
  and accepting an external invitation with a message (the organizer received it; the event shows as accepted).
  Found live: the location set right after creating a meeting did not reach the invitation, so a meeting with a location
  is now created unsent and the invitation goes out with the location; cancelling with a message and replying to an
  invitation need the item's ChangeKey.
* Not possible by this route: generating the Teams link (Outlook gets it from a separate Teams service). The tool says
  so and asks to turn on "Teams meeting" in Outlook. Free/busy of colleagues is still not available (own calendar only).
* Calendar list: cancelled meetings are recognized by their subject too (the server does not always flag them), so they
  no longer count as busy; organizers with an internal Exchange address show the name only; the event detail fills in
  your response from the attendee list.

## 0.12.0 (2026-12-04)
* **Calendar, read-only:** `outlook_calendar` (events in a period, recurrences expanded, your calendar or a group's),
  `outlook_calendar_event` (attendees with responses, Teams link, recurrence, description) and `outlook_calendar_free`
  (free slots for you and colleagues within working hours). The extension discovers which properties the server accepts
  and reports the ones it dropped.

## 0.11.3 (2026-12-04)
* `outlook_threads`: bills are never hidden as automatic. A conversation whose subject or preview talks about an invoice,
  payment slip, collection or overdue payment stays visible (`cobranca: true`) even when it repeats like a routine notice
  or carries an unsubscribe footer. Payment receipts stay hidden. Found live: a carrier's invoices were left out of an
  open-items report.

## 0.11.2 (2026-12-04)
* **Codex support.** The installer registers the MCP in Claude Code and/or OpenAI Codex (`-Agent auto|claude|codex|all`;
  default: every agent installed). For Codex it also sets `startup_timeout_sec = 30` and `tool_timeout_sec = 1800`.
  The uninstaller removes the Codex registration too, only if it points to that installation.
* The server fills in missing Windows environment variables at startup (`winenv.js`), because Codex starts MCP servers
  with a reduced environment; Python is also found outside `PATH`.
* Documentation rewritten: quick start, installation per agent, workflows, tool reference by area, configuration,
  troubleshooting. Version history moved here; `AGENTS.md` added for Codex.

## 0.11.1
* Scams that claim a brand (phone carrier invoice, bank business portal, Correios, Serasa…) from a domain outside the brand.
* Fewer false alarms on HTML attachments that only link to the sender's own site; repeated attachment signals count once.
* No phantom payment slips from digits inside URLs or long statements.
* Report: a message without MIME in the corpus is left out of the PDF with a warning instead of failing the item.

## 0.11.0
* `outlook_report_update`: compares a saved open-items report with the mailbox now and regenerates it.
* `outlook_threads` with less noise (forward-only relays, routine reports, mass mailings); same conversation in a group
  and in the main mailbox merged.
* Tax-guide (DAS/DARF/GPS) and unsolicited-purchase scam rules.

## 0.10.0
* `outlook_threads`, `outlook_thread`, `outlook_report` (open-items report PDF); `outlook_result` `group_by`/`distinct`;
  trusted senders in `outlook_mark`.

## 0.9.0
* `outlook_eml_to_pdf` and `outlook_thread_to_pdf`.

## 0.8.x — validated live
* Large-scale analysis: local corpus (`outlook_sync`, `outlook_corpus`, `offline: true`), short ids, compact results
  with `result_id`, `outlook_result_diff`, `outlook_explain`, `outlook_fixture`, `outlook_mark` (supplier registry),
  `outlook_check_files`.

## 0.7.x — validated live
* `outlook_find_bills` understands bills without a payment slip (boleto), raises alerts and builds the accounts-payable package.

## 0.6.x — validated live
* Windows OCR, compressed attachments, `outlook_scan_threats` (+ Defender), `outlook_archive_mail` /
  `outlook_restore_mail`. 0.6.9: Windows 11 installer without admin, uninstaller, `--doctor`, release package.

## 0.5.x — validated live
* Document analysis (`outlook_read_attachment`, MarkItDown, `strip_quotes`), `outlook_package`, xlsx output.

## 0.4.3 — phases 1–4 validated live (2026-12-03)
* Reading and search, attachments and export, organizing with undo, drafts and two-step sending, deletes.
