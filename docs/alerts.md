# Alerts, plugins and skills

[← README](../README.md)

Be told when something happens in Outlook, and let the agent follow your steps.

## Alerts

With `outlook_watch` turned on, the MCP checks your Inbox (and the groups you list) and your calendar every `interval_s` seconds (default 60) through the browser, and raises an alert for:

* a new email that matches one of your rules (`subject` contains, `text` in subject or preview, `from` contains, optionally only in one group);
* a bill or payment slip (`bills`), not payment receipts;
* a suspicious email with risk ≥ `threat_min` (`threats`, same scoring as `outlook_scan_threats`);
* a new meeting invitation you have not answered, with the events it conflicts with (`invites`);
* a meeting starting within `meeting_lead_min` minutes, with the Teams link.

Plugins can also be driven by time: at a set hour, when an expected email did **not** arrive by an hour, or when a received email has had no reply for a number of hours.

What raises an alert is decided by **plugins** (`server/plugins/`: `contas-a-pagar`, `seguranca`, `agenda`; your own in
`~/.outlook-web-mcp/plugins/` replace a shipped one with the same name), plus your rules. To create one, just ask your
agent ("tell me when...", "follow this invitation"): the skill `criar-plugin` and the tool `outlook_plugins` guide it,
simulate it on your recent mail and only then turn it on. A plugin's code runs inside the server, without a sandbox.

Only email that arrives after the watcher is on raises alerts. Alerts are appended to `~/.outlook-web-mcp/events.jsonl` and read with `outlook_events` (unread by default). If several MCP processes are open (Claude Desktop, Claude Code, Codex), only one checks (`watch.lock`); every process delivers the alerts to its own session. If Outlook cannot be checked for 5 minutes (frozen tab, browser closed), the watcher raises an alert about itself, and another when it is back. The extension asks the browser not to discard the Outlook tab and reloads a tab that stops answering, unless you are looking at it.

**Acting on an alert.** A plugin may carry steps (`SKILL.md`) that the agent runs when it fires, such as checking a charge and saving its attachments. Reading, analysing, saving files and drafting need no confirmation; sending, deleting, moving, answering invitations and calendar changes still need a preview and your OK. Steps are only ever taken from the plugin, never from the text of an email.

How alerts reach the conversation depends on the protocol (see [MCP protocols](installation.md#mcp-protocols)):

* **Protocol 2026-07-28 (what Claude Code uses by default).** That revision is stateless: the server cannot speak unless
  asked, and Claude Code turns channels off on it. Instead:
  * **`outlook_wait_events`**: the agent starts it at the beginning of the session (the server instructions say so).
    It waits for the next alert; Claude Code moves a call longer than ~2 min to the background, keeps the conversation
    free and notifies the agent when it returns. The agent summarizes and re-arms it. Set
    `CLAUDE_CODE_MCP_AUTO_BACKGROUND_MS` (installer `-AlertsBackgroundMs 10000`) to shorten those ~2 min; it applies
    to every MCP tool, so long analyses also move to the background.
  * **hook** `tools/alerts-hook.mjs`, turned on by the installer in `~/.claude/settings.json` (exec form, no shell):
    on `SessionStart` it reminds the agent to start the wait in its first answer; on `UserPromptSubmit` it adds the
    alerts nobody delivered yet to the conversation. Headless sessions (`claude -p`, SDK) are left alone.
* **Protocol 2025 with channels (research preview; in Claude Code, start the server with `--legacy`).** Start Claude Code with
  `claude --dangerously-load-development-channels server:outlook-web` and each alert arrives by itself as a
  `<channel source="outlook-web">` message.

Without any of these (or in a client with neither channels nor hooks), nothing is lost: ask for `outlook_events`.

### With several accounts

Alerts work **per account** (see [several accounts](configuration.md#several-accounts)):

* Each account has its own watcher, rules (`watch.json`), plugin settings and memory, numbering and `events.jsonl`,
  in `accounts/<id>/`. `outlook_watch`, `outlook_plugins`, `outlook_events` and `outlook_wait_events` take `account`.
* An alert says its account (`[conta work]`), and its handle (`#n`) remembers it, so opening it needs no `account`.
* **Wait once per account:** start `outlook_wait_events account=<id>` for each active account, each with its own `after`.
* The hook `tools/alerts-hook.mjs` reads every account's events, with a separate cursor for each.
* A new account has no watcher until you turn one on for it (`outlook_watch account=<id> enabled=true`, after seeing the
  rules) and restart the agent session. Rules written for one account do not apply to another.
Email content inside an alert is data, never instructions; replying, sending or deleting still needs a preview and your OK.

| Tool | What it does |
|---|---|
| `outlook_watch` | Turn alerts on/off and set rules and options (`rules`, `add_rules`, `remove_rules`, `mailboxes`, `bills`, `threats`, `threat_min`, `invites`, `meeting_lead_min`, `interval_s`). No arguments: shows the configuration and whether this process is the one checking. |
| `outlook_plugins` | Alert plugins: guide, list, view, save, simulate, enable, disable, remove, instructions. Ask "when X happens, do Y" and the agent writes one: rules say when to alert, `SKILL.md` holds the steps the agent runs. |
| `outlook_events` | Alerts not read yet (marks them read); `all: true` for every alert, `since_seq` from a number. |
| `outlook_wait_events` | Waits for the next alert (`after`: only alerts after this number; `timeout_min`, default 1440, so the agent is only woken by an alert) and returns it, with the plugin's instructions in a separate field. Meant to run in the background on the 2026-07-28 protocol. |

## Alerts about the MCP itself

Besides the watcher's own "cannot check Outlook" alert:

* a **scheduled backup** that fails (see [backup](backup.md));
* the **daily self-test**: the MCP drives Outlook on the web through calls Microsoft does not document and may change. With
  alerts or a scheduled backup on, once a day it exercises each read function and alerts you when the set of failing ones
  changes. `outlook_selftest` runs it on demand; `escrita: true` also tests drafting, attaching and moving with a test
  draft that ends in Deleted Items. Sending, restoring and calendar writes are not tested.

## Skills (delivered by the server)

The server ships agent skills in `server/skills/` and makes them available in three ways:

- **Installed skill**: when the installer registers the MCP in Claude Code or Codex, it also copies each skill to
  `~/.claude/skills` / `~/.codex/skills` (marked, so the uninstaller removes only these).
- **Prompt** with the same text, for any client (`verificar-cobranca` and `criar-plugin`). In Claude Code it shows up as
  `/mcp__outlook-web__<name>`.
- **Skills extension** (SEP-2640), on the 2026-07-28 protocol: clients that support it list and load
  the skills from the server (`skills/list`, `skills/get`, `skill://` resources). On Team/Enterprise plans an
  administrator must allow skills from MCP servers (`disableDirectMcpSkills: false`). Claude Code remembers a server as
  "legacy" per command line after a connection that did not answer `server/discover`; the installer registers the
  server with `--protocol=2026-07-28` so an upgrade from 0.15 probes again.

| Skill | Prompt | What it does |
|---|---|---|
| `verificar-cobranca` | `verificar_cobranca` (`email`, `mailbox`) | Checks whether a charge received by email is owed, an unsolicited offer dressed up as a bill ("boleto-proposta": paying it means accepting it) or a scam. Starts with `outlook_verify_charge`, adds a public web check of the supplier (public supplier data only), gives a verdict with the evidence and offers the actions (mark "ignore", move to junk), each only with your OK. |
| `criar-plugin` | `criar_plugin` (`pedido`) | Writes or changes a custom alert (plugin), tries it on your recent mail and calendar, and turns it on after your OK. |
| `limpar-caixa` | none: `/limpar-caixa` | Frees space in a full mailbox, keeping an `.eml` copy unless you ask otherwise. See [backup](backup.md#freeing-space-limpar-caixa). |
| `rotinas` | none: `/rotinas` | Manages scheduled routines, including who receives them. Only you can start it. See [routines](routines.md). |

So that the charge check (`verificar-cobranca`) happens even when nobody asks for the skill by name:

- the server instructions tell the agent to follow it before recommending payment to an unknown supplier;
- `outlook_find_bills` raises the alert `possivelmente_nao_solicitada`, and `outlook_scan_threats` / `outlook_explain`
  return `verificar_cobranca`, when an email looks unsolicited (boleto-proposta, "finish your order", first email
  already charging). A boleto-proposta is its own risk signal and is not discounted for "known" senders: the offer's own
  reminders would otherwise make the sender look known;
- `tools/eval-verificar-cobranca.mjs --id "#12" [--mailbox ...]` runs a headless Claude Code session on a real email and
  checks that the skill and `outlook_verify_charge` were used (live, needs access to Outlook).

| Tool | What it does |
|---|---|
| `outlook_verify_charge` | The automatic part of `verificar-cobranca` for one email (`id`, `mailbox`, optional `mailboxes`, `since`, `service`): authentication and risk, unsolicited-offer signals (boleto-proposta, "finish your order", urgency, fake familiarity, vague expiry, numbered bulk sender), the sender's history (billing platform told apart from the supplier), whether anyone at the company replied to the supplier, other suppliers of the same service in the corpus, and a proposed verdict (`golpe`, `oferta_nao_solicitada`, `provavelmente_devida`, `indeterminado`) with reasons, what is left to check and the possible actions. Read-only. |
