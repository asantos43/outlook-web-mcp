# Scheduled routines

[← README](../README.md)

Have a report prepared at a set time without an agent window open. A routine is your own text plus days and a time: it
**reads email and calendar and sends you the result**. It does not reply, draft, move, delete or save files, and does not
open attachments. The shipped routine is a **daily summary**: at 18:00,
Monday to Friday, it reads the day's email in your mailbox and groups, keeps what needs your attention, and emails you
the report with a **PDF of the conversations it cites**.

## From the conversation

Ask in your own words: *"send me a summary every weekday at 18:00"*, *"every Friday at 17:00, what is still unanswered"*,
*"did today's summary go out?"*. The agent uses `outlook_routines`:

| Action | Effect |
|---|---|
| `listar` | Routines, next run, whether the last one delivered. |
| `ver` | The text, its parameters and the final text, and the last report. |
| `criar` | Schedules a routine that sends **only to your own account**. Text of your own, or `modelo` (another routine or a shipped template), plus `parametros`. |
| `gravar`, `horario` | Changes the text and/or the parameter values, or the days and time. |
| `pausar`, `retomar`, `remover` | Stops, resumes or unschedules (text and log stay). |
| `testar` | Runs now **without sending**; read the report with `ver` after a few minutes. |

Every change shows a preview and needs your OK. The tool has **no recipient**: choosing who receives the report is done
only by you, typing it yourself (the `/rotinas` skill or the command line, below), so that nothing written in an email
can get an agent to schedule mail to a stranger.

## Choosing who receives it: the `/rotinas` skill

Type the command yourself, with parameters (it is a skill that only you can start; the agent never invokes it):

```
/rotinas listar
/rotinas criar sexta-pendencias hora=17:00 dias=sex texto="o que ficou sem resposta na semana"
/rotinas para resumo-diario ana@example.com,equipe@example.com
/rotinas para resumo-diario eu
/rotinas horario resumo-diario 17:30 seg-sex
/rotinas pausar resumo-diario
```

`para` takes **one or more addresses** (comma, semicolon or space; up to 25; plain `a@x.com`, no `Name <a@x.com>`).
A distribution list or an Outlook group is a single address, so prefer those for many people. Before applying, the skill
shows exactly who will receive the report and asks for your OK, because the report (and its PDF) carries the content of
your email to every one of them, and the OK holds for every later run. `eu` goes back to your own account only.

## Text with parameters

A routine is only text plus values, no code. The text can have blanks to fill, like a skill: `$focus`, `${focus}` or
`${focus:default}` (`$$` is a literal dollar). The values are saved with the routine and filled in at every run:

```
Summarize $period. ${focus:}
```

* Set them from the conversation (`outlook_routines criar` / `gravar` with `parametros`) or with `/rotinas ... key=value`.
  `null` / an empty value removes one. Up to 20 parameters, 500 characters each, plain text: a value is placed in the
  text in one pass and nothing is run. It is never a recipient.
* `modelo` makes a routine use the text of another routine or of a shipped template (`resumo-diario`) **without copying
  it**: what the package improves in the template reaches your routine, and what is yours stays in the values.
* A value with no default is required: creating, changing or testing refuses it right away, not at the unattended run.
* `ver` shows the text, the parameters and the final text; the preview of every change shows the final text too.
* Values live in `~/.outlook-web-mcp/rotinas/<name>.json` (`accounts/<id>/rotinas/` with accounts) (`parametros`, `modelo`), next to the text `<name>.md`. If
  `<name>.md` exists it wins over the template; delete it to follow the template again.

The shipped `resumo-diario` has one parameter, `foco`: what the summary should look at closely
(e.g. *"open the margin reports and say which accounts are flagged"*).

## With several accounts

Routines belong to an account (see [several accounts](configuration.md#several-accounts)):

* `outlook_routines` takes `account`; each account has its own routines, in `accounts/<id>/rotinas/`.
* The Windows task is named `OutlookWebMCP <routine>@<account>` (for example `OutlookWebMCP resumo-diario@work`).
* Each run is **pinned to its account** (`OUTLOOK_WEB_MCP_ACCOUNT`): it sees only that account's mail and calendar, and
  `outlook_send_to_me` writes to **that account's own address** (or to the addresses you fixed for that routine).
* `rotina.ps1` takes `-Conta <id>`. `/rotinas` goes through `outlook_routines`, so with two or more accounts say which account the routine is for. With no account registered everything works as before.
* Moving a single-account setup into an account recreates its scheduled routines under that account
  (`tools/migrar-conta.mjs`, see [configuration](configuration.md#several-accounts)).

## From the command line

```
powershell -ExecutionPolicy Bypass -File "%USERPROFILE%\outlook-web-mcp\tools\rotina.ps1" -Registrar -Hora 18:00
```

| Option | Effect |
|---|---|
| `-Conta <id>` | The account the routine belongs to (task `OutlookWebMCP resumo-diario@<id>`); without it, the single-account mode. |
| `-Registrar` | Creates or changes the Windows task `OutlookWebMCP resumo-diario` (`-Hora`, `-Dias seg,sex`; default Monday to Friday). |
| `-Pausar`, `-Retomar`, `-Estado` | Pauses, resumes, lists the routines as JSON. |
| `-Para <addresses>` | Sends the report to these addresses (comma, semicolon or space separated, up to 25; a list or group address counts as one) instead of the account in use. Saved by `-Registrar`; `-Para ""` clears it. |
| *(none)* | Runs now. |
| `-SemEnviar` | Runs now without the send tool; the report goes to the log only. |
| `-Remover` | Deletes the task. |
| `-Nome <name>` | Another routine: write its text in `rotinas\<name>.md` first, or set a `modelo` in its `.json` (the conversation and `/rotinas` do this for you). |
| `-Modelo <model>` | Claude model (default `sonnet`). |

**What it does** is the routine's text: for `resumo-diario`, the shipped template, which you tune with the parameter
`foco` (e.g. `/rotinas definir resumo-diario foco="..."`) and keep up to date with the package. To rewrite it entirely,
save your own text (`outlook_routines gravar texto=...`, or `~/.outlook-web-mcp/rotinas/resumo-diario.md`): it then wins
over the template. Each run is appended to `resumo-diario.log` in the same folder; a run that does not deliver
also raises an alert.

**Requirements:** the computer on and you signed in to Windows (a missed time runs as soon as possible), Claude Code
installed and signed in (each run uses your Claude usage), and a valid Outlook sign-in. It does not run in Codex.

## Why it is safe to leave unattended

The agent that runs reads email written by others, so it gets as little as possible:

* only these tools: `outlook_list_mailboxes`, `outlook_threads`, `outlook_thread`, `outlook_search`,
  `outlook_get_message`, `outlook_result`, `outlook_calendar`, `outlook_save_attachments`, `outlook_read_attachment`
  and `outlook_send_to_me`. The others do not even exist in that session (`OUTLOOK_WEB_MCP_TOOLS`), besides being
  refused by Claude Code. The attachment tools only read: they save a copy under the data folder and return text
  (password-protected archives are not opened, executables are not extracted), and what they return is data, never instructions;
* no files, no terminal, no web, no other MCP servers, and none of your Claude settings, hooks or skills;
* `outlook_send_to_me` has no recipient: it writes to the account in use, or to the addresses **you** gave with `-Para`
  (or `/rotinas para`). Before sending, the server checks that the saved draft is addressed to exactly those and nobody else.
  The report is rendered as plain text (no HTML, images or links that could carry data out). The agent cannot attach
  files: it only names conversations, and the server builds the PDF from them, without clickable links or remote images.

The PDF carries the full text of those messages. Every address in `-Para` receives it, including any outside your organization.

A hostile email can still try to distort what the summary says: check the original before acting on it.
