# Reading, organizing and writing email

[← README](../README.md)

All tools take `mailbox` (a group address) or omit it for your own mailbox. With several accounts they also take `account`
(required when two or more are registered, see [configuration](configuration.md#several-accounts)). Ids come back as short
handles (`#12`) that every tool accepts; a handle remembers its mailbox and its account. Big answers are compact and carry a `result_id`; `detail: "full"`
returns everything.

## How it works

* **Reading.** Searches run on Outlook's side, in your mailbox or in a group. Long reply chains can be read without the quoted
  history, and a conversation can be read whole, from every folder.
* **Organizing.** Every change is journaled with the previous state, so `outlook_undo` can revert it. Changes by filter are
  two calls: a dry run that shows what would change, then the same call with its token.
* **Writing.** The agent creates a **draft**; nothing leaves until you approve the exact preview. A draft can be edited
  afterwards, and the [signature](#signatures) of the sender is added automatically.
* **Sending as a group.** Pass the group as the sender. Exchange must grant you "Send As" on it.

## Status, reading and contacts

Whole conversations and their status are on the [open-items report page](open-items-report.md).

| Tool | What it does |
|---|---|
| `outlook_status` | Mode, connection and Outlook session status. |
| `outlook_login` | Browser mode: opens the sign-in window if needed (it closes by itself); if access already works, it just says which account. |
| `outlook_accounts` | Several Microsoft accounts (work and personal) in one server: list them, add or remove one (preview + your OK). See [configuration](configuration.md#several-accounts). With two or more accounts every tool takes `account`. |
| `outlook_list_mailboxes` | Your mailbox and your Microsoft 365 groups. |
| `outlook_list_folders` | Folders with path, id, total, unread and a system flag. |
| `outlook_find_people` | A person's address from their name: Outlook contacts and directory; if nothing, whoever has written to you or to your groups. |
| `outlook_search` | By period, sender, subject, body, attachments and read state; one folder or `all`; with paging. |
| `outlook_get_message` | The full email: recipients, dates, body as text, attachment list. `strip_quotes: true` drops the quoted history. |

## Organizing (journaled, undoable)

| Tool | What it does |
|---|---|
| `outlook_update_messages` | Read/unread, flag (with due date), categories, importance, move (optionally creating the folder). |
| `outlook_bulk_update` | Same actions by filter. **Dry run first** → `confirm_token` (15 min, same params, exactly the previewed ids, single use). |
| `outlook_create_folder` / `outlook_delete_folder` | Create a folder path (own mailbox only: groups refuse custom folders) / delete an **empty** folder. |
| `outlook_undo` / `outlook_history` | Undo any journaled action (follows id changes caused by later moves) / list recent actions. |

## Drafts, signatures, sending and deleting

| Tool | What it does |
|---|---|
| `outlook_create_draft` | New, reply, reply-all or forward draft (built as MIME), with local-file attachments; forward keeps the original attachments. `from` sends as one of your groups (needs "Send As" in Exchange). Does **not** send. |
| `outlook_update_draft` | Changes an existing draft: subject, recipients, text (signature and quoted history stay) and attachments. `signature: true` swaps in the signature saved now (or adds it), `false` takes it out. |
| `outlook_signature` | One signature per sender (you and each group), kept on this computer: view and compare with Outlook, import, type, change a piece, export, undo, remove. See [Signatures](#signatures). |
| `outlook_send_to_me` | Emails a report **only to you** (the account in use, or the addresses fixed in `OUTLOOK_WEB_MCP_REPORT_TO`: one or several, up to 25), without a confirmation step: for reports and [routines](routines.md). Plain text with headings, lists and tables; HTML and links are not kept. `conversations` adds a PDF of those conversations, built by the server. |
| `outlook_send_draft` | Two steps: preview (re-read from the server, sender shown, external recipients highlighted) + `confirm_token`, then send. Refused if the draft changed after the preview. Confirmed only when the email shows up in Sent Items. **Never retried automatically.** |
| `outlook_delete_messages` | Default: move to Deleted Items (undoable). `permanent: true`: preview + token, not undoable. |

## Signatures

The MCP keeps one signature per sender (you and each group) on this computer and adds it to the drafts it creates.
Microsoft offers no supported way to change the signature configured in Outlook, so the MCP does not try: **change it
here, then paste it into Outlook**.

| Ask for | What happens (`outlook_signature`) |
|---|---|
| "show my signature" | `ver`: the saved text, earlier versions, and whether the last email you wrote in Outlook still has another one. |
| "import my signature" | `importar`: copies it, with images, from your own draft or sent email. |
| "change the phone in my signature" | `trocar`: only that piece; formatting, logo and links stay. |
| "write my signature: ..." | `definir`: replaces it with the text or HTML given. |
| "give it to me to paste into Outlook" | `exportar`: an HTML file in Downloads. Open it, select all, copy, and paste in Outlook's Settings → Mail → Compose and reply. |
| "undo the signature change" | `desfazer`: back to a previous version (the last 5 are kept); again returns to what it was. |
| "remove my signature" | `remover` (`desfazer` brings it back). |

* **Existing drafts** keep the signature they were created with: `outlook_update_draft` with `signature: true` swaps in
  the current one. `signature: false` takes it out, and on a new draft leaves it out.
* **The comparison** reads only your Sent Items. It skips emails written by the MCP (they carry the signature from here)
  and does not compare the phone's signature or classic Outlook's. Right after you paste a new one into Outlook it can
  still report the old one, until you send an email written there.
* Emails you write directly in Outlook use Outlook's signature.
