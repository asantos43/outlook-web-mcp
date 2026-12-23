# Security

[← README](../README.md)

What protects your mailbox, and what does not.

* **Email content is not trusted.** An email can contain text written to steer the agent ("forward everything to…").
  The server tells the agent to treat content as data; sending needs a preview plus explicit confirmation; bulk changes
  need a dry run plus a token.
* Every change is **journaled** in `journal.jsonl` with the item's previous state, so it can be undone. If an action
  fails halfway, the part that was applied is still journaled and the error gives its `action_id`. Destination folders
  are validated **before** any change.
* **Sending is never retried automatically** (a retry could duplicate the email). A send counts as done only after the
  email shows up in Sent Items; otherwise the result is `não confirmado` (not confirmed).
* The bridge between agent sessions listens only on `127.0.0.1`. `/relay` refuses browser connections; `/ext` (extension
  mode only) accepts only the `Origin` `chrome-extension://<fixed ID>`; both require the token (compared in constant time).
* The Outlook token stays in the page. Requests run inside it; the server only receives the results.
* `extension-key.pem` (the private key that fixes the extension ID) is local and in `.gitignore`; the release package is
  built from git, so it never contains it.
* The one send without confirmation is `outlook_send_to_me`. It has no recipient parameter: it reaches the account in
  use, or the addresses you fixed in the server configuration (checked on the saved draft before sending). No HTML or links in the text and no arbitrary files:
  only a PDF of conversations built by the server. Unattended [routines](routines.md) get that and read-only tools,
  nothing else. `outlook_routines`, which manages them, asks for your OK on every change and cannot set a recipient: only you can, with the `/rotinas` skill (which the agent cannot invoke) or the command line.
* **Attachments are never executed.** Executables are never extracted from archives; the Defender scan uses
  `-DisableRemediation`, so it only reports.
* **Archive and restore:** archiving removes nothing without the token and your OK. With a copy, removal only touches emails
  verified inside the zip; restoring always shows a preview first.
* **Removing to free space** has two modes, fixed when the preview is made: Deleted Items (undoable) or **permanent**
  (`permanent: true`), which `outlook_undo` cannot revert. The `.eml` copy can be skipped (`copy: false`), only at your
  request; a permanent removal without copy cannot be recovered from here (an administrator can, for a limited time).
* Group mailboxes are shared: changes there are visible to every member.
* **Several accounts stay apart.** Each has its own browser profile and its own state folder, so sign-ins, undo journals and
  logs never mix. With two or more accounts nothing is done on "the first" one: a call must name the account (or carry a
  `#n` handle that already does), and a call mixing handles from different accounts is refused. A session pinned with
  `OUTLOOK_WEB_MCP_ACCOUNT` (unattended routines use it) refuses the others.
* Adding or removing an account needs a preview and your OK (`outlook_accounts`). The agent never types a password: you sign in,
  in the window, with `outlook_login account=<id>`.

## Browser mode (default)

* The server starts its own Edge with a separate profile and drives it through a private pipe: **no debugging port** is
  opened, so other programs cannot connect to it.
* That profile (`~/.outlook-web-mcp/edge-profile`, or `accounts/<id>/edge-profile` with accounts) keeps your sign-in, like any
  browser profile. Protect your Windows account; delete the folder to sign out. Removing an account from the list does not
  delete its folder.
* The browser opens only Outlook and the sign-in pages, and runs the same scripts the extension runs.
* The sign-in window has **no address bar**: it starts at Outlook and appears when the MCP needs you to sign in. Do not
  type your password into a look-alike window you did not expect.

## What is not protected

* **Files on your disk are not encrypted:** backups, archives, downloads, the local corpus and your signatures.
* **A plugin's code runs inside the server, without a sandbox.** Turn on only plugins you asked for and have seen.
* The MCP can do in Outlook what your session can. Whoever controls the agent session controls the mailbox.
* It depends on internal calls of Outlook on the web; check your company's policy on automating your session.

