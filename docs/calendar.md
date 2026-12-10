# Calendar

[← README](../README.md)

Your calendar and the group calendars.

## Reading

| Tool | What it does |
|---|---|
| `outlook_calendar` | Events in a period (default: today + 7 days) for your calendar or a group's (`mailbox`), recurrences expanded: when, subject, location, organizer, your response, show-as, attendees, Teams. `query` filters by text; cancelled events are hidden unless `include_cancelled`. |
| `outlook_calendar_event` | One event: attendees with each one's response, Teams link, reminder, recurrence, attachments and description. |
| `outlook_calendar_free` | Free slots in **your** calendar within working hours (default 09:00–18:00, weekdays, 30 min). Tentative counts as busy unless `tentative_as_busy: false`. It accepts `attendees`, but Outlook on the web refuses the availability call used (`NotImplementedException`), so other people come back as "no data". |

## Writing

Anything that notifies other people (invitations, meeting updates, cancellations, replies to invitations) takes two calls: the first returns a preview and a `confirm_token`, the second, with the user's explicit OK, runs it. Events that only touch your own calendar run directly, are journaled, and `outlook_undo` reverts them.

| Tool | What it does |
|---|---|
| `outlook_calendar_create` | New event (`subject`, `start`, `end` or `duration_min`, `all_day`, `location`, `body`, reminder, show-as, private, categories). With `attendees`/`optional_attendees` it is a meeting and invitations are sent; `teams: true` asks for a Teams link, but Outlook does not create it by this route: the tool warns you to turn on "Teams meeting" in Outlook. |
| `outlook_calendar_update` | Change only what you pass; moving the start keeps the duration; add/remove attendees. Your own event: direct + undo. Meeting you organize: update sent to attendees (`notify: false` to skip). Someone else's invitation: reminder, show-as, private and categories only. |
| `outlook_calendar_delete` | Your own event goes to Deleted Items (undo puts it back). Meeting you organize: cancels it for everyone (optional `message`). Single occurrence or whole series: confirmation required, no undo. |
| `outlook_calendar_respond` | Accept, tentative or decline an invitation, with an optional message; `send_response: false` answers without notifying the organizer. |
