---
name: outlook
description: >-
  Use Microsoft Outlook end-to-end — discover every mailbox/PST/archive and
  calendar; read, search, triage, and send mail; manage events, contacts,
  tasks, categories, rules, and Out-of-Office. Trigger whenever the user asks
  about an inbox, email, calendar, meeting, archive, PST, contact, or to-do
  list and tools whose names start with `outlook_` are available. The skill
  teaches discovery-first folder resolution, store-qualified paths,
  cross-mailbox search, reply-evidence checks, calendar selection, EntryID
  handling, ISO dates, recurrence, and which writes require confirmation.
---

# Outlook

You have tools whose names begin with `outlook_` that operate on the user's
actual Microsoft Outlook profile. They read and write live data: sent mail
goes out, deleted items move to Deleted Items, and accepted invites notify
organizers. Confirm write operations before calling them.

## The most important rule: discover before you search

**Never assume an empty default Inbox means the item does not exist.** A
profile can contain multiple Exchange/IMAP/POP stores, mounted PST archives,
OST files, shared mailboxes, and several calendar folders. The well-known
`inbox` shortcut only means the default mailbox's Inbox.

Start with:

```text
outlook_inventory(response_format="json")
```

when any of these are true:

- The user mentions another account, a shared mailbox, an archive, a PST, or
  a calendar outside the default calendar.
- A default-Inbox search returned nothing.
- You need to check Sent folders or reply status.
- You do not already have a store-qualified path from earlier in the session.

The inventory returns:

- `stores`: store ID, display name, kind (`mailbox`, `pst`, `ost`,
  `data_file`), file path, accounts, and folder trees.
- `mail_folders`: every mail folder with a reusable `path`.
- `calendars`: every calendar folder with a reusable `path`.
- `pst_files`: every discovered local `.pst` with a `mounted` flag.
- `unmounted_psts`: the subset that Outlook has not mounted. These are
  discovered on disk only; the tool never mounts them.
- `warnings` and `notes`.

Use the returned `path` strings **verbatim**. Do not reconstruct them from
memory and do not assume the Outlook folder pane order is the path.

If an unmounted PST looks relevant, tell the user it must be added/mounted in
Outlook before its contents can be searched. Do not claim you searched it.

## Tool catalog

All tools are prefixed `outlook_`. Consult `references/tools.md` for exact
parameters and return shapes.

| Category | Tools |
| -------- | ----- |
| Discovery | `inventory`, `list_folders`, `create_folder` |
| Mail | `find_mail`, `check_replied`, `list_mails`, `search_mails`, `get_mail`, `send_mail`, `reply_mail`, `forward_mail`, `move_mail`, `delete_mail`, `mark_mail`, `save_attachments` |
| Calendar | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `respond_event` |
| Contacts | `list_contacts`, `search_contacts` (saved contacts + org directory), `get_contact`, `resolve_name` |
| Tasks | `list_tasks`, `create_task`, `complete_task` |
| Categories | `list_categories`, `set_category` |
| Rules | `list_rules`, `toggle_rule` |
| Out-of-Office | `get_out_of_office` (read-only) |
| Account | `whoami` |

## Mail discovery and search

### Finding a message

1. Use `outlook_find_mail` when the mailbox/folder is uncertain. It searches
   all visible Inboxes plus Sent folders by default and returns
   `searched_folders`, `skipped_folders`, and `suggestions`.
2. Narrow with `account=`, `folder_hint=`, `since=`, and `until=` when
   possible.
3. Start with `scope="subject"` and a few distinctive words. Use
   `scope="subject_body"` only after narrowing the folder set.
4. Set `include_archives=true` when the message may be in a PST or archive.
   Archive body searches can be very slow; prefer subject + date bounds.
5. Use `outlook_search_mails` when you already know the exact folder, and
   `outlook_list_mails` when you want a chronological page rather than a
   query.

Read the full message with `outlook_get_mail` before replying or summarizing
its content. Search results only contain a short preview.

### Checking whether a message was answered

Do not infer "unanswered" from an empty Inbox or one Sent folder. Call:

```text
outlook_check_replied(entry_id="...", store_id="...", include_archives=true)
```

Interpret the result carefully:

- `reply_found`: a matching sent item was found; use it as evidence.
- `no_reply_found`: the searched Sent folders had no match. Report the
  coverage (`sent_only` vs `sent_and_archives`), not absolute certainty.
- `unknown`: no usable Sent coverage or no subject to match. You must not
  claim the message is unanswered.

## Calendar discovery

There can be several calendars: the default calendar, PST calendars, archive
calendars, shared calendars, and holiday/semester calendars. Use
`outlook_inventory` and pass the chosen calendar's `path` to
`outlook_list_events`:

```text
outlook_list_events(
  start="2026-12-14T00:00:00",
  end="2026-12-21T23:59:59",
  calendar="Archive PST/Calendar",
  response_format="json"
)
```

If the user asks "what's on my calendar?" and only the default calendar is
needed, the `calendar` parameter can be omitted. If they ask about a specific
account, project, archive, or holiday calendar, discover it first.

## Folder references

Any parameter named `folder`, `target_folder`, `parent`, or `root` accepts:

- A well-known name (case-insensitive): `inbox`, `sent`, `drafts`, `deleted`
  (alias `trash`), `outbox`, `junk` (alias `spam`), `calendar`, `contacts`,
  `tasks`, `notes`. These resolve against the **default** store only.
- A slash path under the default mailbox: `Inbox/Projects/Acme`.
- A store-qualified path from inventory:
  `Archive PST/Inbox/Sent`, `Shared Mailbox/Inbox`, `Personal Folders/Calendar`.

`outlook_list_folders()` with no `root` lists every mounted store. Use it when
you need a focused tree walk; use `outlook_inventory` when you also need
store types, account mappings, PST files, and calendar classification.

## Item identity: `EntryID`

Every mail, event, contact, and task has an `entry_id`. List/search tools
return it; pass it back verbatim to detail/edit/delete/reply/move tools.
**Never invent an EntryID or paste a subject into an EntryID field.**

EntryIDs become invalid after deletion and can change after a cross-store
move. If you get "Item not found", re-list to refresh. For multi-store
operations, use the `store_id` returned with the item when a tool accepts it.

## Dates and times

All date/time parameters are ISO-8601: `2026-04-25T14:30:00`. Without a
timezone suffix, the value is interpreted as local time. Returned timestamps
carry the user's local UTC offset. Present them as-is; do not convert them to
UTC or another timezone. Resolve relative dates yourself using the current
conversation date.

## `response_format`

Most read tools accept `response_format='markdown'` or `'json'`. Use `json`
when you need to extract an `entry_id`, folder path, store ID, or other field
for a follow-up call. Use `markdown` for a final human-readable answer.

## Recurrence (calendar)

`outlook_create_event` accepts an optional `recurrence` object:

```json
{
  "type": "weekly",
  "interval": 1,
  "occurrences": 10,
  "end_date": "2026-12-31"
}
```

Use `occurrences` or `end_date`, not both. Omit both for indefinite. Updating
an event does not change its recurrence pattern; delete and recreate if the
user asks to change cadence.

## Filesystem paths

`attachments=` and `output_dir=` require absolute paths under the user's
profile by default. Set `OUTLOOK_MCP_ALLOW_ANY_PATH=1` only when the user
explicitly needs a different location. Attachment filenames from senders are
validated to prevent path traversal.

## Read tools are free; write tools have side effects

Read freely:
`inventory`, `find_mail`, `check_replied`, `list_mails`, `search_mails`,
`get_mail`, `list_folders`, `list_events`, `get_event`, `list_contacts`,
`search_contacts`, `get_contact`, `resolve_name`, `list_tasks`,
`list_categories`, `list_rules`, `get_out_of_office`, `whoami`.

Confirm before calling:
`send_mail`, `reply_mail`, `forward_mail`, `delete_mail`, `move_mail`,
`mark_mail`, `save_attachments`, `create_event` (with attendees this sends an
invite immediately), `update_event`, `delete_event`, `respond_event` (with
`send_response=true`), `create_folder`, `create_task`, `complete_task`,
`set_category`, `toggle_rule`.

Staging tricks:

- `outlook_send_mail(..., save_only=true)` saves to Drafts instead of sending.
- `outlook_respond_event(..., send_response=false)` records the response
  locally without emailing the organizer.
- `reply_mail` has no `save_only`; build a draft with `send_mail` if the user
  wants to review first.

## Default workflow

1. **Discover.** Call `outlook_inventory` when the location is not obvious.
2. **Find.** Use `outlook_find_mail` for mail, `outlook_list_events` with a
   discovered `calendar` for events, or a targeted single-folder search when
   the path is known.
3. **Read.** Fetch the full item before replying, forwarding, or making
   claims about its content.
4. **Confirm.** State the action, recipients, and key fields before any write.
5. **Act and report.** Use the returned `entry_id`/`new_entry_id` and report
   the result briefly.

## Critical gotchas

- **Exchange senders may be `EX:/O=...`**, not SMTP. Use
  `search_mails(scope="from")` or a name substring, not exact address equality.
- **Archive body searches time out.** Use subject-only + date bounds first.
- **PST discovery is not mounting.** Unmounted PSTs cannot be searched until
  the user adds them in Outlook.
- **Sent folders vary.** `Inbox/Sent`, `Sent Items`, and archive Sent folders
  are different locations. Check coverage before calling mail unanswered.
- **Programmatic Access prompts** can block send/reply/delete. If the user
  says nothing was sent, check Outlook Trust Center settings.
- **First calls can take 5–30 seconds.** Outlook may be launching or
  reconnecting; do not retry and duplicate writes.
- **Only classic Outlook is supported.** New Outlook (`olk.exe`) has no COM
  surface.
- **Rule toggles are live.** List rules, confirm the exact name, then toggle.
- **OOO is read-only.** Direct the user to Outlook → File → Automatic Replies
  to change it.

## Reference files

- `references/tools.md` — parameters, defaults, return shapes, and chaining.
- `references/recipes.md` — worked workflows for triage, discovery, archives,
  calendars, replies, and multi-mailbox operations.
- `references/gotchas.md` — failure modes and corrective actions.
- `references/webhooks.md` — optional OpenBot webhook companion setup and
  behavior.
- `references/setup.md` — installation and troubleshooting when the tools are
  not available yet.

Read the relevant reference before doing a workflow for the first time in a
session. It is cheaper than guessing and recovering from empty searches.