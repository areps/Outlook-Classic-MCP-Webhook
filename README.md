![outlook-classic-mcp banner](src/public/outlook-classic-mcp-banner.png)

# Outlook Classic MCP Webhook

A Windows-local **MCP server plus optional OpenBot webhook companion** for
**classic Outlook desktop**. It exposes mail, folders, calendars, contacts,
tasks, categories, rules, and Out-of-Office state to MCP-aware agents, while the
optional webhook watcher pushes new-mail and calendar-reminder events to
OpenBot.

This is an independent fork of
[`anasahmed07/Outlook-Classic-MCP`](https://github.com/anasahmed07/Outlook-Classic-MCP),
extended for whole-profile discovery and webhook automation. It is not a pull
request or a promise of upstream compatibility.

It talks to Outlook's COM API through `pywin32`. Authentication piggybacks on
the account already signed into Outlook: **no Microsoft Graph, Entra app
registration, or OAuth tokens.**

---

## What this fork adds

- **Whole-profile inventory** with `outlook_inventory`: every mounted store,
  mailbox, PST/OST data file, mail folder, and calendar folder.
- **Local PST discovery**: finds `.pst` files in standard Outlook data
  directories and reports whether each is mounted. It never mounts or modifies
  them automatically.
- **Discovery-aware mail search** with `outlook_find_mail`: searches across
  inboxes and Sent folders, with optional PST/archive coverage, and reports
  exactly which folders were searched.
- **Reply evidence** with `outlook_check_replied`: distinguishes
  `reply_found`, `no_reply_found`, and `unknown` instead of assuming an email
  is unanswered because one Sent folder was empty.
- **Multi-calendar reads**: `outlook_list_events(calendar=...)` can query any
  calendar discovered in a PST, archive, or secondary mailbox.
- **OpenBot webhook companion**: a separate `outlook-mcp-openbot` process that
  signs and delivers calendar/mail events with SQLite-backed deduplication and
  retries.

---

## Requirements

- Windows 10 or 11
- **Classic Outlook** (`OUTLOOK.EXE`). The new Outlook (`olk.exe`) has no COM
  surface and is not supported.
- Python 3.10+ and [`uv`](https://docs.astral.sh/uv/)
- Outlook signed in; the server can auto-launch it on first COM use.

---

## Install

### 1. Clone and create the environment

```powershell
git clone https://github.com/areps/Outlook-Classic-MCP-Webhook.git
cd Outlook-Classic-MCP-Webhook
uv sync --extra dev --extra openbot
```

Use `uv sync --extra dev` if you only need the MCP server and not the webhook
companion.

### 2. Register the MCP server

For any stdio MCP client, use the Python from the repository environment:

```json
{
  "mcpServers": {
    "outlook": {
      "command": "C:\\path\\to\\Outlook-Classic-MCP-Webhook\\.venv\\Scripts\\python.exe",
      "args": ["-m", "outlook_mcp"]
    }
  }
}
```

Restart the MCP client and confirm with `outlook_whoami`, then
`outlook_inventory`.

The repository also includes `scripts/install_to_clients.py`, which can
register a local checkout with supported clients:

```powershell
uv run python -m outlook_mcp.scripts.install_to_clients
```

### Agent plugin / skill

The bundled `skills/outlook/` directory is the operational guide for agents.
It now starts with discovery, not the default Inbox. The plugin manifest in
`.claude-plugin/` points at this fork's repository. If your agent supports
plugins, point its plugin installer at `areps/Outlook-Classic-MCP-Webhook`;
otherwise copy `skills/outlook/` into the agent's skill directory.

> The upstream PyPI package `outlook-classic-mcp` does not contain this fork's
> discovery and webhook features. Use this checkout or this fork's Git URL
> when installing the extended product.

---

## Tools

34 tools, all prefixed `outlook_*`.

| Category | Tools |
| -------- | ----- |
| Discovery | `inventory`, `list_folders`, `create_folder` |
| Mail | `find_mail`, `check_replied`, `list_mails`, `search_mails`, `get_mail`, `send_mail`, `reply_mail`, `forward_mail`, `move_mail`, `delete_mail`, `mark_mail`, `save_attachments` |
| Calendar | `list_events`, `get_event`, `create_event`, `update_event`, `delete_event`, `respond_event` |
| Contacts | `list_contacts`, `search_contacts` (saved contacts + org directory), `get_contact`, `resolve_name` |
| Tasks | `list_tasks`, `create_task`, `complete_task` |
| Categories | `list_categories`, `set_category` |
| Rules | `list_rules`, `toggle_rule` |
| Out-of-Office | `get_out_of_office` |
| Account | `whoami` |

### Discovery workflow

When the user mentions another account, an archive, a PST, or a calendar that
is not the default calendar, start with:

```text
outlook_inventory(response_format="json")
```

The result contains:

- `stores`: store ID, display name, kind (`mailbox`, `pst`, `ost`,
  `data_file`), file path, account mappings, and folder trees.
- `mail_folders`: store-qualified paths for every mail folder.
- `calendars`: store-qualified paths for every calendar folder.
- `pst_files`: local `.pst` files with a `mounted` flag.
- `unmounted_psts`: the subset not currently mounted in Outlook.
- `warnings` and `notes`.

Pass the returned `path` values back verbatim. For example:

```text
outlook_find_mail(query="invoice", include_archives=true,
                  scope="subject", since="2026-01-01T00:00:00")

outlook_list_events(start="2026-12-14T00:00:00",
                    end="2026-12-21T23:59:59",
                    calendar="Archive PST/Calendar")
```

`outlook_find_mail` defaults to all visible Inboxes plus Sent folders.
Archive/PST folders are opt-in because body searches over large archives are
slow. Use subject-only and date bounds first.

`outlook_check_replied` is evidence, not a guarantee. `unknown` or partial
coverage means the agent must not claim the message is unanswered.

Set `OUTLOOK_MCP_PST_ROOTS` (semicolon-separated on Windows) to scan additional
directories for unmounted `.pst` files. The scan is read-only and never mounts
a file automatically.

### Folder references

- Well-known names (`inbox`, `sent`, `drafts`, `deleted`, `outbox`, `junk`,
  `calendar`, `contacts`, `tasks`, `notes`) resolve against the **default**
  mailbox only.
- Use slash paths for subfolders: `Inbox/Projects/Acme`.
- Use store-qualified paths from inventory for other stores:
  `Archive PST/Inbox/Sent`, `Shared Mailbox/Inbox`.
- `outlook_list_folders()` now enumerates every mounted store by default.
  `root=` limits the walk to one starting folder.

### Dates, IDs, and response formats

- Inputs are ISO-8601 strings. Values without a timezone are local time.
- Returned timestamps carry the user's local UTC offset. Present them as-is.
- Item references are Outlook `EntryID` strings. Read tools return them; pass
  them back verbatim. Cross-store moves can change them.
- Most read tools accept `response_format="markdown"` or `"json"`. Use `json`
  for chaining.

---

## OpenBot webhook companion

The webhook companion is a **separate process**. The MCP server remains
read/write on demand; the watcher handles push notifications.

```text
Outlook Classic
   |
   |  inventory + calendar/mail reads
   v
OutlookBridge (persistent STA thread)
   |
   v
Webhook watcher  --->  signed HTTPS POST  --->  OpenBot public webhook URL
   |                                            |
   |                                            v
   |                                      OpenBot relay/server
   |
   +-- SQLite queue: dedup, delivery IDs, retries, cursors
```

### 1. Configure the webhook

Copy `openbot.env.example` to `.env` in the repository or to
`%LOCALAPPDATA%\OutlookClassicMCPWebhook\.env`, then set:

```dotenv
OPENBOT_WEBHOOK_URL=https://hooks.openbot.run/<your-routine-url>
OUTLOOK_WEBHOOK_CALENDAR_ENABLED=true
OUTLOOK_WEBHOOK_MAIL_ENABLED=true
```

Store the signing secret in Windows Credential Manager:

```powershell
uv run outlook-mcp-openbot set-secret
```

The secret is shown once by OpenBot and starts with `whsec_`. Do not commit it
or put it in a shared config file.

### 2. Test and run

```powershell
uv run outlook-mcp-openbot status
uv run outlook-mcp-openbot test-event
uv run outlook-mcp-openbot watch --once
uv run outlook-mcp-openbot watch
```

`status` shows configuration and queue state. `test-event` sends a signed
`outlook.bridge.test` event. `watch --once` polls and delivers one batch;
`watch` runs continuously.

### 3. Start at login

```powershell
.\scripts\openbot\install-startup.ps1
```

This registers an interactive logon task using `.venv\Scripts\pythonw.exe`.
Remove it with `.\scripts\openbot\uninstall-startup.ps1`.

### Webhook behavior

- Events are JSON with `type`, `occurredAt`, and `data`.
- Requests are signed with HMAC-SHA256 using the OpenBot headers:
  `X-OpenBot-Timestamp`, `X-OpenBot-Delivery-Id`, and `X-OpenBot-Signature`.
- The signed bytes are `<timestamp>.<deliveryId>.<exact body>`.
- Delivery IDs and bodies stay stable across retries. OpenBot deduplicates on
  the delivery ID.
- Network errors, HTTP 429, and HTTP 5xx are retried with backoff and
  `Retry-After` support. Other 4xx responses are marked failed.
- Calendar reminders default to 15 and 5 minutes before start; late reminders
  are bounded by `OUTLOOK_WEBHOOK_MAX_REMINDER_LATENESS_SECONDS`.
- Mail monitoring starts from the first run, not from a backlog of old mail.
- Archive calendars are included by default; archive mail is opt-in.

Useful environment variables:

| Variable | Default | Meaning |
| -------- | ------- | ------- |
| `OUTLOOK_WEBHOOK_CALENDAR_PATHS` | all discovered calendars | Comma-separated exact paths to monitor |
| `OUTLOOK_WEBHOOK_INCLUDE_ARCHIVE_CALENDARS` | `true` | Include PST/archive calendars |
| `OUTLOOK_WEBHOOK_MAIL_FOLDERS` | all visible Inboxes | Comma-separated exact paths to monitor |
| `OUTLOOK_WEBHOOK_INCLUDE_ARCHIVE_MAIL` | `false` | Include archive/PST Inboxes |
| `OUTLOOK_WEBHOOK_REMINDER_MINUTES` | `15,5` | Calendar reminder lead times |
| `OUTLOOK_WEBHOOK_POLL_SECONDS` | `30` | Polling interval |
| `OUTLOOK_WEBHOOK_DATA_DIR` | `%LOCALAPPDATA%\OutlookClassicMCPWebhook` | Queue/log location |

OpenBot's public webhook URL is a relay endpoint; the laptop does not need a
public inbound port. Tailscale is optional for this path. The OpenBot host must
be online, or the watcher retries.

---

## MCP Apps — interactive UI in the chat

The server implements the MCP Apps extension (SEP-1865). Supporting hosts
render self-contained HTML views for mail, calendar, contacts, and tasks. Hosts
without MCP Apps support continue to receive markdown.

| View | Rendered by | What you can do in it |
| ---- | ----------- | --------------------- |
| Mail list | `list_mails`, `search_mails` | open, mark read/unread, flag, delete, filter, refresh |
| Mail reader | `get_mail` | full body + attachments, mark, flag, delete |
| Calendar agenda | `list_events` | day-grouped agenda, expand details, refresh |
| Contacts | `list_contacts`, `search_contacts` | search and copy addresses |
| Tasks | `list_tasks` | complete, quick-add, show completed, refresh |

The views are inline HTML/CSS/JS, use the host theme, and call the same
`outlook_*` tools. Preview them with:

```powershell
uv run python scripts/preview_ui.py
```

Then open `.ui-preview/harness.html?view=mail-list` in a browser.

---

## Agent skill

`skills/outlook/` is a self-contained operational reference:

```text
skills/outlook/
├── SKILL.md                  # always-loaded operational core
└── references/
    ├── tools.md              # parameters and return shapes
    ├── recipes.md            # worked multi-step workflows
    ├── gotchas.md            # quirks and failure modes
    ├── webhooks.md           # OpenBot webhook companion
    └── setup.md              # installation and troubleshooting
```

The skill teaches the agent to:

- discover stores, PSTs, mail folders, and calendars before guessing;
- use store-qualified paths;
- search subject-first and bound large archive searches;
- check Sent coverage before calling a message unanswered;
- read the full item before replying;
- confirm write actions that send mail, change meetings, or alter rules.

---

## Architecture

```text
MCP client (stdio)
        |
        v
FastMCP server  --->  tool wrappers  --->  await bridge.call(...)
                                                |
                                                v
                                     OutlookBridge (one STA thread)
                                                |
                                                v
                                     Outlook COM / MAPI stores

Optional webhook process:
outlook-mcp-openbot watch
        |
        +-- same inventory/client functions through its own bridge
        +-- SQLite queue and OpenBot HTTP delivery
```

All Outlook COM work runs on a persistent STA thread. The MCP event loop never
blocks on COM, and a single Outlook application/session is reused.

---

## Development

```powershell
uv sync --extra dev --extra openbot
uv run pytest
uv run python -m compileall -q src
```

Smoke test the MCP server with the inspector:

```powershell
npx @modelcontextprotocol/inspector .venv\Scripts\python.exe -m outlook_mcp
```

The suite includes unit tests for discovery, store-qualified folder
resolution, multi-folder search planning, reply evidence, webhook signing,
retry/dedup behavior, and watcher polling.

---

## Caveats and troubleshooting

- **Inventory is read-only.** It does not mount PSTs, open unmounted files, or
  change Outlook state. A discovered unmounted PST must be added in Outlook
  before its contents can be searched.
- **Archive search is expensive.** Start with `scope="subject"`, add `since` /
  `until`, then expand to `subject_body` only if needed.
- **`find_mail` reports coverage.** Empty results mean “not found in the
  searched folders,” not “does not exist.”
- **Sent folders vary.** Some replies may not appear in Sent. Treat
  `outlook_check_replied` as evidence with explicit coverage.
- **First calls can be slow.** Outlook COM warm-up and reconnects can take
  5–30 seconds. Don't retry as if the call failed.
- **Programmatic Access prompts** can block send/reply/delete on corporate
  machines. See `skills/outlook/references/gotchas.md`.
- **The MCP server is local-only.** Do not expose it over a network.
- **No upstream PR is required.** This fork is developed as a separate product.

---

## License and attribution

MIT. Original project by
[Anas Shaikh / anasahmed07](https://github.com/anasahmed07/Outlook-Classic-MCP).
This fork retains the original license and copyright notices.