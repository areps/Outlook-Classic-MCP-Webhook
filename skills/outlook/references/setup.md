# Setting up Outlook Classic MCP Webhook

Read this file when the `outlook_*` tools are not available yet, or when the
user wants to install this fork's MCP server and optional OpenBot webhook
companion.

## Prerequisites — verify these first

1. **Windows 10 or 11.** macOS and Linux are not supported; there is no Outlook
   COM API there.
2. **Classic Outlook desktop** (`OUTLOOK.EXE`). The new Outlook (`olk.exe`) has
   no COM surface. If the "New Outlook" toggle is on, switch it off and reopen
   classic Outlook.
3. **Python 3.10+ and `uv`.** Install `uv` if needed:

   ```powershell
   powershell -ExecutionPolicy ByPass -c "irm https://astral.sh/uv/install.ps1 | iex"
   ```

   Open a fresh terminal and confirm `uv --version`.
4. **An Outlook profile already signed in.** The integration uses Outlook's
   own session. No Microsoft Graph, Entra app, OAuth token, or SMTP password is
   needed.

Outlook does not need to be open before install; the bridge auto-launches it
on first COM use.

## Install this fork

```powershell
git clone https://github.com/areps/Outlook-Classic-MCP-Webhook.git
cd Outlook-Classic-MCP-Webhook
uv sync --extra dev --extra openbot
```

Use `uv sync --extra dev` for MCP-only installs without the webhook companion.

> The upstream PyPI package `outlook-classic-mcp` does not contain this fork's
> discovery and webhook features. Use this checkout or the fork's Git URL.

## Register the MCP server

For any stdio MCP client, add:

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

Use the actual path on the user's machine. Most clients call the top-level key
`mcpServers`; VS Code's `mcp.json` uses `servers`.

The smart client installer can also register a local checkout:

```powershell
uv run python -m outlook_mcp.scripts.install_to_clients
```

Supported clients include Claude Desktop, Claude Code, Cursor, Cline,
Continue, and Windsurf. The installer snapshots existing config files before
merging and is idempotent.

Restart the MCP client after registration. Confirm with:

```text
outlook_whoami()
outlook_inventory(response_format="json")
```

`outlook_inventory` should show every store, mail folder, calendar, and
mounted/unmounted PST. If it only shows the default mailbox, the client is
probably still running the upstream PyPI package rather than this checkout.

## Install the agent skill

Copy `skills/outlook/` into the agent's skill directory, or install the plugin
from this fork. The skill contains the operational rules and references. It is
not optional in practice: without it, agents tend to guess the default Inbox
instead of discovering PSTs, archives, Sent folders, and other calendars.

## Optional: OpenBot webhook companion

Install the extra and create an OpenBot webhook routine:

```powershell
uv sync --extra openbot
uv run outlook-mcp-openbot set-secret
```

Copy `openbot.env.example` to `.env` (or
`%LOCALAPPDATA%\OutlookClassicMCPWebhook\.env`) and set
`OPENBOT_WEBHOOK_URL`. Then:

```powershell
uv run outlook-mcp-openbot status
uv run outlook-mcp-openbot test-event
uv run outlook-mcp-openbot watch --once
uv run outlook-mcp-openbot watch
```

For logon startup:

```powershell
.\scripts\openbot\install-startup.ps1
```

See `references/webhooks.md` for event shapes, signing, retries, and all
configuration variables.

## Optional environment variables

MCP server:

- `OUTLOOK_MCP_ALLOW_ANY_PATH=1` — disables the user-profile sandbox on
  `attachments=` and `output_dir=`. Use only when the user explicitly needs
  paths outside `C:\Users\<them>\...`.
- `OUTLOOK_MCP_PST_ROOTS` — path-separated list of directories to scan for
  unmounted `.pst` files. Defaults to `Documents\Outlook Files` and
  `AppData\Local\Microsoft\Outlook`. The scan is read-only.

Webhook companion:

- `OPENBOT_WEBHOOK_URL` — OpenBot routine webhook URL.
- `OUTLOOK_WEBHOOK_CONFIG` — explicit `.env` path.
- `OUTLOOK_WEBHOOK_DATA_DIR` — queue/log directory.
- `OUTLOOK_WEBHOOK_CALENDAR_PATHS` — comma-separated exact calendar paths.
- `OUTLOOK_WEBHOOK_MAIL_FOLDERS` — comma-separated exact mail folder paths.

See `references/webhooks.md` for the full list.

## First-call behavior

The first `outlook_*` call after a fresh install or reboot can take 5–10
seconds while Outlook's COM surface boots. A reconnect after Outlook closes
can take 15–30 seconds. Do not retry as if the call failed; that can duplicate
write operations.

## Troubleshooting tree

### "I installed it but `outlook_*` tools still don't show up."

1. Fully quit and reopen the MCP client (not just a new chat).
2. Confirm the client config points at this checkout's `.venv` Python.
3. Re-run `uv run python -m outlook_mcp.scripts.install_to_clients` if using
   the smart installer.
4. Confirm the config entry exists under `mcpServers` (or `servers` in VS Code).

### "Inventory only shows the default mailbox."

The client is probably running the upstream PyPI package or a stale `uvx`
cache. Point it at this checkout's `.venv` Python and restart the client.

### "Outlook COM thread did not become ready."

1. Open Outlook manually and let it finish loading.
2. Sign in if prompted.
3. Restart the MCP client.
4. If Outlook was closed mid-session, the bridge normally reconnects on the
   next call; give it 15–30 seconds.

### Send / reply / forward "succeeds" but nothing goes out

Outlook's Programmatic Access security may be blocking the call. See
`gotchas.md` → "You said you sent it but I don't see it in Sent Items." The
setting is under Outlook → File → Options → Trust Center → Programmatic
Access. On corporate machines IT may need to whitelist the Python interpreter.

### "I found a PST on disk but can't search it."

An unmounted PST is only a file. Add it in Outlook via File → Open & Export →
Open Outlook Data File, then call `outlook_inventory` again. The tool never
mounts it automatically.

### "The archive search is slow or timed out."

Use `outlook_find_mail` with `scope="subject"`, a short query, and `since` /
`until`. Include archives only when needed. Avoid `subject_body` across the
whole archive.

### "OpenBot accepted the test event but nothing happened."

HTTP 202 means OpenBot accepted the event; it does not mean the agent run
finished. Check the routine history in OpenBot. If the host is offline, the
watcher retries.

## What you do not need to do

- Do not ask for OAuth tokens, Graph credentials, Entra registrations, or SMTP
  passwords.
- Do not assume macOS/Linux instructions apply.
- Do not expose the MCP server over a network.
- Do not commit webhook secrets or personal mailbox maps.

## After install

Return to `tools.md`, `recipes.md`, and `gotchas.md` for operation. Use
`webhooks.md` when configuring the OpenBot companion.