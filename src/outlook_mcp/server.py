"""FastMCP server construction and tool registration."""

from __future__ import annotations

from mcp.server.fastmcp import FastMCP

from outlook_mcp.bridge import OutlookBridge
from outlook_mcp.tools import register_all
from outlook_mcp.ui import register_ui

INSTRUCTIONS = """\
This MCP server gives you full access to Microsoft Outlook desktop on
Windows via COM automation. It can read and send mail, manage calendar
events, contacts, tasks, color categories, mail rules, and check
Out-of-Office status.

Authentication piggybacks on whatever account Outlook is signed into —
no Microsoft Graph API, no Entra app registration, no OAuth tokens.

PREREQUISITE: classic Outlook (OUTLOOK.EXE) must be installed. The
server auto-launches Outlook on first call; the new "modern" Outlook
(olk.exe) is NOT supported.

Tool categories (all prefixed `outlook_`):
  - Discovery: inventory, list_folders (all stores, PST/OST, calendars), create_folder
  - Mail: find_mail, list, search, check_replied, get, send, reply, forward,
    move, delete, mark, save_attachments
  - Folders: list_folders, create_folder
  - Calendar: list_events (any discovered calendar), get_event, create_event,
    update_event, delete_event, respond_event
  - Contacts: list_contacts, search_contacts (incl. org directory/GAL),
    get_contact, resolve_name (name -> SMTP address)
  - Tasks: list_tasks, create_task, complete_task
  - Categories: list_categories, set_category
  - Rules: list_rules, toggle_rule  (modifies live mail rules — confirm first)
  - Out-of-Office: get_out_of_office
  - Account: whoami  (sanity check on the bound mailbox)

START WITH DISCOVERY when a request may involve more than the default
Inbox: call outlook_inventory first. It maps every mounted store
(Exchange/IMAP/POP, PST, OST), local unmounted PST files, mail folders,
and calendar folders. Use its store-qualified paths verbatim. The
well-known shortcut "inbox" only means the default mailbox's Inbox.

For mail that is not in the default Inbox, prefer outlook_find_mail over
guessing folders. It searches all visible Inboxes plus Sent by default,
can include PST/archive folders, and reports exactly which folders were
searched. Use outlook_check_replied before calling a message
"unanswered"; it distinguishes reply_found, no_reply_found, and unknown
coverage. Archive searches are slower, so prefer subject-only and date
bounds.

For calendar requests, use outlook_inventory to find calendars outside
the default calendar, then pass the calendar path to outlook_list_events.

Most read tools accept response_format='markdown' (default) or 'json'.
Item references use Outlook EntryID strings; list tools return them on
every item — pass them back to detail/edit/delete tools.

All datetimes are in the USER'S LOCAL timezone with an explicit UTC
offset (e.g. 2026-06-10T16:33:22+05:00). Present them as-is — do NOT
convert to another timezone. outlook_whoami reports the timezone name
and current local time.
"""


def build_server() -> tuple[FastMCP, OutlookBridge]:
    """Construct the FastMCP instance, bridge, and wire all tools.

    The bridge is *not* started here — entrypoint.main() does that so
    the readiness wait happens after logging is configured.
    """
    mcp = FastMCP("outlook_mcp", instructions=INSTRUCTIONS)
    bridge = OutlookBridge()
    register_all(mcp, bridge)
    register_ui(mcp)
    return mcp, bridge
