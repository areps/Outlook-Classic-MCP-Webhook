"""Mail COM operations."""

from __future__ import annotations

import ntpath
import os
import re
from html import escape as _html_escape
from typing import Any

from outlook_mcp.client.folders import (
    _safe_get,
    find_store_for_folder,
    folder_path,
    get_item_by_id,
    resolve_folder,
)
from outlook_mcp.client.inventory import build_inventory
from outlook_mcp.constants import (
    IMPORTANCE_MAP,
    OL_CLASS_MAIL,
    OL_CLASS_MEETING_REQUEST,
    OL_FORMAT_HTML,
    OL_FORMAT_PLAIN,
    OL_IMPORTANCE_NORMAL,
    OL_FOLDER_DRAFTS,
    OL_MAIL_ITEM,
)
from outlook_mcp.errors import OutlookError, is_disconnect_error
from outlook_mcp.utils.formatting import from_iso, to_iso, truncate
from outlook_mcp.utils.paths import validate_attachment_path, validate_output_dir
from outlook_mcp.utils.safety import safe_dasl

WINDOWS_RESERVED_DEVICE_NAMES = (
    {"CON", "PRN", "AUX", "NUL", "CLOCK$"}
    | {f"COM{i}" for i in range(1, 10)}
    | {f"LPT{i}" for i in range(1, 10)}
)

# PR_SENDER_SMTP_ADDRESS — unlike urn:schemas:httpmail:fromemail, this
# holds the real SMTP address even for Exchange senders (whose fromemail
# is an EX:/O=... distinguished name).
SMTP_PROPTAG = "http://schemas.microsoft.com/mapi/proptag/0x5D02001F"

# OlInspectorClose.olSave
OL_INSPECTOR_SAVE = 0


def split_search_words(query: str) -> tuple[str, list[str]]:
    """Split a search query into (anchor, remaining_words), lowercased.

    The anchor is the longest word — the most selective term to push
    down into the DASL Restrict. The remaining words are verified in
    Python per item, because DASL can't reliably AND two LIKEs on the
    same property (verified live: it returns zero rows).
    """
    words = [w.lower() for w in query.split() if w]
    if not words:
        return query.lower(), []
    anchor = max(words, key=len)
    remaining = list(words)
    remaining.remove(anchor)
    return anchor, remaining


def _search_haystack(item: Any, scope: str) -> str:
    if scope == "subject":
        fields = ("Subject",)
    elif scope == "from":
        fields = ("SenderName", "SenderEmailAddress")
    else:  # subject_body
        fields = ("Subject", "Body")
    return " ".join(str(_safe_get(item, f, "") or "") for f in fields).lower()


def _mail_summary(item: Any) -> dict[str, Any]:
    attachments = _safe_get(item, "Attachments")
    return {
        "entry_id": _safe_get(item, "EntryID"),
        "conversation_id": _safe_get(item, "ConversationID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "has_attachments": attachments.Count > 0 if attachments else False,
        "importance": _safe_get(item, "Importance"),
        "preview": truncate(_safe_get(item, "Body", ""), 200),
    }


def _mail_full(
    item: Any,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
) -> dict[str, Any]:
    attachments = []
    if _safe_get(item, "Attachments"):
        for i, att in enumerate(item.Attachments, start=1):
            attachments.append(
                {
                    "index": i,
                    "filename": att.FileName,
                    "size_bytes": _safe_get(att, "Size"),
                }
            )
    result = {
        "entry_id": _safe_get(item, "EntryID"),
        "conversation_id": _safe_get(item, "ConversationID"),
        "subject": _safe_get(item, "Subject", ""),
        "from": _safe_get(item, "SenderName"),
        "from_address": _safe_get(item, "SenderEmailAddress"),
        "to": _safe_get(item, "To", ""),
        "cc": _safe_get(item, "CC", ""),
        "bcc": _safe_get(item, "BCC", ""),
        "received": to_iso(_safe_get(item, "ReceivedTime")),
        "sent": to_iso(_safe_get(item, "SentOn")),
        "unread": bool(_safe_get(item, "UnRead", False)),
        "flagged": _safe_get(item, "FlagStatus") == 2,  # olFlagMarked
        "importance": _safe_get(item, "Importance"),
        "categories": _safe_get(item, "Categories", ""),
        "attachments": attachments,
    }
    if include_body:
        body = _safe_get(item, "Body", "") or ""
        if max_body_chars and len(body) > max_body_chars:
            result["body"] = body[:max_body_chars].rstrip()
            result["body_truncated"] = True
            result["body_total_chars"] = len(body)
        else:
            result["body"] = body
    if include_html:
        # Full HTML of a styled corporate mail easily runs to tens of
        # kilobytes — only fetch when explicitly asked for.
        result["html_body"] = _safe_get(item, "HTMLBody", "")
    return result


def list_mails(
    outlook: Any,
    namespace: Any,
    *,
    folder: str | None = "inbox",
    limit: int = 25,
    offset: int = 0,
    unread_only: bool = False,
    since: str | None = None,
    until: str | None = None,
    from_address: str | None = None,
) -> dict[str, Any]:
    f = resolve_folder(namespace, folder)
    items = f.Items
    items.Sort("[ReceivedTime]", True)

    clauses: list[str] = []
    if unread_only:
        clauses.append("[UnRead] = True")
    since_dt = from_iso(since)
    until_dt = from_iso(until)
    # Jet filter dates must be 12-hour + AM/PM; %H with %p would emit
    # e.g. "14:30 PM", which Outlook misparses for afternoon times.
    if since_dt:
        clauses.append(f"[ReceivedTime] >= '{since_dt.strftime('%m/%d/%Y %I:%M %p')}'")
    if until_dt:
        clauses.append(f"[ReceivedTime] <= '{until_dt.strftime('%m/%d/%Y %I:%M %p')}'")

    if clauses:
        items = items.Restrict(" AND ".join(clauses))

    from_lower = from_address.lower() if from_address else None
    results: list[dict[str, Any]] = []
    skipped = 0
    for item in items:
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if from_lower:
            sender = (_safe_get(item, "SenderEmailAddress") or "").lower()
            if from_lower not in sender:
                continue
        if skipped < offset:
            skipped += 1
            continue
        results.append(_mail_summary(item))
        if len(results) >= limit:
            break

    store = find_store_for_folder(namespace, f)
    store_id = str(_safe_get(store, "StoreID", "") or "") if store is not None else None
    path = folder_path(namespace, f, store)
    return {
        "folder": f.Name,
        "folder_path": path,
        "store_id": store_id,
        "count": len(results),
        "offset": offset,
        "limit": limit,
        "items": results,
        "has_more": len(results) == limit,
        "next_offset": offset + len(results) if len(results) == limit else None,
    }


def search_mails(
    outlook: Any,
    namespace: Any,
    *,
    query: str,
    folder: str | None = "inbox",
    limit: int = 25,
    scope: str = "subject_body",
    since: str | None = None,
    until: str | None = None,
) -> dict[str, Any]:
    f = resolve_folder(namespace, folder)
    items = f.Items
    items.Sort("[ReceivedTime]", True)
    since_dt = from_iso(since)
    until_dt = from_iso(until)

    # Multi-word queries: Restrict on the most selective word, then
    # require the remaining words per item in Python (see
    # split_search_words for why DASL can't do the AND itself).
    remaining: list[str] = []
    if scope == "dasl":
        # Caller is explicitly passing a raw DASL filter; don't mangle it.
        filtered = items.Restrict(query)
    else:
        anchor, remaining = split_search_words(query)
        esc = safe_dasl(anchor)
        if scope == "subject":
            filtered = items.Restrict(
                f"@SQL=\"urn:schemas:httpmail:subject\" LIKE '%{esc}%'"
            )
        elif scope == "from":
            filtered = items.Restrict(
                f"@SQL=(\"urn:schemas:httpmail:fromemail\" LIKE '%{esc}%' OR "
                f"\"urn:schemas:httpmail:fromname\" LIKE '%{esc}%' OR "
                f"\"{SMTP_PROPTAG}\" LIKE '%{esc}%')"
            )
        else:  # subject_body
            filtered = items.Restrict(
                f"@SQL=(\"urn:schemas:httpmail:subject\" LIKE '%{esc}%' OR "
                f"\"urn:schemas:httpmail:textdescription\" LIKE '%{esc}%')"
            )

    results: list[dict[str, Any]] = []
    for item in filtered:
        cls = _safe_get(item, "Class")
        if cls not in (OL_CLASS_MAIL, OL_CLASS_MEETING_REQUEST):
            continue
        if remaining:
            haystack = _search_haystack(item, scope)
            if not all(word in haystack for word in remaining):
                continue
        if since_dt or until_dt:
            received = from_iso(to_iso(_safe_get(item, "ReceivedTime")))
            if since_dt and received and received < since_dt:
                break
            if until_dt and received and received > until_dt:
                continue
        results.append(_mail_summary(item))
        if len(results) >= limit:
            break

    store = find_store_for_folder(namespace, f)
    store_id = str(_safe_get(store, "StoreID", "") or "") if store is not None else None
    path = folder_path(namespace, f, store)
    return {
        "query": query,
        "scope": scope,
        "folder": f.Name,
        "folder_path": path,
        "store_id": store_id,
        "count": len(results),
        "items": results,
    }


def get_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    include_body: bool = True,
    include_html: bool = False,
    max_body_chars: int = 10000,
    store_id: str | None = None,
) -> dict[str, Any]:
    return _mail_full(
        get_item_by_id(namespace, entry_id, store_id=store_id),
        include_body=include_body,
        include_html=include_html,
        max_body_chars=max_body_chars,
    )


def find_account(outlook: Any, account: str) -> Any:
    """Return the Outlook Account whose SMTP address or display name matches.

    Matching is case-insensitive. Raises OutlookError listing the available
    accounts if nothing matches.
    """
    wanted = account.strip().lower()
    accounts = outlook.Session.Accounts
    available: list[str] = []
    for i in range(1, accounts.Count + 1):
        acc = accounts.Item(i)
        smtp = str(_safe_get(acc, "SmtpAddress", "") or "")
        display = str(_safe_get(acc, "DisplayName", "") or "")
        available.append(smtp or display)
        if wanted in (smtp.lower(), display.lower()):
            return acc
    raise OutlookError(
        f"Account '{account}' not found. Available accounts: {', '.join(available) or 'none'}"
    )


def send_mail(
    outlook: Any,
    namespace: Any,
    *,
    to: list[str],
    subject: str,
    body: str,
    cc: list[str] | None = None,
    bcc: list[str] | None = None,
    html: bool = False,
    attachments: list[str] | None = None,
    importance: str = "normal",
    save_only: bool = False,
    account: str | None = None,
    signature: bool = False,
) -> dict[str, Any]:
    if account:
        acc = find_account(outlook, account)
        # Create the item inside the account's own Drafts folder so that a
        # saved draft lands in that mailbox, not in the default profile's.
        drafts = acc.DeliveryStore.GetDefaultFolder(OL_FOLDER_DRAFTS)
        mail = drafts.Items.Add(OL_MAIL_ITEM)
        mail.SendUsingAccount = acc
    else:
        mail = outlook.CreateItem(OL_MAIL_ITEM)
    mail.To = "; ".join(to)
    if cc:
        mail.CC = "; ".join(cc)
    if bcc:
        mail.BCC = "; ".join(bcc)
    mail.Subject = subject
    inspector = None
    if signature:
        # Outlook only inserts the default signature once the item's inspector
        # has been created. Keep a reference: the hidden inspector has to be
        # closed again before the item can be sent (see below).
        mail.BodyFormat = OL_FORMAT_HTML
        inspector = mail.GetInspector
        existing = mail.HTMLBody or ""
        if html:
            new_html = body
        else:
            new_html = "<br>".join(_html_escape(line) for line in body.splitlines())
        match = re.search(r"<body[^>]*>", existing, re.IGNORECASE)
        if match:
            mail.HTMLBody = (
                existing[: match.end()]
                + new_html
                + "<br><br>"
                + existing[match.end() :]
            )
        else:
            mail.HTMLBody = new_html + "<br><br>" + existing
    elif html:
        mail.BodyFormat = OL_FORMAT_HTML
        mail.HTMLBody = body
    else:
        mail.BodyFormat = OL_FORMAT_PLAIN
        mail.Body = body
    mail.Importance = IMPORTANCE_MAP.get(importance.lower(), OL_IMPORTANCE_NORMAL)

    for raw_path in attachments or []:
        mail.Attachments.Add(validate_attachment_path(raw_path))

    if inspector is not None:
        # Calling Send() while a never-displayed inspector is still attached
        # fails with E_INVALIDARG (0x80070057, "parameter is incorrect").
        # Save, close the inspector, then reload the item fresh from its store.
        mail.Save()
        entry_id, store_id = mail.EntryID, mail.Parent.StoreID
        inspector.Close(OL_INSPECTOR_SAVE)
        inspector = None
        mail = get_item_by_id(namespace, entry_id, store_id)

    if save_only:
        mail.Save()
        return {
            "status": "saved_to_drafts",
            "entry_id": mail.EntryID,
            "subject": mail.Subject,
        }

    mail.Send()
    return {
        "status": "sent",
        "to": to,
        "cc": cc or [],
        "bcc": bcc or [],
        "subject": subject,
    }


def reply_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    body: str,
    reply_all: bool = False,
    html: bool = False,
    attachments: list[str] | None = None,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    reply = original.ReplyAll() if reply_all else original.Reply()
    if html:
        reply.BodyFormat = OL_FORMAT_HTML
        reply.HTMLBody = body + (reply.HTMLBody or "")
    else:
        reply.Body = body + "\n\n" + (reply.Body or "")
    for raw_path in attachments or []:
        reply.Attachments.Add(validate_attachment_path(raw_path))
    # Cache properties BEFORE Send(): once the reply is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    reply_subject = reply.Subject
    reply.Send()
    return {
        "status": "sent",
        "reply_all": reply_all,
        "in_reply_to": entry_id,
        "subject": reply_subject,
    }


def forward_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    to: list[str],
    body: str = "",
    cc: list[str] | None = None,
    html: bool = False,
) -> dict[str, Any]:
    original = get_item_by_id(namespace, entry_id)
    fwd = original.Forward()
    fwd.To = "; ".join(to)
    if cc:
        fwd.CC = "; ".join(cc)
    if body:
        if html:
            fwd.BodyFormat = OL_FORMAT_HTML
            fwd.HTMLBody = body + (fwd.HTMLBody or "")
        else:
            fwd.Body = body + "\n\n" + (fwd.Body or "")
    # Cache properties BEFORE Send(): once the forward is sent, the underlying
    # COM object has effectively moved from Drafts to Sent Items and reading
    # any of its properties raises a "item has been moved or deleted" COM
    # error. Surfacing that as a failure causes upstream AI agents to retry
    # and send duplicates, even though the original Send() succeeded.
    fwd_subject = fwd.Subject
    fwd.Send()
    return {"status": "sent", "forwarded": entry_id, "to": to, "subject": fwd_subject}


def move_mail(
    outlook: Any, namespace: Any, *, entry_id: str, target_folder: str
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    target = resolve_folder(namespace, target_folder)
    moved = item.Move(target)
    return {"status": "moved", "new_entry_id": moved.EntryID, "folder": target.Name}


def delete_mail(outlook: Any, namespace: Any, *, entry_id: str) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    subject = _safe_get(item, "Subject", "")
    item.Delete()
    return {"status": "deleted", "subject": subject, "entry_id": entry_id}


def mark_mail(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    read: bool | None = None,
    flagged: bool | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    if read is not None:
        item.UnRead = not read
    if flagged is not None:
        item.FlagStatus = 2 if flagged else 0
    item.Save()
    return {
        "status": "updated",
        "entry_id": entry_id,
        "unread": bool(item.UnRead),
        "flagged": item.FlagStatus == 2,
    }


def save_attachments(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    output_dir: str,
    attachment_index: int | None = None,
) -> dict[str, Any]:
    item = get_item_by_id(namespace, entry_id)
    out_dir = validate_output_dir(output_dir)
    saved: list[str] = []
    attachments = list(item.Attachments)
    if attachment_index is not None:
        if attachment_index < 1 or attachment_index > len(attachments):
            raise OutlookError(
                f"attachment_index {attachment_index} out of range "
                f"(message has {len(attachments)} attachments, 1-indexed)."
            )
        attachments = [attachments[attachment_index - 1]]

    for att in attachments:
        # Sender-controlled filename. Reject anything containing path
        # separators, drive-letter prefixes, dot-only names, or reserved
        # Windows device names. These are signals of a path-traversal
        # attempt by the sender, not legitimate attachments.
        raw = att.FileName or ""
        if not raw or raw in (".", ".."):
            raise OutlookError(f"Attachment has invalid filename: {raw!r}")
        if "\\" in raw or "/" in raw:
            raise OutlookError(
                f"Attachment filename contains path separators "
                f"(rejected for safety): {raw!r}"
            )
        if ":" in raw:
            raise OutlookError(
                f"Attachment filename contains colon (rejected for safety): {raw!r}"
            )
        # Defense in depth: basename should be a no-op after the checks
        # above, but use it anyway in case ntpath sees something we missed.
        safe_name = ntpath.basename(raw)
        if safe_name != raw:
            raise OutlookError(
                f"Attachment filename did not normalize cleanly: {raw!r}"
            )
        stem = safe_name.lstrip(".").split(".", 1)[0].upper()
        if stem in WINDOWS_RESERVED_DEVICE_NAMES:
            raise OutlookError(
                f"Attachment has reserved Windows device name: {safe_name!r}"
            )

        # Mails often carry several attachments with the same name (e.g.
        # multiple inline "image.png") — uniquify instead of overwriting.
        target = os.path.join(out_dir, safe_name)
        base, ext = os.path.splitext(safe_name)
        counter = 1
        while os.path.exists(target):
            target = os.path.join(out_dir, f"{base} ({counter}){ext}")
            counter += 1
        att.SaveAsFile(target)
        saved.append(target)
    return {
        "status": "saved",
        "count": len(saved),
        "files": saved,
        "output_dir": out_dir,
    }


_SUBJECT_PREFIX_RE = re.compile(
    r"^\s*(?:\[[^\]]+\]\s*)?(?:(?:re|fw|fwd|aw|wg|tr|sv|vs|rv)\s*:\s*)+",
    re.IGNORECASE,
)


def normalize_subject(subject: str | None) -> str:
    """Normalize reply/forward prefixes for conversation matching."""
    value = str(subject or "")
    previous = None
    while value and value != previous:
        previous = value
        value = _SUBJECT_PREFIX_RE.sub("", value).strip()
    return " ".join(value.split()).casefold()


def _store_matches_account(store: dict[str, Any], account: str) -> bool:
    wanted = account.strip().casefold()
    if not wanted:
        return True
    candidates = [str(store.get("display_name", "")), str(store.get("root_name", ""))]
    for account_info in store.get("accounts", []):
        candidates.extend(
            str(account_info.get(field, "") or "")
            for field in ("display_name", "smtp_address", "user_name")
        )
    return any(
        wanted == candidate.casefold() or wanted in candidate.casefold()
        for candidate in candidates
    )


def _is_inbox_folder(folder: dict[str, Any]) -> bool:
    name = str(folder.get("name", "")).casefold()
    path = str(folder.get("path", "")).casefold()
    return name == "inbox" or path.endswith("/inbox")


def _is_sent_folder(folder: dict[str, Any]) -> bool:
    return "sent" in str(folder.get("name", "")).casefold()


def _is_archive_folder(
    folder: dict[str, Any], stores: dict[str, dict[str, Any]]
) -> bool:
    store = stores.get(str(folder.get("store_id", "")))
    if store and store.get("kind") in {"pst", "ost", "data_file"}:
        return True
    return "archive" in str(folder.get("path", "")).casefold()


def _select_search_locations(
    inventory: dict[str, Any],
    *,
    account: str | None,
    folder_hint: str | None,
    include_sent: bool,
    include_archives: bool,
    max_folders: int,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    stores = {
        str(store.get("store_id", "")): store for store in inventory.get("stores", [])
    }
    mail_folders = list(inventory.get("mail_folders", []))

    if folder_hint:
        wanted = folder_hint.strip().casefold()
        matches = [
            folder
            for folder in mail_folders
            if wanted
            in {
                str(folder.get("path", "")).casefold(),
                str(folder.get("name", "")).casefold(),
            }
        ]
        if not matches:
            raise OutlookError(
                f"Mail folder '{folder_hint}' not found. "
                "Call outlook_inventory and use one of its folder paths."
            )
        return matches[:max_folders], []

    matching_store_ids: set[str] | None = None
    if account:
        matching_store_ids = {
            store_id
            for store_id, store in stores.items()
            if _store_matches_account(store, account)
        }
        if not matching_store_ids:
            available = sorted(
                {
                    str(store.get("display_name", ""))
                    for store in stores.values()
                    if store.get("display_name")
                }
            )
            raise OutlookError(
                f"Account or mailbox '{account}' not found. "
                f"Available stores: {', '.join(available) or 'none'}."
            )

    selected: list[dict[str, Any]] = []
    skipped: list[dict[str, Any]] = []
    for folder in mail_folders:
        store_id = str(folder.get("store_id", ""))
        if matching_store_ids is not None and store_id not in matching_store_ids:
            continue
        archive = _is_archive_folder(folder, stores)
        if archive and not include_archives:
            continue
        inbox = _is_inbox_folder(folder)
        sent = _is_sent_folder(folder)
        if not (inbox or (include_sent and sent) or (archive and include_archives)):
            continue
        selected.append(folder)

    # Inboxes first, then Sent, then archive folders. Stable order keeps
    # tool output predictable for agents.
    def priority(folder: dict[str, Any]) -> tuple[int, str, str]:
        if _is_inbox_folder(folder):
            rank = 0
        elif _is_sent_folder(folder):
            rank = 1
        else:
            rank = 2
        return rank, str(folder.get("store_name", "")), str(folder.get("path", ""))

    selected.sort(key=priority)
    if len(selected) > max_folders:
        for folder in selected[max_folders:]:
            skipped.append(
                {
                    "path": folder.get("path"),
                    "reason": f"max_folders={max_folders} reached",
                }
            )
        selected = selected[:max_folders]
    return selected, skipped


def find_mail(
    outlook: Any,
    namespace: Any,
    *,
    query: str,
    account: str | None = None,
    folder_hint: str | None = None,
    include_sent: bool = True,
    include_archives: bool = False,
    scope: str = "subject",
    per_folder_limit: int = 10,
    total_limit: int = 50,
    max_folders: int = 12,
    since: str | None = None,
    until: str | None = None,
) -> dict[str, Any]:
    """Search multiple mailboxes and folder types with a bounded plan.

    Defaults to every visible Inbox plus Sent folders. Archive/PST folders
    are opt-in because body searches across large archives are slow.
    """
    inventory = build_inventory(
        outlook,
        namespace,
        max_depth=8,
        include_counts=False,
    )
    locations, skipped = _select_search_locations(
        inventory,
        account=account,
        folder_hint=folder_hint,
        include_sent=include_sent,
        include_archives=include_archives,
        max_folders=max_folders,
    )

    items: list[dict[str, Any]] = []
    searched: list[dict[str, Any]] = []
    seen: set[tuple[str, str]] = set()
    has_more = False

    for location in locations:
        path = str(location.get("path", ""))
        try:
            result = search_mails(
                outlook,
                namespace,
                query=query,
                folder=path,
                limit=per_folder_limit,
                scope=scope,
                since=since,
                until=until,
            )
        except OutlookError as exc:
            skipped.append({"path": path, "reason": str(exc)})
            continue
        except Exception as exc:
            if is_disconnect_error(exc):
                raise
            skipped.append({"path": path, "reason": str(exc)})
            continue

        searched.append(
            {
                "path": path,
                "store_id": location.get("store_id"),
                "count": result.get("count", 0),
            }
        )
        if result.get("count", 0) >= per_folder_limit:
            has_more = True
        for item in result.get("items", []):
            key = (
                str(result.get("store_id") or location.get("store_id") or ""),
                str(item.get("entry_id") or ""),
            )
            if key in seen:
                continue
            seen.add(key)
            item["folder_path"] = path
            item["store_id"] = result.get("store_id") or location.get("store_id")
            item["store_name"] = location.get("store_name")
            items.append(item)
            if len(items) >= total_limit:
                has_more = True
                break
        if len(items) >= total_limit:
            break

    suggestions: list[str] = []
    if not items:
        suggestions.append(
            "No match in the searched locations. This does not prove the item is absent."
        )
    if not include_archives:
        suggestions.append(
            "Archive/PST folders were not searched. Retry with include_archives=true "
            "to include them."
        )
    if not include_sent:
        suggestions.append(
            "Sent folders were not searched. Retry with include_sent=true."
        )
    if not account:
        suggestions.append(
            "Use outlook_inventory to find the right account or store, then pass account=..."
        )
    if not items:
        suggestions.append(
            "Try a shorter subject query or scope='subject_body' after narrowing folders."
        )

    return {
        "query": query,
        "scope": scope,
        "account": account,
        "count": len(items),
        "items": items,
        "searched_folders": searched,
        "skipped_folders": skipped,
        "has_more": has_more,
        "suggestions": suggestions,
    }


def check_replied(
    outlook: Any,
    namespace: Any,
    *,
    entry_id: str,
    store_id: str | None = None,
    include_archives: bool = False,
    limit: int = 25,
) -> dict[str, Any]:
    """Look for evidence of a reply in Sent folders.

    ``reply_found`` means a matching sent item was found. ``no_reply_found``
    means the searched Sent folders had no match. ``unknown`` means Sent
    coverage was unavailable or incomplete; callers must not claim the
    message is unanswered in that case.
    """
    original_item = get_item_by_id(namespace, entry_id, store_id=store_id)
    original = _mail_full(original_item, include_body=False)
    parent = _safe_get(original_item, "Parent")
    original_store_id = str(_safe_get(parent, "StoreID", "") or store_id or "")
    original_path = folder_path(namespace, parent) if parent is not None else ""
    if _is_sent_folder({"name": original_path.rsplit("/", 1)[-1]}):
        return {
            "entry_id": entry_id,
            "status": "not_applicable",
            "reason": "The selected item is already in a Sent folder.",
            "searched_folders": [],
            "matches": [],
        }

    inventory = build_inventory(
        outlook,
        namespace,
        max_depth=8,
        include_counts=False,
    )
    stores = {
        str(store.get("store_id", "")): store for store in inventory.get("stores", [])
    }
    sent_locations = [
        folder
        for folder in inventory.get("mail_folders", [])
        if _is_sent_folder(folder)
        and (
            str(folder.get("store_id", "")) == original_store_id
            or (include_archives and _is_archive_folder(folder, stores))
        )
    ]

    if not sent_locations:
        return {
            "entry_id": entry_id,
            "status": "unknown",
            "reason": (
                "No Sent folder was discovered for this mailbox"
                + (" or its archives." if include_archives else ".")
            ),
            "searched_folders": [],
            "matches": [],
        }

    query = normalize_subject(str(original.get("subject", "")))
    if not query:
        return {
            "entry_id": entry_id,
            "status": "unknown",
            "reason": "The original message has no subject to match against Sent.",
            "searched_folders": [],
            "matches": [],
        }

    matches: list[dict[str, Any]] = []
    searched: list[dict[str, Any]] = []
    for location in sent_locations[:10]:
        path = str(location.get("path", ""))
        try:
            result = search_mails(
                outlook,
                namespace,
                query=query,
                folder=path,
                limit=limit,
                scope="subject",
            )
        except Exception as exc:
            if is_disconnect_error(exc):
                raise
            searched.append({"path": path, "error": str(exc)})
            continue
        searched.append({"path": path, "count": result.get("count", 0)})
        for item in result.get("items", []):
            same_conversation = bool(
                original.get("conversation_id")
                and item.get("conversation_id") == original.get("conversation_id")
            )
            same_subject = normalize_subject(item.get("subject")) == query
            if not (same_conversation or same_subject):
                continue
            if str(item.get("entry_id")) == str(entry_id):
                continue
            item["match_reason"] = "conversation_id" if same_conversation else "subject"
            item["folder_path"] = path
            matches.append(item)

    coverage = "sent_and_archives" if include_archives else "sent_only"
    if matches:
        return {
            "entry_id": entry_id,
            "conversation_id": original.get("conversation_id"),
            "status": "reply_found",
            "coverage": coverage,
            "searched_folders": searched,
            "matches": matches,
        }
    return {
        "entry_id": entry_id,
        "conversation_id": original.get("conversation_id"),
        "status": "no_reply_found",
        "coverage": coverage,
        "reason": (
            "No matching sent item was found in the searched folders."
            + (
                ""
                if include_archives
                else " Retry with include_archives=true for fuller coverage."
            )
        ),
        "searched_folders": searched,
        "matches": [],
    }
