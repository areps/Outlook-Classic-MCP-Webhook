"""Read-only Outlook inventory across stores, PSTs, mail, and calendars."""

from __future__ import annotations

import datetime as dt
from typing import Any

from outlook_mcp.client.folders import (
    _safe_get,
    folder_info,
    iter_folder_tree,
    iter_stores,
    store_summary,
)


def _account_map(outlook: Any) -> dict[str, list[dict[str, Any]]]:
    """Map store IDs to the accounts that deliver through them."""
    accounts: dict[str, list[dict[str, Any]]] = {}
    session = _safe_get(outlook, "Session")
    account_items = _safe_get(session, "Accounts") if session is not None else None
    if account_items is None:
        return accounts

    for account in account_items:
        store_id = ""
        delivery_store = _safe_get(account, "DeliveryStore")
        if delivery_store is not None:
            store_id = str(_safe_get(delivery_store, "StoreID", "") or "")
        entry = {
            "display_name": _safe_get(account, "DisplayName"),
            "smtp_address": _safe_get(account, "SmtpAddress"),
            "user_name": _safe_get(account, "UserName"),
            "account_type": _safe_get(account, "AccountType"),
        }
        accounts.setdefault(store_id, []).append(entry)
    return accounts


def build_inventory(
    outlook: Any,
    namespace: Any,
    *,
    max_depth: int = 6,
    include_counts: bool = True,
) -> dict[str, Any]:
    """Return a compact map of every mounted store and useful folder.

    The folder lists are metadata only. Message and event bodies are never
    read. PST/OST files discovered on disk are added by the tool layer after
    this COM call returns.
    """
    account_map = _account_map(outlook)
    default_store_id = ""
    try:
        default_store_id = str(namespace.GetDefaultFolder(6).Parent.StoreID)
    except Exception:
        pass

    stores: list[dict[str, Any]] = []
    calendars: list[dict[str, Any]] = []
    mail_folders: list[dict[str, Any]] = []
    warnings: list[str] = []

    for index, store in enumerate(iter_stores(namespace), start=1):
        try:
            summary = store_summary(store, index=index)
            summary["is_default"] = summary["store_id"] == default_store_id
            summary["accounts"] = account_map.get(summary["store_id"], [])
            root = store.GetRootFolder()
            folders: list[dict[str, Any]] = []
            for folder, path, _depth in iter_folder_tree(
                root,
                summary["display_name"],
                max_depth=max_depth,
            ):
                info = folder_info(
                    folder,
                    path,
                    store=store,
                    include_counts=include_counts,
                )
                folders.append(info)
                if info["folder_type"] == "calendar":
                    calendars.append(info)
                elif info["folder_type"] == "mail":
                    mail_folders.append(info)
            summary["folder_count"] = len(folders)
            summary["folders"] = folders
            stores.append(summary)
        except Exception as exc:  # one broken store must not hide the others
            warnings.append(f"Could not read store {index}: {exc}")

    return {
        "generated_at": dt.datetime.now().astimezone().isoformat(),
        "store_count": len(stores),
        "calendar_count": len(calendars),
        "mail_folder_count": len(mail_folders),
        "stores": stores,
        "calendars": calendars,
        "mail_folders": mail_folders,
        "unmounted_psts": [],
        "warnings": warnings,
        "notes": [
            "Folder paths are store-qualified; pass them back to folder/calendar/mail tools.",
            "PST files listed as unmounted are discovered on disk only. "
            "They are not mounted automatically.",
        ],
    }
