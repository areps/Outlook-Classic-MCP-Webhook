"""Folder resolution, all-store traversal, and folder creation.

All public functions take ``(outlook, namespace, **kwargs)`` so they can
run on the bridge thread directly. Internal helpers take ``namespace``
since they don't need the application object.
"""

from __future__ import annotations

from typing import Any, Iterator

import pythoncom

from outlook_mcp.constants import (
    DEFAULT_FOLDER_MAP,
    FOLDER_TYPE_NAMES,
    OL_FOLDER_INBOX,
)
from outlook_mcp.errors import OutlookError, is_disconnect_error


def _safe_get(item: Any, attr: str, default: Any = None) -> Any:
    try:
        return getattr(item, attr)
    except Exception:
        return default


def iter_stores(namespace: Any) -> Iterator[Any]:
    """Yield every mounted Outlook store, including PST/OST data files."""
    stores = _safe_get(namespace, "Stores")
    if stores is None:
        return
    for store in stores:
        yield store


def store_file_path(store: Any) -> str:
    return str(_safe_get(store, "FilePath", "") or "")


def store_kind(store: Any) -> str:
    path = store_file_path(store).lower()
    if path.endswith(".pst"):
        return "pst"
    if path.endswith(".ost"):
        return "ost"
    if bool(_safe_get(store, "IsDataFileStore", False)):
        return "data_file"
    return "mailbox"


def store_summary(store: Any, *, index: int | None = None) -> dict[str, Any]:
    root = store.GetRootFolder()
    summary = {
        "store_id": str(_safe_get(store, "StoreID", "") or ""),
        "display_name": str(_safe_get(store, "DisplayName", "") or root.Name),
        "root_name": str(root.Name),
        "kind": store_kind(store),
        "file_path": store_file_path(store) or None,
        "is_data_file": bool(_safe_get(store, "IsDataFileStore", False)),
        "exchange_store_type": _safe_get(store, "ExchangeStoreType"),
    }
    if index is not None:
        summary["index"] = index
    return summary


def find_store_by_name(namespace: Any, name: str) -> Any | None:
    wanted = name.strip().lower()
    for store in iter_stores(namespace):
        if str(_safe_get(store, "DisplayName", "") or "").lower() == wanted:
            return store
        root = store.GetRootFolder()
        if str(_safe_get(root, "Name", "") or "").lower() == wanted:
            return store
    return None


def find_store_for_folder(namespace: Any, folder: Any) -> Any | None:
    store_id = str(_safe_get(folder, "StoreID", "") or "")
    if not store_id:
        return None
    for store in iter_stores(namespace):
        if str(_safe_get(store, "StoreID", "") or "") == store_id:
            return store
    return None


def iter_folder_tree(
    folder: Any,
    path: str,
    *,
    depth: int = 0,
    max_depth: int = 4,
) -> Iterator[tuple[Any, str, int]]:
    """Yield ``(folder, store-qualified path, depth)`` for a folder tree."""
    yield folder, path, depth
    if depth >= max_depth:
        return
    children = _safe_get(folder, "Folders")
    if children is None:
        return
    for child in children:
        yield from iter_folder_tree(
            child,
            f"{path}/{child.Name}",
            depth=depth + 1,
            max_depth=max_depth,
        )


def folder_info(
    folder: Any,
    path: str,
    *,
    store: Any | None = None,
    include_counts: bool = True,
) -> dict[str, Any]:
    item_type = int(_safe_get(folder, "DefaultItemType", -1))
    items = _safe_get(folder, "Items") if include_counts else None
    store_id = str(_safe_get(store, "StoreID", "") or "") if store is not None else ""
    info = {
        "name": str(folder.Name),
        "path": path,
        "folder_id": f"{store_id}:{path}" if store_id else path,
        "entry_id": _safe_get(folder, "EntryID"),
        "item_count": int(items.Count) if items is not None else 0,
        "unread_count": int(_safe_get(folder, "UnReadItemCount", 0) or 0)
        if include_counts
        else 0,
        "default_item_type": item_type,
        "folder_type": FOLDER_TYPE_NAMES.get(item_type, "other"),
    }
    if store is not None:
        info["store_id"] = store_id
        info["store_name"] = str(_safe_get(store, "DisplayName", "") or "")
    return info


def _relative_folder_path(root: Any, target: Any) -> str | None:
    target_id = str(_safe_get(target, "EntryID", "") or "")
    target_name = str(_safe_get(target, "Name", "") or "")

    def walk(folder: Any, relative: str) -> str | None:
        folder_id = str(_safe_get(folder, "EntryID", "") or "")
        if target_id and folder_id == target_id:
            return relative
        if not target_id and folder is target:
            return relative
        children = _safe_get(folder, "Folders")
        if children is None:
            return None
        for child in children:
            child_relative = f"{relative}/{child.Name}" if relative else str(child.Name)
            found = walk(child, child_relative)
            if found is not None:
                return found
        return None

    found = walk(root, "")
    if found is None and target_name == str(_safe_get(root, "Name", "") or ""):
        return ""
    return found


def folder_path(namespace: Any, folder: Any, store: Any | None = None) -> str:
    """Return a path that ``resolve_folder`` can consume verbatim."""
    store = store or find_store_for_folder(namespace, folder)
    if store is None:
        return str(folder.Name)
    relative = _relative_folder_path(store.GetRootFolder(), folder)
    store_name = str(_safe_get(store, "DisplayName", "") or store.GetRootFolder().Name)
    return f"{store_name}/{relative}" if relative else store_name


def resolve_folder(namespace: Any, folder: str | None) -> Any:
    """Resolve a folder spec to a MAPIFolder COM object.

    Accepted forms:
      * None / "" -> default Inbox
      * one of the well-known names (``inbox``, ``sent``, ...)
      * a slash-delimited path (``Inbox/Projects/Quinn``), optionally
        prefixed with a store display name.
    """
    if not folder:
        return namespace.GetDefaultFolder(OL_FOLDER_INBOX)

    key = folder.strip().lower()
    if key in DEFAULT_FOLDER_MAP:
        return namespace.GetDefaultFolder(DEFAULT_FOLDER_MAP[key])

    segments = [s for s in folder.replace("\\", "/").split("/") if s]
    if not segments:
        raise OutlookError(f"Invalid folder spec: '{folder}'")

    store = find_store_by_name(namespace, segments[0])
    if store is not None:
        root = store.GetRootFolder()
        segments = segments[1:]
    else:
        root = namespace.GetDefaultFolder(OL_FOLDER_INBOX).Parent

    current = root
    for seg in segments:
        seg_lower = seg.lower()
        match = None
        for sub in current.Folders:
            if sub.Name.lower() == seg_lower:
                match = sub
                break
        if match is None:
            raise OutlookError(
                f"Folder '{seg}' not found under '{current.Name}'. "
                "Use outlook_inventory or outlook_list_folders to see available paths."
            )
        current = match
    return current


def get_item_by_id(namespace: Any, entry_id: str, store_id: str | None = None) -> Any:
    try:
        if store_id:
            return namespace.GetItemFromID(entry_id, store_id)
        return namespace.GetItemFromID(entry_id)
    except pythoncom.com_error as exc:
        if is_disconnect_error(exc):
            # Outlook itself is gone, not the item — let the bridge see
            # the raw COM error so it reconnects and retries.
            raise
        raise OutlookError(
            f"Item with id '{entry_id}' not found. The id may be stale or "
            "the item may have been deleted."
        ) from exc


def list_folders(
    outlook: Any,
    namespace: Any,
    *,
    root: str | None = None,
    max_depth: int = 4,
) -> list[dict[str, Any]]:
    """List folders with store-qualified paths.

    With no ``root``, enumerate every mounted store, not just the default
    mailbox. This is what makes PST archives, secondary accounts, shared
    mailboxes, and their calendars discoverable.
    """
    out: list[dict[str, Any]] = []

    if root:
        start = resolve_folder(namespace, root)
        store = find_store_for_folder(namespace, start)
        if store is not None:
            base = folder_path(namespace, start, store)
        else:
            base = str(start.Name)
        for folder, path, _depth in iter_folder_tree(start, base, max_depth=max_depth):
            out.append(folder_info(folder, path, store=store))
        return out

    for store in iter_stores(namespace):
        store_root = store.GetRootFolder()
        store_name = str(_safe_get(store, "DisplayName", "") or store_root.Name)
        for folder, path, _depth in iter_folder_tree(
            store_root,
            store_name,
            max_depth=max_depth,
        ):
            out.append(folder_info(folder, path, store=store))
    return out


def create_folder(
    outlook: Any, namespace: Any, *, parent: str | None, name: str
) -> dict[str, Any]:
    parent_folder = resolve_folder(namespace, parent)
    new_folder = parent_folder.Folders.Add(name)
    return {
        "name": new_folder.Name,
        "path": folder_path(
            namespace, new_folder, find_store_for_folder(namespace, new_folder)
        ),
        "entry_id": new_folder.EntryID,
    }
