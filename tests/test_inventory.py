from __future__ import annotations

from pathlib import Path
from types import SimpleNamespace

from outlook_mcp.client.folders import folder_path, list_folders, resolve_folder
from outlook_mcp.client.inventory import build_inventory
from outlook_mcp.pst_files import discover_unmounted_psts


class FakeItems:
    def __init__(self, count: int = 0) -> None:
        self.Count = count


class FakeFolder:
    def __init__(
        self, name: str, item_type: int, *, store_id: str, path: str, count: int = 0
    ) -> None:
        self.Name = name
        self.DefaultItemType = item_type
        self.Items = FakeItems(count)
        self.UnReadItemCount = 0
        self.EntryID = f"entry:{path}"
        self.StoreID = store_id
        self.Folders: list[FakeFolder] = []

    def add(self, child: "FakeFolder") -> "FakeFolder":
        self.Folders.append(child)
        return child


class FakeStore:
    def __init__(
        self,
        display_name: str,
        store_id: str,
        root: FakeFolder,
        *,
        file_path: str = "",
        is_data_file: bool = False,
        exchange_store_type: int = 3,
    ) -> None:
        self.DisplayName = display_name
        self.StoreID = store_id
        self._root = root
        self.FilePath = file_path
        self.IsDataFileStore = is_data_file
        self.ExchangeStoreType = exchange_store_type

    def GetRootFolder(self) -> FakeFolder:
        return self._root


class FakeNamespace:
    def __init__(self, stores: list[FakeStore], default_inbox: FakeFolder) -> None:
        self.Stores = stores
        self._default_inbox = default_inbox

    def GetDefaultFolder(self, folder_id: int) -> FakeFolder:
        if folder_id == 6:
            return self._default_inbox
        raise KeyError(folder_id)


def make_profile() -> tuple[FakeNamespace, FakeFolder, FakeFolder]:
    primary_inbox = FakeFolder(
        "Inbox", 0, store_id="primary", path="Primary/Inbox", count=10
    )
    primary_root = FakeFolder("Primary", -1, store_id="primary", path="Primary")
    primary_root.add(primary_inbox)
    primary_root.add(
        FakeFolder("Calendar", 1, store_id="primary", path="Primary/Calendar", count=4)
    )

    archive_inbox = FakeFolder(
        "Inbox", 0, store_id="archive", path="Archive PST/Inbox", count=100
    )
    archive_sent = FakeFolder(
        "Sent", 0, store_id="archive", path="Archive PST/Inbox/Sent", count=20
    )
    archive_inbox.add(archive_sent)
    archive_root = FakeFolder("Archive PST", -1, store_id="archive", path="Archive PST")
    archive_root.add(archive_inbox)
    archive_root.add(
        FakeFolder(
            "Calendar", 1, store_id="archive", path="Archive PST/Calendar", count=12
        )
    )

    primary = FakeStore("Primary", "primary", primary_root, exchange_store_type=1)
    primary_inbox.Parent = primary_root
    archive = FakeStore(
        "Archive PST",
        "archive",
        archive_root,
        file_path=r"C:\Users\example\Documents\Outlook Files\archive.pst",
        is_data_file=True,
        exchange_store_type=3,
    )
    namespace = FakeNamespace([primary, archive], primary_inbox)
    return namespace, primary_inbox, archive_sent


def test_inventory_enumerates_all_stores_calendars_and_mail_folders() -> None:
    namespace, _inbox, _sent = make_profile()
    account = SimpleNamespace(
        DisplayName="Primary Account",
        SmtpAddress="user@example.test",
        UserName="user",
        AccountType=0,
        DeliveryStore=SimpleNamespace(StoreID="primary"),
    )
    outlook = SimpleNamespace(Session=SimpleNamespace(Accounts=[account]))

    data = build_inventory(outlook, namespace)

    assert data["store_count"] == 2
    assert data["calendar_count"] == 2
    assert data["mail_folder_count"] == 3
    assert [store["kind"] for store in data["stores"]] == ["mailbox", "pst"]
    assert data["stores"][0]["is_default"] is True
    assert data["stores"][0]["accounts"][0]["smtp_address"] == "user@example.test"
    assert {calendar["path"] for calendar in data["calendars"]} == {
        "Primary/Calendar",
        "Archive PST/Calendar",
    }


def test_folder_paths_are_store_qualified_and_resolvable() -> None:
    namespace, _inbox, sent = make_profile()

    assert folder_path(namespace, sent) == "Archive PST/Inbox/Sent"
    assert resolve_folder(namespace, "Archive PST/Inbox/Sent") is sent

    folders = list_folders(None, namespace)
    paths = {folder["path"] for folder in folders}
    assert "Primary/Inbox" in paths
    assert "Archive PST/Inbox/Sent" in paths


def test_unmounted_pst_discovery_is_read_only(tmp_path: Path) -> None:
    mounted = tmp_path / "mounted.pst"
    mounted.write_bytes(b"mounted")
    unmounted = tmp_path / "archive.pst"
    unmounted.write_bytes(b"archive")
    (tmp_path / "notes.txt").write_text("not a pst", encoding="utf-8")

    found, warnings = discover_unmounted_psts([str(mounted)], roots=[tmp_path])

    assert warnings == []
    assert {item["path"]: item["mounted"] for item in found} == {
        str(mounted): True,
        str(unmounted): False,
    }
    assert mounted.read_bytes() == b"mounted"
    assert unmounted.read_bytes() == b"archive"
