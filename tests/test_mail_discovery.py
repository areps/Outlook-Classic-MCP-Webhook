from __future__ import annotations

from types import SimpleNamespace

import pytest

from outlook_mcp.client import mail as mail_client
from outlook_mcp.client.mail import (
    _select_search_locations,
    check_replied,
    find_mail,
    normalize_subject,
)
from outlook_mcp.errors import OutlookError


def inventory_fixture() -> dict:
    return {
        "stores": [
            {
                "store_id": "primary",
                "display_name": "Primary",
                "kind": "mailbox",
                "accounts": [
                    {"smtp_address": "user@example.test", "display_name": "User"}
                ],
            },
            {
                "store_id": "archive",
                "display_name": "Archive PST",
                "kind": "pst",
                "accounts": [],
            },
        ],
        "mail_folders": [
            {
                "name": "Inbox",
                "path": "Primary/Inbox",
                "store_id": "primary",
                "store_name": "Primary",
            },
            {
                "name": "Sent Items",
                "path": "Primary/Sent Items",
                "store_id": "primary",
                "store_name": "Primary",
            },
            {
                "name": "Inbox",
                "path": "Archive PST/Inbox",
                "store_id": "archive",
                "store_name": "Archive PST",
            },
            {
                "name": "Sent",
                "path": "Archive PST/Sent",
                "store_id": "archive",
                "store_name": "Archive PST",
            },
        ],
    }


def test_normalize_subject_strips_reply_and_forward_prefixes() -> None:
    assert normalize_subject("RE: FW: Project update") == "project update"
    assert normalize_subject("[External] Re: Project update") == "project update"


def test_search_plan_defaults_to_inboxes_and_sent_without_archives() -> None:
    locations, skipped = _select_search_locations(
        inventory_fixture(),
        account=None,
        folder_hint=None,
        include_sent=True,
        include_archives=False,
        max_folders=12,
    )

    assert [location["path"] for location in locations] == [
        "Primary/Inbox",
        "Primary/Sent Items",
    ]
    assert skipped == []


def test_search_plan_can_include_archives_and_filter_account() -> None:
    locations, _ = _select_search_locations(
        inventory_fixture(),
        account="user@example.test",
        folder_hint=None,
        include_sent=True,
        include_archives=True,
        max_folders=12,
    )
    assert [location["path"] for location in locations] == [
        "Primary/Inbox",
        "Primary/Sent Items",
    ]

    locations, _ = _select_search_locations(
        inventory_fixture(),
        account=None,
        folder_hint=None,
        include_sent=True,
        include_archives=True,
        max_folders=12,
    )
    assert "Archive PST/Inbox" in [location["path"] for location in locations]
    assert "Archive PST/Sent" in [location["path"] for location in locations]


def test_search_plan_honors_explicit_archive_folder_hint() -> None:
    locations, _ = _select_search_locations(
        inventory_fixture(),
        account=None,
        folder_hint="Archive PST/Inbox",
        include_sent=False,
        include_archives=False,
        max_folders=12,
    )
    assert [location["path"] for location in locations] == ["Archive PST/Inbox"]


def test_find_mail_returns_search_coverage_and_suggestions(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    monkeypatch.setattr(
        mail_client, "build_inventory", lambda *args, **kwargs: inventory_fixture()
    )

    def fake_search(outlook, namespace, *, folder, **kwargs):
        if folder == "Primary/Sent Items":
            raise OutlookError("sent folder unavailable")
        return {
            "store_id": "primary",
            "count": 1,
            "items": [
                {"entry_id": "same-id", "subject": "Project", "conversation_id": "c1"}
            ],
        }

    monkeypatch.setattr(mail_client, "search_mails", fake_search)
    result = find_mail(None, None, query="Project", include_archives=False)

    assert result["count"] == 1
    assert result["items"][0]["folder_path"] == "Primary/Inbox"
    assert result["searched_folders"] == [
        {"path": "Primary/Inbox", "store_id": "primary", "count": 1}
    ]
    assert result["skipped_folders"][0]["path"] == "Primary/Sent Items"
    assert result["suggestions"]


def test_check_replied_reports_found_no_reply_and_unknown(
    monkeypatch: pytest.MonkeyPatch,
) -> None:
    original = SimpleNamespace(Parent=SimpleNamespace(StoreID="primary"))
    monkeypatch.setattr(mail_client, "get_item_by_id", lambda *args, **kwargs: original)
    monkeypatch.setattr(
        mail_client,
        "_mail_full",
        lambda *args, **kwargs: {
            "entry_id": "incoming",
            "conversation_id": "conversation-1",
            "subject": "Re: Project update",
        },
    )
    monkeypatch.setattr(
        mail_client, "folder_path", lambda *args, **kwargs: "Primary/Inbox"
    )
    monkeypatch.setattr(
        mail_client, "build_inventory", lambda *args, **kwargs: inventory_fixture()
    )

    monkeypatch.setattr(
        mail_client,
        "search_mails",
        lambda *args, **kwargs: {
            "count": 1,
            "items": [
                {
                    "entry_id": "sent-1",
                    "conversation_id": "conversation-1",
                    "subject": "RE: Project update",
                }
            ],
        },
    )
    found = check_replied(None, None, entry_id="incoming")
    assert found["status"] == "reply_found"
    assert found["matches"][0]["match_reason"] == "conversation_id"

    monkeypatch.setattr(
        mail_client,
        "search_mails",
        lambda *args, **kwargs: {"count": 0, "items": []},
    )
    no_reply = check_replied(None, None, entry_id="incoming")
    assert no_reply["status"] == "no_reply_found"
    assert no_reply["coverage"] == "sent_only"

    empty_inventory = {"stores": [], "mail_folders": []}
    monkeypatch.setattr(
        mail_client, "build_inventory", lambda *args, **kwargs: empty_inventory
    )
    unknown = check_replied(None, None, entry_id="incoming")
    assert unknown["status"] == "unknown"
