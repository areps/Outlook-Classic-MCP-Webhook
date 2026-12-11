from __future__ import annotations

import hashlib
import hmac
import io
import json
import urllib.error
from datetime import datetime, timedelta, timezone
from pathlib import Path
from types import SimpleNamespace
from unittest.mock import MagicMock, patch

from outlook_mcp.openbot.config import Settings
from outlook_mcp.openbot.queue import DeliveryQueue
from outlook_mcp.openbot.watcher import WebhookWatcher
from outlook_mcp.openbot.webhook import OpenBotClient, request_headers, serialize_event

NOW = datetime(2026, 12, 11, 12, 0, tzinfo=timezone(timedelta(hours=8)))


def make_settings(tmp_path: Path) -> Settings:
    return Settings(
        webhook_url="https://hooks.example.test/routine",
        data_dir=tmp_path,
        config_path=None,
        poll_seconds=30,
        calendar_enabled=True,
        calendar_lookahead_hours=24,
        reminder_minutes=(15, 5),
        max_reminder_lateness_seconds=300,
        calendar_paths=(),
        include_archive_calendars=True,
        mail_enabled=True,
        mail_folders=(),
        include_archive_mail=False,
        request_timeout_seconds=2,
        log_level="INFO",
    )


def make_queue(tmp_path: Path) -> DeliveryQueue:
    return DeliveryQueue(tmp_path / "queue.sqlite3")


def make_client(queue: DeliveryQueue) -> OpenBotClient:
    return OpenBotClient(
        webhook_url="https://hooks.example.test/routine",
        secret="whsec_test_secret",
        queue=queue,
        timeout_seconds=2,
    )


def test_request_signature_uses_exact_body() -> None:
    body = b'{"type":"outlook.bridge.test"}'
    headers = request_headers("whsec_test", "delivery123", body, timestamp="1700000000")
    expected = hmac.new(
        b"whsec_test",
        b"1700000000.delivery123." + body,
        hashlib.sha256,
    ).hexdigest()

    assert headers["X-OpenBot-Signature"] == f"sha256={expected}"
    assert headers["Content-Type"] == "application/json"


def test_serialize_event_uses_compact_utf8_json() -> None:
    occurred_at = datetime(2026, 12, 11, 9, 30, tzinfo=timezone.utc)
    body = serialize_event(
        "outlook.calendar.reminder", {"subject": "Café"}, occurred_at
    )
    payload = json.loads(body.decode("utf-8"))

    assert payload["type"] == "outlook.calendar.reminder"
    assert payload["occurredAt"] == "2026-12-11T09:30:00.000+00:00"
    assert payload["data"] == {"subject": "Café"}
    assert "Café".encode("utf-8") in body


def test_queue_deduplicates_event_keys(tmp_path: Path) -> None:
    queue = make_queue(tmp_path)
    first = queue.enqueue(
        delivery_id="delivery-1",
        dedup_key="calendar:one",
        event_type="outlook.calendar.reminder",
        body=b"first",
        now=100,
    )
    duplicate = queue.enqueue(
        delivery_id="delivery-2",
        dedup_key="calendar:one",
        event_type="outlook.calendar.reminder",
        body=b"second",
        now=101,
    )

    assert first is True
    assert duplicate is False
    due = queue.due(now=101)
    assert len(due) == 1
    assert due[0].delivery_id == "delivery-1"
    assert due[0].body == b"first"


@patch("outlook_mcp.openbot.webhook.urllib.request.urlopen")
def test_successful_delivery_marks_queue_delivered(
    mock_urlopen: MagicMock,
    tmp_path: Path,
) -> None:
    response = MagicMock()
    response.status = 202
    response.read.return_value = b""
    response.__enter__.return_value = response
    mock_urlopen.return_value = response

    queue = make_queue(tmp_path)
    client = make_client(queue)
    delivery_id, inserted = client.enqueue_event(
        event_type="outlook.bridge.test",
        dedup_key="test:one",
        data={"message": "hello"},
        now=100,
    )
    expected_body = queue.due(now=100)[0].body

    outcomes = client.deliver_due(now=100)

    assert inserted is True
    assert outcomes[0].delivery_id == delivery_id
    assert outcomes[0].status == "delivered"
    assert queue.counts() == {"pending": 0, "delivered": 1, "failed": 0}
    request = mock_urlopen.call_args.args[0]
    assert request.data == expected_body
    assert request.get_method() == "POST"


@patch("outlook_mcp.openbot.webhook.urllib.request.urlopen")
def test_retryable_http_failure_keeps_same_delivery_id(
    mock_urlopen: MagicMock,
    tmp_path: Path,
) -> None:
    mock_urlopen.side_effect = urllib.error.HTTPError(
        "https://hooks.example.test/routine",
        503,
        "Service Unavailable",
        hdrs=None,
        fp=io.BytesIO(b"offline"),
    )
    queue = make_queue(tmp_path)
    client = make_client(queue)
    delivery_id, _ = client.enqueue_event(
        event_type="outlook.bridge.test",
        dedup_key="test:retry",
        data={"message": "retry"},
        now=100,
    )
    original_body = queue.due(now=100)[0].body

    outcome = client.deliver_due(now=100)[0]

    assert outcome.status == "retry"
    assert outcome.http_status == 503
    assert queue.due(now=104) == []
    retry = queue.due(now=105)[0]
    assert retry.delivery_id == delivery_id
    assert retry.body == original_body
    assert retry.attempts == 1


class FakeOpenBotClient:
    def __init__(self) -> None:
        self.seen: set[str] = set()
        self.events: list[dict] = []

    def enqueue_event(self, **kwargs) -> tuple[str, bool]:
        dedup_key = kwargs["dedup_key"]
        if dedup_key in self.seen:
            return "duplicate", False
        self.seen.add(dedup_key)
        self.events.append(kwargs)
        return f"delivery-{len(self.events)}", True

    def deliver_due(self) -> list:
        return []


def make_watcher(tmp_path: Path, client: FakeOpenBotClient) -> WebhookWatcher:
    settings = make_settings(tmp_path)
    return WebhookWatcher(
        settings=settings,
        bridge=SimpleNamespace(),
        queue=DeliveryQueue(tmp_path / "watcher.sqlite3"),
        client=client,
    )


def test_watcher_calendar_notification_is_queued_once(tmp_path: Path) -> None:
    client = FakeOpenBotClient()
    watcher = make_watcher(tmp_path, client)
    inventory = {
        "stores": [{"store_id": "primary", "kind": "mailbox"}],
        "calendars": [
            {
                "path": "Primary/Calendar",
                "store_id": "primary",
                "name": "Calendar",
            }
        ],
    }

    async def run() -> None:
        watcher.bridge = SimpleNamespace(
            call=lambda func, **kwargs: _async_result(
                {
                    "items": [
                        {
                            "entry_id": "event-1",
                            "subject": "Project meeting",
                            "start": (NOW + timedelta(minutes=10)).isoformat(),
                            "end": (NOW + timedelta(minutes=70)).isoformat(),
                            "location": "Teams",
                        }
                    ]
                }
            )
        )
        first = await watcher._poll_calendar(inventory, NOW)
        second = await watcher._poll_calendar(inventory, NOW)
        assert first == (1, 1)
        assert second == (1, 0)
        assert len(client.events) == 1
        assert client.events[0]["data"]["calendar"] == "Primary/Calendar"
        assert client.events[0]["data"]["reminderMinutesBefore"] == 15

    import asyncio

    asyncio.run(run())


async def _async_result(value):
    return value


def test_watcher_mail_cursor_avoids_backlog_and_duplicates(tmp_path: Path) -> None:
    client = FakeOpenBotClient()
    watcher = make_watcher(tmp_path, client)
    inventory = {
        "stores": [{"store_id": "primary", "kind": "mailbox"}],
        "mail_folders": [
            {
                "path": "Primary/Inbox",
                "store_id": "primary",
                "name": "Inbox",
            }
        ],
    }
    watcher.queue.set_state("mail_cursor:__global__", NOW.isoformat())
    message = {
        "entry_id": "mail-1",
        "subject": "Hello",
        "from": "Example Sender",
        "from_address": "sender@example.test",
        "received": (NOW + timedelta(seconds=10)).isoformat(),
        "unread": True,
    }

    async def run() -> None:
        watcher.bridge = SimpleNamespace(
            call=lambda func, **kwargs: _async_result({"items": [message], "count": 1})
        )
        later = NOW + timedelta(seconds=30)
        first = await watcher._poll_mail(inventory, later)
        second = await watcher._poll_mail(inventory, later)
        assert first == (1, 1)
        assert second == (1, 0)
        assert len(client.events) == 1
        assert client.events[0]["data"]["folder"] == "Primary/Inbox"

    import asyncio

    asyncio.run(run())
