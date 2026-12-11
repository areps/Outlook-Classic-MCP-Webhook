from __future__ import annotations

import asyncio
import logging
import signal
import threading
from dataclasses import dataclass
from datetime import datetime, timedelta
from typing import Any

from outlook_mcp.bridge import OutlookBridge
from outlook_mcp.client import calendar as calendar_client
from outlook_mcp.client import mail as mail_client
from outlook_mcp.client.inventory import build_inventory
from outlook_mcp.openbot.config import Settings
from outlook_mcp.openbot.queue import DeliveryQueue
from outlook_mcp.openbot.webhook import OpenBotClient

LOGGER = logging.getLogger(__name__)
GLOBAL_MAIL_CURSOR = "mail_cursor:__global__"
MAIL_CURSOR_PREFIX = "mail_cursor:"


@dataclass(frozen=True, slots=True)
class PollStats:
    calendars_seen: int = 0
    calendar_notifications_queued: int = 0
    mail_folders_seen: int = 0
    mail_notifications_queued: int = 0
    deliveries_attempted: int = 0


def _now() -> datetime:
    return datetime.now().astimezone()


def _parse_datetime(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None
    return parsed if parsed.tzinfo is not None else parsed.astimezone()


def _is_archive_store(store: dict[str, Any]) -> bool:
    return store.get("kind") in {"pst", "ost", "data_file"}


def _is_inbox(folder: dict[str, Any]) -> bool:
    name = str(folder.get("name", "")).casefold()
    path = str(folder.get("path", "")).casefold()
    return name == "inbox" or path.endswith("/inbox")


class WebhookWatcher:
    def __init__(
        self,
        *,
        settings: Settings,
        bridge: OutlookBridge,
        queue: DeliveryQueue,
        client: OpenBotClient,
    ) -> None:
        self.settings = settings
        self.bridge = bridge
        self.queue = queue
        self.client = client

    def initialize(self) -> None:
        if (
            self.settings.mail_enabled
            and self.queue.get_state(GLOBAL_MAIL_CURSOR) is None
        ):
            self.queue.set_state(GLOBAL_MAIL_CURSOR, _now().isoformat())
        self.queue.prune()

    def _calendar_locations(self, inventory: dict[str, Any]) -> list[dict[str, Any]]:
        stores = {
            str(store.get("store_id", "")): store
            for store in inventory.get("stores", [])
        }
        configured = {path.casefold() for path in self.settings.calendar_paths}
        locations: list[dict[str, Any]] = []
        matched: set[str] = set()
        for calendar in inventory.get("calendars", []):
            path = str(calendar.get("path", ""))
            if configured and path.casefold() not in configured:
                continue
            store = stores.get(str(calendar.get("store_id", "")))
            if (
                store
                and _is_archive_store(store)
                and not self.settings.include_archive_calendars
            ):
                continue
            locations.append(calendar)
            matched.add(path.casefold())
        for path in self.settings.calendar_paths:
            if path.casefold() not in matched:
                locations.append(
                    {
                        "path": path,
                        "store_id": "",
                        "name": path.rsplit("/", 1)[-1],
                    }
                )
        return locations

    def _mail_locations(self, inventory: dict[str, Any]) -> list[dict[str, Any]]:
        stores = {
            str(store.get("store_id", "")): store
            for store in inventory.get("stores", [])
        }
        configured = {path.casefold() for path in self.settings.mail_folders}
        locations: list[dict[str, Any]] = []
        matched: set[str] = set()
        for folder in inventory.get("mail_folders", []):
            path = str(folder.get("path", ""))
            if configured:
                if path.casefold() in configured:
                    locations.append(folder)
                    matched.add(path.casefold())
                continue
            if not _is_inbox(folder):
                continue
            store = stores.get(str(folder.get("store_id", "")))
            if (
                store
                and _is_archive_store(store)
                and not self.settings.include_archive_mail
            ):
                continue
            locations.append(folder)
        if configured:
            for path in self.settings.mail_folders:
                if path.casefold() not in matched:
                    locations.append(
                        {
                            "path": path,
                            "store_id": "",
                            "name": path.rsplit("/", 1)[-1],
                        }
                    )
        return locations

    async def _poll_calendar(
        self, inventory: dict[str, Any], now: datetime
    ) -> tuple[int, int]:
        locations = self._calendar_locations(inventory)
        queued = 0
        # Include recently started events so a 0-minute reminder can still fire.
        query_start = now - timedelta(
            seconds=self.settings.max_reminder_lateness_seconds
        )
        end = now + timedelta(hours=self.settings.calendar_lookahead_hours)
        for location in locations:
            path = str(location.get("path", ""))
            try:
                result = await self.bridge.call(
                    calendar_client.list_events,
                    start=query_start.isoformat(),
                    end=end.isoformat(),
                    limit=200,
                    include_recurrences=True,
                    calendar=path,
                )
            except Exception:
                LOGGER.exception("Could not read calendar %s", path)
                continue

            for event in result.get("items", []):
                start = _parse_datetime(event.get("start"))
                if start is None:
                    continue
                for lead_minutes in self.settings.reminder_minutes:
                    notify_at = start - timedelta(minutes=lead_minutes)
                    if lead_minutes == 0:
                        due = (
                            start
                            <= now
                            <= start
                            + timedelta(
                                seconds=self.settings.max_reminder_lateness_seconds
                            )
                        )
                    else:
                        due = (
                            notify_at <= now < start
                            and (now - notify_at).total_seconds()
                            <= self.settings.max_reminder_lateness_seconds
                        )
                    if not due:
                        continue
                    dedup_key = (
                        f"calendar:{path}:{event.get('entry_id')}:"
                        f"{event.get('start')}:{lead_minutes}"
                    )
                    _, inserted = self.client.enqueue_event(
                        event_type="outlook.calendar.reminder",
                        dedup_key=dedup_key,
                        data={
                            "calendar": path,
                            "entryId": event.get("entry_id"),
                            "subject": event.get("subject", ""),
                            "start": event.get("start"),
                            "end": event.get("end"),
                            "location": event.get("location", ""),
                            "reminderMinutesBefore": lead_minutes,
                            "minutesUntilStart": max(
                                0,
                                round((start - now).total_seconds() / 60),
                            ),
                        },
                        occurred_at=now,
                        now=now.timestamp(),
                    )
                    if inserted:
                        queued += 1
                        LOGGER.info(
                            "Queued calendar reminder for %s at %s",
                            event.get("subject", "(no subject)"),
                            event.get("start"),
                        )
        return len(locations), queued

    async def _poll_mail(
        self, inventory: dict[str, Any], now: datetime
    ) -> tuple[int, int]:
        locations = self._mail_locations(inventory)
        queued = 0
        global_cursor = self.queue.get_state(GLOBAL_MAIL_CURSOR) or now.isoformat()
        for location in locations:
            path = str(location.get("path", ""))
            store_id = str(location.get("store_id", ""))
            cursor_key = f"{MAIL_CURSOR_PREFIX}{store_id}:{path}"
            cursor = self.queue.get_state(cursor_key) or global_cursor
            try:
                cursor_dt = datetime.fromisoformat(cursor.replace("Z", "+00:00"))
            except ValueError:
                cursor_dt = now
            since = (cursor_dt - timedelta(seconds=5)).isoformat()
            try:
                result = await self.bridge.call(
                    mail_client.list_mails,
                    folder=path,
                    limit=100,
                    since=since,
                )
            except Exception:
                LOGGER.exception("Could not read mail folder %s", path)
                continue

            for message in reversed(result.get("items", [])):
                received = _parse_datetime(message.get("received")) or now
                dedup_key = f"mail:{store_id}:{message.get('entry_id')}"
                _, inserted = self.client.enqueue_event(
                    event_type="outlook.mail.received",
                    dedup_key=dedup_key,
                    data={
                        "folder": path,
                        "entryId": message.get("entry_id"),
                        "subject": message.get("subject", ""),
                        "sender": message.get("from", ""),
                        "senderAddress": message.get("from_address", ""),
                        "receivedAt": message.get("received"),
                        "unread": bool(message.get("unread")),
                    },
                    occurred_at=received,
                    now=now.timestamp(),
                )
                if inserted:
                    queued += 1
                    LOGGER.info(
                        "Queued mail notification from %s", message.get("from", "")
                    )
            self.queue.set_state(cursor_key, now.isoformat())
        return len(locations), queued

    async def poll_once(self, *, now: datetime | None = None) -> PollStats:
        now = now or _now()
        inventory = await self.bridge.call(
            build_inventory,
            max_depth=8,
            include_counts=False,
        )
        calendars_seen = 0
        calendar_queued = 0
        mail_seen = 0
        mail_queued = 0
        if self.settings.calendar_enabled:
            calendars_seen, calendar_queued = await self._poll_calendar(inventory, now)
        if self.settings.mail_enabled:
            mail_seen, mail_queued = await self._poll_mail(inventory, now)
        return PollStats(
            calendars_seen=calendars_seen,
            calendar_notifications_queued=calendar_queued,
            mail_folders_seen=mail_seen,
            mail_notifications_queued=mail_queued,
        )

    async def deliver_due(self) -> int:
        outcomes = await asyncio.to_thread(self.client.deliver_due)
        return len(outcomes)

    async def run_once(self) -> PollStats:
        self.initialize()
        stats = await self.poll_once()
        attempted = await self.deliver_due()
        return PollStats(
            calendars_seen=stats.calendars_seen,
            calendar_notifications_queued=stats.calendar_notifications_queued,
            mail_folders_seen=stats.mail_folders_seen,
            mail_notifications_queued=stats.mail_notifications_queued,
            deliveries_attempted=attempted,
        )

    async def run_forever(self) -> None:
        stop_event = threading.Event()

        def request_stop(signum: int, frame: object) -> None:
            LOGGER.info("Stopping webhook watcher")
            stop_event.set()

        for signal_name in ("SIGINT", "SIGTERM"):
            signum = getattr(signal, signal_name, None)
            if signum is not None:
                try:
                    signal.signal(signum, request_stop)
                except (ValueError, OSError):
                    pass

        self.initialize()
        LOGGER.info(
            "Webhook watcher started: poll=%ss calendars=%s mail=%s reminders=%s",
            self.settings.poll_seconds,
            self.settings.calendar_enabled,
            self.settings.mail_enabled,
            self.settings.reminder_minutes,
        )
        while not stop_event.is_set():
            try:
                stats = await self.poll_once()
                if (
                    stats.calendar_notifications_queued
                    or stats.mail_notifications_queued
                ):
                    LOGGER.info(
                        "Queued %s calendar and %s mail notifications",
                        stats.calendar_notifications_queued,
                        stats.mail_notifications_queued,
                    )
            except Exception:
                LOGGER.exception("Outlook polling failed")
            try:
                await self.deliver_due()
            except Exception:
                LOGGER.exception("OpenBot delivery pass failed")
            await asyncio.to_thread(stop_event.wait, self.settings.poll_seconds)
