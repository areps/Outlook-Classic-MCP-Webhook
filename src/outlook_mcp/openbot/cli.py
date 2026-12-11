from __future__ import annotations

import argparse
import asyncio
import getpass
import json
import logging
import sys
import uuid
from dataclasses import asdict

from outlook_mcp.bridge import OutlookBridge
from outlook_mcp.client.inventory import build_inventory
from outlook_mcp.openbot.config import ConfigError, Settings
from outlook_mcp.openbot.credentials import (
    CredentialError,
    delete_secret,
    read_secret,
    store_secret,
)
from outlook_mcp.openbot.queue import DeliveryQueue
from outlook_mcp.openbot.watcher import WebhookWatcher
from outlook_mcp.openbot.webhook import OpenBotClient
from outlook_mcp.pst_files import discover_unmounted_psts

LOGGER = logging.getLogger(__name__)


def _configure_logging(settings: Settings) -> None:
    from logging.handlers import RotatingFileHandler

    settings.data_dir.mkdir(parents=True, exist_ok=True)
    formatter = logging.Formatter("%(asctime)s %(levelname)s %(name)s: %(message)s")
    file_handler = RotatingFileHandler(
        settings.log_path,
        maxBytes=5 * 1024 * 1024,
        backupCount=3,
        encoding="utf-8",
    )
    file_handler.setFormatter(formatter)
    console_handler = logging.StreamHandler(sys.stderr)
    console_handler.setFormatter(formatter)

    root = logging.getLogger()
    root.setLevel(getattr(logging, settings.log_level))
    for handler in list(root.handlers):
        root.removeHandler(handler)
        handler.close()
    root.addHandler(file_handler)
    root.addHandler(console_handler)


def _build_runtime(
    settings: Settings,
    *,
    require_secret: bool = True,
) -> tuple[DeliveryQueue, OpenBotClient]:
    settings.data_dir.mkdir(parents=True, exist_ok=True)
    queue = DeliveryQueue(settings.database_path)
    secret = read_secret(required=require_secret)
    client = OpenBotClient(
        webhook_url=settings.webhook_url,
        secret=secret.value if secret else "",
        queue=queue,
        timeout_seconds=settings.request_timeout_seconds,
    )
    return queue, client


async def _run_watcher(
    settings: Settings,
    queue: DeliveryQueue,
    client: OpenBotClient,
    *,
    once: bool,
) -> int:
    bridge = OutlookBridge()
    bridge.start()
    try:
        watcher = WebhookWatcher(
            settings=settings,
            bridge=bridge,
            queue=queue,
            client=client,
        )
        if once:
            stats = await watcher.run_once()
            print(json.dumps(asdict(stats), indent=2))
        else:
            await watcher.run_forever()
        return 0
    finally:
        bridge.stop()


def _watch(args: argparse.Namespace) -> int:
    settings = Settings.from_env(require_webhook=True)
    _configure_logging(settings)
    queue, client = _build_runtime(settings)
    return asyncio.run(_run_watcher(settings, queue, client, once=args.once))


def _test_event(_: argparse.Namespace) -> int:
    settings = Settings.from_env(require_webhook=True)
    _configure_logging(settings)
    queue, client = _build_runtime(settings)
    delivery_id, inserted = client.enqueue_event(
        event_type="outlook.bridge.test",
        dedup_key=f"test:{uuid.uuid4().hex}",
        data={
            "message": "Outlook Classic MCP webhook test event",
            "source": "Outlook Classic",
        },
    )
    if not inserted:
        print("Test event was already queued.")
        return 0

    outcomes = client.deliver_due(limit=100)
    outcome = next((item for item in outcomes if item.delivery_id == delivery_id), None)
    if outcome is None:
        print(f"Queued test delivery {delivery_id}; it was not due immediately.")
        return 3
    if outcome.status == "delivered":
        print(
            f"OpenBot accepted test delivery {delivery_id} (HTTP {outcome.http_status})."
        )
        return 0
    if outcome.status == "retry":
        print(f"Test delivery {delivery_id} is queued for retry: {outcome.error}")
        return 3
    print(f"Test delivery failed: HTTP {outcome.http_status}: {outcome.error}")
    return 4


def _status(_: argparse.Namespace) -> int:
    settings = Settings.from_env(require_webhook=False)
    settings.data_dir.mkdir(parents=True, exist_ok=True)
    secret = read_secret(required=False)
    queue = DeliveryQueue(settings.database_path)

    print(
        f"Config file: {settings.config_path or 'not found (using environment/defaults)'}"
    )
    print(f"Data directory: {settings.data_dir}")
    print(f"OpenBot webhook: {settings.webhook_origin}")
    print(f"Webhook secret: {secret.source if secret else 'not configured'}")
    print(f"Queue: {json.dumps(queue.counts(), sort_keys=True)}")
    print(
        f"Calendar watch: {settings.calendar_enabled} (reminders {settings.reminder_minutes})"
    )
    print(f"Mail watch: {settings.mail_enabled}")
    return 0


async def _inventory_async(settings: Settings, *, max_depth: int) -> int:
    bridge = OutlookBridge()
    bridge.start()
    try:
        data = await bridge.call(
            build_inventory,
            max_depth=max_depth,
            include_counts=True,
        )
    finally:
        bridge.stop()

    mounted_paths = [
        store["file_path"] for store in data["stores"] if store.get("file_path")
    ]
    psts, warnings = discover_unmounted_psts(mounted_paths)
    data["pst_files"] = psts
    data["unmounted_psts"] = [item for item in psts if not item["mounted"]]
    data["warnings"].extend(warnings)
    print(json.dumps(data, indent=2, default=str))
    return 0


def _inventory(args: argparse.Namespace) -> int:
    settings = Settings.from_env(require_webhook=False)
    _configure_logging(settings)
    return asyncio.run(_inventory_async(settings, max_depth=args.max_depth))


def _set_secret(_: argparse.Namespace) -> int:
    first = getpass.getpass("OpenBot webhook secret (whsec_...): ")
    second = getpass.getpass("Repeat secret: ")
    if first != second:
        raise CredentialError("Secrets do not match")
    store_secret(first)
    print("Stored the OpenBot webhook secret in Windows Credential Manager.")
    return 0


def _delete_secret(_: argparse.Namespace) -> int:
    removed = delete_secret()
    print(
        "Deleted the stored webhook secret."
        if removed
        else "No stored webhook secret was found."
    )
    return 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="outlook-mcp-openbot",
        description="OpenBot webhook companion for Outlook Classic MCP",
    )
    subparsers = parser.add_subparsers(dest="command", required=True)

    watch_parser = subparsers.add_parser(
        "watch", help="Run the Outlook-to-OpenBot watcher"
    )
    watch_parser.add_argument(
        "--once", action="store_true", help="Poll and deliver once, then exit"
    )
    watch_parser.set_defaults(handler=_watch)

    test_parser = subparsers.add_parser(
        "test-event", help="Send a signed test event to OpenBot"
    )
    test_parser.set_defaults(handler=_test_event)

    status_parser = subparsers.add_parser(
        "status", help="Show webhook configuration and queue status"
    )
    status_parser.set_defaults(handler=_status)

    inventory_parser = subparsers.add_parser(
        "inventory",
        help="Print the same store/folder/calendar inventory used by the MCP tool",
    )
    inventory_parser.add_argument("--max-depth", type=int, default=6)
    inventory_parser.set_defaults(handler=_inventory)

    set_secret_parser = subparsers.add_parser(
        "set-secret",
        help="Store the OpenBot webhook secret in Windows Credential Manager",
    )
    set_secret_parser.set_defaults(handler=_set_secret)

    delete_secret_parser = subparsers.add_parser(
        "delete-secret",
        help="Delete the OpenBot webhook secret from Windows Credential Manager",
    )
    delete_secret_parser.set_defaults(handler=_delete_secret)
    return parser


def main(argv: list[str] | None = None) -> int:
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.handler(args))
    except (ConfigError, CredentialError, RuntimeError) as exc:
        print(f"Error: {exc}", file=sys.stderr)
        return 2
    except KeyboardInterrupt:
        return 130
