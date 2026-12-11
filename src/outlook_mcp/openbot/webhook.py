from __future__ import annotations

import hashlib
import hmac
import http.client
import json
import logging
import time
import urllib.error
import urllib.request
import uuid
from dataclasses import dataclass
from datetime import datetime
from typing import Any

from outlook_mcp.openbot.queue import Delivery, DeliveryQueue

LOGGER = logging.getLogger(__name__)
MAX_BODY_BYTES = 512 * 1024


@dataclass(frozen=True, slots=True)
class DeliveryOutcome:
    delivery_id: str
    status: str
    http_status: int | None = None
    error: str | None = None


def _utc_now() -> datetime:
    return datetime.now().astimezone()


def serialize_event(
    event_type: str, data: Any, occurred_at: datetime | None = None
) -> bytes:
    if not event_type or len(event_type) > 256:
        raise ValueError("OpenBot event type must contain 1 to 256 characters")
    occurred = occurred_at or _utc_now()
    payload = {
        "type": event_type,
        "occurredAt": occurred.isoformat(timespec="milliseconds"),
        "data": data,
    }
    body = json.dumps(payload, ensure_ascii=False, separators=(",", ":")).encode(
        "utf-8"
    )
    if len(body) > MAX_BODY_BYTES:
        raise ValueError(
            f"OpenBot event body is {len(body)} bytes; limit is {MAX_BODY_BYTES}"
        )
    return body


def signature(secret: str, timestamp: str, delivery_id: str, body: bytes) -> str:
    signed_bytes = f"{timestamp}.{delivery_id}.".encode("utf-8") + body
    digest = hmac.new(secret.encode("utf-8"), signed_bytes, hashlib.sha256).hexdigest()
    return f"sha256={digest}"


def request_headers(
    secret: str,
    delivery_id: str,
    body: bytes,
    timestamp: str | None = None,
) -> dict[str, str]:
    timestamp = timestamp or str(int(time.time()))
    return {
        "Content-Type": "application/json",
        "User-Agent": "OutlookClassicMCPWebhook/0.1",
        "X-OpenBot-Timestamp": timestamp,
        "X-OpenBot-Delivery-Id": delivery_id,
        "X-OpenBot-Signature": signature(secret, timestamp, delivery_id, body),
    }


def retry_delay_seconds(attempt_number: int, retry_after: str | None = None) -> float:
    if retry_after:
        try:
            return min(3600.0, max(1.0, float(retry_after)))
        except ValueError:
            pass
    exponent = min(max(0, attempt_number - 1), 8)
    return float(min(900, 5 * (2**exponent)))


class OpenBotClient:
    def __init__(
        self,
        *,
        webhook_url: str,
        secret: str,
        queue: DeliveryQueue,
        timeout_seconds: float = 10.0,
    ) -> None:
        self.webhook_url = webhook_url
        self.secret = secret
        self.queue = queue
        self.timeout_seconds = timeout_seconds

    def enqueue_event(
        self,
        *,
        event_type: str,
        dedup_key: str,
        data: Any,
        occurred_at: datetime | None = None,
        now: float | None = None,
    ) -> tuple[str, bool]:
        body = serialize_event(event_type, data, occurred_at)
        delivery_id = uuid.uuid4().hex
        inserted = self.queue.enqueue(
            delivery_id=delivery_id,
            dedup_key=dedup_key,
            event_type=event_type,
            body=body,
            now=now,
        )
        return delivery_id, inserted

    def deliver_due(
        self, *, now: float | None = None, limit: int = 25
    ) -> list[DeliveryOutcome]:
        return [
            self._deliver(delivery, now=now)
            for delivery in self.queue.due(now=now, limit=limit)
        ]

    def _deliver(
        self, delivery: Delivery, *, now: float | None = None
    ) -> DeliveryOutcome:
        timestamp = time.time() if now is None else now
        headers = request_headers(self.secret, delivery.delivery_id, delivery.body)
        request = urllib.request.Request(
            self.webhook_url,
            data=delivery.body,
            headers=headers,
            method="POST",
        )
        attempt_number = delivery.attempts + 1
        retry_after: str | None = None

        try:
            with urllib.request.urlopen(
                request, timeout=self.timeout_seconds
            ) as response:
                status = int(response.status)
                response.read(256)
        except urllib.error.HTTPError as exc:
            status = int(exc.code)
            retry_after = exc.headers.get("Retry-After") if exc.headers else None
            exc.read(256)
        except (
            urllib.error.URLError,
            TimeoutError,
            OSError,
            http.client.HTTPException,
        ) as exc:
            delay = retry_delay_seconds(attempt_number)
            error = f"Network error: {exc}"
            self.queue.schedule_retry(
                delivery.delivery_id,
                delay_seconds=delay,
                error=error,
                now=timestamp,
            )
            LOGGER.warning(
                "OpenBot delivery %s failed at network layer; retrying in %.0fs",
                delivery.delivery_id,
                delay,
            )
            return DeliveryOutcome(delivery.delivery_id, "retry", error=error)

        if 200 <= status < 300:
            self.queue.mark_delivered(delivery.delivery_id, now=timestamp)
            LOGGER.info(
                "Delivered OpenBot event %s (%s)",
                delivery.event_type,
                delivery.delivery_id,
            )
            return DeliveryOutcome(
                delivery.delivery_id, "delivered", http_status=status
            )

        error = self._http_error_message(status)
        if status == 429 or status >= 500:
            delay = retry_delay_seconds(attempt_number, retry_after)
            self.queue.schedule_retry(
                delivery.delivery_id,
                delay_seconds=delay,
                error=f"HTTP {status}: {error}",
                now=timestamp,
            )
            LOGGER.warning(
                "OpenBot returned HTTP %s for %s; retrying in %.0fs",
                status,
                delivery.delivery_id,
                delay,
            )
            return DeliveryOutcome(
                delivery.delivery_id, "retry", http_status=status, error=error
            )

        self.queue.mark_failed(
            delivery.delivery_id,
            error=f"HTTP {status}: {error}",
            now=timestamp,
        )
        LOGGER.error(
            "OpenBot permanently rejected %s: HTTP %s", delivery.delivery_id, status
        )
        return DeliveryOutcome(
            delivery.delivery_id, "failed", http_status=status, error=error
        )

    @staticmethod
    def _http_error_message(status: int) -> str:
        return {
            400: "invalid event body",
            401: "signature, timestamp, or secret rejected; check the secret and Windows clock",
            404: "webhook route not found; check the OpenBot routine URL",
            413: "event body too large",
            415: "content type rejected",
            429: "rate limited",
            503: "OpenBot host is offline or unavailable",
        }.get(status, "request failed")
