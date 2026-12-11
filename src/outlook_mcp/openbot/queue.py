from __future__ import annotations

import sqlite3
import time
from contextlib import contextmanager
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterator


@dataclass(frozen=True, slots=True)
class Delivery:
    delivery_id: str
    dedup_key: str
    event_type: str
    body: bytes
    status: str
    attempts: int
    next_attempt_at: float
    created_at: float
    last_error: str | None


class DeliveryQueue:
    """SQLite-backed delivery, deduplication, and cursor state."""

    def __init__(self, path: Path) -> None:
        self.path = path
        self.path.parent.mkdir(parents=True, exist_ok=True)
        self._initialize()

    def _connect(self) -> sqlite3.Connection:
        connection = sqlite3.connect(self.path, timeout=10)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA busy_timeout = 10000")
        return connection

    @contextmanager
    def _connection(self) -> Iterator[sqlite3.Connection]:
        connection = self._connect()
        try:
            yield connection
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        finally:
            connection.close()

    def _initialize(self) -> None:
        with self._connection() as connection:
            connection.execute("PRAGMA journal_mode = WAL")
            connection.executescript(
                """
                CREATE TABLE IF NOT EXISTS deliveries (
                    delivery_id TEXT PRIMARY KEY,
                    dedup_key TEXT NOT NULL UNIQUE,
                    event_type TEXT NOT NULL,
                    body BLOB NOT NULL,
                    status TEXT NOT NULL DEFAULT 'pending',
                    attempts INTEGER NOT NULL DEFAULT 0,
                    next_attempt_at REAL NOT NULL,
                    last_error TEXT,
                    created_at REAL NOT NULL,
                    updated_at REAL NOT NULL
                );

                CREATE INDEX IF NOT EXISTS idx_deliveries_due
                ON deliveries(status, next_attempt_at);

                CREATE TABLE IF NOT EXISTS state (
                    key TEXT PRIMARY KEY,
                    value TEXT NOT NULL,
                    updated_at REAL NOT NULL
                );
                """
            )

    def enqueue(
        self,
        *,
        delivery_id: str,
        dedup_key: str,
        event_type: str,
        body: bytes,
        now: float | None = None,
    ) -> bool:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            cursor = connection.execute(
                """
                INSERT INTO deliveries (
                    delivery_id, dedup_key, event_type, body, status,
                    attempts, next_attempt_at, created_at, updated_at
                ) VALUES (?, ?, ?, ?, 'pending', 0, ?, ?, ?)
                ON CONFLICT(dedup_key) DO NOTHING
                """,
                (
                    delivery_id,
                    dedup_key,
                    event_type,
                    body,
                    timestamp,
                    timestamp,
                    timestamp,
                ),
            )
            return cursor.rowcount == 1

    def due(self, *, now: float | None = None, limit: int = 25) -> list[Delivery]:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            rows = connection.execute(
                """
                SELECT delivery_id, dedup_key, event_type, body, status,
                       attempts, next_attempt_at, created_at, last_error
                FROM deliveries
                WHERE status = 'pending' AND next_attempt_at <= ?
                ORDER BY created_at, delivery_id
                LIMIT ?
                """,
                (timestamp, limit),
            ).fetchall()
        return [self._delivery_from_row(row) for row in rows]

    def mark_delivered(self, delivery_id: str, *, now: float | None = None) -> None:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            connection.execute(
                """
                UPDATE deliveries
                SET status = 'delivered', attempts = attempts + 1,
                    last_error = NULL, updated_at = ?
                WHERE delivery_id = ?
                """,
                (timestamp, delivery_id),
            )

    def schedule_retry(
        self,
        delivery_id: str,
        *,
        delay_seconds: float,
        error: str,
        now: float | None = None,
    ) -> None:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            connection.execute(
                """
                UPDATE deliveries
                SET status = 'pending', attempts = attempts + 1,
                    next_attempt_at = ?, last_error = ?, updated_at = ?
                WHERE delivery_id = ?
                """,
                (timestamp + delay_seconds, error[:500], timestamp, delivery_id),
            )

    def mark_failed(
        self,
        delivery_id: str,
        *,
        error: str,
        now: float | None = None,
    ) -> None:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            connection.execute(
                """
                UPDATE deliveries
                SET status = 'failed', attempts = attempts + 1,
                    last_error = ?, updated_at = ?
                WHERE delivery_id = ?
                """,
                (error[:500], timestamp, delivery_id),
            )

    def counts(self) -> dict[str, int]:
        with self._connection() as connection:
            rows = connection.execute(
                "SELECT status, COUNT(*) AS count FROM deliveries GROUP BY status"
            ).fetchall()
        counts = {"pending": 0, "delivered": 0, "failed": 0}
        counts.update({str(row["status"]): int(row["count"]) for row in rows})
        return counts

    def get_state(self, key: str) -> str | None:
        with self._connection() as connection:
            row = connection.execute(
                "SELECT value FROM state WHERE key = ?", (key,)
            ).fetchone()
        return None if row is None else str(row["value"])

    def set_state(self, key: str, value: str, *, now: float | None = None) -> None:
        timestamp = time.time() if now is None else now
        with self._connection() as connection:
            connection.execute(
                """
                INSERT INTO state(key, value, updated_at) VALUES (?, ?, ?)
                ON CONFLICT(key) DO UPDATE SET value = excluded.value, updated_at = excluded.updated_at
                """,
                (key, value, timestamp),
            )

    def prune(self, *, older_than_seconds: float = 30 * 24 * 3600) -> int:
        cutoff = time.time() - older_than_seconds
        with self._connection() as connection:
            cursor = connection.execute(
                "DELETE FROM deliveries WHERE status IN ('delivered', 'failed') AND updated_at < ?",
                (cutoff,),
            )
            return cursor.rowcount

    @staticmethod
    def _delivery_from_row(row: sqlite3.Row) -> Delivery:
        return Delivery(
            delivery_id=str(row["delivery_id"]),
            dedup_key=str(row["dedup_key"]),
            event_type=str(row["event_type"]),
            body=bytes(row["body"]),
            status=str(row["status"]),
            attempts=int(row["attempts"]),
            next_attempt_at=float(row["next_attempt_at"]),
            created_at=float(row["created_at"]),
            last_error=None if row["last_error"] is None else str(row["last_error"]),
        )

    def diagnostic_snapshot(self) -> dict[str, Any]:
        return {"path": str(self.path), "counts": self.counts()}
