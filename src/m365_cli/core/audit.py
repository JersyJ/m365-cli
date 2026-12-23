from __future__ import annotations

import contextlib
import sqlite3
import threading
import time
from dataclasses import dataclass
from pathlib import Path

from m365_cli.core.errors import RateLimitError
from m365_cli.core.paths import open_sqlite

_WINDOW_SECONDS = 60


@dataclass(frozen=True, slots=True)
class AuditEntry:
    """One row of the send log."""

    at: str
    action: str
    summary: str


class AuditLog:
    """Send log with a rate limit.

    Every action that notifies other people (mail, invitation, meeting response, cancellation) calls
    `guard()` before and `record()` after it. The log is a WAL-mode SQLite file, so the limit holds
    across processes (CLI and MCP server).
    """

    def __init__(self, path: Path, *, max_per_minute: int) -> None:
        """Open or create the log at `path`."""
        self._max = max_per_minute
        self._lock = threading.Lock()
        self._db = open_sqlite(path)
        with self._db:
            self._db.execute(
                "CREATE TABLE IF NOT EXISTS sends ("
                "at TEXT NOT NULL DEFAULT (datetime('now', 'localtime')), "
                "epoch REAL, action TEXT NOT NULL, summary TEXT NOT NULL)"
            )
            with contextlib.suppress(sqlite3.OperationalError):
                self._db.execute("ALTER TABLE sends ADD COLUMN epoch REAL")

    def guard(self, action: str) -> None:
        """Refuse when one more send would exceed the per-minute limit.

        Raises:
            RateLimitError: There were already `max_per_minute` sends in the last 60 seconds.
        """
        cutoff = time.time() - _WINDOW_SECONDS
        with self._lock:
            (count,) = self._db.execute(
                "SELECT COUNT(*) FROM sends WHERE "
                "(epoch IS NOT NULL AND epoch > ?) OR "
                "(epoch IS NULL AND at > datetime('now', 'localtime', ?))",
                (cutoff, f"-{_WINDOW_SECONDS} seconds"),
            ).fetchone()
        if count >= self._max:
            raise RateLimitError(
                f"Send limit reached ({self._max} per minute). Wait a minute, then retry '{action}'."
            )

    def record(self, action: str, summary: str) -> None:
        """Log one completed send."""
        with self._lock, self._db:
            self._db.execute(
                "INSERT INTO sends (epoch, action, summary) VALUES (?, ?, ?)",
                (time.time(), action, summary),
            )

    def recent(self, limit: int = 20) -> list[AuditEntry]:
        """Last send actions, newest first."""
        with self._lock:
            rows = self._db.execute(
                "SELECT at, action, summary FROM sends ORDER BY rowid DESC LIMIT ?", (limit,)
            ).fetchall()
        return [AuditEntry(*row) for row in rows]

    def close(self) -> None:
        """Close the SQLite connection."""
        with self._lock:
            self._db.close()
