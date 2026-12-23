from __future__ import annotations

import base64
import hashlib
import json
import threading
import time
from collections.abc import Iterable
from dataclasses import dataclass
from pathlib import Path
from typing import Any

from m365_cli.core.errors import InvalidInputError, NotFoundError
from m365_cli.core.paths import open_sqlite

_HASH_CHARS = 7
_PRUNE_DAYS = 90


@dataclass(frozen=True, slots=True)
class BackendId:
    """Identifies an item in a backend.

    Attributes:
        kind: "m" mail item, "e" calendar item, "c" chat, "p" message, "d" draft, "i" image, "o" cursor.
        item_id: Backend item identifier.
        container_id: Optional mailbox or conversation identifier.
    """

    kind: str
    item_id: str
    container_id: str = ""


class RefStore:
    """Short, stable references for long backend IDs.

    Backend IDs are long opaque strings; repeating them costs tokens and invites copy errors. We map
    each one to a short ref such as `m:7KQ2PXA` (kind prefix + 7 base32 chars of a SHA-1). Refs are
    deterministic and persisted in a WAL-mode SQLite file so they survive restarts.
    """

    def __init__(self, path: Path) -> None:
        """Open or create the store at `path` and prune refs untouched for 90+ days."""
        self._lock = threading.Lock()
        self._db = open_sqlite(path)
        with self._db:
            self._db.execute(
                "CREATE TABLE IF NOT EXISTS refs (ref TEXT PRIMARY KEY, kind TEXT NOT NULL, "
                "item_id TEXT NOT NULL, container_id TEXT NOT NULL, "
                "touched TEXT NOT NULL DEFAULT CURRENT_TIMESTAMP)"
            )
            self._db.execute(
                "CREATE TABLE IF NOT EXISTS meta (key TEXT PRIMARY KEY, value TEXT NOT NULL, "
                "expires REAL NOT NULL)"
            )
            self._db.execute("DELETE FROM refs WHERE touched < datetime('now', ?)", (f"-{_PRUNE_DAYS} days",))
            self._db.execute("DELETE FROM meta WHERE expires < ?", (time.time(),))

    @staticmethod
    def make_ref(kind: str, item_id: str) -> str:
        """Deterministic ref for an item ID."""
        digest = hashlib.sha1(item_id.encode(), usedforsecurity=False).digest()
        return f"{kind}:{base64.b32encode(digest).decode()[:_HASH_CHARS]}"

    def put(self, backend_id: BackendId) -> str:
        """Store the mapping and return the ref."""
        return self.put_many([backend_id])[0]

    def put_many(self, backend_ids: Iterable[BackendId]) -> list[str]:
        """Store several mappings in one transaction and return their refs in order."""
        rows = [(self.make_ref(b.kind, b.item_id), b.kind, b.item_id, b.container_id) for b in backend_ids]
        if not rows:
            return []
        with self._lock, self._db:
            self._db.executemany(
                "INSERT INTO refs (ref, kind, item_id, container_id) VALUES (?, ?, ?, ?) "
                "ON CONFLICT(ref) DO UPDATE SET item_id = excluded.item_id, "
                "container_id = excluded.container_id, touched = CURRENT_TIMESTAMP",
                rows,
            )
        return [r[0] for r in rows]

    def get(self, ref: str, *, kinds: str | None = None) -> BackendId:
        """Look up a ref; `kinds` restricts the allowed prefixes (e.g. "em").

        Raises:
            InvalidInputError: Malformed ref or wrong kind.
            NotFoundError: Unknown ref.
        """
        ref = ref.strip()
        if ":" not in ref:
            raise InvalidInputError(f"Not a ref: {ref!r} (expected e.g. 'm:7KQ2PXA').")
        kind = ref.split(":", 1)[0]
        if kinds is not None and kind not in kinds:
            raise InvalidInputError(f"Ref {ref} has kind '{kind}', expected one of: {', '.join(kinds)}.")
        with self._lock:
            row = self._db.execute(
                "SELECT kind, item_id, container_id FROM refs WHERE ref = ?", (ref,)
            ).fetchone()
        if row is None:
            raise NotFoundError(f"Unknown ref {ref}; list items again to get current refs.")
        return BackendId(*row)

    def get_meta(self, key: str) -> Any:
        """Return a non-expired JSON metadata value stored under `key`, or None."""
        with self._lock:
            row = self._db.execute(
                "SELECT value FROM meta WHERE key = ? AND expires > ?", (key, time.time())
            ).fetchone()
        return json.loads(row[0]) if row is not None else None

    def set_meta(self, key: str, value: Any, *, ttl: float) -> None:
        """Persist a JSON metadata value under `key` for `ttl` seconds."""
        with self._lock, self._db:
            self._db.execute(
                "INSERT OR REPLACE INTO meta (key, value, expires) VALUES (?, ?, ?)",
                (key, json.dumps(value), time.time() + ttl),
            )

    def clear_meta(self, prefix: str) -> None:
        """Delete all persisted metadata entries whose key starts with `prefix`."""
        with self._lock, self._db:
            self._db.execute("DELETE FROM meta WHERE key LIKE ?", (f"{prefix}%",))

    def close(self) -> None:
        """Close the SQLite connection."""
        with self._lock:
            self._db.close()
