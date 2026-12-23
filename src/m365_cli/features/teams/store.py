from __future__ import annotations

import threading
from datetime import timedelta
from pathlib import Path

from m365_cli.core.errors import NotFoundError
from m365_cli.core.paths import open_sqlite
from m365_cli.core.timeutil import now
from m365_cli.features.teams.models import Member, TeamsDraft

_KEEP = timedelta(days=7)
_MISSING_DRAFT = "Unknown Teams draft (already sent, or older than 7 days). Draft it again."


class TeamsStore:
    """SQLite store for local Teams drafts (atomic cross-process take) and cached user/chat names."""

    def __init__(self, path: Path) -> None:
        """Open or create the Teams store at `path`."""
        self._lock = threading.Lock()
        self._db = open_sqlite(path, isolation_level=None)
        self._db.execute(
            "CREATE TABLE IF NOT EXISTS drafts "
            "(id TEXT PRIMARY KEY, created TEXT NOT NULL, data TEXT NOT NULL)"
        )
        self._db.execute(
            "CREATE TABLE IF NOT EXISTS profiles "
            "(mri TEXT PRIMARY KEY, name TEXT NOT NULL, email TEXT NOT NULL)"
        )

    def put_draft(self, draft: TeamsDraft) -> None:
        """Save or replace a local draft and prune expired ones."""
        cutoff = (now() - _KEEP).isoformat()
        with self._lock:
            self._db.execute("BEGIN IMMEDIATE")
            try:
                self._db.execute("DELETE FROM drafts WHERE created < ?", (cutoff,))
                self._db.execute(
                    "INSERT OR REPLACE INTO drafts (id, created, data) VALUES (?, ?, ?)",
                    (draft.id, draft.created.isoformat(), draft.model_dump_json()),
                )
                self._db.execute("COMMIT")
            except BaseException:
                self._db.execute("ROLLBACK")
                raise

    def get_draft(self, draft_id: str) -> TeamsDraft:
        """Return a draft without removing it.

        Raises:
            NotFoundError: Unknown, already sent, or older than 7 days.
        """
        cutoff = (now() - _KEEP).isoformat()
        with self._lock:
            row = self._db.execute(
                "SELECT data FROM drafts WHERE id = ? AND created >= ?", (draft_id, cutoff)
            ).fetchone()
        if row is None:
            raise NotFoundError(_MISSING_DRAFT)
        return TeamsDraft.model_validate_json(row[0])

    def take_draft(self, draft_id: str) -> TeamsDraft:
        """Atomically remove and return a draft so two processes cannot both send it.

        Raises:
            NotFoundError: Unknown, already sent, or older than 7 days.
        """
        cutoff = (now() - _KEEP).isoformat()
        with self._lock:
            self._db.execute("BEGIN IMMEDIATE")
            try:
                row = self._db.execute(
                    "SELECT data FROM drafts WHERE id = ? AND created >= ?", (draft_id, cutoff)
                ).fetchone()
                if row is not None:
                    self._db.execute("DELETE FROM drafts WHERE id = ?", (draft_id,))
                self._db.execute("COMMIT")
            except BaseException:
                self._db.execute("ROLLBACK")
                raise
        if row is None:
            raise NotFoundError(_MISSING_DRAFT)
        return TeamsDraft.model_validate_json(row[0])

    def get_profile(self, mri: str) -> Member | None:
        """Cached person or chat label by MRI, or None."""
        with self._lock:
            row = self._db.execute("SELECT name, email FROM profiles WHERE mri = ?", (mri,)).fetchone()
        return Member(name=row[0], mri=mri, email=row[1]) if row else None

    def put_profiles(self, members: list[Member]) -> None:
        """Upsert cached people or chat labels in one transaction."""
        if not members:
            return
        with self._lock:
            self._db.execute("BEGIN IMMEDIATE")
            try:
                self._db.executemany(
                    "INSERT OR REPLACE INTO profiles (mri, name, email) VALUES (?, ?, ?)",
                    [(m.mri, m.name, m.email) for m in members],
                )
                self._db.execute("COMMIT")
            except BaseException:
                self._db.execute("ROLLBACK")
                raise

    def close(self) -> None:
        """Close the SQLite connection."""
        with self._lock:
            self._db.close()
