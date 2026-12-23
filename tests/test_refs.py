from pathlib import Path

import pytest

from m365_cli.core.errors import InvalidInputError, NotFoundError
from m365_cli.core.refs import BackendId, RefStore


def test_refs_are_short_stable_and_roundtrip(tmp_path: Path) -> None:
    store = RefStore(tmp_path / "refs.sqlite3")
    reopened = RefStore(tmp_path / "refs.sqlite3")
    try:
        bid = BackendId("m", "00" * 70, "STORE")
        ref = store.put(bid)
        same_ref_again = store.put(bid)
        assert ref == same_ref_again
        assert ref.startswith("m:") and len(ref) == 9
        assert store.get(ref) == bid
        assert reopened.get(ref) == bid
    finally:
        store.close()
        reopened.close()


def test_ref_kind_is_enforced(tmp_path: Path) -> None:
    store = RefStore(tmp_path / "refs.sqlite3")
    try:
        ref = store.put(BackendId("e", "abc"))
        with pytest.raises(InvalidInputError):
            store.get(ref, kinds="m")
        assert store.get(ref, kinds="em").item_id == "abc"
    finally:
        store.close()


def test_unknown_and_malformed_refs(tmp_path: Path) -> None:
    store = RefStore(tmp_path / "refs.sqlite3")
    try:
        with pytest.raises(NotFoundError):
            store.get("m:AAAAAAA")
        with pytest.raises(InvalidInputError):
            store.get("nonsense")
    finally:
        store.close()


def test_refs_auto_prunes_stale_entries_on_open(tmp_path: Path) -> None:
    path = tmp_path / "refs.sqlite3"
    store = RefStore(path)
    try:
        old_ref = store.put(BackendId("m", "old-id"))
        fresh_ref = store.put(BackendId("m", "fresh-id"))
        with store._db:
            store._db.execute(
                "UPDATE refs SET touched = datetime('now', '-120 days') WHERE ref = ?", (old_ref,)
            )
    finally:
        store.close()

    reopened = RefStore(path)
    try:
        assert reopened.get(fresh_ref).item_id == "fresh-id"
        with pytest.raises(NotFoundError):
            reopened.get(old_ref)
    finally:
        reopened.close()
