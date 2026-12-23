from __future__ import annotations

import os
import re
import sqlite3
from pathlib import Path, PureWindowsPath
from typing import Literal

from m365_cli.core.errors import InvalidInputError

_WSL_MOUNT = re.compile(r"^/mnt/([a-zA-Z])(?:/(.*))?$")
_WINDOWS_DRIVE = re.compile(r"^([a-zA-Z]):[\\/](.*)$")


def to_windows_path(path: str) -> str:
    r"""Translate a WSL path so WSL callers can pass /mnt/c/... paths to the Windows-side tool.

    '/mnt/c/Users/x/a.pdf' -> 'C:\Users\x\a.pdf'; Windows paths pass through unchanged.

    Raises:
        InvalidInputError: For Linux-only paths that Windows cannot open.
    """
    p = path.strip().strip('"')
    if m := _WSL_MOUNT.match(p):
        drive, rest = m.group(1).upper(), (m.group(2) or "")
        return str(PureWindowsPath(f"{drive}:/", *rest.split("/")))
    if p.startswith("/"):
        raise InvalidInputError(f"Linux-only path {p!r}: use a path under /mnt/c/... or a Windows path.")
    return str(PureWindowsPath(p))


def local_path(path: str) -> str:
    r"""A path this process can open, made absolute.

    On Windows, WSL paths become Windows paths; under WSL, Windows paths (C:\...) become /mnt/c/....

    Raises:
        InvalidInputError: A Windows path where no /mnt/<drive> exists (not WSL).
    """
    if os.name == "nt":
        return to_windows_path(path)
    p = path.strip().strip('"')
    if m := _WINDOWS_DRIVE.match(p):
        mount = Path(f"/mnt/{m.group(1).lower()}")
        if not mount.is_dir():
            raise InvalidInputError(f"Windows path {p!r} cannot be used here; give a path on this machine.")
        p = str(mount / m.group(2).replace("\\", "/"))
    return os.path.normpath(Path.cwd() / Path(p).expanduser())


def safe_file_name(name: str) -> str:
    """A file name without path parts or characters Windows refuses (names come from other people)."""
    name = re.sub(r'[\\/:*?"<>|\x00-\x1f]', "_", name).strip().strip(".")
    return name or "file"


def save_new(directory: Path, name: str, data: bytes) -> Path:
    """Write `data` to a new file in `directory`, never over an existing one ('a.pdf', 'a (1).pdf', ...)."""
    directory.mkdir(parents=True, exist_ok=True)
    base = Path(safe_file_name(name))
    path = directory / base
    n = 1
    while True:
        try:
            with path.open("xb") as handle:
                handle.write(data)
            return path
        except FileExistsError:
            path = directory / f"{base.stem} ({n}){base.suffix}"
            n += 1


def open_sqlite(
    path: Path, *, isolation_level: Literal["DEFERRED", "EXCLUSIVE", "IMMEDIATE"] | None = "DEFERRED"
) -> sqlite3.Connection:
    """Open a WAL-mode SQLite database at `path`, creating parent directories as needed."""
    path.parent.mkdir(parents=True, exist_ok=True)
    db = sqlite3.connect(path, timeout=5, check_same_thread=False, isolation_level=isolation_level)
    db.execute("PRAGMA journal_mode=WAL")
    db.execute("PRAGMA synchronous=NORMAL")
    return db
