from __future__ import annotations

import os
import re
from pathlib import Path, PureWindowsPath

from m365_cli.core.errors import InvalidInputError

_WSL_MOUNT = re.compile(r"^/mnt/([a-zA-Z])(?:/(.*))?$")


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
    """A path this process can open: on Windows, WSL paths become Windows paths; elsewhere unchanged."""
    if os.name == "nt":
        return to_windows_path(path)
    return str(Path(path.strip().strip('"')).expanduser())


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
