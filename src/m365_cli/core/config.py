from __future__ import annotations

import os
import tomllib
from pathlib import Path
from typing import Any, Literal

from pydantic import BaseModel, ConfigDict, Field, ValidationError, field_validator, model_validator

from m365_cli.core.errors import InvalidInputError

APP_NAME = "m365-cli"

Backend = Literal["web", "fake"]
Window = Literal["offscreen", "minimized", "normal"]

_LEGACY_KEYS = {
    "teams_browser": "browser",
    "teams_port": "browser_port",
    "teams_profile_dir": "browser_profile_dir",
    "teams_window": "browser_window",
}


def _app_dir(env_var: str, fallback: str) -> Path:
    base = os.environ.get(env_var)
    return Path(base) / APP_NAME if base else Path.home() / fallback / APP_NAME


def config_dir() -> Path:
    """Directory of config.toml: %APPDATA%/m365-cli on Windows, else $XDG_CONFIG_HOME (~/.config)/m365-cli."""
    if os.name == "nt":
        return _app_dir("APPDATA", "AppData/Roaming")
    return _app_dir("XDG_CONFIG_HOME", ".config")


def data_dir() -> Path:
    """Directory for refs, the send log, the browser profile and the fake state.

    %LOCALAPPDATA%/m365-cli on Windows, else $XDG_DATA_HOME (~/.local/share)/m365-cli.
    """
    if os.name == "nt":
        return _app_dir("LOCALAPPDATA", "AppData/Local")
    return _app_dir("XDG_DATA_HOME", ".local/share")


class Settings(BaseModel):
    """User settings (all keys optional).

    Sources, later ones win: the defaults below, `config.toml` in `config_dir()`, then the
    environment variables M365_AGENT_BACKEND, M365_AGENT_FAKE_STATE and M365_AGENT_DATA_DIR.

    Legacy keys `teams_browser`, `teams_port`, `teams_profile_dir`, `teams_window` and
    `backend = "outlook"` remain accepted for backward compatibility with older config files.

    Example config.toml:

        disabled_features = ["people"]
        list_limit = 20
        body_max_chars = 4000
        signoff = "Sent with my assistant"
        signature_new = "auto"
        signature_reply = "auto"
        work_hours = [8, 17]
        max_sends_per_minute = 5
        teams_protected = ["All Company*", "*Announcements*"]
        browser = "chrome"
        browser_port = 9222
        browser_window = "minimized"
    """

    model_config = ConfigDict(extra="forbid", frozen=True)

    backend: Backend = "web"
    fake_state: Path | None = None
    disabled_features: list[str] = Field(default_factory=list)
    list_limit: int = Field(default=15, ge=1, le=200)
    body_max_chars: int = Field(default=6000, ge=200)
    signoff: str = ""
    signature_new: str = "auto"
    signature_reply: str = "auto"
    mail_style: str = ""
    read_protected: bool = False
    work_hours: tuple[int, int] = (8, 17)
    max_sends_per_minute: int = Field(default=5, ge=1, le=60)
    data_dir: Path = Field(default_factory=data_dir)
    browser: str | None = None
    browser_port: int = Field(default=9222, ge=1024, le=65535)
    browser_profile_dir: Path | None = None
    browser_window: Window = "minimized"
    teams_protected: list[str] = Field(default_factory=list)

    @model_validator(mode="before")
    @classmethod
    def _compat(cls, data: Any) -> Any:
        """Accept legacy `teams_*` browser keys and `backend = 'outlook'` from older config files."""
        if not isinstance(data, dict):
            return data
        values = dict(data)
        for old, new in _LEGACY_KEYS.items():
            if old in values:
                old_value = values.pop(old)
                values.setdefault(new, old_value)
        if values.get("backend") == "outlook":
            values["backend"] = "web"
        return values

    @field_validator("work_hours")
    @classmethod
    def _valid_work_hours(cls, value: tuple[int, int]) -> tuple[int, int]:
        start, end = value
        if not (0 <= start < end <= 24):
            raise ValueError("work_hours must satisfy 0 <= start < end <= 24")
        return value

    @classmethod
    def load(cls, path: Path | None = None, **overrides: Any) -> Settings:
        """Load config.toml and the environment, then apply `overrides` (None values are ignored).

        A `fake_state` without an explicit backend switches to the fake backend.

        Raises:
            InvalidInputError: The file or a value is invalid.
        """
        path = path or config_dir() / "config.toml"
        values: dict[str, Any] = {}
        try:
            if path.exists():
                values = tomllib.loads(path.read_text(encoding="utf-8"))
            values |= _environment()
            values |= {k: v for k, v in overrides.items() if v is not None}
            if values.get("fake_state") and "backend" not in overrides:
                values.setdefault("backend", "fake")
            settings = cls.model_validate(values)
        except (tomllib.TOMLDecodeError, ValidationError) as exc:
            raise InvalidInputError(f"Invalid config {path}: {exc}") from exc
        return settings


def _environment() -> dict[str, Any]:
    names = {
        "M365_AGENT_BACKEND": "backend",
        "M365_AGENT_FAKE_STATE": "fake_state",
        "M365_AGENT_DATA_DIR": "data_dir",
    }
    return {key: os.environ[var] for var, key in names.items() if os.environ.get(var)}
