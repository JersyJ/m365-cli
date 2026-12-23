from __future__ import annotations

import threading
import time
from collections.abc import Callable
from typing import Any, ClassVar, Literal

from m365_cli.backends.browser.cdp import CdpConnection
from m365_cli.backends.browser.session import PageSession
from m365_cli.core.errors import BackendUnavailableError, M365Error

TEAMS_URL = "https://teams.cloud.microsoft/"
TEAMS_HOSTS = ("teams.cloud.microsoft", "teams.microsoft.com", "teams.chat.microsoft.com")
_NO_TOKEN_WAIT = 15
_FORGET_SKYPE_TOKENS = """(() => {
  const keys = Object.keys(localStorage).filter((k) => k.endsWith('.Discover.SKYPE-TOKEN'));
  keys.forEach((k) => localStorage.removeItem(k));
  return keys.length;
})()"""

Auth = Literal["skype"] | str


class TeamsAuthError(BackendUnavailableError):
    """Teams refused the session (expired or missing sign-in)."""


class TeamsRateLimitError(M365Error):
    """Teams kept answering 429 (too many requests)."""


class TeamsApiError(M365Error):
    """Teams answered with an unexpected HTTP status."""

    def __init__(self, message: str, status: int) -> None:
        """Store the HTTP status next to the message."""
        super().__init__(message)
        self.status = status


class TeamsSession(PageSession):
    """Calls the Teams web APIs from inside the signed-in Teams tab of the dedicated browser."""

    app: ClassVar[str] = "Teams"
    url: ClassVar[str] = TEAMS_URL
    hosts: ClassVar[tuple[str, ...]] = TEAMS_HOSTS
    auth_error: ClassVar[type[BackendUnavailableError]] = TeamsAuthError
    _CONV_TTL: ClassVar[float] = 30.0

    def __init__(self, *args: Any, **kwargs: Any) -> None:
        """Remember the browser settings; nothing starts before the first call."""
        super().__init__(*args, **kwargs)
        self._cleared = False
        self._cache_lock = threading.Lock()
        self._me_cache: dict[str, Any] | None = None
        self._chat_service_cache = ""
        self._onedrive_cache = ""
        self._convs_cache: tuple[float, int, list[dict[str, Any]]] | None = None

    def _refresh_meta(self) -> None:
        info = self.status() or {}
        with self._cache_lock:
            me = info.get("me")
            if isinstance(me, dict) and me.get("oid"):
                self._me_cache = dict(me)
            if cs := str(info.get("chatService") or ""):
                self._chat_service_cache = cs
            if od := str(info.get("oneDrive") or ""):
                self._onedrive_cache = od

    def me(self) -> dict[str, Any]:
        """Signed-in account metadata (`oid`, `name`, `upn`) from the page script, cached on the session."""
        with self._cache_lock:
            if self._me_cache is not None:
                return self._me_cache
        self._refresh_meta()
        with self._cache_lock:
            if self._me_cache is None:
                raise BackendUnavailableError(
                    "Teams has not loaded your account yet. Retry in a few seconds."
                )
            return self._me_cache

    def chat_service(self) -> str:
        """Teams chat service base URL from the page script, cached on the session."""
        with self._cache_lock:
            if self._chat_service_cache:
                return self._chat_service_cache
        self._refresh_meta()
        with self._cache_lock:
            return self._chat_service_cache

    def one_drive(self) -> str:
        """The user's OneDrive host URL from Teams sign-in state, cached on the session."""
        with self._cache_lock:
            if self._onedrive_cache:
                return self._onedrive_cache
        self._refresh_meta()
        with self._cache_lock:
            if not self._onedrive_cache:
                raise TeamsAuthError(
                    "Teams has no OneDrive sign-in in this browser yet. Open Files in the Teams window "
                    "once, then retry."
                )
            return self._onedrive_cache

    def cached_conversations(self, min_size: int = 0) -> list[dict[str, Any]] | None:
        """Cached conversation list if fresh and fetched with at least `min_size`, else None."""
        if self._CONV_TTL <= 0:
            return None
        with self._cache_lock:
            cached = self._convs_cache
            if cached is not None and cached[1] >= min_size and time.monotonic() - cached[0] < self._CONV_TTL:
                return list(cached[2])
        return None

    def remember_conversations(self, items: list[dict[str, Any]], *, page_size: int) -> None:
        """Store a conversation list in the short-TTL cache without downgrading a fresher larger fetch."""
        if self._CONV_TTL <= 0:
            return
        now_t = time.monotonic()
        with self._cache_lock:
            cached = self._convs_cache
            if cached is not None and cached[1] > page_size and now_t - cached[0] < self._CONV_TTL:
                return
            self._convs_cache = (now_t, page_size, list(items))

    def conversations(
        self, loader: Callable[[], list[dict[str, Any]]], *, page_size: int = 500
    ) -> list[dict[str, Any]]:
        """Return the listed conversations, reusing a short-TTL cache on live sessions."""
        if (cached := self.cached_conversations(min_size=page_size)) is not None:
            return cached
        items = loader()
        self.remember_conversations(items, page_size=page_size)
        return items

    def invalidate_conversations(self) -> None:
        """Drop the cached conversation list after a write or read-state change."""
        with self._cache_lock:
            self._convs_cache = None

    def _is_ready(self, state: dict[str, Any]) -> bool:
        return bool(state.get("skype")) and bool(state.get("me"))

    def _api_error(self, message: str, status: int) -> M365Error:
        return TeamsApiError(message, status)

    def _rate_limit_error(self) -> M365Error:
        return TeamsRateLimitError("Teams is rate-limiting requests (429). Wait a minute, then retry.")

    def _missing_token_error(self, error: str, *, binary: bool) -> M365Error:
        where = "a file" if binary else "that part of Teams"
        return TeamsAuthError(
            f"Teams has no token for {error.split(' ', 1)[-1]}. Open {where} in the Teams window once, "
            "then retry."
        )

    def _install_hook(self, cdp: CdpConnection, **kwargs: Any) -> None:
        self._cleared = False
        super()._install_hook(cdp, **kwargs)

    def _recover(self, cdp: CdpConnection, href: str, waited: float) -> None:
        """Teams reused its cached (encrypted) skype token and never called authz: drop that cache once.

        Only the `*.Discover.SKYPE-TOKEN` entries are removed, so the reload makes Teams call authz
        again. Clearing the whole origin would also remove MSAL's cache and sign the user out.
        """
        if self._cleared or waited < _NO_TOKEN_WAIT:
            return
        state = self._state(cdp)
        if state is None or not state.get("me") or state.get("skype"):
            return
        self._cleared = True
        cdp.evaluate(_FORGET_SKYPE_TOKENS)
        cdp.call("Page.navigate", {"url": TEAMS_URL})

    def request(
        self,
        service: str,
        path: str,
        *,
        method: str = "GET",
        body: Any = None,
        auth: tuple[Auth, ...] = ("skype",),
        headers: dict[str, str] | None = None,
        raw: bytes | None = None,
    ) -> Any:
        """Call one Teams service and return the parsed JSON body (None for an empty body)."""
        return self._send(
            service=service, path=path, method=method, body=body, auth=auth, headers=headers, raw=raw
        )

    def login(self, *, wait: float = 180, on_prompt: Callable[[], None] | None = None) -> dict[str, Any]:
        """Sign in interactively and clear cached account/conversation state."""
        with self._cache_lock:
            self._me_cache = None
            self._chat_service_cache = ""
            self._onedrive_cache = ""
            self._convs_cache = None
        return super().login(wait=wait, on_prompt=on_prompt)

    def request_many(
        self,
        service: str,
        paths: list[str],
        *,
        auth: tuple[Auth, ...] = ("skype",),
        return_errors: bool = False,
    ) -> list[Any]:
        """Run several Teams GET requests concurrently inside the tab."""
        return self._send_many(
            [{"service": service, "path": p, "auth": auth} for p in paths], return_errors=return_errors
        )

    def upload(self, upload_url: str, data: bytes) -> Any:
        """Send bytes to an upload session in chunks and return the last answer (the new item)."""
        return self._upload_chunks(upload_url, data)

    def download(
        self, service: str, path: str, *, auth: tuple[Auth, ...], headers: dict[str, str] | None = None
    ) -> bytes:
        """Download a binary file from a service (e.g. SharePoint or AMS); returns the raw bytes."""
        return self._send(service=service, path=path, auth=auth, headers=headers, binary=True)
