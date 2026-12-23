from __future__ import annotations

import threading
from collections.abc import Callable
from pathlib import Path
from typing import TYPE_CHECKING, Any

from m365_cli.core.audit import AuditLog
from m365_cli.core.config import Settings
from m365_cli.core.errors import InvalidInputError
from m365_cli.core.refs import RefStore
from m365_cli.core.timeutil import use_clock

if TYPE_CHECKING:
    from m365_cli.backends.browser import Browser, BrowserConfig
    from m365_cli.backends.fake import FakeStore
    from m365_cli.backends.outlook_web import OutlookWebSession
    from m365_cli.backends.teams import TeamsSession
    from m365_cli.features.teams.store import TeamsStore


class AppContext:
    """Application context shared by all features: settings, ref store, send log, lazy backends.

    Backends and local stores are created lazily and thread-safely on first use.
    """

    def __init__(self, settings: Settings | None = None) -> None:
        """Use `settings` or load them.

        With the fake backend, the clock is frozen at the clock of the fake data.
        """
        self.settings = settings or Settings.load()
        self._lock = threading.RLock()
        if self.is_fake:
            use_clock(self.fake.state.clock)

    def _lazy[T](self, attr: str, factory: Callable[[], T]) -> T:
        if attr in self.__dict__:
            return self.__dict__[attr]
        with self._lock:
            if attr not in self.__dict__:
                self.__dict__[attr] = factory()
            return self.__dict__[attr]

    @property
    def is_fake(self) -> bool:
        """True when the fake backend is active."""
        return self.settings.backend == "fake"

    @property
    def refs(self) -> RefStore:
        """Short-ref store."""
        return self._lazy("refs", lambda: RefStore(self.settings.data_dir / "refs.sqlite3"))

    @property
    def audit(self) -> AuditLog:
        """Send log with the per-minute send limit."""
        return self._lazy(
            "audit",
            lambda: AuditLog(
                self.settings.data_dir / "audit.sqlite3", max_per_minute=self.settings.max_sends_per_minute
            ),
        )

    def _browser(self) -> BrowserConfig:
        from m365_cli.backends.browser import BrowserConfig, wsl
        from m365_cli.backends.browser.session import browser_candidates

        s = self.settings
        named = s.browser in ("chrome", "edge")
        executable = Path(s.browser) if s.browser and not named else None
        browser = s.browser if named else None
        profile = "edge-teams" if s.browser == "edge" else "chrome-teams"
        profile_dir = s.browser_profile_dir
        if profile_dir is None:
            resolved = executable or next((p for p in browser_candidates(browser) if p.exists()), None)
            if wsl.is_wsl() and wsl.is_windows_browser(resolved) and (win := wsl.windows_local_appdata()):
                profile_dir = win / "m365-cli" / profile
            else:
                profile_dir = s.data_dir / profile
        return BrowserConfig(
            port=s.browser_port,
            profile_dir=profile_dir,
            executable=executable,
            browser=browser,
            window=s.browser_window,
        )

    @property
    def browser(self) -> Browser:
        """Shared dedicated browser process used by both Outlook and Teams tabs."""

        def make() -> Browser:
            from m365_cli.backends.browser import Browser

            return Browser(self._browser())

        return self._lazy("browser", make)

    @property
    def teams(self) -> TeamsSession:
        """Teams session in the dedicated browser (or fake transport), started on first use."""

        def make() -> TeamsSession:
            if self.is_fake:
                from m365_cli.backends.fake.transport import FakeTeamsSession

                return FakeTeamsSession(self.fake)
            from m365_cli.backends.teams import TeamsSession

            return TeamsSession(self.browser)

        return self._lazy("teams", make)

    @property
    def teams_store(self) -> TeamsStore:
        """SQLite store for local Teams drafts and cached profile/chat names."""

        def make() -> TeamsStore:
            path = self.settings.data_dir / "teams.sqlite3"
            if self.is_fake:
                from m365_cli.backends.fake.transport import FakeTeamsStore

                return FakeTeamsStore(path, self.fake)
            from m365_cli.features.teams.store import TeamsStore

            return TeamsStore(path)

        return self._lazy("teams_store", make)

    @property
    def outlook_web(self) -> OutlookWebSession:
        """Outlook on the web session (or fake transport), started on first use."""

        def make() -> OutlookWebSession:
            if self.is_fake:
                from m365_cli.backends.fake.transport import FakeOutlookWebSession

                return FakeOutlookWebSession(self.fake)
            from m365_cli.backends.outlook_web import OutlookWebSession

            return OutlookWebSession(self.browser, meta=self.refs)

        return self._lazy("outlook_web", make)

    @property
    def fake(self) -> FakeStore:
        """Fake backend store.

        Raises:
            InvalidInputError: The fake backend is not active.
        """
        if not self.is_fake:
            raise InvalidInputError("The fake backend is not active (set backend = 'fake').")

        def make() -> FakeStore:
            from m365_cli.backends.fake import FakeStore

            return FakeStore(self.settings.fake_state or self.settings.data_dir / "fake-state.json")

        return self._lazy("fake", make)

    def close(self) -> None:
        """Stop running backends, close local stores, and restore the real clock."""
        with self._lock:
            to_close: list[Any] = [
                self.__dict__[attr]
                for attr in ("teams", "outlook_web", "refs", "audit", "teams_store")
                if attr in self.__dict__
            ]
        for resource in to_close:
            resource.close()
        if self.is_fake:
            use_clock(None)
