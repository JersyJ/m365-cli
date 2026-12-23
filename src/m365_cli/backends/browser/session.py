from __future__ import annotations

import base64
import contextlib
import json
import math
import os
import shutil
import subprocess
import sys
import threading
import time
import urllib.parse
import urllib.request
from collections.abc import Callable
from dataclasses import dataclass
from importlib import resources
from pathlib import Path
from typing import Any, ClassVar

from m365_cli.backends.browser import wsl
from m365_cli.backends.browser.cdp import CdpConnection, ConnectionLostError
from m365_cli.core.errors import BackendUnavailableError, M365Error, NotFoundError
from m365_cli.core.paths import to_windows_path

_SSO_EXT_ID = "ppnbnpeolgkicgegkbkbjmhlideopiji"
SSO_STORE_URL = f"https://chromewebstore.google.com/detail/microsoft-single-sign-on/{_SSO_EXT_ID}"
LOGIN_HOSTS = ("login.microsoftonline.com", "login.microsoft.com", "login.live.com")
_PICK_SINGLE_ACCOUNT = """(() => {
  const tiles = [...document.querySelectorAll('#tilesHolder [role="button"][data-test-id*="@"]')];
  if (tiles.length !== 1) return false;
  tiles[0].click();
  return true;
})()"""
HOOK_VERSION = 17
_START_WAIT = 25
_READY_WAIT = 60
_LOGIN_GRACE = 5
_MAX_RETRIES = 3
_BATCH_SIZE = 24
_UPLOAD_CHUNK = 10 * 320 * 1024
_FETCH_TIMEOUT_MS = 25_000
_BINARY_TIMEOUT_MS = 55_000
_LINUX_BROWSERS = {
    "chrome": ("google-chrome", "google-chrome-stable", "chromium", "chromium-browser"),
    "edge": ("microsoft-edge", "microsoft-edge-stable"),
}
_MAC_BROWSERS = {
    "chrome": ("/Applications/Google Chrome.app/Contents/MacOS/Google Chrome",),
    "edge": ("/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge",),
}
_WINDOWS_BROWSERS = {
    "chrome": r"Google\Chrome\Application\chrome.exe",
    "edge": r"Microsoft\Edge\Application\msedge.exe",
}
_ANTI_THROTTLE_FLAGS = (
    "--disable-background-timer-throttling",
    "--disable-backgrounding-occluded-windows",
    "--disable-renderer-backgrounding",
    "--disable-features=CalculateNativeWinOcclusion,IntensiveWakeUpThrottling,msEdgeSleepingTabs,msEdgeEfficiencyMode",
)
_LOCAL_HTTP = urllib.request.build_opener(urllib.request.ProxyHandler({}))


@dataclass(frozen=True, slots=True)
class BrowserConfig:
    """How to find or start the dedicated browser that runs Teams and Outlook on the web.

    Attributes:
        port: DevTools port on 127.0.0.1.
        profile_dir: Browser profile used only by this tool.
        executable: Browser executable; None = find `browser`.
        browser: "chrome" or "edge" to find; None = Chrome, then Edge.
        window: Where the window starts: "offscreen", "minimized" or "normal".
    """

    port: int
    profile_dir: Path
    executable: Path | None = None
    browser: str | None = None
    window: str = "minimized"
    wsl_bridge: bool | None = None


def browser_candidates(browser: str | None = None) -> list[Path]:
    """Executables of `browser` ("chrome" or "edge"; None = both, Chrome first) to try.

    Windows install folders, macOS Applications, WSL Windows browsers then Linux PATH, or Linux PATH.
    """
    kinds = [browser] if browser else ["chrome", "edge"]
    if os.name == "nt":
        roots = [os.environ.get(v, "") for v in ("PROGRAMFILES", "PROGRAMFILES(X86)", "LOCALAPPDATA")]
        return [Path(root) / _WINDOWS_BROWSERS[kind] for kind in kinds for root in roots if root]
    if sys.platform == "darwin":
        return [Path(path) for kind in kinds for path in _MAC_BROWSERS[kind]]
    names = [name for kind in kinds for name in _LINUX_BROWSERS[kind]]
    linux = [Path(found) for name in names if (found := shutil.which(name))]
    return [*wsl.windows_browser_candidates(browser), *linux] if wsl.is_wsl() else linux


def _hook_source() -> str:
    return resources.files("m365_cli.backends.browser").joinpath("hook.js").read_text(encoding="utf-8")


def host_of(url: str) -> str:
    """Host name of a URL ('' when it has none)."""
    try:
        return urllib.parse.urlsplit(url).hostname or ""
    except ValueError:
        return ""


class Browser:
    """Dedicated browser process shared by the web app tabs (Outlook and Teams).

    Owns executable discovery, WSL interop, launching the profile, DevTools tab discovery,
    window visibility, and Chrome's Microsoft Single Sign On extension prompt.
    """

    def __init__(self, config: BrowserConfig) -> None:
        """Remember the browser settings; the browser starts only when a tab connects."""
        self.config = config
        self._lock = threading.Lock()
        self._claimed_tabs: dict[str, str] = {}

    def resolved_executable(self) -> Path | None:
        """First matching browser executable on disk, or None."""
        if self.config.executable is not None:
            return self.config.executable
        return next((p for p in browser_candidates(self.config.browser) if p.exists()), None)

    def use_wsl_bridge(self) -> bool:
        """True when WSL NAT mode needs the PowerShell TCP bridge to reach Windows Chrome/Edge."""
        if self.config.wsl_bridge is not None:
            return self.config.wsl_bridge
        return wsl.needs_bridge(self.resolved_executable())

    def needs_sso_extension(self) -> bool:
        """True when Chrome is used and the Microsoft Single Sign On extension is not installed yet."""
        if self.config.browser == "edge":
            return False
        exe = self.resolved_executable()
        if exe is not None and "edge" in exe.name.lower():
            return False
        return not (self.config.profile_dir / "Default" / "Extensions" / _SSO_EXT_ID).is_dir()

    def open_sso_install(self) -> None:
        """Open the Web Store page of the Microsoft Single Sign On extension in a visible window.

        Chrome does not allow a silent extension install (only an admin policy can force one),
        so the user adds it with one click on this page.
        """
        with self._lock:
            tabs = self.tabs()
            if tabs is None:
                self.start(SSO_STORE_URL)
                tabs = self.wait_for_tabs()
                tab = tabs[0]
            else:
                tab = self.open_tab(SSO_STORE_URL, app="browser")
        cdp = self.open_cdp(str(tab["webSocketDebuggerUrl"]))
        try:
            self.show_window(cdp)
        finally:
            cdp.close()

    def connect_tab(
        self, url: str, hosts: tuple[str, ...], *, app: str, minimize: bool = True
    ) -> CdpConnection:
        """Find or open the tab for `url`/`hosts`, starting the browser if needed."""
        with self._lock:
            tabs = self.tabs()
            started = tabs is None
            if tabs is None:
                self.start(url)
                tabs = self.wait_for_tabs()
            tab = next((t for t in tabs if host_of(t.get("url", "")) in hosts), None)
            if tab is None:
                tab = self._matching_login_tab(tabs, hosts, app=app, allow_any=started)
            opened = tab is None
            if tab is None:
                tab = self.open_tab(url, app=app)
            if ws := str(tab.get("webSocketDebuggerUrl") or ""):
                self._claimed_tabs[app] = ws
        cdp = self.open_cdp(str(tab["webSocketDebuggerUrl"]))
        if minimize and (started or opened) and self.config.window == "minimized":
            self.minimize_window(cdp)
        return cdp

    def _matching_login_tab(
        self, tabs: list[dict[str, Any]], hosts: tuple[str, ...], *, app: str, allow_any: bool
    ) -> dict[str, Any] | None:
        other_claimed = {ws for owner, ws in self._claimed_tabs.items() if owner != app}
        login_tabs = [
            t
            for t in tabs
            if host_of(t.get("url", "")) in LOGIN_HOSTS
            and str(t.get("webSocketDebuggerUrl") or "") not in other_claimed
        ]
        own_ws = self._claimed_tabs.get(app)
        if own_ws and (own := next((t for t in login_tabs if t.get("webSocketDebuggerUrl") == own_ws), None)):
            return own
        for tab in login_tabs:
            decoded = urllib.parse.unquote(str(tab.get("url", ""))).lower()
            if any(h in decoded for h in hosts):
                return tab
        return login_tabs[0] if (allow_any or login_tabs) and login_tabs else None

    def open_cdp(self, ws_url: str) -> CdpConnection:
        """Open a DevTools WebSocket connection, routing through the WSL bridge when needed."""
        if not self.use_wsl_bridge():
            return CdpConnection(ws_url)
        try:
            sock = wsl.open_tcp(self.config.port, timeout=10)
        except OSError as exc:
            raise BackendUnavailableError(f"Cannot connect to the browser tab: {exc}") from exc
        return CdpConnection(ws_url, sock=sock)

    def _endpoint(self, path: str) -> str:
        return f"http://127.0.0.1:{self.config.port}{path}"

    def tabs(self) -> list[dict[str, Any]] | None:
        """Open page targets from DevTools `/json/list`, or None if the browser is not listening."""
        try:
            if self.use_wsl_bridge():
                raw = json.loads(wsl.http_request("GET", self.config.port, "/json/list", timeout=3))
            else:
                with _LOCAL_HTTP.open(self._endpoint("/json/list"), timeout=3) as response:
                    raw = json.load(response)
        except (OSError, ValueError):
            return None
        return [t for t in raw if t.get("type") == "page" and t.get("webSocketDebuggerUrl")]

    def wait_for_tabs(self) -> list[dict[str, Any]]:
        """Poll `/json/list` until the freshly launched browser exposes at least one tab."""
        deadline = time.monotonic() + _START_WAIT
        while time.monotonic() < deadline:
            time.sleep(0.5)
            found = self.tabs()
            if found:
                return found
        raise BackendUnavailableError(
            f"The browser did not open its DevTools port {self.config.port} (blocked by a policy, "
            "or the port is used by another program)."
        )

    def open_tab(self, target_url: str, *, app: str = "browser") -> dict[str, Any]:
        """Open a new tab via DevTools `/json/new`."""
        path = "/json/new?" + urllib.parse.quote(target_url, safe="")
        try:
            if self.use_wsl_bridge():
                return json.loads(wsl.http_request("PUT", self.config.port, path, timeout=5))
            request = urllib.request.Request(self._endpoint(path), method="PUT")
            with _LOCAL_HTTP.open(request, timeout=5) as response:
                return json.load(response)
        except (OSError, ValueError) as exc:
            raise BackendUnavailableError(f"Cannot open a {app} tab: {exc}") from exc

    def ensure_open(self, *urls: str, minimize: bool = True) -> None:
        """Start the browser with all `urls` at once if it is not already running."""
        if not urls:
            return
        with self._lock:
            if self.tabs() is not None:
                return
            self.start(*urls)
            tabs = self.wait_for_tabs()
        if minimize and self.config.window == "minimized" and tabs:
            cdp = self.open_cdp(str(tabs[0]["webSocketDebuggerUrl"]))
            try:
                self.minimize_window(cdp)
            finally:
                cdp.close()

    def start(self, *start_urls: str) -> None:
        """Launch the dedicated browser detached with background throttling disabled."""
        executable = self.resolved_executable()
        if executable is None or not executable.exists():
            wanted = {"chrome": "Chrome", "edge": "Edge"}.get(self.config.browser or "", "Chrome or Edge")
            raise BackendUnavailableError(f"{wanted} not found; set browser in config.toml to its path")
        self.config.profile_dir.mkdir(parents=True, exist_ok=True)
        profile_arg = (
            to_windows_path(str(self.config.profile_dir))
            if os.name != "nt" and executable.suffix.lower() == ".exe"
            else str(self.config.profile_dir)
        )
        args = [
            str(executable),
            f"--remote-debugging-port={self.config.port}",
            "--remote-debugging-address=127.0.0.1",
            f"--user-data-dir={profile_arg}",
            "--no-first-run",
            "--no-default-browser-check",
            *_ANTI_THROTTLE_FLAGS,
            "--window-position=" + ("-32000,-32000" if self.config.window == "offscreen" else "80,60"),
            "--window-size=1280,860",
            *start_urls,
        ]
        flags = getattr(subprocess, "DETACHED_PROCESS", 0) | getattr(
            subprocess, "CREATE_NEW_PROCESS_GROUP", 0
        )
        subprocess.Popen(
            args,
            creationflags=flags,
            start_new_session=os.name != "nt",
            stdin=subprocess.DEVNULL,
            stdout=subprocess.DEVNULL,
            stderr=subprocess.DEVNULL,
            close_fds=True,
        )

    @staticmethod
    def minimize_window(cdp: CdpConnection) -> None:
        """Minimize the browser window; Chrome on Windows ignores --start-minimized."""
        try:
            window = cdp.call("Browser.getWindowForTarget")
            cdp.call(
                "Browser.setWindowBounds",
                {"windowId": window["windowId"], "bounds": {"windowState": "minimized"}},
            )
        except M365Error:
            return

    @staticmethod
    def show_window(cdp: CdpConnection) -> None:
        """Restore the window, then size it; from minimized, Chrome ignores bounds sent with the state."""
        try:
            window = cdp.call("Browser.getWindowForTarget")
            normal = {"windowId": window["windowId"], "bounds": {"windowState": "normal"}}
            cdp.call("Browser.setWindowBounds", normal)
            bounds = {"left": 80, "top": 60, "width": 1280, "height": 860}
            cdp.call("Browser.setWindowBounds", {"windowId": window["windowId"], "bounds": bounds})
            cdp.call("Page.bringToFront")
        except M365Error:
            return


class PageSession:
    """One web app (Teams, Outlook) in its own tab of the shared `Browser`.

    The tokens never leave the browser: a page script (hook.js) keeps the tokens that the web app
    itself obtains and runs our `fetch()` calls with them. Subclasses name the app, its address and
    hosts, and when the page is ready.
    """

    app: ClassVar[str] = "the web app"
    url: ClassVar[str] = ""
    hosts: ClassVar[tuple[str, ...]] = ()
    auth_error: ClassVar[type[BackendUnavailableError]] = BackendUnavailableError

    def __init__(self, browser: Browser | BrowserConfig) -> None:
        """Remember the shared browser; nothing starts before the first call."""
        self.browser = browser if isinstance(browser, Browser) else Browser(browser)
        self._cdp: CdpConnection | None = None
        self._script_id: str | None = None
        self._generation = 0
        self._lock = threading.RLock()

    def _is_ready(self, state: dict[str, Any]) -> bool:
        """True when the page script has what the app needs (tokens, account)."""
        raise NotImplementedError

    def _recover(self, cdp: CdpConnection, href: str, waited: float) -> None:
        """Called while waiting for the page to become ready; apps override it to unstick a load."""

    def _api_error(self, message: str, status: int) -> M365Error:
        return M365Error(message)

    def _rate_limit_error(self) -> M365Error:
        return self._api_error(f"{self.app} is rate-limiting requests (429). Wait a minute, then retry.", 429)

    def _error_detail(self, text: str) -> str:
        return text.strip().replace("\n", " ")[:200]

    def _missing_token_error(self, error: str, *, binary: bool) -> M365Error:
        return BackendUnavailableError(f"{self.app} request failed: {error}")

    def _http_error(self, status: int, text: str, method: str, path: str) -> M365Error:
        where = f"{method} {path.split('?', 1)[0]}"
        detail = self._error_detail(text)
        if status in (401, 403):
            suffix = f": {detail}" if detail else ""
            return self.auth_error(f"{self.app} refused {where} ({status}){suffix}.")
        if status == 404:
            return NotFoundError(f"{self.app} item not found ({detail or where}).")
        return self._api_error(f"{self.app} answered {status} for {where}: {detail}", status)

    def status(self) -> dict[str, Any]:
        """Token and service state of the page script (no token values)."""
        with self._lock:
            return self._ready_cdp().evaluate("window.__m365cli.status()")

    def login(self, *, wait: float = 180, on_prompt: Callable[[], None] | None = None) -> dict[str, Any]:
        """Sign in interactively: show the browser if login is needed and wait until ready."""
        with self._lock:
            if self._cdp is not None:
                try:
                    if self._hook_ready(self._cdp):
                        return self._state(self._cdp) or {}
                except BackendUnavailableError:
                    self._reset_cdp()
            if self._cdp is None:
                self._cdp = self._connect(minimize=False)
                if self._hook_ready(self._cdp):
                    return self._state(self._cdp) or {}
            self._install_hook(self._cdp, wait=wait, interactive=True, on_prompt=on_prompt)
            return self._state(self._cdp) or {}

    def minimize(self) -> None:
        """Minimize the browser window when `browser_window == 'minimized'`."""
        with self._lock:
            if self._cdp is not None and self.browser.config.window == "minimized":
                Browser.minimize_window(self._cdp)

    def close(self) -> None:
        """Disconnect from the browser; the browser keeps running."""
        with self._lock:
            self._reset_cdp()

    def _reset_cdp(self) -> None:
        cdp, self._cdp, self._script_id = self._cdp, None, None
        if cdp is not None:
            with contextlib.suppress(OSError, M365Error):
                cdp.close()

    def _eval_hook(self, expr: str, *, cdp_timeout: float, retry_disconnect: bool = True) -> Any:
        with self._lock:
            if not retry_disconnect and self._cdp is not None:
                try:
                    self._cdp.evaluate("1", timeout=5)
                except BackendUnavailableError:
                    self._reset_cdp()
            for attempt in range(2):
                cdp = self._cdp
                if cdp is None:
                    cdp = self._ready_cdp()
                try:
                    reply = cdp.evaluate(expr, timeout=cdp_timeout)
                except ConnectionLostError:
                    self._reset_cdp()
                    if attempt == 0 and retry_disconnect:
                        continue
                    raise
                except BackendUnavailableError:
                    self._reset_cdp()
                    raise
                if isinstance(reply, dict) and reply.get("error") == "not-ready" and attempt == 0:
                    try:
                        self._install_hook(cdp)
                    except ConnectionLostError:
                        self._reset_cdp()
                    continue
                return reply
        return None

    def _call(self, payload: dict[str, Any]) -> dict[str, Any]:
        timeout_ms = int(payload.get("timeoutMs") or _FETCH_TIMEOUT_MS)
        method = str(payload.get("method") or "GET").upper()
        expr = (
            f"window.__m365cli && window.__m365cli.version === {HOOK_VERSION} "
            f"? window.__m365cli.call({json.dumps(payload)}) "
            ': {status: 0, error: "not-ready"}'
        )
        reply = self._eval_hook(expr, cdp_timeout=timeout_ms / 1000 + 10, retry_disconnect=method == "GET")
        return reply if isinstance(reply, dict) else {"status": 0, "error": "no answer"}

    def _call_many(self, payloads: list[dict[str, Any]], *, limit: int = 6) -> list[dict[str, Any]]:
        if not payloads:
            return []
        if len(payloads) == 1:
            return [self._call(payloads[0])]
        waves = math.ceil(len(payloads) / max(1, limit))
        per_req = max(int(p.get("timeoutMs") or _FETCH_TIMEOUT_MS) for p in payloads)
        all_gets = all(str(p.get("method") or "GET").upper() == "GET" for p in payloads)
        expr = (
            f"window.__m365cli && window.__m365cli.version === {HOOK_VERSION} "
            f"? window.__m365cli.callMany({json.dumps(payloads)}, {limit}) "
            ': {status: 0, error: "not-ready"}'
        )
        reply = self._eval_hook(expr, cdp_timeout=waves * (per_req / 1000) + 10, retry_disconnect=all_gets)
        if isinstance(reply, list) and len(reply) == len(payloads):
            return [r if isinstance(r, dict) else {"status": 0, "error": "no answer"} for r in reply]
        return [{"status": 0, "error": "no answer"} for _ in payloads]

    @staticmethod
    def _decode_ok(reply: dict[str, Any], *, binary: bool) -> Any:
        if binary:
            return base64.b64decode(str(reply.get("base64") or ""))
        text = str(reply.get("body") or "")
        if not text.strip():
            return None
        try:
            return json.loads(text)
        except ValueError:
            return text

    def _send_many(
        self, specs: list[dict[str, Any]], *, limit: int = 6, return_errors: bool = False
    ) -> list[Any]:
        """Run HTTP requests concurrently in chunks, renewing once on batch 401 and retrying safe outliers."""
        if not specs:
            return []
        results: list[Any] = []
        for start in range(0, len(specs), _BATCH_SIZE):
            chunk = specs[start : start + _BATCH_SIZE]
            payloads = [
                {
                    "service": s["service"],
                    "path": s["path"],
                    "method": s.get("method", "GET"),
                    "body": s.get("body"),
                    "auth": list(s.get("auth") or ()),
                    "headers": s.get("headers") or {},
                    "binary": bool(s.get("binary")),
                    "timeoutMs": _FETCH_TIMEOUT_MS,
                }
                for s in chunk
            ]
            seen_gen = self._generation
            replies = self._call_many(payloads, limit=limit)
            auth_failed = [
                i
                for i, r in enumerate(replies)
                if int(r.get("status") or 0) == 401
                or (
                    int(r.get("status") or 0) == 0
                    and str(r.get("error", "")).startswith(("no-skype-token", "no-token"))
                )
            ]
            renewed_indices: set[int] = set()
            if len(auth_failed) > 1:
                self._renew(seen_gen)
                renewed_indices = set(auth_failed)
                retry_replies = self._call_many([payloads[i] for i in auth_failed], limit=limit)
                for idx, rep in zip(auth_failed, retry_replies, strict=True):
                    replies[idx] = rep
            for idx, (spec, reply) in enumerate(zip(chunk, replies, strict=True)):
                try:
                    results.append(
                        self._finish_batch_item(spec, reply, already_renewed=idx in renewed_indices)
                    )
                except M365Error as exc:
                    if not return_errors:
                        raise
                    results.append(exc)
        return results

    def _finish_batch_item(
        self, spec: dict[str, Any], reply: dict[str, Any], *, already_renewed: bool
    ) -> Any:
        status = int(reply.get("status") or 0)
        binary = bool(spec.get("binary"))
        method = str(spec.get("method", "GET")).upper()
        if 200 <= status < 300:
            return self._decode_ok(reply, binary=binary)
        if status == 0:
            error = str(reply.get("error", "no answer"))
            if error.startswith(("no-skype-token", "no-token")):
                if already_renewed:
                    raise self._missing_token_error(error, binary=binary)
                return self._send(**spec)
            if reply.get("timeout") and method == "GET":
                return self._send(**spec)
            raise BackendUnavailableError(f"{self.app} request failed: {error}")
        if status == 401:
            if already_renewed:
                raise self._http_error(401, str(reply.get("body") or ""), method, str(spec["path"]))
            return self._send(**spec)
        if status == 429:
            return self._send(**spec)
        raise self._http_error(status, str(reply.get("body") or ""), method, str(spec["path"]))

    def _send(
        self,
        *,
        service: str,
        path: str,
        method: str = "GET",
        body: Any = None,
        auth: list[str] | tuple[str, ...] = (),
        headers: dict[str, str] | None = None,
        binary: bool = False,
        raw: bytes | None = None,
    ) -> Any:
        """Send one HTTP request inside the browser tab with 401 renew, 429 backoff and GET timeout retry."""
        timeout_ms = _BINARY_TIMEOUT_MS if (binary or raw is not None) else _FETCH_TIMEOUT_MS
        payload: dict[str, Any] = {
            "service": service,
            "path": path,
            "method": method,
            "body": body,
            "auth": list(auth),
            "headers": headers or {},
            "binary": binary,
            "timeoutMs": timeout_ms,
        }
        if raw is not None:
            payload["bodyBase64"] = base64.b64encode(raw).decode()
        renewed = False
        retried_timeout = False
        for attempt in range(_MAX_RETRIES + 1):
            seen_gen = self._generation
            reply = self._call(payload)
            status = int(reply.get("status") or 0)
            if status == 0:
                error = str(reply.get("error", "no answer"))
                if reply.get("timeout") and method == "GET" and not retried_timeout:
                    retried_timeout = True
                    continue
                if error.startswith(("no-skype-token", "no-token")) and not renewed:
                    self._renew(seen_gen)
                    renewed = True
                    continue
                if error.startswith(("no-skype-token", "no-token")):
                    raise self._missing_token_error(error, binary=binary)
                raise BackendUnavailableError(f"{self.app} request failed: {error}")
            if status == 401 and not renewed:
                self._renew(seen_gen)
                renewed = True
                continue
            if status == 429 and attempt < _MAX_RETRIES:
                time.sleep(retry_wait(reply.get("retryAfter"), attempt))
                continue
            if 200 <= status < 300:
                return self._decode_ok(reply, binary=binary)
            raise self._http_error(status, str(reply.get("body") or ""), method, path)
        raise self._rate_limit_error()

    def _upload_chunks(self, upload_url: str, data: bytes, *, service: str | None = None) -> Any:
        """Upload bytes to an upload session in 3.2 MiB chunks; returns the last chunk's answer."""
        parts = urllib.parse.urlsplit(upload_url)
        target_service = service or f"https://{parts.hostname}"
        path = f"{parts.path}?{parts.query}" if parts.query else parts.path
        reply: Any = None
        for start in range(0, len(data), _UPLOAD_CHUNK):
            chunk = data[start : start + _UPLOAD_CHUNK]
            reply = self._send(
                service=target_service,
                path=path,
                method="PUT",
                raw=chunk,
                headers={"Content-Range": f"bytes {start}-{start + len(chunk) - 1}/{len(data)}"},
            )
        return reply

    def _ready_cdp(self) -> CdpConnection:
        """The tab's connection with the page script ready; a lost connection is replaced once."""
        ready = False
        if self._cdp is not None:
            try:
                ready = self._hook_ready(self._cdp)
            except BackendUnavailableError:
                self._reset_cdp()
        if self._cdp is None:
            self._cdp = self._connect()
            ready = self._hook_ready(self._cdp)
        if not ready:
            self._install_hook(self._cdp)
        return self._cdp

    def _renew(self, seen_generation: int | None = None) -> None:
        with self._lock:
            if seen_generation is not None and self._generation != seen_generation:
                return
            cdp = self._cdp or self._connect()
            self._cdp = cdp
            self._install_hook(cdp)
            self._generation += 1

    def _state(self, cdp: CdpConnection) -> dict[str, Any] | None:
        state = cdp.evaluate("window.__m365cli ? window.__m365cli.status() : null")
        return state if isinstance(state, dict) else None

    def _hook_ready(self, cdp: CdpConnection) -> bool:
        state = self._state(cdp)
        return state is not None and state.get("version") == HOOK_VERSION and self._is_ready(state)

    def _install_hook(
        self,
        cdp: CdpConnection,
        *,
        wait: float = _READY_WAIT,
        interactive: bool = False,
        on_prompt: Callable[[], None] | None = None,
    ) -> None:
        cdp.call("Page.enable")
        try:
            if self._script_id:
                with contextlib.suppress(M365Error):
                    cdp.call("Page.removeScriptToEvaluateOnNewDocument", {"identifier": self._script_id})
                self._script_id = None
            added = cdp.call("Page.addScriptToEvaluateOnNewDocument", {"source": _hook_source()})
            self._script_id = str(added.get("identifier") or "") or None
            cdp.call("Page.navigate", {"url": self.url})
            started = time.monotonic()
            login_since: float | None = None
            prompted = False
            picked = False
            while time.monotonic() < started + wait:
                time.sleep(1.5)
                try:
                    href = str(cdp.evaluate("location.href") or "")
                    if host_of(href) in LOGIN_HOSTS:
                        if not picked and cdp.evaluate(_PICK_SINGLE_ACCOUNT):
                            picked = True
                            login_since = time.monotonic()
                            continue
                        if interactive:
                            if not prompted:
                                Browser.show_window(cdp)
                                if on_prompt is not None:
                                    on_prompt()
                                prompted = True
                            continue
                        now_t = time.monotonic()
                        login_since = now_t if login_since is None else login_since
                        if now_t - login_since >= _LOGIN_GRACE:
                            Browser.show_window(cdp)
                            raise self.auth_error(
                                f"{self.app} needs you to sign in. Run 'm365 login' (or sign in in "
                                "the browser window that is now visible), then retry."
                            )
                        continue
                    login_since = None
                    if self._hook_ready(cdp):
                        return
                    self._recover(cdp, href, time.monotonic() - started)
                except (self.auth_error, ConnectionLostError):
                    raise
                except BackendUnavailableError:
                    continue
            Browser.show_window(cdp)
            raise self.auth_error(
                f"{self.app} did not finish loading in the browser. Check the browser window (now visible), "
                "sign in if asked, then retry."
            )
        finally:
            with contextlib.suppress(M365Error):
                cdp.call("Page.disable")

    def _connect(self, *, minimize: bool = True) -> CdpConnection:
        return self.browser.connect_tab(self.url, self.hosts, app=self.app, minimize=minimize)


def retry_wait(retry_after: object, attempt: int, cap: float = 20.0) -> float:
    """Seconds to wait before retrying a 429: the server's Retry-After, doubled per attempt, capped."""
    try:
        seconds = float(str(retry_after))
    except ValueError:
        seconds = 2.0
    return min(max(seconds, 1.0) * (2**attempt), cap)
