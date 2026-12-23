from __future__ import annotations

import base64
import contextlib
import functools
import http.client
import os
import platform
import select
import shutil
import socket
import subprocess
import threading
from pathlib import Path

from m365_cli.core.paths import local_path

_WIN_BROWSERS = {
    "chrome": Path("Google/Chrome/Application/chrome.exe"),
    "edge": Path("Microsoft/Edge/Application/msedge.exe"),
}

_BRIDGE_PS = """
$c = New-Object System.Net.Sockets.TcpClient
$r = $c.BeginConnect('127.0.0.1', {port}, $null, $null)
if (-not $r.AsyncWaitHandle.WaitOne({timeout_ms})) {{ [Environment]::Exit(1) }}
try {{ $c.EndConnect($r) }} catch {{ [Environment]::Exit(1) }}
$n = $c.GetStream()
$in = [Console]::OpenStandardInput()
$out = [Console]::OpenStandardOutput()
$out.WriteByte(0)
$out.Flush()
$t1 = $in.CopyToAsync($n)
$t2 = $n.CopyToAsync($out)
[System.Threading.Tasks.Task]::WaitAny(@($t1, $t2)) | Out-Null
try {{ $out.Flush() }} catch {{}}
try {{ $c.Close() }} catch {{}}
[Environment]::Exit(0)
"""


def is_wsl() -> bool:
    """True when running as Linux inside Windows Subsystem for Linux."""
    return os.name != "nt" and (
        bool(os.environ.get("WSL_DISTRO_NAME")) or "microsoft" in platform.release().lower()
    )


@functools.lru_cache(maxsize=1)
def networking_mode() -> str:
    """WSL networking mode ('mirrored', 'nat', ...); returns '' outside WSL."""
    if not is_wsl():
        return ""
    wslinfo = shutil.which("wslinfo")
    if not wslinfo:
        return "nat"
    try:
        out = subprocess.run(
            [wslinfo, "--networking-mode"], capture_output=True, text=True, timeout=2, check=False
        )
    except (OSError, subprocess.TimeoutExpired):
        return "nat"
    return out.stdout.strip().lower() or "nat"


@functools.lru_cache(maxsize=1)
def windows_local_appdata() -> Path | None:
    """Mounted WSL path of the Windows user's %LOCALAPPDATA%, or None when unavailable."""
    if not is_wsl():
        return None
    cmd = shutil.which("cmd.exe") or "/mnt/c/Windows/system32/cmd.exe"
    if not Path(cmd).exists():
        return None
    try:
        out = subprocess.run(
            [cmd, "/c", "echo", "%LOCALAPPDATA%"], capture_output=True, text=True, timeout=3, check=False
        )
    except (OSError, subprocess.TimeoutExpired):
        return None
    raw = out.stdout.strip()
    if not raw or "%" in raw:
        return None
    try:
        path = Path(local_path(raw))
    except Exception:
        return None
    return path if path.is_dir() else None


def windows_browser_candidates(browser: str | None = None) -> list[Path]:
    """Windows Chrome/Edge executables visible from WSL under /mnt/c."""
    if not is_wsl():
        return []
    kinds = [browser] if browser else ["chrome", "edge"]
    roots = [Path("/mnt/c/Program Files"), Path("/mnt/c/Program Files (x86)")]
    if appdata := windows_local_appdata():
        roots.append(appdata)
    return [root / _WIN_BROWSERS[kind] for kind in kinds for root in roots]


def is_windows_browser(executable: Path | None) -> bool:
    """True when `executable` launches a Windows browser (a .exe or a script invoking one)."""
    if executable is None:
        return False
    if executable.suffix.lower() == ".exe":
        return True
    try:
        head = executable.read_bytes()[:4096]
    except OSError:
        return False
    if head.startswith(b"\x7fELF"):
        return False
    return b".exe" in head.lower()


def needs_bridge(executable: Path | None) -> bool:
    """True in WSL NAT mode when talking to a Windows browser on Windows 127.0.0.1."""
    return is_wsl() and networking_mode() != "mirrored" and is_windows_browser(executable)


def _powershell() -> str:
    found = shutil.which("powershell.exe")
    if found:
        return found
    default = "/mnt/c/Windows/System32/WindowsPowerShell/v1.0/powershell.exe"
    if Path(default).exists():
        return default
    raise OSError("powershell.exe not found; cannot bridge WSL NAT mode to Windows 127.0.0.1.")


def _reap(proc: subprocess.Popen[bytes], *, timeout: float = 2.0, kill_first: bool = False) -> None:
    if kill_first:
        with contextlib.suppress(OSError):
            proc.kill()
    try:
        proc.wait(timeout=timeout)
    except (OSError, subprocess.TimeoutExpired):
        with contextlib.suppress(OSError):
            proc.kill()


def open_tcp(port: int, *, timeout: float = 5.0) -> socket.socket:
    """Open a socket connected to Windows 127.0.0.1:`port` through WSL interop (no firewall needed).

    Raises:
        OSError: Windows refused or timed out the connection on `port`.
    """
    script = _BRIDGE_PS.format(port=port, timeout_ms=max(500, int(timeout * 1000)))
    encoded = base64.b64encode(script.encode("utf-16-le")).decode("ascii")
    proc = subprocess.Popen(
        [_powershell(), "-NoLogo", "-NoProfile", "-NonInteractive", "-EncodedCommand", encoded],
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.DEVNULL,
        close_fds=True,
    )
    assert proc.stdin is not None and proc.stdout is not None
    fd = proc.stdout.fileno()
    ready, _, _ = select.select([fd], [], [], timeout + 4.0)
    if not ready or os.read(fd, 1) != b"\x00":
        _reap(proc, kill_first=True)
        raise OSError(f"Cannot connect to Windows 127.0.0.1:{port} via WSL interop.")

    client_sock, pump_sock = socket.socketpair()
    stdin_fd = proc.stdin.fileno()

    def to_win() -> None:
        try:
            while chunk := pump_sock.recv(65536):
                view = memoryview(chunk)
                while view:
                    written = os.write(stdin_fd, view)
                    view = view[written:]
        except OSError:
            pass
        finally:
            with contextlib.suppress(OSError):
                proc.stdin.close()
            _reap(proc, timeout=1.5)

    def from_win() -> None:
        try:
            while chunk := os.read(fd, 65536):
                pump_sock.sendall(chunk)
        except OSError:
            pass
        finally:
            with contextlib.suppress(OSError):
                pump_sock.shutdown(socket.SHUT_WR)
            with contextlib.suppress(OSError):
                pump_sock.close()
            with contextlib.suppress(OSError):
                proc.stdout.close()
            _reap(proc)

    threading.Thread(target=to_win, name="wsl-cdp-tx", daemon=True).start()
    threading.Thread(target=from_win, name="wsl-cdp-rx", daemon=True).start()
    return client_sock


class _BridgedHTTPConnection(http.client.HTTPConnection):
    """HTTPConnection whose socket tunnels through WSL interop to Windows 127.0.0.1."""

    def connect(self) -> None:
        """Connect via `open_tcp` instead of direct Linux TCP."""
        self.sock = open_tcp(self.port, timeout=float(self.timeout or 5.0))


def http_request(method: str, port: int, path: str, *, timeout: float = 5.0) -> bytes:
    """Send one HTTP request to Windows 127.0.0.1:`port` over the WSL interop bridge."""
    conn = _BridgedHTTPConnection("127.0.0.1", port, timeout=timeout)
    try:
        conn.request(method, path, headers={"Host": f"127.0.0.1:{port}", "Connection": "close"})
        response = conn.getresponse()
        data = response.read()
        if response.status >= 400:
            raise OSError(f"HTTP {response.status} for {method} {path}")
        return data
    finally:
        conn.close()
