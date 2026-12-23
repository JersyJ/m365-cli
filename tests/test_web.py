import json
from datetime import date, datetime

import pytest
from websockets.exceptions import ConnectionClosedError

from m365_cli.backends.browser import cdp as cdp_module
from m365_cli.backends.browser.cdp import ConnectionLostError
from m365_cli.backends.browser.session import HOOK_VERSION, Browser, BrowserConfig, PageSession
from m365_cli.backends.outlook_web.session import ews_id, from_utc, from_wall, quote, rest_id, to_utc, wall
from m365_cli.core.context import AppContext
from m365_cli.core.errors import BackendUnavailableError, InvalidInputError
from m365_cli.features.calendar.models import Repeat
from m365_cli.features.calendar.service import CalendarService, _recurrence, _set_field
from m365_cli.features.mail.models import MailQuery, MailSummary
from m365_cli.features.mail.render import summary_line
from m365_cli.features.mail.service import (
    _CONTENT_CLASS,
    _MESSAGE_CLASS,
    _above_original,
    _filter,
    _inline_images,
    _is_protected,
    _kind,
    _matches,
    _scheduled,
)


def _props(**values: str) -> dict:
    ids = {"cls": _MESSAGE_CLASS, "cc": _CONTENT_CLASS}
    return {"SingleValueExtendedProperties": [{"PropertyId": ids[k], "Value": v} for k, v in values.items()]}


def test_ids_round_trip() -> None:
    ews = "AAkALg/AAAA+AAA="
    assert rest_id(ews) == "AAkALg-AAAA_AAA="
    assert ews_id(rest_id(ews)) == ews


def test_times_round_trip_and_wall_clock() -> None:
    local = datetime(2026, 11, 17, 9, 30)
    assert from_utc(to_utc(local)) == local
    assert from_utc(None) is None
    assert from_wall({"DateTime": "2026-11-18T16:00:00.0000000", "TimeZone": "UTC"}) == datetime(
        2026, 11, 18, 16
    )
    assert wall(local, "Central Europe Standard Time") == {
        "DateTime": "2026-11-17T09:30:00",
        "TimeZone": "Central Europe Standard Time",
    }


def test_filter_puts_sort_field_first_and_quotes() -> None:
    assert _filter(MailQuery()) == ""
    flt = _filter(MailQuery(unread_only=True, subject="O'Neil", sender="jan", flagged=True))
    assert flt.startswith("ReceivedDateTime ge 1900-01-01T00:00:00Z and ")
    assert "IsRead eq false" in flt
    assert "contains(Subject,'O''Neil')" in flt
    assert "contains(From/EmailAddress/Name,'jan')" in flt
    assert "Flag/FlagStatus eq 'Flagged'" in flt
    assert quote("a'b") == "a''b"


def test_search_results_get_the_other_filters() -> None:
    m = {
        "ReceivedDateTime": "2026-11-17T08:00:00Z",
        "IsRead": False,
        "HasAttachments": True,
        "Flag": {"FlagStatus": "NotFlagged"},
        "Subject": "Re: GitHub Copilot Access",
        "From": {"EmailAddress": {"Name": "Niklas", "Address": "niklas@example.com"}},
    }
    assert _matches(m, MailQuery(text="x", unread_only=True, has_attachments=True, sender="niklas"))
    assert not _matches(m, MailQuery(text="x", flagged=True))
    assert not _matches(m, MailQuery(text="x", subject="invoice"))
    assert not _matches(m, MailQuery(text="x", since=datetime(2030, 1, 1)))


def test_kind_and_protected() -> None:
    assert _kind({}) == "mail"
    assert _kind({"@odata.type": "#Microsoft.OutlookServices.EventMessageRequest"}) == "meeting"
    assert _kind(_props(cls="REPORT.IPM.Note.NDR")) == "report"
    server_spelling = {
        "SingleValueExtendedProperties": [{"PropertyId": "String 0x1a", "Value": "REPORT.IPM.Note.NDR"}]
    }
    assert _kind(server_spelling) == "report"
    assert _kind(_props(cls="IPM.Task")) == "other"
    assert _is_protected(_props(cls="IPM.Note", cc="rpmsg.message"))
    assert _is_protected(_props(cls="IPM.Note.SMIME"))
    assert not _is_protected(_props(cls="IPM.Note"))


def test_inline_images_become_cid_attachments() -> None:
    html = '<p>Hi</p><img src="data:image/png;base64,iVBOR\nw0K"><img src="data:image/jpg;base64,AAAA">'
    fragment, images = _inline_images(html)
    assert "data:" not in fragment
    assert 'src="cid:m365img1@m365-cli"' in fragment
    assert images == [("m365img1@m365-cli", "png", "iVBORw0K"), ("m365img2@m365-cli", "jpeg", "AAAA")]


def test_reply_text_goes_above_the_original() -> None:
    draft = {"Body": {"Content": '<html><body dir="ltr"><div>original</div></body></html>'}}
    assert _above_original(draft, "<div>ours</div>") == (
        '<html><body dir="ltr"><div>ours</div><br><div>original</div></body></html>'
    )
    assert _above_original({"Body": {"Content": "plain"}}, "<b>x</b>").count("<body>") == 1


def test_recurrence_and_location_field() -> None:
    zone = "Central Europe Standard Time"
    weekly = _recurrence(Repeat(every="week", count=4), ["mon"], datetime(2027, 3, 15, 9), zone)
    assert weekly["Pattern"] == {
        "Type": "Weekly",
        "Interval": 1,
        "DaysOfWeek": ["Monday"],
        "FirstDayOfWeek": "Monday",
    }
    assert weekly["Range"] == {
        "StartDate": "2027-03-15",
        "RecurrenceTimeZone": zone,
        "Type": "Numbered",
        "NumberOfOccurrences": 4,
    }
    monthly = _recurrence(Repeat(every="month", until=date(2027, 6, 1)), [], datetime(2027, 3, 15, 9), zone)
    assert monthly["Pattern"]["DayOfMonth"] == 15
    assert monthly["Range"]["Type"] == "EndDate"
    assert _set_field("Location", "Room 1")["Path"]["FieldURI"] == "EnhancedLocation"
    assert _set_field("Subject", "x")["Item"] == {"__type": "CalendarItem:#Exchange", "Subject": "x"}


def test_series_reply_needs_a_recurring_meeting(fake_ctx: AppContext) -> None:
    cal = CalendarService(fake_ctx)
    events = {e.subject: e for e in cal.find(datetime(2026, 11, 9), datetime(2026, 11, 12)).items}
    assert "(whole series)" in cal.respond(events["Daily standup"].ref, "decline", series=True)
    with pytest.raises(InvalidInputError):
        cal.respond(events["Weekly GitLab Meeting"].ref, "accept", series=True)


def test_scheduled_mark_only_for_waiting_drafts() -> None:
    later = {
        "IsDraft": True,
        "SingleValueExtendedProperties": [
            {"PropertyId": "SystemTime 0x3fef", "Value": "2099-01-01T08:00:00Z"}
        ],
    }
    assert _scheduled(later) is not None
    assert _scheduled({**later, "IsDraft": False}) is None
    assert _scheduled({"IsDraft": True}) is None
    summary = MailSummary(
        ref="m:AAAAAAA", received=None, sender="me", subject="s", scheduled=datetime(2099, 1, 1, 9)
    )
    assert "[scheduled " in summary_line(summary)


class _Ws:
    """A fake DevTools websocket: answers every call, or fails as `fail` says."""

    def __init__(self, fail: str = "") -> None:
        self.fail = fail
        self.sent: list[dict] = []

    def send(self, text: str) -> None:
        if self.fail == "closed":
            raise ConnectionClosedError(None, None)
        msg = json.loads(text)
        if self.fail == "closed-on-call" and ".call(" in msg.get("params", {}).get("expression", ""):
            raise ConnectionClosedError(None, None)
        self.sent.append(msg)

    def recv(self, timeout: float | None = None) -> str:
        if self.fail == "timeout":
            raise TimeoutError
        message = self.sent[-1]
        if message["method"] == "Browser.getWindowForTarget":
            return json.dumps({"id": message["id"], "result": {"windowId": 1}})
        ready = "status()" in message["params"].get("expression", "")
        value = {"version": HOOK_VERSION, "ok": True} if ready else {"status": 200}
        return json.dumps({"id": message["id"], "result": {"result": {"value": value}}})

    def close(self) -> None:
        pass


class _App(PageSession):
    url = "https://app.example/"
    hosts = ("app.example",)

    def _is_ready(self, state: dict) -> bool:
        return bool(state.get("ok"))


def _app(monkeypatch: pytest.MonkeyPatch, tmp_path, sockets: list[_Ws]) -> tuple[_App, list[int]]:
    """A session already connected to `sockets[0]`, with a fake browser that is not running."""
    monkeypatch.setattr(cdp_module, "connect", lambda *a, **k: sockets.pop(0))
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path, window="minimized"))
    started: list[int] = []
    tab = {"url": "https://app.example/", "webSocketDebuggerUrl": "ws://tab"}
    monkeypatch.setattr(app.browser, "tabs", lambda: [tab] if started else None)
    monkeypatch.setattr(app.browser, "start", lambda url: started.append(1))
    monkeypatch.setattr(app.browser, "wait_for_tabs", lambda: [tab])
    app._cdp = cdp_module.CdpConnection("ws://tab")
    return app, started


def test_lost_browser_connection_starts_the_browser_again(monkeypatch, tmp_path):
    fresh = _Ws()
    app, started = _app(monkeypatch, tmp_path, [_Ws("closed"), fresh])
    dead = app._cdp
    assert app._call({}) == {"status": 200}
    assert started == [1]
    assert app._cdp is not dead
    minimized = {"windowId": 1, "bounds": {"windowState": "minimized"}}
    assert any(m["method"] == "Browser.setWindowBounds" and m["params"] == minimized for m in fresh.sent)


def test_slow_browser_call_is_not_retried_and_recycles_connection(monkeypatch, tmp_path):
    sockets = [_Ws("timeout"), _Ws()]
    app, started = _app(monkeypatch, tmp_path, sockets)
    with pytest.raises(BackendUnavailableError) as raised:
        app._call({})
    assert not isinstance(raised.value, ConnectionLostError)
    assert app._cdp is None
    assert started == []
    assert len(sockets) == 1
    assert app._call({}) == {"status": 200}
    assert started == [1]


def test_send_retries_timed_out_get_once_but_not_post(monkeypatch, tmp_path):
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    replies = [{"status": 0, "error": "timeout", "timeout": True}, {"status": 200, "body": '{"ok": true}'}]
    seen: list[dict] = []

    def fake_call(payload: dict) -> dict:
        seen.append(payload)
        return replies.pop(0)

    monkeypatch.setattr(app, "_call", fake_call)
    assert app._send(service="self", path="/items") == {"ok": True}
    assert len(seen) == 2

    replies.append({"status": 0, "error": "timeout", "timeout": True})
    with pytest.raises(BackendUnavailableError, match="timeout"):
        app._send(service="self", path="/items", method="POST")
    assert len(seen) == 3


def test_send_many_uses_single_batch_and_falls_back_on_retryable_items(monkeypatch, tmp_path):
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    batch_calls: list[int] = []
    single_calls: list[str] = []

    def fake_call_many(payloads: list[dict], *, limit: int = 6) -> list[dict]:
        batch_calls.append(len(payloads))
        return [{"status": 200, "body": '{"n": 1}'}, {"status": 429, "retryAfter": "0"}]

    def fake_send(**kwargs: object) -> dict:
        single_calls.append(str(kwargs["path"]))
        return {"n": 2}

    monkeypatch.setattr(app, "_call_many", fake_call_many)
    monkeypatch.setattr(app, "_send", fake_send)
    out = app._send_many([{"service": "self", "path": "/a"}, {"service": "self", "path": "/b"}])
    assert out == [{"n": 1}, {"n": 2}]
    assert batch_calls == [2] and single_calls == ["/b"]


def test_send_many_renews_once_on_batch_401(monkeypatch, tmp_path):
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    renews: list[int] = []
    batches = [
        [{"status": 401, "body": "expired"}, {"status": 401, "body": "expired"}],
        [{"status": 200, "body": '{"n": 1}'}, {"status": 200, "body": '{"n": 2}'}],
    ]
    monkeypatch.setattr(app, "_call_many", lambda payloads, *, limit=6: batches.pop(0))
    monkeypatch.setattr(app, "_renew", lambda gen=None: renews.append(1))
    assert app._send_many([{"service": "self", "path": "/a"}, {"service": "self", "path": "/b"}]) == [
        {"n": 1},
        {"n": 2},
    ]
    assert renews == [1]


def test_renew_coalesces_already_renewed_generation(monkeypatch, tmp_path):
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    app._cdp = object()  # type: ignore[assignment]
    installed: list[int] = []
    monkeypatch.setattr(app, "_install_hook", lambda cdp: installed.append(1))
    gen = app._generation
    app._renew(gen)
    app._renew(gen)
    assert installed == [1]


def test_browser_candidates_on_macos(monkeypatch):
    from m365_cli.backends.browser import session

    monkeypatch.setattr(session.os, "name", "posix")
    monkeypatch.setattr(session.sys, "platform", "darwin")
    edge = session.browser_candidates("edge")
    assert len(edge) == 1 and "Microsoft Edge.app" in str(edge[0])
    both = session.browser_candidates()
    assert "Google Chrome.app" in str(both[0]) and "Microsoft Edge.app" in str(both[1])


def test_install_hook_fails_immediately_on_connection_lost(monkeypatch, tmp_path):
    from typing import Any

    from m365_cli.backends.browser import session

    monkeypatch.setattr(session.time, "sleep", lambda _: None)

    class _DyingCdp:
        def call(self, method: str, params: dict | None = None) -> dict:
            return {"identifier": "s1"}

        def evaluate(self, expression: str, *, timeout: float = 30) -> object:
            raise ConnectionLostError("tab closed")

    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    cdp: Any = _DyingCdp()
    with pytest.raises(ConnectionLostError, match="tab closed"):
        app._install_hook(cdp)


def test_install_hook_waits_for_silent_sso_redirect_before_prompting(monkeypatch, tmp_path):
    from typing import Any

    from m365_cli.backends.browser import session

    clock = [0.0]
    monkeypatch.setattr(session.time, "monotonic", lambda: clock[0])
    monkeypatch.setattr(session.time, "sleep", lambda dt: clock.__setitem__(0, clock[0] + dt))

    class _SsoCdp:
        def __init__(self, hrefs: list[str], *, pickable: bool = False) -> None:
            self.hrefs = hrefs
            self.pickable = pickable
            self.pick_calls = 0
            self.shown = False

        def call(self, method: str, params: dict | None = None) -> dict:
            if method == "Page.bringToFront":
                self.shown = True
            return {"identifier": "s1", "windowId": 1}

        def evaluate(self, expression: str, *, timeout: float = 30) -> object:
            if expression == "location.href":
                return self.hrefs.pop(0) if len(self.hrefs) > 1 else self.hrefs[0]
            if "#tilesHolder" in expression:
                self.pick_calls += 1
                return self.pickable
            return {"version": HOOK_VERSION, "ok": True}

    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    silent: Any = _SsoCdp(
        [
            "https://login.microsoftonline.com/authorize",
            "https://login.microsoftonline.com/authorize",
            "https://app.example/",
        ]
    )
    app._install_hook(silent)
    assert not silent.shown

    clock[0] = 0.0
    auto_pick: Any = _SsoCdp(
        ["https://login.microsoftonline.com/authorize", "https://app.example/"], pickable=True
    )
    app._install_hook(auto_pick)
    assert auto_pick.pick_calls == 1 and not auto_pick.shown

    clock[0] = 0.0
    stuck_after_pick: Any = _SsoCdp(["https://login.microsoftonline.com/authorize"], pickable=True)
    with pytest.raises(BackendUnavailableError, match="needs you to sign in"):
        app._install_hook(stuck_after_pick)
    assert stuck_after_pick.pick_calls == 1 and stuck_after_pick.shown

    clock[0] = 0.0
    stuck: Any = _SsoCdp(["https://login.microsoftonline.com/authorize"])
    with pytest.raises(BackendUnavailableError, match="needs you to sign in"):
        app._install_hook(stuck)
    assert stuck.shown and clock[0] >= session._LOGIN_GRACE

    clock[0] = 0.0
    prompts: list[int] = []
    interactive: Any = _SsoCdp(["https://login.microsoftonline.com/authorize"] * 8 + ["https://app.example/"])
    app._install_hook(interactive, interactive=True, on_prompt=lambda: prompts.append(1))
    assert interactive.shown and prompts == [1]


def test_needs_sso_extension_detects_chrome_edge_and_installed_ext(tmp_path):
    from pathlib import Path

    from m365_cli.backends.browser.session import _SSO_EXT_ID

    chrome = Browser(BrowserConfig(port=1, profile_dir=tmp_path, executable=Path("/usr/bin/google-chrome")))
    assert chrome.needs_sso_extension()
    (tmp_path / "Default" / "Extensions" / _SSO_EXT_ID).mkdir(parents=True)
    assert not chrome.needs_sso_extension()
    edge = Browser(BrowserConfig(port=1, profile_dir=tmp_path / "fresh", browser="edge"))
    assert not edge.needs_sso_extension()


def test_teams_session_caches_meta_and_conversations(monkeypatch, tmp_path):
    from m365_cli.backends.teams.session import TeamsSession

    session = TeamsSession(BrowserConfig(port=1, profile_dir=tmp_path))
    status_calls = 0

    def fake_status() -> dict:
        nonlocal status_calls
        status_calls += 1
        return {
            "me": {"oid": "u1", "name": "Alex", "upn": "alex@example.com"},
            "chatService": "https://chat.example",
            "oneDrive": "https://contoso-my.sharepoint.com",
        }

    monkeypatch.setattr(session, "status", fake_status)
    assert session.me()["oid"] == "u1"
    assert session.chat_service() == "https://chat.example"
    assert session.one_drive() == "https://contoso-my.sharepoint.com"
    assert status_calls == 1

    loads = 0

    def load_convs() -> list[dict]:
        nonlocal loads
        loads += 1
        return [{"id": f"c{loads}"}]

    assert session.conversations(load_convs) == [{"id": "c1"}]
    assert session.conversations(load_convs) == [{"id": "c1"}]
    assert loads == 1
    session.invalidate_conversations()
    assert session.conversations(load_convs) == [{"id": "c2"}]
    assert loads == 2


def test_rest_pages_is_lazy_and_keeps_text_prefer_header(monkeypatch, tmp_path):
    from m365_cli.backends.outlook_web.session import OutlookWebSession

    session = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path))
    seen: list[tuple[str, dict[str, str]]] = []
    pages = [
        {
            "value": [{"Id": "1"}, {"Id": "2"}],
            "@odata.nextLink": "https://outlook.office.com/api/beta/p2?k=1",
        },
        {
            "value": [{"Id": "3"}, {"Id": "4"}],
            "@odata.nextLink": "https://outlook.office.com/api/beta/p3?k=2",
        },
        {"value": [{"Id": "5"}]},
    ]

    def fake_request(path: str, *, headers=None, **kwargs):
        seen.append((path, dict(headers or {})))
        return pages[len(seen) - 1]

    monkeypatch.setattr(session, "request", fake_request)
    it = session.rest_pages("/messages", max_items=10, text=True)
    first_three = [next(it), next(it), next(it)]
    assert [x["Id"] for x in first_three] == ["1", "2", "3"]
    assert len(seen) == 2
    assert 'outlook.body-content-type="text"' in seen[1][1]["Prefer"]


class _RecordingCdp:
    """Records DevTools calls and evaluated scripts; enough for TeamsSession._recover."""

    def __init__(self) -> None:
        self.calls: list[str] = []

    def call(self, method: str, params: dict | None = None) -> dict:
        self.calls.append(method)
        return {}

    def evaluate(self, expression: str, *, timeout: float = 30) -> object:
        self.calls.append("evaluate:" + ("forget-skype" if "SKYPE-TOKEN" in expression else expression))
        return 1


def _recover_with(monkeypatch: pytest.MonkeyPatch, tmp_path, state: dict, waited: float = 60) -> list[str]:
    from typing import Any

    from m365_cli.backends.teams.session import TeamsSession

    session = TeamsSession(BrowserConfig(port=1, profile_dir=tmp_path))
    monkeypatch.setattr(session, "_state", lambda cdp: state)
    cdp: Any = _RecordingCdp()
    session._recover(cdp, "https://teams.cloud.microsoft/", waited=waited)
    session._recover(cdp, "https://teams.cloud.microsoft/", waited=waited)
    return cdp.calls


def test_teams_without_skype_token_drops_only_the_cached_token_once(monkeypatch, tmp_path):
    calls = _recover_with(monkeypatch, tmp_path, {"me": {"oid": "a"}, "skype": None})
    assert calls == ["evaluate:forget-skype", "Page.navigate"]
    assert "Storage.clearDataForOrigin" not in calls


@pytest.mark.parametrize(
    ("state", "waited"),
    [
        ({"me": {"oid": "a"}, "skype": 3500}, 60),  # token already there
        ({"me": None, "skype": None}, 60),  # not signed in (yet)
        ({"me": {"oid": "a"}, "skype": None}, 5),  # too early
    ],
)
def test_teams_recover_leaves_the_page_alone(monkeypatch, tmp_path, state, waited):
    assert _recover_with(monkeypatch, tmp_path, state, waited) == []


@pytest.mark.parametrize(
    ("browser_opt", "executable", "browser", "profile"),
    [
        (None, None, None, "chrome-teams"),
        ("chrome", None, "chrome", "chrome-teams"),
        ("edge", None, "edge", "edge-teams"),
        ("/opt/my-browser", "/opt/my-browser", None, "chrome-teams"),
    ],
)
def test_browser_setting(monkeypatch, tmp_path, browser_opt, executable, browser, profile):
    from pathlib import Path

    from m365_cli.backends.browser import wsl
    from m365_cli.core.config import Settings

    monkeypatch.setattr(wsl, "is_wsl", lambda: False)
    config = AppContext(Settings(data_dir=tmp_path, browser=browser_opt))._browser()
    assert config.executable == (Path(executable) if executable else None)
    assert config.browser == browser
    assert config.profile_dir == tmp_path / profile
    assert config.window == "minimized"


def test_app_context_shares_one_browser_without_deadlock(tmp_path):
    from m365_cli.core.config import Settings

    ctx = AppContext(Settings(data_dir=tmp_path))
    try:
        assert ctx.outlook_web.browser is ctx.teams.browser
        assert ctx.outlook_web.browser is ctx.browser
    finally:
        ctx.close()


def test_config_legacy_aliases_and_validation(tmp_path):
    from m365_cli.core.config import Settings

    legacy = tmp_path / "legacy.toml"
    legacy.write_text(
        'backend = "outlook"\n'
        'teams_browser = "edge"\n'
        "teams_port = 9333\n"
        f'teams_profile_dir = "{tmp_path.as_posix()}/p"\n'
        'teams_window = "offscreen"\n',
        encoding="utf-8",
    )
    loaded = Settings.load(legacy)
    assert loaded.backend == "web"
    assert loaded.browser == "edge"
    assert loaded.browser_port == 9333
    assert loaded.browser_profile_dir == tmp_path / "p"
    assert loaded.browser_window == "offscreen"

    both = tmp_path / "both.toml"
    both.write_text('teams_browser = "edge"\nbrowser = "chrome"\n', encoding="utf-8")
    assert Settings.load(both).browser == "chrome"

    bad_hours = tmp_path / "bad.toml"
    bad_hours.write_text("work_hours = [17, 8]\n", encoding="utf-8")
    with pytest.raises(InvalidInputError, match="work_hours"):
        Settings.load(bad_hours)

    unknown = tmp_path / "unknown.toml"
    unknown.write_text("not_a_key = 1\n", encoding="utf-8")
    with pytest.raises(InvalidInputError):
        Settings.load(unknown)


def test_browser_candidates_only_of_the_chosen_browser(monkeypatch):
    from m365_cli.backends.browser import session, wsl

    monkeypatch.setattr(session.os, "name", "posix")
    monkeypatch.setattr(session.sys, "platform", "linux")
    monkeypatch.setattr(wsl, "is_wsl", lambda: False)
    monkeypatch.setattr(session.shutil, "which", lambda name: "/usr/bin/" + name)
    assert [p.name for p in session.browser_candidates("edge")] == ["microsoft-edge", "microsoft-edge-stable"]
    names = [p.name for p in session.browser_candidates()]
    assert (names[0], names[-1]) == ("google-chrome", "microsoft-edge-stable")


def test_wsl_nat_vs_mirrored_bridge_and_profile_translation(monkeypatch, tmp_path):
    from pathlib import Path

    from m365_cli.backends.browser import session, wsl

    monkeypatch.setattr(wsl, "is_wsl", lambda: True)
    win_chrome = Path("/mnt/c/Program Files/Google/Chrome/Application/chrome.exe")
    wrapper = tmp_path / "m365-chrome"
    wrapper.write_text('#!/usr/bin/env bash\nexec "/mnt/c/.../chrome.exe" "$@"\n', encoding="utf-8")
    elf = tmp_path / "linux-chrome"
    elf.write_bytes(b"\x7fELF\x02\x01")

    assert wsl.is_windows_browser(win_chrome)
    assert wsl.is_windows_browser(wrapper)
    assert not wsl.is_windows_browser(elf)

    monkeypatch.setattr(wsl, "networking_mode", lambda: "mirrored")
    assert not wsl.needs_bridge(win_chrome)
    assert not wsl.needs_bridge(wrapper)

    monkeypatch.setattr(wsl, "networking_mode", lambda: "nat")
    assert wsl.needs_bridge(win_chrome)
    assert wsl.needs_bridge(wrapper)
    assert not wsl.needs_bridge(elf)

    launched: list[list[str]] = []
    monkeypatch.setattr(session.subprocess, "Popen", lambda args, **kw: launched.append(args))
    monkeypatch.setattr(Path, "exists", lambda self: True)
    monkeypatch.setattr(Path, "mkdir", lambda self, **kw: None)
    browser = Browser(
        BrowserConfig(
            port=9222,
            profile_dir=Path("/mnt/c/Users/domin/AppData/Local/m365-cli/chrome-teams"),
            executable=win_chrome,
        )
    )
    browser.start("https://app.example/")
    assert r"--user-data-dir=C:\Users\domin\AppData\Local\m365-cli\chrome-teams" in launched[0]


def test_cli_lazy_group_lists_and_resolves_features_on_demand(monkeypatch):
    from typer.testing import CliRunner

    from m365_cli import cli as cli_module

    built: list[str] = []
    real_discover = cli_module.discover_features

    def spy_discover(settings):
        features = real_discover(settings)
        wrapped = []
        for feat in features:
            if feat.build_cli:
                orig = feat.build_cli

                def wrap(get_ctx, _orig=orig, _name=feat.name):
                    built.append(_name)
                    return _orig(get_ctx)

                wrapped.append(type(feat)(name=feat.name, help=feat.help, build_cli=wrap))
            else:
                wrapped.append(feat)
        return wrapped

    monkeypatch.setattr(cli_module, "discover_features", spy_discover)
    app = cli_module.build_app()
    runner = CliRunner()
    help_out = runner.invoke(app, ["--help"])
    assert help_out.exit_code == 0 and "mail" in help_out.output and "teams" in help_out.output
    assert built == []
    mail_help = runner.invoke(app, ["mail", "--help"])
    assert mail_help.exit_code == 0 and "list" in mail_help.output
    assert built == ["mail"]


def test_browser_ensure_open_starts_all_urls_together(monkeypatch, tmp_path):
    browser = Browser(BrowserConfig(port=1, profile_dir=tmp_path, window="normal"))
    started: list[tuple[str, ...]] = []
    monkeypatch.setattr(browser, "tabs", lambda: None)
    monkeypatch.setattr(browser, "start", lambda *urls: started.append(urls))
    monkeypatch.setattr(browser, "wait_for_tabs", lambda: [{"webSocketDebuggerUrl": "ws://tab"}])
    browser.ensure_open("https://outlook.cloud.microsoft/", "https://teams.cloud.microsoft/")
    assert started == [("https://outlook.cloud.microsoft/", "https://teams.cloud.microsoft/")]


def test_outlook_persisted_profile_meta_reused_across_sessions(monkeypatch, tmp_path):
    from m365_cli.backends.outlook_web.session import OutlookWebSession
    from m365_cli.core.refs import RefStore

    store = RefStore(tmp_path / "refs.sqlite3")
    try:
        s1 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        calls1: list[str] = []

        def fake_rest(path: str, **kwargs):
            calls1.append(path)
            if "mailboxsettings" in path:
                return {"TimeZone": "Central Europe Standard Time"}
            return {"DisplayName": "Alex", "EmailAddress": "alex@example.com"}

        monkeypatch.setattr(s1, "rest", fake_rest)
        assert s1.timezone() == "Central Europe Standard Time"
        assert s1.me() == ("Alex", "alex@example.com")
        assert len(calls1) == 2

        s2 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        monkeypatch.setattr(s2, "rest", lambda *a, **k: (_ for _ in ()).throw(AssertionError("hit network")))
        assert s2.timezone() == "Central Europe Standard Time"
        assert s2.me() == ("Alex", "alex@example.com")
    finally:
        store.close()


def test_outlook_folders_batches_subfolders_by_level_and_persists(monkeypatch, tmp_path):
    from m365_cli.backends.outlook_web.session import OutlookWebSession
    from m365_cli.core.refs import RefStore

    store = RefStore(tmp_path / "refs.sqlite3")
    try:
        s1 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        many_calls: list[list[str]] = []

        def fake_pages(path: str, **kwargs):
            yield {"Id": "f1", "DisplayName": "Inbox", "ChildFolderCount": 1, "WellKnownName": "inbox"}
            yield {"Id": "f2", "DisplayName": "Archive", "ChildFolderCount": 1, "WellKnownName": "archive"}

        def fake_many(calls, **kwargs):
            many_calls.append([p for p, *_ in calls])
            return [
                {"value": [{"Id": "f1a", "DisplayName": "Alerts", "ChildFolderCount": 0}]},
                {"value": [{"Id": "f2a", "DisplayName": "2026", "ChildFolderCount": 0}]},
            ]

        monkeypatch.setattr(s1, "rest_pages", fake_pages)
        monkeypatch.setattr(s1, "rest_many", fake_many)
        paths = [f["path"] for f in s1.folders()]
        assert paths == ["Inbox", "Archive", "Inbox/Alerts", "Archive/2026"]
        assert len(many_calls) == 1 and len(many_calls[0]) == 2

        s2 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        monkeypatch.setattr(
            s2, "rest_pages", lambda *a, **k: (_ for _ in ()).throw(AssertionError("hit network"))
        )
        assert [f["path"] for f in s2.folders()] == paths
    finally:
        store.close()


def test_outlook_resolve_many_batches_names_and_skips_direct_emails(monkeypatch, tmp_path):
    from m365_cli.backends.outlook_web.session import OutlookWebSession

    session = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path))
    batched: list[list[str]] = []

    def fake_many(calls, **kwargs):
        batched.append([p for p, *_ in calls])
        return [
            {"value": [{"DisplayName": "Jana", "EmailAddresses": [{"Address": "jana@example.com"}]}]},
            {"value": [{"DisplayName": "Petr", "EmailAddresses": [{"Address": "petr@example.com"}]}]},
        ]

    monkeypatch.setattr(session, "rest_many", fake_many)
    out = session.resolve_many(["direct@example.com", "Jana", "Eva <eva@example.com>", "Petr"])
    assert out == [
        ("direct@example.com", "direct@example.com"),
        ("Jana", "jana@example.com"),
        ("Eva", "eva@example.com"),
        ("Petr", "petr@example.com"),
    ]
    assert len(batched) == 1 and len(batched[0]) == 2


def test_post_is_not_replayed_on_disconnect_or_batch_timeout(monkeypatch, tmp_path):
    fresh = _Ws()
    app, started = _app(monkeypatch, tmp_path, [_Ws("closed"), fresh])
    assert app._call({"method": "POST", "path": "/send"}) == {"status": 200}
    assert started == [1]

    app_mid, started_mid = _app(monkeypatch, tmp_path, [_Ws("closed-on-call"), _Ws()])
    with pytest.raises(ConnectionLostError):
        app_mid._call({"method": "POST", "path": "/send"})
    assert started_mid == [] and app_mid._cdp is None

    app_hung, started_hung = _app(monkeypatch, tmp_path, [_Ws("timeout"), _Ws()])
    assert app_hung._call({"method": "POST", "path": "/send"}) == {"status": 200}
    assert started_hung == [1]

    app2 = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    sent_calls: list[str] = []
    monkeypatch.setattr(
        app2,
        "_call_many",
        lambda payloads, *, limit=6: [{"status": 0, "error": "timeout", "timeout": True}],
    )
    monkeypatch.setattr(app2, "_send", lambda **kw: sent_calls.append(str(kw["path"])) or {"ok": True})
    with pytest.raises(BackendUnavailableError, match="timeout"):
        app2._send_many([{"service": "self", "path": "/attach", "method": "POST"}])
    assert sent_calls == []

    monkeypatch.setattr(
        app2,
        "_call_many",
        lambda payloads, *, limit=6: [{"status": 0, "error": "no-token x"}],
    )
    assert app2._send_many([{"service": "self", "path": "/attach", "method": "POST"}]) == [{"ok": True}]
    assert sent_calls == ["/attach"]


def test_call_many_scales_cdp_timeout_with_batch_size(monkeypatch, tmp_path):
    app = _App(BrowserConfig(port=1, profile_dir=tmp_path))
    timeouts: list[float] = []

    def fake_eval(expr: str, *, cdp_timeout: float, retry_disconnect: bool = True):
        timeouts.append(cdp_timeout)
        return [{"status": 200}] * 24

    monkeypatch.setattr(app, "_eval_hook", fake_eval)
    app._call_many([{"path": f"/{i}", "timeoutMs": 25_000} for i in range(24)], limit=6)
    assert timeouts == [110.0]


def test_outlook_clears_persisted_meta_on_account_switch(monkeypatch, tmp_path):
    from m365_cli.backends.outlook_web.session import OUTLOOK_AUD, OutlookWebSession
    from m365_cli.core.refs import RefStore

    store = RefStore(tmp_path / "refs.sqlite3")
    try:
        s1 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        s1._is_ready({"me": {"upn": "a@example.com"}, "bearers": {OUTLOOK_AUD: 3600}})
        monkeypatch.setattr(s1, "rest", lambda p, **k: {"TimeZone": "UTC"})
        assert s1.timezone() == "UTC"

        s2 = OutlookWebSession(BrowserConfig(port=1, profile_dir=tmp_path / "prof"), meta=store)
        s2._is_ready({"me": {"upn": "b@example.com"}, "bearers": {OUTLOOK_AUD: 3600}})
        monkeypatch.setattr(s2, "rest", lambda p, **k: {"TimeZone": "Central Europe Standard Time"})
        assert s2.timezone() == "Central Europe Standard Time"
    finally:
        store.close()


def test_wsl_helpers_handle_subprocess_timeout(monkeypatch):
    import subprocess

    from m365_cli.backends.browser import wsl

    wsl.networking_mode.cache_clear()
    wsl.windows_local_appdata.cache_clear()
    monkeypatch.setattr(wsl, "is_wsl", lambda: True)
    monkeypatch.setattr(wsl.shutil, "which", lambda name: f"/usr/bin/{name}")
    monkeypatch.setattr(wsl.Path, "exists", lambda self: True)

    def boom(*args, **kwargs):
        raise subprocess.TimeoutExpired(cmd="x", timeout=1)

    monkeypatch.setattr(wsl.subprocess, "run", boom)
    try:
        assert wsl.networking_mode() == "nat"
        assert wsl.windows_local_appdata() is None
    finally:
        wsl.networking_mode.cache_clear()
        wsl.windows_local_appdata.cache_clear()


def test_connect_tab_reuses_matching_login_tabs_without_opening_extras(monkeypatch, tmp_path):
    browser = Browser(BrowserConfig(port=1, profile_dir=tmp_path, window="normal"))
    opened: list[str] = []
    tabs = [
        {
            "url": "https://login.microsoftonline.com/oauth2?redirect_uri=https%3A%2F%2Foutlook.cloud.microsoft%2F",
            "webSocketDebuggerUrl": "ws://tab-outlook",
        },
        {
            "url": "https://login.microsoftonline.com/oauth2?redirect_uri=https%3A%2F%2Fteams.cloud.microsoft%2F",
            "webSocketDebuggerUrl": "ws://tab-teams",
        },
    ]
    connected: list[str] = []
    monkeypatch.setattr(browser, "tabs", lambda: tabs)
    monkeypatch.setattr(browser, "open_tab", lambda url, **k: opened.append(url) or tabs[0])
    monkeypatch.setattr(browser, "open_cdp", lambda ws: connected.append(ws) or ws)
    browser.connect_tab("https://outlook.cloud.microsoft/mail/", ("outlook.cloud.microsoft",), app="Outlook")
    browser.connect_tab("https://teams.cloud.microsoft/", ("teams.cloud.microsoft",), app="Teams")
    browser.connect_tab("https://outlook.cloud.microsoft/mail/", ("outlook.cloud.microsoft",), app="Outlook")
    assert connected == ["ws://tab-outlook", "ws://tab-teams", "ws://tab-outlook"] and opened == []
