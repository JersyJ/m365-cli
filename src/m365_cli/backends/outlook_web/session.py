from __future__ import annotations

import json
import re
import threading
import time
import urllib.parse
from collections.abc import Callable, Iterator, Sequence
from datetime import UTC, datetime
from typing import Any, ClassVar

from m365_cli.backends.browser.session import PageSession
from m365_cli.core.errors import BackendUnavailableError, InvalidInputError, M365Error, NotFoundError

OUTLOOK_URL = "https://outlook.cloud.microsoft/mail/"
OUTLOOK_HOSTS = ("outlook.cloud.microsoft", "outlook.office.com", "outlook.office365.com")
OUTLOOK_AUD = "https://outlook.office.com"
REST = "/api/beta"
_FOLDER_TTL = 600
_PROFILE_META_TTL = 6 * 3600
_WALL_TIME = re.compile(r"^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})")


class OutlookAuthError(BackendUnavailableError):
    """Outlook on the web refused the session (expired or missing sign-in, or no access)."""


class OutlookApiError(M365Error):
    """Outlook on the web answered with an unexpected status or an error message."""

    def __init__(self, message: str, status: int = 0) -> None:
        """Store the HTTP status next to the message."""
        super().__init__(message)
        self.status = status


def rest_id(ews_id: str) -> str:
    """REST form of an Exchange item id (URL-safe base64)."""
    return ews_id.replace("/", "-").replace("+", "_")


def ews_id(rest: str) -> str:
    """Exchange (service.svc) form of a REST item id."""
    return rest.replace("-", "/").replace("_", "+")


def from_utc(value: str | None) -> datetime | None:
    """A UTC timestamp of the API ('2026-11-17T08:22:45Z') as naive local time."""
    if not value:
        return None
    parsed = datetime.fromisoformat(value.replace("Z", "+00:00"))
    return (parsed if parsed.tzinfo else parsed.replace(tzinfo=UTC)).astimezone().replace(tzinfo=None)


def to_utc(value: datetime) -> str:
    """Naive local time as an API UTC timestamp."""
    return value.astimezone(UTC).strftime("%Y-%m-%dT%H:%M:%SZ")


def from_wall(value: dict[str, Any] | None) -> datetime | None:
    """An API date-time-with-zone object, read in the mailbox time zone, as a naive wall-clock time."""
    m = _WALL_TIME.match(str((value or {}).get("DateTime", "")))
    return datetime.fromisoformat(m.group(1)) if m else None


def wall(value: datetime, zone: str) -> dict[str, str]:
    """Naive wall-clock time in the mailbox time zone as an API date-time-with-zone object."""
    return {"DateTime": value.strftime("%Y-%m-%dT%H:%M:%S"), "TimeZone": zone}


def quote(value: str) -> str:
    """Quote a value for a single-quoted OData string literal."""
    return value.replace("'", "''")


def person_addresses(person: dict[str, Any]) -> list[str]:
    """Email addresses on an Outlook people record."""
    return [str(e["Address"]) for e in person.get("EmailAddresses") or [] if e.get("Address")]


def recipient_name(recipient: dict[str, Any] | None) -> str:
    """Display name (or email fallback) of an Outlook recipient/attendee object."""
    address = (recipient or {}).get("EmailAddress") or {}
    return str(address.get("Name") or address.get("Address") or "")


def recipient_address(recipient: dict[str, Any] | None) -> str:
    """Email address of an Outlook recipient/attendee object."""
    return str(((recipient or {}).get("EmailAddress") or {}).get("Address") or "")


class OutlookWebSession(PageSession):
    """Calls the Outlook REST API (/api/beta) and Outlook on the web's service.svc from inside its tab.

    Item ids are immutable ids (they survive moves and sending). Event times are read and written in
    the mailbox time zone; message timestamps come as UTC and are turned into local time.
    """

    app: ClassVar[str] = "Outlook"
    url: ClassVar[str] = OUTLOOK_URL
    hosts: ClassVar[tuple[str, ...]] = OUTLOOK_HOSTS
    auth_error: ClassVar[type[BackendUnavailableError]] = OutlookAuthError

    def __init__(self, *args: Any, meta: Any = None, **kwargs: Any) -> None:
        """Remember the browser settings; nothing starts before the first call."""
        super().__init__(*args, **kwargs)
        self._cache: dict[str, Any] = {}
        self._cache_lock = threading.Lock()
        self._meta = meta
        self._account = str(meta.get_meta(self._account_key()) or "").lower() if meta is not None else ""

    def _meta_prefix(self) -> str:
        return f"outlook:{self.browser.config.profile_dir}:"

    def _account_key(self) -> str:
        return f"{self._meta_prefix()}account"

    def _meta_key(self, key: str) -> str:
        return f"{self._meta_prefix()}{self._account}:{key}"

    def clear_cache(self) -> None:
        """Drop in-memory and persisted metadata for this browser profile."""
        with self._cache_lock:
            self._cache.clear()
        if self._meta is not None:
            self._meta.clear_meta(self._meta_prefix())

    def _sync_account(self, state: dict[str, Any]) -> None:
        upn = str((state.get("me") or {}).get("upn") or "").lower()
        if not upn or upn == self._account:
            return
        if self._account:
            self.clear_cache()
        self._account = upn
        if self._meta is not None:
            self._meta.set_meta(self._account_key(), upn, ttl=_PROFILE_META_TTL)

    def login(self, *, wait: float = 180, on_prompt: Callable[[], None] | None = None) -> dict[str, Any]:
        """Sign in interactively and clear stale cached account metadata for this profile."""
        self.clear_cache()
        self._account = ""
        state = super().login(wait=wait, on_prompt=on_prompt)
        self._sync_account(state)
        return state

    def _load_persisted(self, key: str, *, ttl: float | None = None) -> Any:
        if self._meta is None:
            return None
        val = self._meta.get_meta(self._meta_key(key))
        if val is not None:
            parsed = tuple(val) if key == "me" and isinstance(val, list) else val
            with self._cache_lock:
                self._cache[key] = (time.monotonic(), parsed) if ttl is not None else parsed
            return parsed
        return None

    def _save_persisted(self, key: str, value: Any, ttl: float) -> None:
        if self._meta is not None:
            self._meta.set_meta(self._meta_key(key), value, ttl=ttl)

    def _cached[T](
        self,
        key: str,
        loader: Callable[[], T],
        *,
        ttl: float | None = None,
        persist_ttl: float | None = None,
        refresh: bool = False,
    ) -> T:
        if not refresh:
            with self._cache_lock:
                if key in self._cache:
                    if ttl is None:
                        return self._cache[key]
                    ts, value = self._cache[key]
                    if time.monotonic() - ts < ttl:
                        return value
            if persist_ttl is not None and (saved := self._load_persisted(key, ttl=ttl)) is not None:
                return saved
        value = loader()
        with self._cache_lock:
            self._cache[key] = (time.monotonic(), value) if ttl is not None else value
        if persist_ttl is not None:
            self._save_persisted(key, value, persist_ttl)
        return value

    def warm_profile(self) -> None:
        """Fetch uncached timezone and primary mailbox identity together in one batched call."""
        with self._cache_lock:
            need_tz = "tz" not in self._cache
            need_me = "me" not in self._cache
        if need_tz and self._load_persisted("tz") is not None:
            need_tz = False
        if need_me and self._load_persisted("me") is not None:
            need_me = False
        calls: list[tuple[str, str, Any, str | None]] = []
        if need_tz:
            calls.append(("/mailboxsettings?$select=TimeZone", "GET", None, None))
        if need_me:
            calls.append(("", "GET", None, None))
        if not calls:
            return
        replies = self.rest_many(calls)
        idx = 0
        tz_val: str | None = None
        me_val: tuple[str, str] | None = None
        with self._cache_lock:
            if need_tz:
                tz_val = str((replies[idx] or {}).get("TimeZone") or "UTC")
                self._cache["tz"] = tz_val
                idx += 1
            if need_me:
                reply = replies[idx] or {}
                me_val = (
                    str(reply.get("DisplayName") or ""),
                    str(reply.get("EmailAddress") or "").lower(),
                )
                self._cache["me"] = me_val
        if tz_val is not None:
            self._save_persisted("tz", tz_val, _PROFILE_META_TTL)
        if me_val is not None:
            self._save_persisted("me", me_val, _PROFILE_META_TTL)

    def _is_ready(self, state: dict[str, Any]) -> bool:
        ready = bool(state.get("me")) and OUTLOOK_AUD in (state.get("bearers") or {})
        if ready:
            self._sync_account(state)
        return ready

    def _api_error(self, message: str, status: int) -> M365Error:
        return OutlookApiError(message, status)

    def _error_detail(self, text: str) -> str:
        return _error_text(text)

    def _http_error(self, status: int, text: str, method: str, path: str) -> M365Error:
        if status == 400:
            where = f"{method} {path.split('?', 1)[0]}"
            return InvalidInputError(f"Outlook rejected {where}: {_error_text(text)}")
        if status == 404:
            where = f"{method} {path.split('?', 1)[0]}"
            return NotFoundError(
                f"Outlook item not found ({_error_text(text) or where}); list again to get current refs."
            )
        return super()._http_error(status, text, method, path)

    def request(
        self,
        path: str,
        *,
        method: str = "GET",
        body: Any = None,
        headers: dict[str, str] | None = None,
        binary: bool = False,
        raw: bytes | None = None,
        token: bool = True,
        service: str = "self",
    ) -> Any:
        """Call a path on the Outlook origin with the Outlook token; parsed JSON (or bytes with `binary`)."""
        return self._send(
            service=service,
            path=path,
            method=method,
            body=body,
            auth=[OUTLOOK_AUD] if token else [],
            headers=headers,
            binary=binary,
            raw=raw,
        )

    @staticmethod
    def _rest_headers(*, mailbox: str | None, timezone: str | None, text: bool) -> dict[str, str]:
        prefer = [
            'IdType="ImmutableId"',
            f'outlook.timezone="{timezone or "UTC"}"',
            f'outlook.body-content-type="{"text" if text else "html"}"',
        ]
        headers = {"Prefer": ", ".join(prefer)}
        if mailbox:
            headers["X-AnchorMailbox"] = f"SMTP:{mailbox}"
        return headers

    def rest(
        self,
        path: str,
        *,
        method: str = "GET",
        body: Any = None,
        mailbox: str | None = None,
        timezone: str | None = None,
        text: bool = False,
        binary: bool = False,
    ) -> Any:
        """Outlook REST call; `path` follows /me (or /users/{mailbox} for another mailbox)."""
        return self.request(
            **self._rest_spec(
                path, method=method, body=body, mailbox=mailbox, timezone=timezone, text=text, binary=binary
            )
        )

    def rest_many(
        self,
        calls: Sequence[tuple[str, str, Any, str | None]],
        *,
        timezone: str | None = None,
        text: bool = False,
    ) -> list[Any]:
        """Run Outlook REST calls concurrently inside the tab: (path, method, body, mailbox)."""
        specs = [
            {
                "service": "self",
                "auth": [OUTLOOK_AUD],
                **self._rest_spec(
                    path, method=method, body=body, mailbox=mailbox, timezone=timezone, text=text
                ),
            }
            for path, method, body, mailbox in calls
        ]
        return self._send_many(specs)

    def _rest_spec(
        self,
        path: str,
        *,
        method: str = "GET",
        body: Any = None,
        mailbox: str | None = None,
        timezone: str | None = None,
        text: bool = False,
        binary: bool = False,
    ) -> dict[str, Any]:
        who = f"/users/{urllib.parse.quote(mailbox)}" if mailbox else "/me"
        headers = self._rest_headers(mailbox=mailbox, timezone=timezone, text=text)
        if body is not None:
            headers["Content-Type"] = "application/json"
        return {
            "path": f"{REST}{who}{path}",
            "method": method,
            "body": body,
            "headers": headers,
            "binary": binary,
        }

    def upload(self, upload_url: str, data: bytes) -> None:
        """Upload bytes to an upload session in chunks (the URL carries its own token)."""
        parts = urllib.parse.urlsplit(upload_url)
        service = "self" if parts.hostname in OUTLOOK_HOSTS else f"https://{parts.hostname}"
        self._upload_chunks(upload_url, data, service=service)

    def rest_pages(
        self, path: str, *, max_items: int, mailbox: str | None = None, **kwargs: Any
    ) -> Iterator[dict[str, Any]]:
        """Yield items of a listing lazily, following `@odata.nextLink` up to `max_items`."""
        yielded = 0
        headers = self._rest_headers(
            mailbox=mailbox, timezone=kwargs.get("timezone"), text=bool(kwargs.get("text"))
        )
        page = self.rest(path, mailbox=mailbox, **kwargs) or {}
        while True:
            for item in page.get("value", []):
                yield item
                yielded += 1
                if yielded >= max_items:
                    return
            link = page.get("@odata.nextLink")
            if not link:
                return
            parts = urllib.parse.urlsplit(link)
            next_path = f"{parts.path}?{parts.query}" if parts.query else parts.path
            page = self.request(next_path, headers=headers) or {}

    def svc(self, action: str, body: dict[str, Any], *, mailbox: str | None = None) -> dict[str, Any]:
        """Run one Outlook on the web service.svc action; returns its first response message."""
        request = {
            "__type": f"{action}JsonRequest:#Exchange",
            "Header": {
                "__type": "JsonRequestHeaders:#Exchange",
                "RequestServerVersion": "V2018_01_08",
                "TimeZoneContext": {
                    "__type": "TimeZoneContext:#Exchange",
                    "TimeZoneDefinition": {
                        "__type": "TimeZoneDefinitionType:#Exchange",
                        "Id": self.timezone(),
                    },
                },
            },
            "Body": {"__type": f"{action}Request:#Exchange", **body},
        }
        reply = self.svc_raw(action, request, mailbox=mailbox) or {}
        answer = reply.get("Body") or {}
        items = (answer.get("ResponseMessages") or {}).get("Items") or []
        if not items:
            detail = answer.get("FaultMessage") or answer.get("ExceptionName") or "no answer"
            raise OutlookApiError(f"Outlook could not run {action}: {detail}")
        first = items[0]
        if first.get("ResponseClass") == "Error":
            raise OutlookApiError(
                f"Outlook could not run {action}: {first.get('MessageText') or first.get('ResponseCode')}"
            )
        return first

    def svc_raw(self, action: str, request: Any, *, mailbox: str | None = None) -> Any:
        """Send a raw service.svc request body; returns the parsed answer."""
        headers = {
            "Action": action,
            "Content-Type": "application/json; charset=utf-8",
            "Prefer": 'IdType="ImmutableId"',
            "x-req-source": "Mail",
        }
        if mailbox:
            headers["X-AnchorMailbox"] = f"SMTP:{mailbox}"
        return self.request(
            f"/owa/service.svc?action={action}&app=Mail", method="POST", body=request, headers=headers
        )

    def cloud_settings(self, names: str, *, account: bool = False) -> list[dict[str, Any]]:
        """Outlook cloud settings by name (signature names; with `account`, one signature's content)."""
        path = "/ows/v1/OutlookCloudSettings/settings/" + ("account" if account else "")
        headers = {"x-islargesetting": "true"} if account else {}
        reply = self.request(f"{path}?settingname={urllib.parse.quote(names)}", headers=headers)
        return [s for s in reply if isinstance(s, dict)] if isinstance(reply, list) else []

    def user_options(self) -> dict[str, Any]:
        """Outlook on the web user options (compose font and more), cached."""
        return self._cached(
            "options",
            lambda: (self.svc_raw("GetOwaUserConfiguration", {}) or {}).get("UserOptions") or {},
            persist_ttl=_PROFILE_META_TTL,
        )

    def cached_setting[T](self, key: str, loader: Callable[[], T]) -> T:
        """Cache a rarely-changing Outlook account setting in memory and for 6 hours on disk."""
        return self._cached(key, loader, persist_ttl=_PROFILE_META_TTL)

    def timezone(self) -> str:
        """The mailbox time zone (Windows name, e.g. 'Central Europe Standard Time'), cached."""
        return self._cached(
            "tz",
            lambda: (self.rest("/mailboxsettings?$select=TimeZone") or {}).get("TimeZone") or "UTC",
            persist_ttl=_PROFILE_META_TTL,
        )

    def me(self) -> tuple[str, str]:
        """(display name, primary address) of the signed-in user, cached."""

        def load() -> tuple[str, str]:
            reply = self.rest("") or {}
            return str(reply.get("DisplayName") or ""), str(reply.get("EmailAddress") or "").lower()

        return self._cached("me", load, persist_ttl=_PROFILE_META_TTL)

    def folders(self, mailbox: str | None = None, *, refresh: bool = False) -> list[dict[str, Any]]:
        """Mail folders of a mailbox with their path ('Inbox/Alerts'), cached for 10 minutes."""

        def load() -> list[dict[str, Any]]:
            select = "$top=250&$select=Id,DisplayName,ChildFolderCount,WellKnownName"
            found: list[dict[str, Any]] = []
            frontier: list[tuple[str, str]] = [("/mailfolders", "")]
            while frontier and len(found) < 2000:
                if len(frontier) == 1:
                    path, prefix = frontier[0]
                    batches = [
                        (prefix, list(self.rest_pages(f"{path}?{select}", max_items=2000, mailbox=mailbox)))
                    ]
                else:
                    replies = self.rest_many([(f"{p}?{select}", "GET", None, mailbox) for p, _ in frontier])
                    batches = []
                    for (path, prefix), page in zip(frontier, replies, strict=True):
                        items = list((page or {}).get("value") or [])
                        if (page or {}).get("@odata.nextLink"):
                            items = list(self.rest_pages(f"{path}?{select}", max_items=2000, mailbox=mailbox))
                        batches.append((prefix, items))
                next_frontier: list[tuple[str, str]] = []
                for prefix, items in batches:
                    for f in items:
                        label = (
                            f"{prefix}/{f.get('DisplayName')}" if prefix else str(f.get("DisplayName") or "")
                        )
                        found.append(
                            {**f, "WellKnownName": str(f.get("WellKnownName") or "").lower(), "path": label}
                        )
                        if f.get("ChildFolderCount"):
                            next_frontier.append((f"/mailfolders/{f['Id']}/childfolders", label))
                frontier = next_frontier
            return found

        return self._cached(
            f"folders|{mailbox or ''}", load, ttl=_FOLDER_TTL, persist_ttl=_FOLDER_TTL, refresh=refresh
        )

    def shared_mailboxes(self) -> list[tuple[str, str]]:
        """(display name, address) of the other mailboxes added to Outlook on the web, cached."""

        def load() -> list[tuple[str, str]]:
            reply = self.svc_raw("GetOtherMailboxConfiguration", {}) or {}
            return [
                (
                    str(e.get("DisplayName") or e.get("PrincipalSMTPAddress")),
                    str(e["PrincipalSMTPAddress"]).lower(),
                )
                for e in reply.get("OtherMailboxEntries") or []
                if e.get("PrincipalSMTPAddress")
            ]

        return self._cached("shared", load)

    def mailbox(self, name: str | None) -> str | None:
        """Address of another mailbox given by address or (part of its) name; None for your own."""
        key = (name or "").strip().lower()
        if not key or key == self.me()[1]:
            return None
        if "@" in key:
            return key
        boxes = self.shared_mailboxes()
        found = [a for n, a in boxes if n.lower() == key] or [a for n, a in boxes if key in n.lower()]
        if len(found) == 1:
            return found[0]
        known = ", ".join(f"{n} <{a}>" for n, a in boxes) or "none"
        raise NotFoundError(f"No unique mailbox {name!r}. Mailboxes: {known}.")

    def find_people(self, query: str, *, top: int = 10) -> list[dict[str, Any]]:
        """People matching a name or address (your contacts and the directory), best first."""
        search = urllib.parse.quote(f'"{query.replace(chr(34), "")}"')
        reply = self.rest(f"/people?$search={search}&$top={top}") or {}
        return list(reply.get("value", []))

    @staticmethod
    def _direct_address(value: str) -> tuple[str, str] | None:
        text = value.strip()
        m = re.match(r"^(.*?)\s*<([^<>@\s]+@[^<>\s]+)>$", text)
        if m:
            return m.group(1).strip() or m.group(2), m.group(2)
        return (text, text) if "@" in text else None

    @staticmethod
    def _pick_person(text: str, candidates: list[dict[str, Any]]) -> tuple[str, str] | None:
        people = [p for p in candidates if person_addresses(p)]
        exact = [p for p in people if str(p.get("DisplayName", "")).lower() == text.lower()]
        chosen = exact or people
        if len(chosen) != 1:
            return None
        return str(chosen[0].get("DisplayName") or ""), person_addresses(chosen[0])[0]

    def resolve(self, value: str) -> tuple[str, str] | None:
        """(name, address) for an address or a name that matches one person; None when not unique."""
        if direct := self._direct_address(value):
            return direct
        text = value.strip()
        return self._pick_person(text, self.find_people(text)) if text else None

    def resolve_many(self, values: list[str]) -> list[tuple[str, str] | None]:
        """Resolve several addresses or names, batching directory lookups in one `rest_many` call."""
        out: list[tuple[str, str] | None] = [None] * len(values)
        lookup: list[tuple[int, str]] = []
        for idx, value in enumerate(values):
            if direct := self._direct_address(value):
                out[idx] = direct
            elif text := value.strip():
                lookup.append((idx, text))
        if len(lookup) == 1:
            idx, text = lookup[0]
            out[idx] = self._pick_person(text, self.find_people(text))
        elif len(lookup) > 1:
            calls = [
                (
                    f"/people?$search={urllib.parse.quote(f'"{t.replace(chr(34), "")}"')}&$top=10",
                    "GET",
                    None,
                    None,
                )
                for _, t in lookup
            ]
            for (idx, text), reply in zip(lookup, self.rest_many(calls), strict=True):
                out[idx] = self._pick_person(text, list((reply or {}).get("value", [])))
        return out

    def schedules(
        self, addresses: list[str], start: datetime, end: datetime, minutes: int
    ) -> list[tuple[str, str | None]]:
        """Free/busy of people as (address, availability digits or None when not available)."""
        zone = self.timezone()
        body = {
            "Schedules": addresses,
            "StartTime": wall(start, zone),
            "EndTime": wall(end, zone),
            "AvailabilityViewInterval": minutes,
        }
        reply = self.rest("/calendar/getschedule", method="POST", body=body, timezone=zone) or {}
        result = []
        for schedule in reply.get("value", []):
            view = str(schedule.get("AvailabilityView") or "")
            result.append(
                (str(schedule.get("ScheduleId") or ""), None if schedule.get("Error") or not view else view)
            )
        return result

    def immutable_ids(self, ids: list[str], *, mailbox: str | None = None) -> list[str]:
        """Immutable ids for ids that a search returned (search answers with ordinary ids)."""
        if not ids:
            return []
        body = {"InputIds": ids, "SourceIdType": "RestId", "TargetIdType": "RestImmutableEntryId"}
        reply = self.rest("/translateexchangeids", method="POST", body=body, mailbox=mailbox) or {}
        out = [str(r.get("TargetId") or "") for r in reply.get("value", [])]
        return [new or old for new, old in zip(out, ids, strict=False)] if len(out) == len(ids) else ids


def _error_text(text: str) -> str:
    try:
        data = json.loads(text)
    except ValueError:
        return text.strip().replace("\n", " ")[:200]
    if isinstance(data, dict):
        error = data.get("error") or {}
        body = data.get("Body") or {}
        return str(error.get("message") or body.get("FaultMessage") or body.get("ExceptionName") or "")[:300]
    return ""
