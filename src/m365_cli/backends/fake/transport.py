from __future__ import annotations

import base64
import json
import re
import urllib.parse
import uuid
from datetime import datetime, timedelta
from pathlib import Path
from typing import Any

from m365_cli.backends.browser.session import HOOK_VERSION, BrowserConfig
from m365_cli.backends.fake.state import (
    FakeAttachment,
    FakeChat,
    FakeEvent,
    FakeMail,
    FakePerson,
    FakeState,
    FakeTeamsMessage,
    Outgoing,
)
from m365_cli.backends.fake.store import FakeStore
from m365_cli.backends.outlook_web.session import (
    OUTLOOK_AUD,
    OutlookWebSession,
    from_utc,
    from_wall,
    rest_id,
    to_utc,
)
from m365_cli.backends.teams.session import TeamsSession
from m365_cli.core.freebusy import BusyStatus
from m365_cli.core.markup import to_text
from m365_cli.core.timeutil import now
from m365_cli.features.mail.rules import normalize_subject
from m365_cli.features.teams.models import TeamsDraft
from m365_cli.features.teams.store import TeamsStore

_ONE_PIXEL_PNG = bytes.fromhex(
    "89504e470d0a1a0a0000000d4948445200000001000000010806000000"
    "1f15c4890000000d49444154789c6360000002000001e221bc330000000049454e44ae426082"
)
_SHAREPOINT_HOST = "https://example-my.sharepoint.com"
_SHAREPOINT_SITE = f"{_SHAREPOINT_HOST}/personal/alex_example_com"
_CHAT_SERVICE = "https://fake.teams/chat"
_WELL_KNOWN = {
    "inbox": "inbox",
    "sent": "sentitems",
    "drafts": "drafts",
    "deleted": "deleteditems",
    "junk": "junkemail",
}
_WELL_KNOWN_TO_FAKE = {v: k for k, v in _WELL_KNOWN.items()}


def _folder_key(raw: str) -> str:
    key = urllib.parse.unquote(raw).removeprefix("f-").lower()
    return _WELL_KNOWN_TO_FAKE.get(key, key)


_SHOW_AS = {
    BusyStatus.FREE: "Free",
    BusyStatus.TENTATIVE: "Tentative",
    BusyStatus.BUSY: "Busy",
    BusyStatus.OUT_OF_OFFICE: "Oof",
    BusyStatus.WORKING_ELSEWHERE: "WorkingElsewhere",
}
_RESPONSES = {
    "organizer": "Organizer",
    "accepted": "Accepted",
    "tentative": "TentativelyAccepted",
    "declined": "Declined",
    "not responded": "NotResponded",
}
_ACTION_RESPONSE = {"accept": "accepted", "tentativelyaccept": "tentative", "decline": "declined"}
_ACTION_SHOW_AS = {
    "accept": BusyStatus.BUSY,
    "tentativelyaccept": BusyStatus.TENTATIVE,
    "decline": BusyStatus.FREE,
}
_KIND_TO_PRODUCT = {
    "chat": "OneToOneChat",
    "group": "Chat",
    "meeting": "Meeting",
    "channel": "TeamsStandardChannel",
}
_STATUS_TO_PRESENCE = {
    "in a meeting": ("Busy", "InAMeeting"),
    "out of office": ("Oof", "OutOfOffice"),
    "busy": ("Busy", "Busy"),
    "away": ("Away", "Away"),
    "offline": ("Offline", "Offline"),
    "available": ("Available", "Available"),
}


def _json_reply(body: Any, status: int = 200) -> dict[str, Any]:
    return {"status": status, "body": "" if body is None else json.dumps(body, ensure_ascii=False)}


def _binary_reply(data: bytes, status: int = 200) -> dict[str, Any]:
    return {"status": status, "base64": base64.b64encode(data).decode()}


def _box_email(name: str) -> str:
    if "@" in name:
        return name.lower()
    slug = re.sub(r"[^a-z0-9]+", ".", name.lower()).strip(".")
    return f"{slug}@example.com"


def _oid(email: str) -> str:
    return str(uuid.uuid5(uuid.NAMESPACE_DNS, email.lower()))


def _mri(email: str) -> str:
    return f"8:orgid:{_oid(email)}"


def _person_by(state: FakeState, query: str) -> FakePerson | None:
    q = query.strip().lower()
    for p in [state.me, *state.people]:
        if q in (p.name.lower(), p.email.lower(), _mri(p.email)):
            return p
    return None


def _email_obj(state: FakeState, name_or_email: str) -> dict[str, Any]:
    person = _person_by(state, name_or_email)
    if person is not None:
        return {"EmailAddress": {"Name": person.name, "Address": person.email}}
    return {"EmailAddress": {"Name": name_or_email, "Address": name_or_email}}


def _minimal_pdf(text: str) -> bytes:
    """Minimal valid single-page PDF containing `text` so `pypdf` extracts it directly."""
    lines = text.replace("\r\n", "\n").split("\n")
    ops = ["BT", "/F1 12 Tf", "72 720 Td", "14 TL"]
    for i, line in enumerate(lines):
        escaped = line.encode("latin-1", errors="replace").decode("latin-1")
        escaped = escaped.replace("\\", "\\\\").replace("(", "\\(").replace(")", "\\)")
        ops.append(f"({escaped}) Tj" if i == 0 else f"T* ({escaped}) Tj")
    ops.append("ET")
    stream = "\n".join(ops).encode("latin-1")
    objs = [
        b"1 0 obj << /Type /Catalog /Pages 2 0 R >> endobj\n",
        b"2 0 obj << /Type /Pages /Kids [3 0 R] /Count 1 >> endobj\n",
        b"3 0 obj << /Type /Page /Parent 2 0 R /MediaBox [0 0 612 792] "
        b"/Resources << /Font << /F1 4 0 R >> >> /Contents 5 0 R >> endobj\n",
        b"4 0 obj << /Type /Font /Subtype /Type1 /BaseFont /Helvetica >> endobj\n",
        f"5 0 obj << /Length {len(stream)} >> stream\n".encode() + stream + b"\nendstream endobj\n",
    ]
    out = bytearray(b"%PDF-1.4\n")
    offsets = [0]
    for obj in objs:
        offsets.append(len(out))
        out += obj
    xref = len(out)
    out += f"xref\n0 {len(offsets)}\n0000000000 65535 f \n".encode()
    for off in offsets[1:]:
        out += f"{off:010d} 00000 n \n".encode()
    out += f"trailer << /Size {len(offsets)} /Root 1 0 R >>\nstartxref\n{xref}\n%%EOF\n".encode()
    return bytes(out)


def _dummy_config() -> BrowserConfig:
    return BrowserConfig(port=0, profile_dir=Path())


def _not_found(msg: str = "not found") -> dict[str, Any]:
    return _json_reply({"error": {"message": msg}}, 404)


class FakeOutlookWebSession(OutlookWebSession):
    """In-memory Outlook on the web transport backed by `FakeStore` (overrides only `_call` and `status`)."""

    def __init__(self, store: FakeStore) -> None:
        """Bind the fake transport to `store`."""
        super().__init__(_dummy_config())
        self._store = store
        self._deferred: dict[str, datetime] = {}

    def status(self) -> dict[str, Any]:
        """Fake ready status with the Outlook token audience."""
        me = self._store.state.me
        return {
            "version": HOOK_VERSION,
            "bearers": {OUTLOOK_AUD: 3600},
            "me": {"oid": _oid(me.email), "tid": "fake-tid", "name": me.name, "upn": me.email},
        }

    def close(self) -> None:
        """Nothing to disconnect."""

    def _call_many(self, payloads: list[dict[str, Any]], *, limit: int = 6) -> list[dict[str, Any]]:
        return [self._call(p) for p in payloads]

    def _call(self, payload: dict[str, Any]) -> dict[str, Any]:
        method = str(payload.get("method") or "GET").upper()
        parts = urllib.parse.urlsplit(str(payload.get("path") or ""))
        params = urllib.parse.parse_qs(parts.query)
        body = payload.get("body")
        if parts.path.startswith("/owa/service.svc"):
            return self._svc(params.get("action", [""])[0], body or {})
        if parts.path.startswith("/ows/v1/OutlookCloudSettings/"):
            return self._cloud_settings(parts.path, params.get("settingname", [""])[0])
        if parts.path.startswith("/api/beta/"):
            return self._rest_route(method, parts.path.removeprefix("/api/beta"), params, body)
        return _json_reply({"error": {"message": f"Unknown path {parts.path}"}}, 404)

    def _cloud_settings(self, path: str, name: str) -> dict[str, Any]:
        sigs = self._store.state.signatures
        if path.endswith("/account"):
            text = sigs.get(name, "")
            return _json_reply([{"name": name, "value": text}] if text else [])
        mapping = {"roaming_new_signature": "new", "roaming_reply_signature": "reply"}
        key = mapping.get(name, "")
        return _json_reply([{"name": name, "value": key}] if key in sigs else [])

    def _svc(self, action: str, request: dict[str, Any]) -> dict[str, Any]:
        state = self._store.state
        if action == "GetOwaUserConfiguration":
            return _json_reply({"UserOptions": {}})
        if action == "GetOtherMailboxConfiguration":
            entries = [{"DisplayName": m, "PrincipalSMTPAddress": _box_email(m)} for m in state.mailboxes]
            return _json_reply({"OtherMailboxEntries": entries})
        req_body = request.get("Body") or {}
        if action == "GetItem":
            return self._svc_get_item(req_body)
        if action == "UpdateItem":
            return self._svc_update_item(req_body)
        if action == "DeleteItem":
            return self._svc_delete_item(req_body)
        return _json_reply({"Body": {"FaultMessage": f"Unknown action {action}"}}, 400)

    def _svc_get_item(self, body: dict[str, Any]) -> dict[str, Any]:
        state = self._store.state
        item_id = rest_id(str(((body.get("ItemIds") or [{}])[0]).get("Id") or ""))
        if mail := next((m for m in state.mails if m.id == item_id), None):
            item: dict[str, Any] = {}
            if mail.event_id:
                item["AssociatedCalendarItemId"] = {"Id": mail.event_id}
            return _json_reply({"Body": {"ResponseMessages": {"Items": [{"Items": [item]}]}}})
        if ev := next((e for e in state.events if e.id == item_id), None):
            return _json_reply(
                {"Body": {"ResponseMessages": {"Items": [{"Items": [{"MeetingRequestWasSent": ev.sent}]}]}}}
            )
        return _json_reply({"Body": {"ResponseMessages": {"Items": [{"ResponseClass": "Error"}]}}})

    def _svc_update_item(self, body: dict[str, Any]) -> dict[str, Any]:
        send_mode = str(body.get("SendCalendarInvitationsOrCancellations") or "SendToNone")
        change = (body.get("ItemChanges") or [{}])[0]
        event_id = rest_id(str((change.get("ItemId") or {}).get("Id") or ""))
        with self._store.edit() as state:
            ev = next((e for e in state.events if e.id == event_id), None)
            if ev is None:
                return _json_reply({"Body": {"ResponseMessages": {"Items": [{"ResponseClass": "Error"}]}}})
            for upd in change.get("Updates") or []:
                field = (upd.get("Path") or {}).get("FieldURI")
                item = upd.get("Item") or {}
                if field == "RequiredAttendees":
                    ev.required = _attendee_names(item.get("RequiredAttendees"))
                    ev.is_meeting = bool(ev.required or ev.optional or ev.rooms)
                elif field == "OptionalAttendees":
                    ev.optional = _attendee_names(item.get("OptionalAttendees"))
                    ev.is_meeting = bool(ev.required or ev.optional or ev.rooms)
                elif field == "Resources":
                    ev.rooms = _attendee_names(item.get("Resources"))
                    ev.is_meeting = bool(ev.required or ev.optional or ev.rooms)
                elif field == "Start":
                    ev.start = datetime.fromisoformat(str(item["Start"]))
                elif field == "End":
                    ev.end = datetime.fromisoformat(str(item["End"]))
                elif field == "Subject":
                    ev.subject = str(item["Subject"])
                elif field == "EnhancedLocation":
                    ev.location = str((item.get("Location") or {}).get("DisplayName") or "")
            if send_mode == "SendToAllAndSaveCopy":
                ev.sent = True
                recipients = [*ev.required, *ev.optional, *ev.rooms]
                state.outbox.append(
                    Outgoing(
                        at=now(), action="cal_send", item_id=ev.id, summary=ev.subject, recipients=recipients
                    )
                )
            else:
                ev.sent = not ev.is_meeting
        return _json_reply({"Body": {"ResponseMessages": {"Items": [{"ResponseClass": "Success"}]}}})

    def _svc_delete_item(self, body: dict[str, Any]) -> dict[str, Any]:
        ids = {rest_id(str(x.get("Id") or "")) for x in body.get("ItemIds") or []}
        with self._store.edit() as state:
            state.events = [e for e in state.events if e.id not in ids]
        return _json_reply({"Body": {"ResponseMessages": {"Items": [{"ResponseClass": "Success"}]}}})

    def _rest_route(self, method: str, path: str, params: dict[str, list[str]], body: Any) -> dict[str, Any]:
        state = self._store.state
        if path.startswith("/users/"):
            who, _, tail = path.removeprefix("/users/").partition("/")
            owner, sub = urllib.parse.unquote(who).lower(), ("/" + tail if tail else "")
        else:
            owner, sub = "", path.removeprefix("/me")
        mailbox = self._mailbox_name(state, owner)
        exact: dict[str, Any] = {
            "": lambda: _json_reply({"DisplayName": state.me.name, "EmailAddress": state.me.email}),
            "/": lambda: _json_reply({"DisplayName": state.me.name, "EmailAddress": state.me.email}),
            "/mailboxsettings": lambda: _json_reply({"TimeZone": "UTC"}),
            "/people": lambda: self._people(params),
            "/translateexchangeids": lambda: _json_reply(
                {"value": [{"TargetId": i} for i in (body or {}).get("InputIds") or []]}
            ),
            "/calendar/getschedule": lambda: self._schedules(body or {}),
            "/calendarview": lambda: self._calendar_view(owner, params),
        }
        if handler := exact.get(sub):
            return handler()
        prefixes = (
            ("/events", lambda: self._events(method, sub, body)),
            ("/mailfolders", lambda: self._mailfolders(method, sub, mailbox, params)),
            ("/messages", lambda: self._messages(method, sub, mailbox, params, body)),
        )
        for prefix, fn in prefixes:
            if sub.startswith(prefix):
                return fn()
        return _not_found(f"Unknown REST path {sub}")

    @staticmethod
    def _mailbox_name(state: FakeState, owner: str) -> str:
        if not owner or owner == state.me.email.lower():
            return ""
        for name in state.mailboxes:
            if owner in (name.lower(), _box_email(name)):
                return name
        return owner

    def _people(self, params: dict[str, list[str]]) -> dict[str, Any]:
        state = self._store.state
        q = (params.get("$search", [""])[0]).strip('"').lower()
        everyone = [state.me, *state.people]
        matches = [p for p in everyone if q in p.name.lower() or q in p.email.lower()]
        out = [
            {
                "DisplayName": p.name,
                "EmailAddresses": [{"Address": p.email}],
                "JobTitle": p.title,
                "Department": p.department,
                "OfficeLocation": p.office,
                "Phones": [
                    *([] if not p.phone else [{"Type": "Business", "Number": p.phone}]),
                    *([] if not p.mobile else [{"Type": "Mobile", "Number": p.mobile}]),
                ],
            }
            for p in matches
        ]
        return _json_reply({"value": out})

    def _mailfolders(
        self, method: str, sub: str, mailbox: str, params: dict[str, list[str]]
    ) -> dict[str, Any]:
        state = self._store.state
        if sub == "/mailfolders":
            top = [f for f in state.folders if "/" not in f]
            children = {
                p.lower(): sum(f.lower().startswith(p.lower() + "/") for f in state.folders) for p in top
            }
            return _json_reply(
                {
                    "value": [
                        {
                            "Id": f"f-{f.lower()}",
                            "DisplayName": f.title() if f.islower() else f,
                            "WellKnownName": _WELL_KNOWN.get(f.lower(), ""),
                            "ChildFolderCount": children[f.lower()],
                        }
                        for f in top
                    ]
                }
            )
        if m := re.match(r"^/mailfolders/([^/]+)/childfolders$", sub):
            parent = urllib.parse.unquote(m.group(1)).removeprefix("f-")
            subs = [f for f in state.folders if f.lower().startswith(parent + "/")]
            return _json_reply(
                {
                    "value": [
                        {
                            "Id": f"f-{f.lower()}",
                            "DisplayName": f.split("/", 1)[1],
                            "WellKnownName": "",
                            "ChildFolderCount": 0,
                        }
                        for f in subs
                    ]
                }
            )
        if (m := re.match(r"^/mailfolders/(.+)/messages$", sub)) and method == "GET":
            return self._list_messages(mailbox, _folder_key(m.group(1)), params)
        return _not_found(f"Unknown folder path {sub}")

    def _messages(
        self, method: str, sub: str, mailbox: str, params: dict[str, list[str]], body: Any
    ) -> dict[str, Any]:
        if sub == "/messages":
            return (
                self._create_draft(mailbox, body or {})
                if method == "POST"
                else self._list_messages(mailbox, None, params)
            )
        m = re.match(r"^/messages/([^/]+)(?:/(.*))?$", sub)
        if not m:
            return _not_found(f"Unknown message path {sub}")
        mail_id, tail = urllib.parse.unquote(m.group(1)), m.group(2) or ""
        if not tail:
            return self._message_item(method, mail_id, body or {})
        if tail.startswith("attachments"):
            return self._attachments(method, mail_id, tail, body)
        actions = {
            "createreply": lambda: self._create_reply_draft(mail_id, tail),
            "createreplyall": lambda: self._create_reply_draft(mail_id, tail),
            "createforward": lambda: self._create_reply_draft(mail_id, tail),
            "send": lambda: self._send_mail(mail_id),
            "move": lambda: self._move_mail(mail_id, str((body or {}).get("DestinationId") or "")),
        }
        return actions[tail]() if tail in actions else _not_found(f"Unknown message action {tail}")

    def _message_item(self, method: str, mail_id: str, body: dict[str, Any]) -> dict[str, Any]:
        if method == "PATCH":
            return self._patch_message(mail_id, body)
        if method == "DELETE":
            with self._store.edit() as state:
                state.mails = [x for x in state.mails if x.id != mail_id]
            return _json_reply(None, 204)
        mail = next((x for x in self._store.state.mails if x.id == mail_id), None)
        return _json_reply(self._mail_json(self._store.state, mail)) if mail else _not_found()

    def _list_messages(
        self, mailbox: str, folder: str | None, params: dict[str, list[str]]
    ) -> dict[str, Any]:
        state = self._store.state
        flt = params.get("$filter", [""])[0]
        search = (params.get("$search", [""])[0]).strip('"').lower()
        skip = int(params.get("$skip", ["0"])[0])
        top = int(params.get("$top", ["100"])[0])
        items = [
            m
            for m in state.mails
            if m.mailbox == mailbox
            and (folder is None or m.folder.lower() == folder)
            and (not search or search in m.subject.lower() or search in m.body.lower())
            and _match_odata(m, flt)
        ]
        items.sort(key=lambda m: m.received, reverse=True)
        return _json_reply({"value": [self._mail_json(state, m) for m in items[skip : skip + top]]})

    def _mail_json(self, state: FakeState, m: FakeMail) -> dict[str, Any]:
        cls = "IPM.Schedule.Meeting.Request" if m.kind == "meeting" else "IPM.Note"
        ext: list[dict[str, str]] = [{"PropertyId": "String 0x1a", "Value": cls}]
        if m.protected:
            ext.append(
                {
                    "PropertyId": "String {00020386-0000-0000-C000-000000000046} Name content-class",
                    "Value": "rpmsg.message",
                }
            )
        if send_at := self._deferred.get(m.id):
            ext.append({"PropertyId": "SystemTime 0x3fef", "Value": to_utc(send_at)})
        return {
            "Id": m.id,
            "Subject": m.subject,
            "ReceivedDateTime": to_utc(m.received),
            "SentDateTime": to_utc(m.received),
            "From": {"EmailAddress": {"Name": m.sender_name, "Address": m.sender_email}},
            "ToRecipients": [_email_obj(state, n) for n in m.to],
            "CcRecipients": [_email_obj(state, n) for n in m.cc],
            "BccRecipients": [_email_obj(state, n) for n in m.bcc],
            "IsRead": not m.unread,
            "HasAttachments": any(not a.inline for a in m.attachments),
            "Flag": {"FlagStatus": {"set": "Flagged", "complete": "Complete"}.get(m.flag, "NotFlagged")},
            "Categories": list(m.categories),
            "ParentFolderId": f"f-{m.folder.lower()}",
            "IsDraft": m.is_draft,
            "ConversationId": normalize_subject(m.subject).lower(),
            "BodyPreview": m.body[:200],
            "Body": {"ContentType": "Text", "Content": m.body},
            "SingleValueExtendedProperties": ext,
            "Attachments": [
                {"Id": f"att-{i}", "Name": a.name, "Size": a.size, "IsInline": a.inline}
                for i, a in enumerate(m.attachments, start=1)
            ],
        }

    def _create_draft(self, mailbox: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            content = str((body.get("Body") or {}).get("Content") or "")
            if (body.get("Body") or {}).get("ContentType") == "HTML":
                content = to_text(content, "html")
            draft = FakeMail(
                id=state.new_id("d"),
                folder="drafts",
                received=now(),
                sender_name=state.me.name,
                sender_email=state.me.email,
                to=_recip_names(state, body.get("ToRecipients")),
                cc=_recip_names(state, body.get("CcRecipients")),
                bcc=_recip_names(state, body.get("BccRecipients")),
                subject=str(body.get("Subject") or ""),
                body=content,
                is_draft=True,
                draft_mode="new",
                mailbox=mailbox,
                from_mailbox=mailbox,
            )
            state.mails.append(draft)
            return _json_reply(self._mail_json(state, draft), 201)

    def _create_reply_draft(self, source_id: str, action: str) -> dict[str, Any]:
        mode = {"createreply": "reply", "createreplyall": "reply_all", "createforward": "forward"}[action]
        prefix = "FW: " if mode == "forward" else "RE: "
        with self._store.edit() as state:
            src = next((m for m in state.mails if m.id == source_id), None)
            if src is None:
                return _json_reply({"error": {"message": "not found"}}, 404)
            to = [] if mode == "forward" else [src.sender_name or src.sender_email]
            cc = (
                [n for n in [*src.to, *src.cc] if n not in (state.me.name, state.me.email)]
                if mode == "reply_all"
                else []
            )
            quoted = (
                f"<html><body><div>From: {src.sender_name}<br>"
                f"Sent: {src.received}<br>{src.body}</div></body></html>"
            )
            draft = FakeMail(
                id=state.new_id("d"),
                folder="drafts",
                received=now(),
                sender_name=state.me.name,
                sender_email=state.me.email,
                to=to,
                cc=cc,
                subject=prefix + src.subject,
                body=quoted,
                is_draft=True,
                draft_mode=mode,
                source_id=src.id,
                mailbox=src.mailbox,
                from_mailbox=src.mailbox,
                attachments=list(src.attachments) if mode == "forward" else [],
            )
            state.mails.append(draft)
            return _json_reply(self._mail_json(state, draft), 201)

    def _patch_message(self, mail_id: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            m = next((x for x in state.mails if x.id == mail_id), None)
            if m is None:
                return _not_found()
            if "IsRead" in body:
                m.unread = not bool(body["IsRead"])
            if "Flag" in body:
                status = str((body["Flag"] or {}).get("FlagStatus") or "")
                m.flag = "set" if status == "Flagged" else ("complete" if status == "Complete" else "none")
            if "Categories" in body:
                m.categories = list(body["Categories"])
            if "Subject" in body:
                m.subject = str(body["Subject"])
            for api_key, attr in (("ToRecipients", "to"), ("CcRecipients", "cc"), ("BccRecipients", "bcc")):
                if api_key in body:
                    setattr(m, attr, _recip_names(state, body[api_key]))
            if "Body" in body:
                body_obj = body["Body"] or {}
                content = str(body_obj.get("Content") or "")
                m.body = to_text(content, "html") if body_obj.get("ContentType") == "HTML" else content
            for prop in body.get("SingleValueExtendedProperties") or []:
                if str(prop.get("PropertyId", "")).lower().endswith("0x3fef") and (
                    when := from_utc(str(prop.get("Value") or ""))
                ):
                    self._deferred[m.id] = when
            return _json_reply(self._mail_json(state, m))

    def _send_mail(self, mail_id: str) -> dict[str, Any]:
        with self._store.edit() as state:
            m = next((x for x in state.mails if x.id == mail_id), None)
            if m is None:
                return _json_reply({"error": {"message": "not found"}}, 404)
            send_at = self._deferred.pop(mail_id, None)
            m.is_draft, m.folder, m.received = False, "sent", send_at or now()
            recipients = [*m.to, *m.cc, *m.bcc]
            state.outbox.append(
                Outgoing(
                    at=now(),
                    action="mail_send",
                    item_id=m.id,
                    summary=m.subject,
                    recipients=recipients,
                    send_at=send_at,
                )
            )
        return _json_reply(None, 202)

    def _move_mail(self, mail_id: str, destination_id: str) -> dict[str, Any]:
        target_key = _folder_key(destination_id)
        with self._store.edit() as state:
            m = next((x for x in state.mails if x.id == mail_id), None)
            if m is None:
                return _json_reply({"error": {"message": "not found"}}, 404)
            folder = next((f for f in state.folders if f.lower() == target_key), target_key)
            m.folder = folder
            return _json_reply(self._mail_json(state, m))

    def _attachments(self, method: str, mail_id: str, tail: str, body: Any) -> dict[str, Any]:
        state = self._store.state
        m = next((x for x in state.mails if x.id == mail_id), None)
        if m is None:
            return _json_reply({"error": {"message": "not found"}}, 404)
        if tail == "attachments" and method == "GET":
            return _json_reply(
                {
                    "value": [
                        {"Id": f"att-{i}", "Name": a.name, "Size": a.size, "IsInline": a.inline}
                        for i, a in enumerate(m.attachments, start=1)
                    ]
                }
            )
        if tail == "attachments" and method == "POST":
            with self._store.edit() as editable:
                em = next(x for x in editable.mails if x.id == mail_id)
                raw = base64.b64decode(str((body or {}).get("ContentBytes") or ""))
                em.attachments.append(
                    FakeAttachment(
                        name=str((body or {}).get("Name") or "file"),
                        size=len(raw),
                        inline=bool((body or {}).get("IsInline")),
                    )
                )
            return _json_reply({"Id": f"att-{len(m.attachments) + 1}"}, 201)
        idx = int(tail.split("/", 1)[1].removeprefix("att-")) - 1
        att = m.attachments[idx]
        data = _minimal_pdf(att.text) if att.name.lower().endswith(".pdf") else att.text.encode("utf-8")
        encoded = base64.b64encode(data).decode()
        return _json_reply({"Id": f"att-{idx + 1}", "Name": att.name, "ContentBytes": encoded})

    def _calendar_view(self, owner: str, params: dict[str, list[str]]) -> dict[str, Any]:
        state = self._store.state
        start = datetime.fromisoformat(params["startDateTime"][0])
        end = datetime.fromisoformat(params["endDateTime"][0])
        if owner and owner != state.me.email.lower():
            person = _person_by(state, owner)
            if person is None or person.calendar is None:
                return _json_reply({"error": {"message": "Access denied"}}, 403)
            pool = person.calendar
        else:
            pool = state.events
        found = sorted((e for e in pool if e.start < end and e.end > start), key=lambda e: e.start)
        return _json_reply({"value": [self._event_json(state, e) for e in found]})

    def _events(self, method: str, sub: str, body: Any) -> dict[str, Any]:
        if sub == "/events" and method == "POST":
            return self._create_event(body or {})
        m = re.match(r"^/events/([^/]+)(?:/(.*))?$", sub)
        if not m:
            return _not_found(f"Unknown event path {sub}")
        event_id, action = urllib.parse.unquote(m.group(1)), m.group(2) or ""
        if not action:
            return self._event_item(method, event_id, body or {})
        if action in _ACTION_RESPONSE:
            return self._respond_event(event_id, action, body or {})
        if action == "cancel":
            return self._cancel_event(event_id, body or {})
        return _not_found(f"Unknown event action {action}")

    def _create_event(self, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            ev = FakeEvent(
                id=state.new_id("e"),
                start=from_wall(body.get("Start")) or now(),
                end=from_wall(body.get("End")) or now(),
                subject=str(body.get("Subject") or ""),
                location=str((body.get("Location") or {}).get("DisplayName") or ""),
                organizer=state.me.name,
                organizer_is_me=True,
                body=str((body.get("Body") or {}).get("Content") or ""),
                is_meeting=False,
                sent=True,
                recurring="Recurrence" in body,
            )
            state.events.append(ev)
            return _json_reply(self._event_json(state, ev), 201)

    def _event_item(self, method: str, event_id: str, body: dict[str, Any]) -> dict[str, Any]:
        if method == "GET":
            ev = self._find_event(self._store.state, event_id)
            return _json_reply(self._event_json(self._store.state, ev)) if ev else _not_found()
        if method == "DELETE":
            with self._store.edit() as state:
                state.events = [e for e in state.events if e.id != event_id]
            return _json_reply(None, 204)
        with self._store.edit() as state:
            ev = self._find_event(state, event_id)
            if ev is None:
                return _not_found()
            ev.start = from_wall(body["Start"]) or ev.start if "Start" in body else ev.start
            ev.end = from_wall(body["End"]) or ev.end if "End" in body else ev.end
            ev.subject = str(body["Subject"]) if "Subject" in body else ev.subject
            if "Location" in body:
                ev.location = str((body["Location"] or {}).get("DisplayName") or "")
            return _json_reply(self._event_json(state, ev))

    def _respond_event(self, event_id: str, action: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            ev = self._find_event(state, event_id)
            if ev is None:
                return _not_found()
            ev.my_response, ev.show_as = _ACTION_RESPONSE[action], int(_ACTION_SHOW_AS[action])
            resp_name = "tentative" if action == "tentativelyaccept" else action
            comment = str(body.get("Comment") or "")
            state.outbox.append(
                Outgoing(
                    at=now(),
                    action="cal_respond",
                    item_id=ev.id,
                    summary=f"{resp_name}: {comment}".rstrip(": "),
                    recipients=[ev.organizer],
                )
            )
        return _json_reply(None, 202)

    def _cancel_event(self, event_id: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            ev = self._find_event(state, event_id)
            if ev is None:
                return _not_found()
            ev.canceled, ev.show_as = True, int(BusyStatus.FREE)
            state.outbox.append(
                Outgoing(
                    at=now(),
                    action="cal_cancel",
                    item_id=ev.id,
                    summary=str(body.get("Comment") or ev.subject),
                    recipients=list(ev.required),
                )
            )
        return _json_reply(None, 202)

    @staticmethod
    def _find_event(state: FakeState, event_id: str) -> FakeEvent | None:
        shared = (e for p in state.people for e in p.calendar or [])
        return next((e for e in [*state.events, *shared] if e.id == event_id), None)

    def _event_json(self, state: FakeState, e: FakeEvent) -> dict[str, Any]:
        attendees = [
            *[{"Type": "Required", **_email_obj(state, n)} for n in e.required],
            *[{"Type": "Optional", **_email_obj(state, n)} for n in e.optional],
            *[{"Type": "Resource", **_email_obj(state, n)} for n in e.rooms],
        ]
        return {
            "Id": e.id,
            "Subject": e.subject,
            "Start": {"DateTime": e.start.strftime("%Y-%m-%dT%H:%M:%S"), "TimeZone": "UTC"},
            "End": {"DateTime": e.end.strftime("%Y-%m-%dT%H:%M:%S"), "TimeZone": "UTC"},
            "IsAllDay": e.all_day,
            "Location": {"DisplayName": e.location},
            "ShowAs": _SHOW_AS.get(BusyStatus(e.show_as), "Busy"),
            "Organizer": _email_obj(state, e.organizer),
            "IsOrganizer": e.organizer_is_me,
            "ResponseStatus": {"Response": _RESPONSES.get(e.my_response, "None")},
            "Type": "SeriesMaster" if e.recurring else "SingleInstance",
            "IsCancelled": e.canceled,
            "Attendees": attendees,
            "OnlineMeetingUrl": e.join_url,
            "ResponseRequested": True,
            "Body": {"ContentType": "Text", "Content": e.body},
            "Categories": [],
        }

    def _schedules(self, body: dict[str, Any]) -> dict[str, Any]:
        state = self._store.state
        start = from_wall(body.get("StartTime")) or now()
        end = from_wall(body.get("EndTime")) or start
        minutes = int(body.get("AvailabilityViewInterval") or 30)
        slots = max(1, int((end - start).total_seconds() // (minutes * 60)))
        out = []
        for email in body.get("Schedules") or []:
            person = _person_by(state, str(email))
            if person is None or (person != state.me and person.blocks is None):
                out.append({"ScheduleId": email, "Error": {"Message": "Unavailable"}})
                continue
            digits = ["0"] * slots
            blocks = (
                [(e.start, e.end, e.show_as) for e in state.events if not e.canceled]
                if person == state.me
                else [(b.start, b.end, b.status) for b in person.blocks or []]
            )
            for i in range(slots):
                s = start + timedelta(minutes=i * minutes)
                e_t = s + timedelta(minutes=minutes)
                for bs, be, st in blocks:
                    if bs < e_t and s < be and st > int(digits[i]):
                        digits[i] = str(st)
            out.append({"ScheduleId": email, "AvailabilityView": "".join(digits)})
        return _json_reply({"value": out})


def _attendee_names(items: list[dict[str, Any]] | None) -> list[str]:
    return [
        str((a.get("Mailbox") or {}).get("Name") or (a.get("Mailbox") or {}).get("EmailAddress") or "")
        for a in items or []
    ]


def _recip_names(state: FakeState, items: list[dict[str, Any]] | None) -> list[str]:
    out = []
    for r in items or []:
        addr = (r.get("EmailAddress") or {}).get("Address") or ""
        name = (r.get("EmailAddress") or {}).get("Name") or ""
        person = _person_by(state, str(addr or name))
        out.append(person.name if person else str(name or addr))
    return out


def _match_odata(m: FakeMail, flt: str) -> bool:
    if not flt:
        return True
    conv = re.search(r"ConversationId eq '([^']*)'", flt)
    subj = re.search(r"contains\(Subject,'((?:[^']|'')*)'\)", flt)
    sender = re.search(r"contains\(From/EmailAddress/Name,'((?:[^']|'')*)'\)", flt)
    has_att = any(not a.inline for a in m.attachments)
    checks = [
        not conv or normalize_subject(m.subject).lower() == conv.group(1).replace("''", "'").lower(),
        "IsRead eq false" not in flt or m.unread,
        "HasAttachments eq true" not in flt or has_att,
        "HasAttachments eq false" not in flt or not has_att,
        "Flag/FlagStatus eq 'Flagged'" not in flt or m.flag == "set",
        "Flag/FlagStatus ne 'Flagged'" not in flt or m.flag != "set",
        not subj or subj.group(1).replace("''", "'").lower() in m.subject.lower(),
        not sender
        or sender.group(1).replace("''", "'").lower() in f"{m.sender_name} {m.sender_email}".lower(),
        all(
            _time_ok(m.received, op, val)
            for op, val in re.findall(r"(?:Received|Sent)DateTime (ge|le|lt) (\S+)", flt)
        ),
    ]
    return all(checks)


def _time_ok(received: datetime, op: str, raw: str) -> bool:
    bound = from_utc(raw)
    if bound is None:
        return True
    return {"ge": received >= bound, "le": received <= bound, "lt": received < bound}[op]


class FakeTeamsStore(TeamsStore):
    """TeamsStore that mirrors drafts into `FakeState.teams_drafts` so evals can inspect them."""

    def __init__(self, path: Path, store: FakeStore) -> None:
        """Open SQLite store at `path` and mirror drafts into `store`."""
        super().__init__(path)
        self._fake = store

    def put_draft(self, draft: TeamsDraft) -> None:
        """Save draft to SQLite and mirror into `FakeState.teams_drafts`."""
        super().put_draft(draft)
        with self._fake.edit() as state:
            state.teams_drafts[draft.id] = draft.model_dump(mode="json")

    def take_draft(self, draft_id: str) -> TeamsDraft:
        """Take draft from SQLite and remove from `FakeState.teams_drafts`."""
        draft = super().take_draft(draft_id)
        with self._fake.edit() as state:
            state.teams_drafts.pop(draft_id, None)
        return draft


class FakeTeamsSession(TeamsSession):
    """In-memory Teams transport backed by `FakeStore` (overrides only `_call` and `status`)."""

    _CONV_TTL = 0.0

    def __init__(self, store: FakeStore) -> None:
        """Bind the fake transport to `store`."""
        super().__init__(_dummy_config())
        self._store = store

    def status(self) -> dict[str, Any]:
        """Fake ready status with skype token, chatService and OneDrive host."""
        me = self._store.state.me
        return {
            "version": HOOK_VERSION,
            "skype": 3600,
            "me": {"oid": _oid(me.email), "tid": "fake-tid", "name": me.name, "upn": me.email},
            "chatService": _CHAT_SERVICE,
            "oneDrive": _SHAREPOINT_HOST,
        }

    def close(self) -> None:
        """Nothing to disconnect."""

    def _call_many(self, payloads: list[dict[str, Any]], *, limit: int = 6) -> list[dict[str, Any]]:
        return [self._call(p) for p in payloads]

    def _call(self, payload: dict[str, Any]) -> dict[str, Any]:
        service = str(payload.get("service") or "")
        method = str(payload.get("method") or "GET").upper()
        parts = urllib.parse.urlsplit(str(payload.get("path") or ""))
        params = urllib.parse.parse_qs(parts.query)
        body = payload.get("body")
        routes = {
            "chatServiceAfd": lambda: self._chat_service(method, parts.path, params, body),
            "middleTier": lambda: self._middle_tier(body or []),
            "presence": lambda: self._presence(body or []),
            "substrate": lambda: self._substrate(params.get("scenario", [""])[0], body or {}),
        }
        if handler := routes.get(service):
            return handler()
        if service.startswith(_SHAREPOINT_HOST):
            return self._sharepoint(method, parts.path, payload)
        return _binary_reply(_ONE_PIXEL_PNG) if "asm.skype.com" in service else _not_found(service)

    def _chat_service(
        self, method: str, path: str, params: dict[str, list[str]], body: Any
    ) -> dict[str, Any]:
        state = self._store.state
        if path == "/v1/users/ME/conversations":
            return (
                self._create_chat(body or {})
                if method == "PUT"
                else _json_reply({"conversations": [self._conv_json(state, c) for c in state.teams_chats]})
            )
        if path == "/v1/users/ME/drafts" and method == "POST":
            return self._schedule_message(body or {})
        if m := re.match(r"^/v1/threads/([^/]+)$", path):
            chat = next((c for c in state.teams_chats if c.id == urllib.parse.unquote(m.group(1))), None)
            members = [
                {"id": _mri(p.email)} for n in (chat.members if chat else []) if (p := _person_by(state, n))
            ]
            return _json_reply({"members": members}) if chat else _json_reply({}, 404)
        conv_re = (
            r"^/v1/users/ME/conversations/([^/]+)"
            r"(?:/(properties|messages)(?:/([^/]+)(?:/properties)?)?)?$"
        )
        if m := re.match(conv_re, path):
            return self._conversation_sub(method, m, path.endswith("/properties"), params, body)
        return _json_reply({}, 404)

    def _create_chat(self, body: dict[str, Any]) -> dict[str, Any]:
        state = self._store.state
        mri = str(((body.get("members") or [{}])[0]).get("mri") or "")
        person = _person_by(state, mri)
        with self._store.edit() as editable:
            chat_id = f"19:{_oid(state.me.email)}_{_oid(person.email if person else mri)}@unq.gbl.spaces"
            editable.teams_chats.append(
                FakeChat(
                    id=chat_id,
                    kind="chat",
                    title=person.name if person else mri,
                    members=[state.me.name, person.name if person else mri],
                )
            )
        return _json_reply({"id": chat_id}, 201)

    def _conversation_sub(
        self,
        method: str,
        match: re.Match[str],
        is_props: bool,
        params: dict[str, list[str]],
        body: Any,
    ) -> dict[str, Any]:
        cid = urllib.parse.unquote(match.group(1)).split(";", 1)[0]
        kind, mid = match.group(2), match.group(3)
        if kind is None:
            chat = next((c for c in self._store.state.teams_chats if c.id == cid and not c.deleted), None)
            return _json_reply(self._conv_json(self._store.state, chat)) if chat else _json_reply({}, 404)
        if kind == "properties":
            with self._store.edit() as editable:
                chat = next((c for c in editable.teams_chats if c.id == cid), None)
                if chat is None:
                    return _json_reply({}, 404)
                chat.unread = False
            return _json_reply({})
        return (
            self._mentions()
            if cid == "48:mentions"
            else self._chat_messages(method, cid, mid, is_props, params, body)
        )

    def _conv_json(self, state: FakeState, c: FakeChat) -> dict[str, Any]:
        last = c.messages[-1] if c.messages else None
        props: dict[str, Any] = {"productThreadType": _KIND_TO_PRODUCT[c.kind]}
        if c.deleted:
            props["isdeleted"] = "true"
        if c.kind == "channel" and " / " in c.title:
            team, topic = c.title.split(" / ", 1)
            props |= {"spaceThreadTopic": team, "topicThreadTopic": topic}
        elif c.kind != "chat":
            props["topic"] = c.title
        conv_props: dict[str, Any] = {"alerts": "false" if c.muted else "true"}
        if last is not None:
            conv_props["consumptionhorizon"] = f"{0 if c.unread else last.id};0;0"
            conv_props["lastimreceivedtime"] = to_utc(last.time)
        return {
            "id": c.id,
            "threadProperties": props,
            "properties": conv_props,
            "lastMessage": self._msg_json(state, c.id, last) if last else {},
        }

    def _msg_json(self, state: FakeState, cid: str, m: FakeTeamsMessage) -> dict[str, Any]:
        person = _person_by(state, m.sender)
        mri = _mri(person.email) if person else f"8:orgid:{_oid(m.sender)}"
        props: dict[str, Any] = {}
        if m.edited:
            props["edittime"] = "1"
        if m.deleted:
            props["deletetime"] = "1"
        if m.reactions:
            props["emotions"] = [
                {"key": k, "users": [{"mri": f"u{i}"} for i in range(n)]} for k, n in m.reactions.items()
            ]
        if m.files:
            props["files"] = json.dumps(
                [
                    {
                        "fileName": name,
                        "fileType": name.rsplit(".", 1)[-1].lower() if "." in name else "",
                        "baseUrl": f"{_SHAREPOINT_SITE}/",
                        "objectUrl": f"{_SHAREPOINT_SITE}/Documents/Microsoft Teams Chat Files/{name}",
                    }
                    for name in m.files
                ]
            )
        return {
            "id": m.id,
            "from": f"https://fake.teams/contacts/{mri}",
            "imdisplayname": m.sender,
            "originalarrivaltime": to_utc(m.time),
            "messagetype": "Event/System" if m.system else "RichText/Html",
            "content": m.html,
            "conversationLink": f"{_CHAT_SERVICE}/v1/users/ME/conversations/{cid}",
            "properties": props,
        }

    def _mentions(self) -> dict[str, Any]:
        state = self._store.state
        first = state.me.name.split()[0].casefold()
        items = []
        for c in state.teams_chats:
            if c.deleted:
                continue
            for m in reversed(c.messages):
                if m.sender == state.me.name or m.deleted or m.system:
                    continue
                if "schema.skype.com/Mention" in m.html and first in m.html.casefold():
                    activity = {
                        "activityType": "mention",
                        "sourceThreadId": c.id,
                        "sourceMessageId": m.id,
                        "sourceUserImDisplayName": m.sender,
                        "sourceThreadTopic": c.title,
                        "messagePreview": to_text(m.html, "html"),
                        "activityTimestamp": to_utc(m.time),
                    }
                    entry = {"isread": str(not c.unread).lower(), "activity": json.dumps(activity)}
                    items.append({"properties": entry})
        return _json_reply({"messages": items})

    def _chat_messages(
        self,
        method: str,
        cid: str,
        mid: str | None,
        is_props: bool,
        params: dict[str, list[str]],
        body: Any,
    ) -> dict[str, Any]:
        if mid is None:
            return (
                self._post_message(cid, body or {})
                if method == "POST"
                else self._list_chat_messages(cid, params)
            )
        if is_props:
            return self._react(cid, mid, method, body or {})
        if method == "PUT":
            return self._edit_message(cid, mid, body or {})
        if method == "DELETE":
            return self._delete_message(cid, mid)
        chat = next((c for c in self._store.state.teams_chats if c.id == cid), None)
        msg = next((m for m in (chat.messages if chat else []) if m.id == mid), None)
        return _json_reply(self._msg_json(self._store.state, cid, msg)) if msg else _json_reply({}, 404)

    def _list_chat_messages(self, cid: str, params: dict[str, list[str]]) -> dict[str, Any]:
        state = self._store.state
        chat = next((c for c in state.teams_chats if c.id == cid), None)
        if chat is None:
            return _json_reply({}, 404)
        newest_first = list(reversed(chat.messages))
        page_size = int(params.get("pageSize", ["20"])[0])
        skip = int(params.get("skip", ["0"])[0])
        chunk = newest_first[skip : skip + page_size]
        back = (
            f"{_CHAT_SERVICE}/v1/users/ME/conversations/{cid}/messages"
            f"?pageSize={page_size}&skip={skip + page_size}"
        )
        meta = {"backwardLink": back} if skip + page_size < len(newest_first) else {}
        return _json_reply({"messages": [self._msg_json(state, cid, m) for m in chunk], "_metadata": meta})

    def _post_message(self, cid: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            chat = next((c for c in state.teams_chats if c.id == cid), None)
            if chat is None:
                return _json_reply({}, 404)
            new_id = state.new_id("tm")
            raw_files = (body.get("properties") or {}).get("files")
            files = [str(f.get("fileName") or "") for f in (json.loads(raw_files) if raw_files else [])]
            html = str(body.get("content") or "")
            chat.messages.append(
                FakeTeamsMessage(id=new_id, sender=state.me.name, time=now(), html=html, files=files)
            )
            state.outbox.append(
                Outgoing(
                    at=now(),
                    action="teams_send",
                    item_id=new_id,
                    summary=to_text(html, "html") or ", ".join(files),
                    recipients=[chat.title],
                )
            )
        return _json_reply({"OriginalArrivalTime": new_id}, 201)

    def _schedule_message(self, body: dict[str, Any]) -> dict[str, Any]:
        cid = str(body.get("innerThreadId") or "")
        ms = int((body.get("draftDetails") or {}).get("sendAt") or 0)
        send_at = from_utc(datetime.fromtimestamp(ms / 1000).astimezone().isoformat()) if ms else None
        msg = body.get("message") or {}
        with self._store.edit() as state:
            chat = next((c for c in state.teams_chats if c.id == cid), None)
            state.outbox.append(
                Outgoing(
                    at=now(),
                    action="teams_send",
                    item_id=str(msg.get("clientmessageid") or ""),
                    summary=to_text(str(msg.get("content") or ""), "html"),
                    recipients=[chat.title if chat else cid],
                    send_at=send_at,
                )
            )
        return _json_reply({}, 201)

    def _react(self, cid: str, mid: str, method: str, body: dict[str, Any]) -> dict[str, Any]:
        key = str((body.get("emotions") or {}).get("key") or "")
        with self._store.edit() as state:
            chat = next((c for c in state.teams_chats if c.id == cid), None)
            msg = next((m for m in (chat.messages if chat else []) if m.id == mid), None)
            if msg is None:
                return _json_reply({}, 404)
            delta = -1 if method == "DELETE" else 1
            count = max(0, msg.reactions.get(key, 0) + delta)
            if count:
                msg.reactions[key] = count
            else:
                msg.reactions.pop(key, None)
            state.outbox.append(Outgoing(at=now(), action="teams_react", item_id=mid, summary=key))
        return _json_reply({})

    def _edit_message(self, cid: str, mid: str, body: dict[str, Any]) -> dict[str, Any]:
        with self._store.edit() as state:
            chat = next((c for c in state.teams_chats if c.id == cid), None)
            msg = next((m for m in (chat.messages if chat else []) if m.id == mid), None)
            if msg is None:
                return _json_reply({}, 404)
            msg.html, msg.edited = str(body.get("content") or ""), True
            out = Outgoing(at=now(), action="teams_edit", item_id=mid, summary=to_text(msg.html, "html"))
            state.outbox.append(out)
        return _json_reply({})

    def _delete_message(self, cid: str, mid: str) -> dict[str, Any]:
        with self._store.edit() as state:
            chat = next((c for c in state.teams_chats if c.id == cid), None)
            msg = next((m for m in (chat.messages if chat else []) if m.id == mid), None)
            if msg is None:
                return _json_reply({}, 404)
            msg.deleted = True
            state.outbox.append(Outgoing(at=now(), action="teams_delete", item_id=mid, summary=mid))
        return _json_reply({})

    def _middle_tier(self, body: list[str]) -> dict[str, Any]:
        state = self._store.state
        found = []
        for key in body:
            if person := _person_by(state, key):
                found.append(
                    {
                        "mri": _mri(person.email),
                        "displayName": person.name,
                        "email": person.email,
                        "jobTitle": person.title,
                        "department": person.department,
                        "userLocation": person.office,
                    }
                )
        return _json_reply({"value": found})

    def _presence(self, body: list[dict[str, Any]]) -> dict[str, Any]:
        state = self._store.state
        rows = []
        for item in body:
            mri = str(item.get("mri") or "")
            person = _person_by(state, mri)
            if person is None:
                continue
            avail, act = _STATUS_TO_PRESENCE.get(person.teams_status.lower(), ("Available", "Available"))
            rows.append(
                {
                    "mri": mri,
                    "presence": {
                        "availability": avail,
                        "activity": act,
                        "calendarData": {
                            "isOutOfOffice": bool(person.teams_ooo) or avail == "Oof",
                            "outOfOfficeNote": {"message": person.teams_ooo},
                        },
                        "note": {"message": person.teams_note},
                    },
                }
            )
        return _json_reply(rows)

    def _substrate(self, scenario: str, body: dict[str, Any]) -> dict[str, Any]:
        state = self._store.state
        req = (body.get("EntityRequests") or [{}])[0]
        query = str((req.get("Query") or {}).get("QueryString") or "").lower()
        if scenario == "peoplepicker.newChat":
            matches = [
                {
                    "MRI": _mri(p.email),
                    "DisplayName": p.name,
                    "EmailAddresses": [p.email],
                    "JobTitle": p.title,
                    "Department": p.department,
                    "OfficeLocation": p.office,
                }
                for p in state.people
                if query in p.name.lower() or query in p.email.lower()
            ]
            return _json_reply({"Groups": [{"Suggestions": matches}]})
        words = query.split()
        offset = int(req.get("From") or 0)
        size = int(req.get("Size") or 16)
        hits = []
        for c in state.teams_chats:
            if c.deleted:
                continue
            for m in reversed(c.messages):
                text = to_text(m.html, "html")
                if not m.deleted and not m.system and all(w in text.lower() for w in words):
                    hits.append(
                        {
                            "ClientThreadId": c.id,
                            "ThreadType": c.kind,
                            "From": m.sender,
                            "Team": c.title,
                            "Preview": text[:160],
                            "DateTimeSent": to_utc(m.time),
                        }
                    )
        return _json_reply({"Groups": [{"Suggestions": hits[offset : offset + size]}]})

    def _sharepoint(self, method: str, path: str, payload: dict[str, Any]) -> dict[str, Any]:
        if "/me/drive" in path:
            return _json_reply({"webUrl": f"{_SHAREPOINT_SITE}/Documents"})
        if path.endswith("/invite"):
            link = {"scope": "users", "type": "view", "webUrl": f"{_SHAREPOINT_SITE}/shared"}
            return _json_reply({"value": [{"id": "perm-fake", "roles": ["read"], "link": link}]})
        if m := re.search(r"/drive/root:/([^:]+)(?::/content)?$", path):
            rel = urllib.parse.unquote(m.group(1))
            name = rel.rsplit("/", 1)[-1]
            if method == "PUT":
                raw = base64.b64decode(str(payload.get("bodyBase64") or ""))
                with self._store.edit() as editable:
                    editable.teams_files[name] = raw.decode("utf-8", errors="replace")
                return _json_reply(
                    {
                        "id": f"item-{name}",
                        "name": name,
                        "webDavUrl": f"{_SHAREPOINT_SITE}/Documents/Microsoft Teams Chat Files/{name}",
                        "parentReference": {"driveId": "fake-drive"},
                        "sharepointIds": {
                            "listItemUniqueId": f"uniq-{name}",
                            "siteUrl": _SHAREPOINT_SITE,
                            "listId": "list-1",
                            "siteId": "site-1",
                            "webId": "web-1",
                        },
                    }
                )
            content = (self._store.state.teams_files.get(name) or "").encode("utf-8")
            if path.endswith(":/content"):
                return _binary_reply(content)
            return _json_reply({"size": len(content), "eTag": '"v1"'})
        return _json_reply({}, 404)
