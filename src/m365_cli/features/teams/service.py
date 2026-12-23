from __future__ import annotations

import time
import urllib.parse
import uuid
from collections.abc import Iterator
from datetime import datetime
from functools import cached_property
from pathlib import Path
from typing import TYPE_CHECKING, Any

from m365_cli.backends.teams.session import TeamsApiError, TeamsAuthError
from m365_cli.core.doctext import extract_bytes
from m365_cli.core.errors import BackendUnavailableError, InvalidInputError, M365Error, NotFoundError
from m365_cli.core.markup import BodyFormat
from m365_cli.core.paging import Page, take_page
from m365_cli.core.paths import local_path, save_new
from m365_cli.core.refs import BackendId
from m365_cli.core.text import one_line, with_signoff
from m365_cli.core.timeutil import now
from m365_cli.features.teams import rules
from m365_cli.features.teams.models import (
    Chat,
    ChatKind,
    Digest,
    FileText,
    Member,
    Mention,
    MessagePage,
    Presence,
    SavedFiles,
    SearchHit,
    SharedFile,
    TeamsDraft,
    TeamsImage,
    TeamsMessage,
)
from m365_cli.features.teams.onedrive import (
    CHAT_FOLDER,
    ChatFiles,
    download_file,
    local_files,
    read_unchanged,
    recipients,
)

if TYPE_CHECKING:
    from m365_cli.core.context import AppContext

CHAT = "chatServiceAfd"
MIDDLE_TIER = "middleTier"
SPACES = "https://api.spaces.skype.com"
SUBSTRATE = "substrate"
SUBSTRATE_AUD = "66a88757-258c-4c72-893c-3e8bed4d6899"
SUBSTRATE_OFFICE = "https://substrate.office.com"
PRESENCE = "presence"
_LIST_SIZE = 500
_FAST_LIST_SIZE = 100
_MENTIONS = "48:mentions"


class _Progress:
    """How far a send got: once a file may be in OneDrive, a failure must not bring the draft back."""

    def __init__(self) -> None:
        """Nothing has reached OneDrive yet."""
        self.files_landed = False


class _FilesLanded(BackendUnavailableError):
    """A send failed after a file reached OneDrive; the draft stays removed so nothing is duplicated."""


_FILE_SCAN = 40
_IMAGE_MAX = 4 * 1024 * 1024
_MESSAGE_VIEW = "msnp24Equivalent|supportsMessageProperties"
_PROFILE_PATH = "/beta/users/fetchShortProfile?isMailAddress={}&enableGuest=true&skypeTeamsInfo=true"


def _q(conversation_id: str) -> str:
    return urllib.parse.quote(conversation_id, safe=";=")


class TeamsService:
    """Teams operations (chats, messages, drafts, presence, search, shared files) via the web APIs."""

    def __init__(self, ctx: AppContext) -> None:
        """Use the context's Teams session, refs, send log and settings."""
        self._ctx = ctx
        self._session = ctx.teams
        self._refs = ctx.refs
        self._store = ctx.teams_store

    @cached_property
    def _me(self) -> Member:
        me = self._session.me()
        return Member(
            name=str(me.get("name") or ""), mri=rules.user_mri(str(me["oid"])), email=str(me.get("upn") or "")
        )

    @staticmethod
    def _filter_listed(reply: Any) -> tuple[list[dict[str, Any]], int]:
        raw = (reply or {}).get("conversations") or []
        now_ms = int(time.time() * 1000)
        return [c for c in raw if rules.is_listed(c, now_ms=now_ms)], len(raw)

    @cached_property
    def _conversations(self) -> list[dict[str, Any]]:
        def load() -> list[dict[str, Any]]:
            path = f"/v1/users/ME/conversations?view=msnp24Equivalent&pageSize={_LIST_SIZE}"
            return self._filter_listed(self._session.request(CHAT, path))[0]

        return self._session.conversations(load, page_size=_LIST_SIZE)

    def _recent_conversations(self, needed: int) -> list[dict[str, Any]]:
        """Fast top-100 fetch when it provably covers `needed` newest chats, else full 500-chat fetch."""
        if "_conversations" in self.__dict__:
            return self._conversations
        if (cached := self._session.cached_conversations(min_size=_FAST_LIST_SIZE)) is not None and len(
            cached
        ) >= needed:
            return cached
        path = f"/v1/users/ME/conversations?view=msnp24Equivalent&pageSize={_FAST_LIST_SIZE}"
        listed, raw_count = self._filter_listed(self._session.request(CHAT, path))
        if len(listed) >= needed or raw_count < _FAST_LIST_SIZE:
            self._session.remember_conversations(listed, page_size=_FAST_LIST_SIZE)
            return listed
        return self._conversations

    def chats(
        self,
        *,
        query: str | None = None,
        kind: ChatKind | None = None,
        unread_only: bool = False,
        offset: int = 0,
        limit: int = 15,
    ) -> Page[Chat]:
        """List chats, newest activity first, resolving titles lazily when no `query` is given."""
        if not query and not kind and not unread_only and offset + limit < _FAST_LIST_SIZE:
            raw = self._recent_conversations(offset + limit + 1)
            convs = sorted(raw, key=lambda c: _last_time(c) or datetime.min, reverse=True)
            page_convs, more = take_page(convs, offset=offset, limit=limit)
            return Page(items=self._build_chats(page_convs), offset=offset, has_more=more)
        convs = self._select_conversations(kind=kind, unread_only=unread_only)
        if not query:
            page_convs, more = take_page(convs, offset=offset, limit=limit)
            return Page(items=self._build_chats(page_convs), offset=offset, has_more=more)
        found = [c for c in self._build_chats(convs) if rules.matches(c.title, query)]
        items, more = take_page(found, offset=offset, limit=limit)
        return Page(items=items, offset=offset, has_more=more)

    def _select_conversations(
        self, *, kind: ChatKind | None = None, unread_only: bool = False
    ) -> list[dict[str, Any]]:
        convs = self._conversations
        if kind:
            convs = [c for c in convs if rules.chat_kind(c) == kind]
        if unread_only:
            convs = [c for c in convs if rules.is_unread(c, self._me)]
        return sorted(convs, key=lambda c: _last_time(c) or datetime.min, reverse=True)

    def _build_chats(self, convs: list[dict[str, Any]]) -> list[Chat]:
        self._load_profiles(
            [m for c in convs if (m := rules.other_member_mri(str(c.get("id", "")), self._me.mri))]
        )
        self._prefetch_untitled(convs)
        refs = self._refs.put_many(BackendId("c", str(c["id"])) for c in convs)
        return [self._chat(c, ref=ref) for c, ref in zip(convs, refs, strict=True)]

    def _prefetch_untitled(self, convs: list[dict[str, Any]]) -> None:
        """Batch-fetch thread members for untitled chats whose names are not cached yet."""
        need: list[str] = []
        for c in convs:
            kind = rules.chat_kind(c) or "group"
            if kind == "channel":
                continue
            props = c.get("threadProperties") or {}
            if props.get("topicThreadTopic") or props.get("topic"):
                continue
            cid = str(c["id"])
            if kind == "chat" and (other := rules.other_member_mri(cid, self._me.mri)):
                cached_p = self._store.get_profile(other)
                if cached_p and cached_p.name:
                    continue
            cached = self._store.get_profile(f"chat:{cid}")
            if not (cached and cached.name):
                need.append(cid)
        if len(need) < 2:
            return
        threads = self._session.request_many(
            CHAT, [f"/v1/threads/{_q(cid)}?view=msnp24Equivalent" for cid in need]
        )
        mris_by_chat: dict[str, list[str]] = {}
        all_mris: list[str] = []
        for cid, thread in zip(need, threads, strict=True):
            mris = [
                str(m.get("id"))
                for m in (thread or {}).get("members") or []
                if str(m.get("id", "")).startswith("8:")
            ]
            mris_by_chat[cid] = mris
            all_mris += mris
        self._load_profiles(all_mris)
        self._prefetched_members = mris_by_chat

    def _all_chats(self) -> list[Chat]:
        return self._build_chats(self._select_conversations())

    def _chat(self, conv: dict[str, Any], *, ref: str | None = None) -> Chat:
        conv_id = str(conv["id"])
        kind = rules.chat_kind(conv) or "group"
        last = conv.get("lastMessage") or {}
        preview = ""
        if last and not rules.is_system(last):
            preview = one_line(rules.message_text(last)[0], 90)
        return Chat(
            ref=ref or self._refs.put(BackendId("c", conv_id)),
            id=conv_id,
            kind=kind,
            title=one_line(self._title(conv, kind), 80),
            last_time=_last_time(conv),
            last_from=one_line(str(last.get("imdisplayname") or ""), 40) if preview else "",
            last_preview=preview,
            unread=rules.is_unread(conv, self._me),
            muted=rules.is_muted(conv),
        )

    def _title(self, conv: dict[str, Any], kind: ChatKind) -> str:
        """Chat title; 1:1 and untitled group chats are named after the other people (cached per chat)."""
        props = conv.get("threadProperties") or {}
        conv_id = str(conv["id"])
        if kind == "channel":
            team = str(props.get("spaceThreadTopic") or "")
            topic = str(props.get("topicThreadTopic") or props.get("topic") or "")
            return f"{team} / {topic}" if team and topic and team != topic else (team or topic or "General")
        title = str(props.get("topicThreadTopic") or props.get("topic") or "")
        if not title and kind == "chat" and (other := rules.other_member_mri(conv_id, self._me.mri)):
            cached_person = self._store.get_profile(other)
            title = cached_person.name if cached_person else ""
        if title:
            return title
        cached = self._store.get_profile(f"chat:{conv_id}")
        if cached and cached.name:
            return cached.name
        others = [m for m in self._members(conv_id) if not self._is_me(m)]
        names = [m.name for m in others if m.name]
        if kind == "chat":
            title = names[0] if names else ""
        elif names:
            title = ", ".join(n.split()[0] for n in names[:4]) + (
                f" +{len(others) - 4}" if len(others) > 4 else ""
            )
        if not title:
            return "1:1 chat" if kind == "chat" else "Group chat"
        self._store.put_profiles([Member(name=title, mri=f"chat:{conv_id}")])
        return title

    def _is_me(self, member: Member) -> bool:
        """You, by user ID or by name (old chats can hold your user ID from before a tenant move)."""
        me = self._me
        return member.mri == me.mri or (bool(member.name) and member.name.casefold() == me.name.casefold())

    def _members(self, conv_id: str) -> list[Member]:
        """Chat members with names: from the directory, else from the names on their messages."""
        prefetched: dict[str, list[str]] = getattr(self, "_prefetched_members", {})
        if conv_id in prefetched:
            mris = prefetched[conv_id]
        else:
            thread = self._session.request(CHAT, f"/v1/threads/{_q(conv_id)}?view=msnp24Equivalent") or {}
            mris = [
                str(m.get("id")) for m in thread.get("members") or [] if str(m.get("id", "")).startswith("8:")
            ]
            self._load_profiles(mris)
        members = [self._store.get_profile(mri) or Member(name="", mri=mri) for mri in mris]
        if any(not m.name for m in members):
            seen = self._names_on_messages(conv_id)
            self._store.put_profiles(
                [Member(name=seen[m.mri], mri=m.mri) for m in members if not m.name and m.mri in seen]
            )
            members = [self._store.get_profile(m.mri) or m for m in members]
        return members

    def _names_on_messages(self, conv_id: str) -> dict[str, str]:
        path = (
            f"/v1/users/ME/conversations/{_q(conv_id)}/messages?view={_MESSAGE_VIEW}&pageSize=50&startTime=1"
        )
        reply = self._session.request(CHAT, path) or {}
        names: dict[str, str] = {}
        for m in reply.get("messages") or []:
            name = str(m.get("imdisplayname") or m.get("fromDisplayNameInToken") or "")
            if name and not rules.is_system(m):
                names.setdefault(rules.mri_of(str(m.get("from", ""))), name)
        return names

    def _load_profiles(self, mris: list[str]) -> None:
        """Look up unknown users; users the directory cannot resolve (other tenants) get no name."""
        missing = sorted({m for m in mris if m and self._store.get_profile(m) is None})
        for start in range(0, len(missing), 50):
            batch = missing[start : start + 50]
            reply = self._session.request(
                MIDDLE_TIER, _PROFILE_PATH.format("false"), method="POST", body=batch, auth=(SPACES,)
            )
            found = _profiles_of(reply)
            known = {m.mri for m in found}
            self._store.put_profiles(found + [Member(name="", mri=m) for m in batch if m not in known])

    def _profile_by_email(self, email: str) -> Member:
        reply = self._session.request(
            MIDDLE_TIER, _PROFILE_PATH.format("true"), method="POST", body=[email], auth=(SPACES,)
        )
        found = _profiles_of(reply)
        if not found:
            raise InvalidInputError(f"No Teams user with email {email}.")
        self._store.put_profiles(found)
        return found[0]

    def _resolve(self, chat: str) -> Chat:
        text = chat.strip()
        if text.startswith("c:"):
            conv_id = self._refs.get(text, kinds="c").item_id
        elif text.startswith(("19:", "48:")):
            conv_id = text
        else:
            return rules.pick_one(self._all_chats(), text, "chat", lambda c: c.title)
        cached_convs = self.__dict__.get("_conversations") or self._session.cached_conversations() or []
        known = next((c for c in cached_convs if c.get("id") == conv_id), None)
        if known is None:
            known = self._session.request(
                CHAT, f"/v1/users/ME/conversations/{_q(conv_id)}?view=msnp24Equivalent"
            )
            if not isinstance(known, dict) or "id" not in known:
                raise NotFoundError(f"Teams chat {chat} not found (deleted, or you left it).")
        return self._chat(known)

    def read(
        self, chat: str, *, limit: int = 20, since: datetime | None = None, older: str | None = None
    ) -> MessagePage:
        """Read the newest messages of a chat, oldest first, with optional paging cursor `older`."""
        target = self._resolve(chat)
        if older:
            cursor = self._refs.get(older, kinds="o")
            if cursor.container_id != target.id:
                raise InvalidInputError("This cursor belongs to another chat.")
            path = cursor.item_id
        else:
            path = (
                f"/v1/users/ME/conversations/{_q(target.id)}/messages?view={_MESSAGE_VIEW}"
                f"&pageSize={min(max(limit, 1), 200)}&startTime=1"
            )
        reply = self._session.request(CHAT, path) or {}
        raw = [m for m in reply.get("messages") or [] if not rules.is_system(m)]
        messages = [self._message(m, target.id) for m in raw]
        if since:
            messages = [m for m in messages if m.time is None or m.time >= since]
        reached_since = since is not None and len(messages) < len(raw)
        older_ref = None
        link = self._own_path(str((reply.get("_metadata") or {}).get("backwardLink") or ""))
        if link and not reached_since:
            older_ref = self._refs.put(BackendId("o", link, target.id))
        return MessagePage(chat=target, messages=list(reversed(messages)), older=older_ref)

    def _own_path(self, link: str) -> str:
        """The path of a paging link, only when it points to our own chat service.

        Paging links are full URLs from the server; we only follow them on the chat-service host so a
        request with your tokens never goes anywhere else.
        """
        if not link:
            return ""
        base = self._session.chat_service()
        if not base or not link.startswith(base + "/v1/"):
            return ""
        return link[len(base) :]

    def _message(self, raw: dict[str, Any], conv_id: str) -> TeamsMessage:
        props = raw.get("properties") or {}
        text, mentions, quote, images = rules.message_text(raw)
        sender_mri = rules.mri_of(str(raw.get("from", "")))
        sender = str(raw.get("imdisplayname") or raw.get("fromDisplayNameInToken") or "")
        if not sender and (profile := self._store.get_profile(sender_mri)):
            sender = profile.name
        thread = str(raw.get("conversationLink") or "").rsplit("/conversations/", 1)[-1] or conv_id
        return TeamsMessage(
            ref=self._refs.put(BackendId("p", str(raw.get("id")), thread)),
            id=str(raw.get("id")),
            sender=one_line(sender or "Unknown", 60),
            sender_mri=sender_mri,
            time=rules.parse_time(raw.get("originalarrivaltime") or raw.get("composetime")),
            text="" if props.get("deletetime") else text,
            edited=bool(props.get("edittime") or raw.get("edittime")),
            deleted=bool(props.get("deletetime")),
            quote=quote,
            mentions=mentions,
            reactions=rules.reactions_of(props),
            files=rules.files_of(props),
            images=[self._refs.put(BackendId("i", src, thread)) for src in images if rules.image_object(src)],
        )

    def draft(
        self,
        body: str,
        *,
        chat: str | None = None,
        to: str | None = None,
        reply_to: str | None = None,
        body_format: BodyFormat = "markdown",
        attachments: list[str] | None = None,
    ) -> TeamsDraft:
        """Prepare a local Teams draft (message, reply, or new 1:1 chat) with optional attachments."""
        files = local_files(attachments)
        if body.strip() or not files:
            rules.check_body(body)
            body = with_signoff(body, self._ctx.settings.signoff)
        quote = ""
        target: Chat | None = None
        person: Member | None = None
        reply_id = reply_quote = ""
        if reply_to:
            ref = self._refs.get(reply_to, kinds="p")
            conv_id = rules.conversation_id(ref.container_id)
            msg_path = f"/v1/users/ME/conversations/{_q(conv_id)}/messages/{ref.item_id}"
            cached_convs = self.__dict__.get("_conversations") or self._session.cached_conversations() or []
            known = next((c for c in cached_convs if c.get("id") == conv_id), None)
            if known is None:
                conv_path = f"/v1/users/ME/conversations/{_q(conv_id)}?view=msnp24Equivalent"
                known, original = self._session.request_many(CHAT, [conv_path, msg_path])
                if not isinstance(known, dict) or "id" not in known:
                    raise NotFoundError(f"Teams chat {conv_id} not found (deleted, or you left it).")
                target = self._chat(known)
                original = original or {}
            else:
                target = self._chat(known)
                original = self._session.request(CHAT, msg_path) or {}
            message = self._message(original, conv_id)
            reply_id = message.id
            reply_quote = f"{message.sender}: {one_line(message.text, 120)}"
            if target.kind != "channel":
                quote = rules.quote_html(message.id, message.sender_mri, message.sender, message.text)
            if chat and self._resolve(chat).id != target.id:
                raise InvalidInputError("reply_to belongs to another chat than `chat`.")
        elif to:
            target, person = self._chat_with(to)
        elif chat:
            target = self._resolve(chat)
        else:
            raise InvalidInputError("Give chat, to, or reply_to.")
        members = self._draft_members(target, person) if "@[" in body or files else []
        mentions = rules.resolve_mentions(body, members)
        content, text = rules.body_html(body, body_format, mentions) if body.strip() else ("", "")
        shared_with: list[Member] = []
        if files:
            if target is not None and target.kind == "channel":
                raise InvalidInputError("Sending files to a channel is not supported; use a chat.")
            me = self._me
            shared_with = recipients(members, lambda m: m.mri == me.mri or (not m.email and self._is_me(m)))
        draft = TeamsDraft(
            id=uuid.uuid4().hex,
            chat_id=target.id if target else "",
            chat_title=target.title if target else (person.name if person else ""),
            chat_kind=target.kind if target else "chat",
            to=person,
            html=quote + content,
            text=text,
            reply_to_id=reply_id,
            reply_quote=reply_quote,
            mentions=mentions,
            files=files,
            shared_with=shared_with,
            created=now(),
        )
        self._store.put_draft(draft)
        return draft.model_copy(update={"ref": self._refs.put(BackendId("d", draft.id))})

    def _chat_with(self, to: str) -> tuple[Chat | None, Member | None]:
        """The 1:1 chat with a person (name or email); for an email without a chat, the person."""
        if "@" not in to:
            one_on_ones = self._build_chats(self._select_conversations(kind="chat"))
            try:
                return rules.pick_one(one_on_ones, to, "1:1 chat", lambda c: c.title), None
            except InvalidInputError as exc:
                raise InvalidInputError(f"{exc} To start a new chat, give the person's email.") from exc
        person = self._profile_by_email(to.strip())
        cached = self.__dict__.get("_conversations") or self._session.cached_conversations()
        if cached is not None:
            for conv in cached:
                if rules.other_member_mri(str(conv.get("id", "")), self._me.mri) == person.mri:
                    return self._chat(conv), None
        me_id = self._me.mri.removeprefix(rules.ORGID_PREFIX)
        other_id = person.mri.removeprefix(rules.ORGID_PREFIX)
        if person.mri.startswith(rules.ORGID_PREFIX) and me_id != other_id:
            a, b = sorted((me_id, other_id))
            direct_id = f"19:{a}_{b}@unq.gbl.spaces"
            try:
                direct = self._session.request(
                    CHAT, f"/v1/users/ME/conversations/{_q(direct_id)}?view=msnp24Equivalent"
                )
                if isinstance(direct, dict) and direct.get("id"):
                    return self._chat(direct), None
            except (NotFoundError, TeamsApiError):
                pass
            except TeamsAuthError as exc:
                if "(403)" not in str(exc):
                    raise
        for conv in self._conversations:
            if rules.other_member_mri(str(conv.get("id", "")), self._me.mri) == person.mri:
                return self._chat(conv), None
        return None, person

    def _draft_members(self, target: Chat | None, person: Member | None) -> list[Member]:
        if target is None:
            return [m for m in (person, self._me) if m]
        return self._members(target.id)

    def send(self, draft_ref: str, *, send_at: datetime | None = None) -> str:
        """Send (or schedule) a previously saved local Teams draft."""
        draft_id = self._refs.get(draft_ref, kinds="d").item_id
        draft = self._store.get_draft(draft_id)
        settings = self._ctx.settings
        rules.check_protected(draft.chat_title, settings.teams_protected)
        if send_at is not None and send_at <= now():
            raise InvalidInputError("send_at is in the past.")
        if draft.files and send_at is not None:
            raise InvalidInputError("A message with files cannot be scheduled; send it now.")
        contents = [read_unchanged(f) for f in draft.files]
        self._ctx.audit.guard("teams_send")
        draft = self._store.take_draft(draft_id)
        progress = _Progress()
        try:
            target, message_id = self._deliver(draft, contents, send_at, progress)
        except BaseException:
            if not progress.files_landed:
                self._store.put_draft(draft)
            raise
        self._session.invalidate_conversations()
        self.__dict__.pop("_conversations", None)
        when = f" (scheduled for {send_at:%Y-%m-%d %H:%M})" if send_at else ""
        names = f" [files: {', '.join(f.name for f in draft.files)}]" if draft.files else ""
        self._ctx.audit.record("teams_send", f"{draft.chat_title}{when}: {one_line(draft.text, 80)}{names}")
        ref = self._refs.put(BackendId("p", message_id, target)) if message_id else ""
        verb = "Scheduled" if send_at else "Sent"
        return f"{verb} to {draft.chat_title} ({draft.chat_kind}){when}." + (
            f" Message {ref}." if ref else ""
        )

    def _deliver(
        self, draft: TeamsDraft, contents: list[bytes], send_at: datetime | None, progress: _Progress
    ) -> tuple[str, str]:
        """Create the chat if needed, upload and share the files, post (or schedule) the message.

        Returns the conversation target and the new message ID.

        Raises:
            _FilesLanded: Something failed after a file reached OneDrive (the message says what exists).
        """
        chat_id = draft.chat_id or self._start_chat(draft)
        cards = self._upload_files(draft, contents, progress) if draft.files else []
        target = chat_id
        if draft.chat_kind == "channel" and draft.reply_to_id:
            target = f"{chat_id};messageid={draft.reply_to_id}"
        payload = rules.message_payload(
            draft.html,
            display_name=self._me.name,
            mentions=draft.mentions,
            client_id=rules.client_message_id(),
            files=cards,
        )
        if send_at is not None:
            path, body = "/v1/users/ME/drafts", rules.scheduled_payload(target, payload, send_at)
        else:
            path, body = f"/v1/users/ME/conversations/{_q(target)}/messages", payload
        try:
            reply = self._session.request(CHAT, path, method="POST", body=body) or {}
        except M365Error as exc:
            if not cards:
                raise
            shared = ", ".join(str(c["objectUrl"]) for c in cards)
            raise _FilesLanded(
                f"The files were uploaded and shared with the chat members ({shared}), but the message "
                f"failed: {exc}. The draft is removed, so a retry cannot duplicate the files."
            ) from exc
        return target, str(reply.get("OriginalArrivalTime") or "")

    def _upload_files(
        self, draft: TeamsDraft, contents: list[bytes], progress: _Progress
    ) -> list[dict[str, Any]]:
        """Upload each file to OneDrive and share it with the chat members; the cards for the message.

        `progress.files_landed` is set as soon as an upload may have created a file, so a failure from
        then on keeps the draft removed (a retry would duplicate files).

        Raises:
            _FilesLanded: A file failed once uploading had started; the message says what already exists.
        """
        drive = ChatFiles(self._session)
        drive.site()
        cards: list[dict[str, Any]] = []
        for file, data in zip(draft.files, contents, strict=True):
            step = "upload"
            progress.files_landed = True
            try:
                item = drive.upload(file.name, data)
                step = "share"
                cards.append(rules.file_card(item, drive.share(item, draft.shared_with)))
            except M365Error as exc:
                if not cards and step == "upload" and isinstance(exc, TeamsAuthError):
                    progress.files_landed = False
                    raise
                done = [str(c["objectUrl"]) for c in cards]
                lines = [
                    f"Sending stopped at {file.name} ({step} failed: {exc}). Nothing was posted to the chat."
                ]
                if done:
                    lines.append(
                        "Already uploaded and shared with the chat members: " + ", ".join(done) + "."
                    )
                where = f"your OneDrive folder '{CHAT_FOLDER}'"
                lines.append(
                    f"{file.name} is in {where}; check who can open it there (Manage access)."
                    if step == "share"
                    else f"{file.name} may already be in {where}; check before you send it again."
                )
                lines.append("The draft is removed, so a retry cannot duplicate files.")
                raise _FilesLanded(" ".join(lines)) from exc
        return cards

    def _start_chat(self, draft: TeamsDraft) -> str:
        if draft.to is None:
            raise InvalidInputError("The draft has no chat.")
        body = {"members": [{"mri": draft.to.mri, "role": "Admin"}]}
        reply = self._session.request(CHAT, "/v1/users/ME/conversations", method="PUT", body=body) or {}
        conv_id = str(reply.get("id") or "")
        if not conv_id:
            raise BackendUnavailableError("Teams did not create the chat; nothing was sent.")
        return conv_id

    def status(self, query: str) -> Presence:
        """Look up a colleague's live Teams presence, status note, and directory card."""
        card = self._resolve_contact(query)
        reply = self._session.request(
            PRESENCE,
            "/v1/presence/getpresence/",
            method="POST",
            body=[{"mri": card["mri"]}],
            auth=(SPACES,),
        )
        rows = reply if isinstance(reply, list) else []
        raw = next((r.get("presence") or {} for r in rows if r.get("mri") == card["mri"]), {})
        return Presence(
            name=card["name"],
            mri=card["mri"],
            email=card["email"],
            title=card["title"],
            department=card["department"],
            office=card["office"],
            **rules.parse_presence(raw),
        )

    def mark_read(self, chat: str) -> str:
        """Mark a chat or channel read up to its newest message."""
        target = self._resolve(chat)
        last = self._last_message_id(target.id)
        if not last:
            return f"{target.title}: no messages to mark."
        self._session.request(
            CHAT,
            f"/v1/users/ME/conversations/{_q(target.id)}/properties?name=consumptionhorizon",
            method="PUT",
            body={"consumptionhorizon": rules.consumption_horizon(last)},
        )
        self._session.invalidate_conversations()
        self.__dict__.pop("_conversations", None)
        return f"Marked {target.title} read."

    def _last_message_id(self, conv_id: str) -> str:
        path = (
            f"/v1/users/ME/conversations/{_q(conv_id)}/messages?view={_MESSAGE_VIEW}&pageSize=1&startTime=1"
        )
        reply = self._session.request(CHAT, path) or {}
        messages = reply.get("messages") or []
        return str(messages[0].get("id")) if messages else ""

    def digest(self, *, unread_only: bool = True, limit: int = 15) -> Digest:
        """Mentions/replies to you, plus unread conversations (only unread chat titles resolved)."""
        mentions_path = (
            f"/v1/users/ME/conversations/{_MENTIONS}/messages?view={_MESSAGE_VIEW}"
            f"&pageSize={max(limit * 2, 20)}&startTime=1"
        )
        convs_path = f"/v1/users/ME/conversations?view=msnp24Equivalent&pageSize={_LIST_SIZE}"
        reply: dict[str, Any] = {}
        if "_conversations" not in self.__dict__ and self._session.cached_conversations(_LIST_SIZE) is None:
            convs_reply, mentions_reply = self._session.request_many(
                CHAT, [convs_path, mentions_path], return_errors=True
            )
            if isinstance(convs_reply, M365Error):
                raise convs_reply
            convs = self._filter_listed(convs_reply)[0]
            self._session.remember_conversations(convs, page_size=_LIST_SIZE)
            self.__dict__["_conversations"] = convs
            reply = {} if isinstance(mentions_reply, M365Error) else (mentions_reply or {})
        else:
            try:
                reply = self._session.request(CHAT, mentions_path) or {}
            except M365Error:
                reply = {}
        unread = self.chats(unread_only=True, limit=limit).items
        mentions: list[Mention] = []
        for raw in reply.get("messages") or []:
            item = rules.parse_activity(raw)
            if item is None or (unread_only and not item["unread"]):
                continue
            ref = self._refs.put(BackendId("p", item["message_id"], item["thread"]))
            chat_ref = self._refs.put(BackendId("c", rules.conversation_id(item["thread"])))
            mentions.append(
                Mention(
                    ref=ref,
                    chat_ref=chat_ref,
                    who=one_line(item["who"], 50),
                    where=one_line(item["where"], 50),
                    kind=item["kind"],
                    preview=item["preview"],
                    time=item["time"],
                    unread=item["unread"],
                )
            )
            if len(mentions) >= limit:
                break
        return Digest(mentions=mentions, unread=unread)

    def search(self, query: str, *, offset: int = 0, limit: int = 15) -> Page[SearchHit]:
        """Full-text search across Teams chats and channels."""
        if not query.strip():
            raise InvalidInputError("Give something to search for.")
        body = {
            "Scenario": {"Name": "powerbar"},
            "Cvid": str(uuid.uuid4()),
            "EntityRequests": [
                {
                    "EntityType": "Message",
                    "ContentSources": ["Teams"],
                    "Provenances": ["Teams"],
                    "Query": {"QueryString": query, "DisplayQueryString": query},
                    "From": offset,
                    "Size": min(max(limit, 1), 50) + 1,
                }
            ],
        }
        reply = self._session.request(
            SUBSTRATE,
            "/search/api/v1/suggestions?scenario=powerbar",
            method="POST",
            body=body,
            auth=(SUBSTRATE_OFFICE,),
        )
        hits: list[SearchHit] = []
        for group in (reply or {}).get("Groups") or []:
            for s in group.get("Suggestions") or []:
                thread = str(s.get("ClientThreadId") or "")
                if not thread.startswith("19:") and not thread.startswith("48:"):
                    continue
                team, channel = str(s.get("Team") or ""), str(s.get("Channel") or "")
                where = f"{team} / {channel}" if team and channel else team or channel
                hits.append(
                    SearchHit(
                        chat_ref=self._refs.put(BackendId("c", thread)),
                        kind=rules.search_kind(str(s.get("ThreadType") or "")),
                        who=one_line(rules.sender_name(s.get("From")), 50),
                        where=one_line(where, 50),
                        preview=one_line(str(s.get("Preview") or ""), 160),
                        time=rules.parse_time(s.get("DateTimeSent")),
                    )
                )
        return Page(items=hits[:limit], offset=offset, has_more=len(hits) > limit)

    def files(self, chat: str, *, limit: int = 30) -> list[SharedFile]:
        """List files shared in a chat's recent messages."""
        found: list[SharedFile] = []
        for raw, entry in self._file_messages(chat):
            found.append(
                SharedFile(
                    name=entry["name"],
                    file_type=entry["type"],
                    who=one_line(str(raw.get("imdisplayname") or ""), 40),
                    time=rules.parse_time(raw.get("originalarrivaltime") or raw.get("composetime")),
                )
            )
            if len(found) >= limit:
                break
        return found

    def file_text(self, chat: str, name: str) -> FileText:
        """Extract text of a shared file from a chat's recent messages."""
        match = self._pick_file(self._shared_entries(chat), name)
        text, cut = extract_bytes(
            match["name"], download_file(self._session, match), self._ctx.settings.body_max_chars
        )
        return FileText(name=match["name"], text=text, truncated=cut)

    def save_files(self, chat: str, save_to: str, *, name: str | None = None) -> SavedFiles:
        """Save one named file (or every recent shared file) from a chat into `save_to`."""
        entries = self._shared_entries(chat)
        if name:
            entries = [self._pick_file(entries, name)]
        directory = Path(local_path(save_to))
        saved: list[str] = []
        failed: list[str] = []
        for entry in entries:
            try:
                saved.append(str(save_new(directory, entry["name"], download_file(self._session, entry))))
            except (M365Error, OSError) as exc:
                if name:
                    raise
                failed.append(f"{entry['name']}: {exc}")
        return SavedFiles(saved=saved, failed=failed)

    def _shared_entries(self, chat: str) -> list[dict[str, str]]:
        """Files in the chat's recent messages, newest first, each file once (a file can be posted twice)."""
        seen: set[str] = set()
        out: list[dict[str, str]] = []
        for _, entry in self._file_messages(chat):
            if entry["url"] not in seen:
                seen.add(entry["url"])
                out.append(entry)
        return out

    @staticmethod
    def _pick_file(entries: list[dict[str, str]], name: str) -> dict[str, str]:
        """The file with this name (the newest when several share it), else the one partial match."""
        exact = [e for e in entries if e["name"].casefold() == name.casefold()]
        return exact[0] if exact else rules.pick_one(entries, name, "shared file", lambda e: e["name"])

    def image(self, image_ref: str) -> TeamsImage:
        """Download an image from a Teams message (full size first, falling back to the scaled view)."""
        found = rules.image_object(self._refs.get(image_ref, kinds="i").item_id)
        if found is None:
            raise InvalidInputError(f"{image_ref} is not an image stored in Teams.")
        base, object_id = found
        data = b""
        for view in ("imgpsh_fullsize_anim", "imgo"):
            try:
                data = self._session.download(base, f"/v1/objects/{object_id}/views/{view}", auth=("ams",))
            except NotFoundError:
                continue
            if len(data) <= _IMAGE_MAX:
                break
        mime = rules.image_type(data)
        if mime is None or len(data) > _IMAGE_MAX:
            raise InvalidInputError(
                f"Teams gave no viewable image for {image_ref} (missing, too large or not an image)."
            )
        return TeamsImage(ref=image_ref, mime=mime, data=data)

    def _file_messages(self, chat: str) -> Iterator[tuple[dict[str, Any], dict[str, str]]]:
        """Yield (message, file-entry) pairs for files in a chat's recent messages, newest first."""
        target = self._resolve(chat)
        path = (
            f"/v1/users/ME/conversations/{_q(target.id)}/messages?view={_MESSAGE_VIEW}"
            f"&pageSize={_FILE_SCAN}&startTime=1"
        )
        reply = self._session.request(CHAT, path) or {}
        for raw in reply.get("messages") or []:
            for entry in rules.file_entries(raw.get("properties") or {}):
                yield raw, entry

    def update_message(
        self,
        message_ref: str,
        *,
        react: str | None = None,
        remove_react: bool = False,
        edit: str | None = None,
        delete: bool = False,
        body_format: BodyFormat = "markdown",
    ) -> str:
        """React to a Teams message, or edit or delete one of your own."""
        ref = self._refs.get(message_ref, kinds="p")
        conv_id = ref.container_id.split(";", 1)[0]
        base = f"/v1/users/ME/conversations/{_q(conv_id)}/messages/{ref.item_id}"
        chosen = [bool(react or remove_react), edit is not None, delete]
        if sum(chosen) != 1:
            raise InvalidInputError("Give exactly one of: react, edit, delete.")
        if remove_react and not react:
            raise InvalidInputError("Give react=<emoji> with remove_react=true.")
        if delete:
            self._ctx.audit.guard("teams_delete")
            self._session.request(CHAT, f"{base}?behavior=softDelete", method="DELETE")
            self._ctx.audit.record("teams_delete", f"message {message_ref}")
            return "Message deleted."
        if edit is not None:
            rules.check_body(edit)
            self._ctx.audit.guard("teams_edit")
            content, _ = rules.body_html(edit, body_format, [])
            self._session.request(
                CHAT, base, method="PUT", body=rules.edit_payload(content, ref.item_id, self._me.name)
            )
            self._ctx.audit.record("teams_edit", f"message {message_ref}")
            return "Message edited."
        key = rules.reaction_key(react or "")
        self._ctx.audit.guard("teams_react")
        if remove_react:
            self._session.request(
                CHAT,
                f"{base}/properties?name=emotions",
                method="DELETE",
                body={"emotions": {"key": key, "value": ref.item_id}},
            )
            self._ctx.audit.record("teams_react", f"removed {key} on {message_ref}")
            return f"Removed reaction {key}."
        self._session.request(
            CHAT,
            f"{base}/properties?name=emotions",
            method="PUT",
            body={"emotions": {"key": key, "value": ref.item_id}},
        )
        self._ctx.audit.record("teams_react", f"{key} on {message_ref}")
        return f"Reacted {key}."

    def _resolve_contact(self, query: str) -> dict[str, str]:
        """Resolve a colleague by name or email to an MRI and directory card via the people directory."""
        if "@" in query:
            card = self._card_by_email(query.strip())
            if card:
                return card
        people = self._search_people(query)
        if not people:
            raise InvalidInputError(f"No Teams user matches {query!r}. Try a full name or an email.")
        exact = [p for p in people if query.casefold() in (p["name"].casefold(), p["email"].casefold())]
        chosen = exact or people
        if len(chosen) > 1:
            names = ", ".join(dict.fromkeys(p["name"] for p in chosen))
            raise InvalidInputError(f"{query!r} matches several people: {names}. Use a full name or email.")
        return chosen[0]

    def _search_people(self, query: str) -> list[dict[str, str]]:
        body = {
            "Scenario": {"Name": "peoplepicker.newChat"},
            "Cvid": str(uuid.uuid4()),
            "EntityRequests": [
                {
                    "Query": {"QueryString": query, "DisplayQueryString": query},
                    "EntityType": "People",
                    "Provenances": ["Mailbox", "Directory"],
                    "From": 0,
                    "Size": 10,
                }
            ],
        }
        reply = self._session.request(
            SUBSTRATE,
            "/search/api/v1/suggestions?scenario=peoplepicker.newChat",
            method="POST",
            body=body,
            auth=(SUBSTRATE_AUD,),
        )
        out: list[dict[str, str]] = []
        for group in (reply or {}).get("Groups") or []:
            for s in group.get("Suggestions") or []:
                mri = str(s.get("MRI") or "")
                if not mri.startswith("8:"):
                    continue
                emails = s.get("EmailAddresses") or []
                out.append(
                    {
                        "mri": mri,
                        "name": str(s.get("DisplayName") or s.get("Text") or ""),
                        "email": str(emails[0] if emails else s.get("QueryText") or ""),
                        "title": str(s.get("JobTitle") or ""),
                        "department": str(s.get("Department") or ""),
                        "office": str(s.get("OfficeLocation") or s.get("AdditionalOfficeLocation") or ""),
                    }
                )
        return out

    def _card_by_email(self, email: str) -> dict[str, str] | None:
        reply = self._session.request(
            MIDDLE_TIER, _PROFILE_PATH.format("true"), method="POST", body=[email], auth=(SPACES,)
        )
        values = reply.get("value") if isinstance(reply, dict) else None
        card = (values or [None])[0]
        if not isinstance(card, dict) or not card.get("mri"):
            return None
        return {
            "mri": str(card["mri"]),
            "name": str(card.get("displayName") or card.get("givenName") or ""),
            "email": str(card.get("email") or card.get("userPrincipalName") or email),
            "title": str(card.get("jobTitle") or ""),
            "department": str(card.get("department") or ""),
            "office": str(card.get("userLocation") or ""),
        }


def _last_time(conv: dict[str, Any]) -> datetime | None:
    last = conv.get("lastMessage") or {}
    return rules.parse_time(
        last.get("originalarrivaltime") or (conv.get("properties") or {}).get("lastimreceivedtime")
    )


def _profiles_of(reply: Any) -> list[Member]:
    values = reply.get("value") if isinstance(reply, dict) else reply
    out = []
    for p in values if isinstance(values, list) else []:
        if isinstance(p, dict) and p.get("mri"):
            out.append(
                Member(
                    name=str(p.get("displayName") or p.get("givenName") or ""),
                    mri=str(p["mri"]),
                    email=str(p.get("email") or p.get("userPrincipalName") or ""),
                )
            )
    return out
