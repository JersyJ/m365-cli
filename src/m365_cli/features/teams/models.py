from __future__ import annotations

from datetime import datetime
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

ChatKind = Literal["chat", "group", "meeting", "channel"]


class _Model(BaseModel):
    model_config = ConfigDict(frozen=True)


class Member(_Model):
    """A person in a chat: display name and Teams user ID (MRI, e.g. '8:orgid:<guid>')."""

    name: str
    mri: str
    email: str = ""


class Chat(_Model):
    """A Teams conversation: 1:1 chat, group chat, meeting chat or channel.

    Attributes:
        muted: You muted it in Teams (no notifications for new messages).
    """

    ref: str
    id: str
    kind: ChatKind
    title: str
    last_time: datetime | None = None
    last_from: str = ""
    last_preview: str = ""
    unread: bool = False
    muted: bool = False


class TeamsMessage(_Model):
    """One message, already converted to plain text.

    Attributes:
        quote: "Sender: preview" of the message this one replies to ('' when none).
        reactions: Reaction key (e.g. 'like', '1f525_fire') to number of people.
    """

    ref: str
    id: str
    sender: str
    sender_mri: str = ""
    time: datetime | None = None
    text: str = ""
    edited: bool = False
    deleted: bool = False
    quote: str = ""
    mentions: list[str] = Field(default_factory=list)
    reactions: dict[str, int] = Field(default_factory=dict)
    files: list[str] = Field(default_factory=list)
    images: list[str] = Field(default_factory=list)


class TeamsImage(_Model):
    """An image from a Teams message: its bytes and MIME type."""

    ref: str
    mime: str
    data: bytes


class MessagePage(_Model):
    """Messages of one chat, oldest first; `older` is the cursor ref for the previous page."""

    chat: Chat
    messages: list[TeamsMessage]
    older: str | None = None


class AttachedFile(_Model):
    """A local file to send with a draft, pinned by size and SHA-256: the send uploads what was previewed."""

    name: str
    path: str
    size: int
    sha256: str


class TeamsDraft(BaseModel):
    """A message saved locally until it is sent; Teams itself never sees it before teams_send.

    For a first message to a person without a 1:1 chat, `chat_id` is empty and `to` holds the person.
    `files` are uploaded to the sender's OneDrive on send and shared (view only) with `shared_with`.
    """

    ref: str = ""
    id: str
    chat_id: str = ""
    chat_title: str
    chat_kind: ChatKind = "chat"
    to: Member | None = None
    html: str
    text: str
    reply_to_id: str = ""
    reply_quote: str = ""
    mentions: list[Member] = Field(default_factory=list)
    files: list[AttachedFile] = Field(default_factory=list)
    shared_with: list[Member] = Field(default_factory=list)
    created: datetime


class Presence(_Model):
    """A colleague's live Teams presence plus their directory card."""

    name: str
    mri: str
    email: str = ""
    title: str = ""
    department: str = ""
    office: str = ""
    status: str
    available: bool = False
    out_of_office: bool = False
    ooo_note: str = ""
    message: str = ""
    last_active: datetime | None = None
    device: str = ""


class Mention(_Model):
    """An @mention, reply or reaction directed at you, from the Teams activity feed.

    Attributes:
        chat_ref: The `c:` ref of the chat or channel the message is in, for replying or reading it.
    """

    ref: str
    chat_ref: str = ""
    who: str
    where: str
    kind: str
    preview: str = ""
    time: datetime | None = None
    unread: bool = True


class Digest(_Model):
    """What needs your attention on Teams: mentions/replies to you, and unread conversations."""

    mentions: list[Mention]
    unread: list[Chat]


class SearchHit(_Model):
    """One message matching a search, linked to its conversation for reading or replying."""

    chat_ref: str
    kind: str
    who: str
    where: str
    preview: str = ""
    time: datetime | None = None


class SharedFile(_Model):
    """A file shared in a chat."""

    name: str
    file_type: str = ""
    who: str = ""
    time: datetime | None = None


class SavedFiles(_Model):
    """Result of saving shared files: the paths written and the files that could not be saved."""

    saved: list[str] = Field(default_factory=list)
    failed: list[str] = Field(default_factory=list)


class FileText(_Model):
    """Extracted text of a shared file."""

    name: str
    text: str
    truncated: bool = False
