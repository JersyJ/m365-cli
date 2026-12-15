from __future__ import annotations

from datetime import datetime
from typing import Literal

from pydantic import BaseModel, ConfigDict, Field

ChatKind = Literal["chat", "group", "meeting", "channel"]
CHAT_KINDS: tuple[ChatKind, ...] = ("chat", "group", "meeting", "channel")


class Member(BaseModel):
    """A person in a chat: display name and Teams user ID (MRI, e.g. '8:orgid:<guid>')."""

    model_config = ConfigDict(frozen=True)

    name: str
    mri: str
    email: str = ""


class Chat(BaseModel):
    """A Teams conversation: 1:1 chat, group chat, meeting chat or channel.

    Attributes:
        muted: You muted it in Teams (no notifications for new messages).
    """

    model_config = ConfigDict(frozen=True)

    ref: str
    id: str
    kind: ChatKind
    title: str
    last_time: datetime | None = None
    last_from: str = ""
    last_preview: str = ""
    unread: bool = False
    muted: bool = False


class TeamsMessage(BaseModel):
    """One message, already converted to plain text.

    Attributes:
        quote: "Sender: preview" of the message this one replies to ('' when none).
        reactions: Reaction key (e.g. 'like', '1f525_fire') to number of people.
        system: An event like "X added Y", not a message somebody wrote.
    """

    model_config = ConfigDict(frozen=True)

    ref: str
    id: str
    sender: str
    sender_mri: str = ""
    time: datetime | None = None
    text: str = ""
    edited: bool = False
    deleted: bool = False
    system: bool = False
    quote: str = ""
    mentions: list[str] = Field(default_factory=list)
    reactions: dict[str, int] = Field(default_factory=dict)
    files: list[str] = Field(default_factory=list)
    images: list[str] = Field(default_factory=list)


class TeamsImage(BaseModel):
    """An image from a Teams message: its bytes and MIME type."""

    model_config = ConfigDict(frozen=True)

    ref: str
    mime: str
    data: bytes


class MessagePage(BaseModel):
    """Messages of one chat, oldest first; `older` is the cursor ref for the previous page."""

    model_config = ConfigDict(frozen=True)

    chat: Chat
    messages: list[TeamsMessage]
    older: str | None = None


class AttachedFile(BaseModel):
    """A local file to send with a draft, pinned by size and SHA-256: the send uploads what was previewed."""

    model_config = ConfigDict(frozen=True)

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
    reply_to_mri: str = ""
    reply_to_name: str = ""
    mentions: list[Member] = Field(default_factory=list)
    files: list[AttachedFile] = Field(default_factory=list)
    shared_with: list[Member] = Field(default_factory=list)
    created: datetime


class Presence(BaseModel):
    """A colleague's live Teams presence plus their directory card."""

    model_config = ConfigDict(frozen=True)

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


class Mention(BaseModel):
    """An @mention, reply or reaction directed at you, from the Teams activity feed.

    Attributes:
        chat_ref: The `c:` ref of the chat or channel the message is in, for replying or reading it.
    """

    model_config = ConfigDict(frozen=True)

    ref: str
    chat_ref: str = ""
    who: str
    where: str
    kind: str
    preview: str = ""
    time: datetime | None = None
    unread: bool = True


class Digest(BaseModel):
    """What needs your attention on Teams: mentions/replies to you, and unread conversations."""

    model_config = ConfigDict(frozen=True)

    mentions: list[Mention]
    unread: list[Chat]


class SearchHit(BaseModel):
    """One message matching a search, linked to its conversation for reading or replying."""

    model_config = ConfigDict(frozen=True)

    chat_ref: str
    kind: str
    who: str
    where: str
    preview: str = ""
    time: datetime | None = None


class SharedFile(BaseModel):
    """A file shared in a chat."""

    model_config = ConfigDict(frozen=True)

    name: str
    file_type: str = ""
    who: str = ""
    time: datetime | None = None


class SavedFiles(BaseModel):
    """Result of saving shared files: the paths written and the files that could not be saved."""

    model_config = ConfigDict(frozen=True)

    saved: list[str] = Field(default_factory=list)
    failed: list[str] = Field(default_factory=list)


class FileText(BaseModel):
    """Extracted text of a shared file."""

    model_config = ConfigDict(frozen=True)

    name: str
    text: str
    truncated: bool = False
