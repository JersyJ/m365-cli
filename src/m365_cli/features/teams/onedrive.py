from __future__ import annotations

import hashlib
import urllib.parse
from collections.abc import Callable, Iterable
from pathlib import Path
from typing import Any

from m365_cli.backends.teams.session import TeamsApiError, TeamsAuthError, TeamsSession
from m365_cli.core.errors import BackendUnavailableError, InvalidInputError, M365Error
from m365_cli.core.paths import local_path
from m365_cli.features.teams.models import AttachedFile, Member

SHAREPOINT_AUD = "00000003-0000-0ff1-ce00-000000000000"
CHAT_FOLDER = "Microsoft Teams Chat Files"
"""The OneDrive folder Teams puts chat files in."""
MAX_FILE = 250 * 1024 * 1024
"""Largest file we send; the bytes travel base64-encoded through the browser tab in chunks."""
SIMPLE_UPLOAD = 4 * 1024 * 1024
"""Files up to this size go up in one request, as Teams does; larger ones through an upload session."""
DOWNLOAD_CHUNK = 16 * 1024 * 1024
"""Range size for chunked SharePoint downloads."""
_ORGID = "8:orgid:"
_EXISTING_ACCESS = "existingAccess"
"""Scope of the link that works only for people who already have access; it grants nothing itself."""


def local_files(paths: Iterable[str] | None) -> list[AttachedFile]:
    """The files to attach, checked and pinned (size, SHA-256) when the draft is made.

    Raises:
        InvalidInputError: A file is missing, empty or larger than MAX_FILE.
    """
    files = []
    for raw in paths or []:
        path = Path(local_path(raw))
        if not path.is_file():
            raise InvalidInputError(f"File not found: {path}")
        size = path.stat().st_size
        if size == 0:
            raise InvalidInputError(f"{path.name} is empty.")
        if size > MAX_FILE:
            limit = MAX_FILE // 2**20
            raise InvalidInputError(f"{path.name} is larger than {limit} MB; share a link instead.")
        digest = hashlib.sha256(path.read_bytes()).hexdigest()
        files.append(AttachedFile(name=path.name, path=str(path), size=size, sha256=digest))
    return files


def read_unchanged(file: AttachedFile) -> bytes:
    """The file's bytes, refused when it changed since the draft was made.

    Raises:
        InvalidInputError: The file is gone or its content differs from the previewed one.
    """
    try:
        data = Path(file.path).read_bytes()
    except OSError as exc:
        raise InvalidInputError(f"{file.name} cannot be read any more: {exc}") from exc
    if hashlib.sha256(data).hexdigest() != file.sha256:
        raise InvalidInputError(f"{file.name} changed after the draft was made. Draft it again.")
    return data


def recipients(members: Iterable[Member], is_me: Callable[[Member], bool]) -> list[Member]:
    """The chat members who get view access: everyone but me, each found in my organization's directory.

    People from other organizations (external access) also have 8:orgid: IDs, but the directory lookup
    does not find them, so they have no e-mail address here.

    Raises:
        InvalidInputError: A member is not in my organization's directory.
    """
    others = [m for m in members if not is_me(m)]
    outside = [m.name or m.mri for m in others if not m.mri.startswith(_ORGID) or not m.email]
    if outside:
        raise InvalidInputError(
            "Files can only be shared with people in your organization's directory; not with "
            + ", ".join(outside)
            + "."
        )
    return others


class ChatFiles:
    """Upload chat files to the user's OneDrive and share them, the way Teams web does."""

    def __init__(self, session: TeamsSession) -> None:
        """Use the Teams tab's SharePoint token through `session`."""
        self._session = session
        self._site = ""

    def site(self) -> str:
        """The user's OneDrive site URL, e.g. https://contoso-my.sharepoint.com/personal/jane_contoso_com.

        Raises:
            TeamsAuthError: Teams has not signed in to OneDrive in this browser yet.
        """
        if not self._site:
            host = self._session.one_drive()
            drive = self._request(host, "/_api/v2.0/me/drive?$select=webUrl") or {}
            web = str(drive.get("webUrl") or "")
            if "/personal/" not in web:
                raise TeamsAuthError(f"OneDrive did not return your personal site (got {web or 'nothing'}).")
            self._site = web.rsplit("/", 1)[0]
        return self._site

    def upload(self, name: str, data: bytes) -> dict[str, Any]:
        """Upload into the chat files folder; a name already taken gets a new one, never a replacement."""
        site = self.site()
        target = urllib.parse.quote(f"{CHAT_FOLDER}/{name}")
        if len(data) <= SIMPLE_UPLOAD:
            item = self._request(
                site,
                f"/_api/v2.0/drive/root:/{target}:/content?@name.conflictBehavior=rename&$select=*,sharepointIds,webDavUrl",
                method="PUT",
                raw=data,
                headers={"Content-Type": "application/octet-stream"},
            )
        else:
            upload = self._request(
                site,
                f"/_api/v2.0/drive/root:/{target}:/createUploadSession",
                method="POST",
                body={"item": {"@name.conflictBehavior": "rename"}},
            )
            upload_url = str((upload or {}).get("uploadUrl") or "")
            if not upload_url:
                raise BackendUnavailableError(f"OneDrive did not open an upload session for {name}.")
            item = self._session.upload(upload_url, data)
        item = item or {}
        if not item.get("sharepointIds") or not item.get("webDavUrl"):
            path = f"/_api/v2.0/drive/items/{item.get('id')}?$select=*,sharepointIds,webDavUrl"
            item = self._request(site, path) or {}
        if not (item.get("sharepointIds") or {}).get("listItemUniqueId") or not item.get("webDavUrl"):
            raise BackendUnavailableError(f"OneDrive did not confirm the upload of {name}.")
        return item

    def share(self, item: dict[str, Any], people: list[Member]) -> dict[str, Any] | None:
        """Give `people` view access; returns the permission for the file card, None if nobody else is in it.

        The permission is a 'specific people' view link. Where the organization's default link is 'people
        with existing access', OneDrive grants each person access directly and returns no such link; the
        permission is then the existing-access link, after checking that every person can view the file.
        """
        if not people:
            return None
        unique = item["sharepointIds"]["listItemUniqueId"]
        reply = self._request(
            self.site(),
            f"/_api/v2.0/sites/root/items/{unique}/driveItem/invite",
            method="POST",
            body={
                "recipients": [{"objectId": m.mri.removeprefix(_ORGID)} for m in people],
                "roles": ["read"],
            },
            headers={"Prefer": "ReturnSpecificErrorCode,getDefaultLink"},
        )
        links = [
            p
            for p in (reply or {}).get("value") or []
            if (p.get("link") or {}).get("webUrl") and p["link"].get("scope") != _EXISTING_ACCESS
        ]
        if not links:
            return self._direct_access(item, people)
        link = links[0]
        scope, kind = link["link"].get("scope"), link["link"].get("type")
        if scope != "users" or kind != "view" or set(link.get("roles") or ["read"]) != {"read"}:
            path = f"/_api/v2.0/sites/root/items/{unique}/driveItem/permissions/{link.get('id')}"
            try:
                self._request(self.site(), path, method="DELETE")
            except M365Error as exc:
                url = link["link"].get("webUrl")
                raise BackendUnavailableError(
                    f"OneDrive made a {scope}/{kind} link for {item.get('name')} ({url}) instead of a view "
                    f"link for the chat members, and removing it failed ({exc}). Remove it in OneDrive under "
                    "Manage access. Nothing was sent."
                ) from exc
            raise BackendUnavailableError(
                f"OneDrive made a {scope}/{kind} link for {item.get('name')} instead of a view link for the "
                "chat members; it was removed and nothing was sent."
            )
        return link

    def _direct_access(self, item: dict[str, Any], people: list[Member]) -> dict[str, Any]:
        """The existing-access link of a file that `people` were given view access to directly.

        Raises:
            BackendUnavailableError: Someone has no direct view-only access, or there is no such link.
        """
        unique = item["sharepointIds"]["listItemUniqueId"]
        reply = self._request(self.site(), f"/_api/v2.0/sites/root/items/{unique}/driveItem/permissions")
        permissions = (reply or {}).get("value") or []
        viewers = {
            str(((p.get("grantedToV2") or {}).get("user") or {}).get("id") or "").lower()
            for p in permissions
            if p.get("roles") == ["read"]
        }
        missing = [m.name or m.mri for m in people if m.mri.removeprefix(_ORGID).lower() not in viewers]
        if missing:
            raise BackendUnavailableError(
                f"OneDrive did not return a sharing link for {item.get('name')} and gave no view access to "
                + ", ".join(missing)
                + "."
            )
        for permission in permissions:
            link = permission.get("link") or {}
            if link.get("scope") == _EXISTING_ACCESS and link.get("webUrl"):
                return permission
        raise BackendUnavailableError(f"OneDrive did not return a sharing link for {item.get('name')}.")

    def _request(self, base: str, path: str, **kwargs: Any) -> Any:
        return self._session.request(base, path, auth=(SHAREPOINT_AUD,), **kwargs)


def sharepoint_hosts(session: TeamsSession) -> set[str]:
    """The organization's SharePoint hosts, derived from the OneDrive host Teams signed in to."""
    one_drive = urllib.parse.urlsplit(session.one_drive()).hostname
    if not one_drive or "-my." not in one_drive:
        raise TeamsAuthError(
            "Teams has no OneDrive sign-in in this browser yet. Open Files in the Teams window once, "
            "then retry."
        )
    return {one_drive, one_drive.replace("-my.", ".", 1)}


def download_file(session: TeamsSession, entry: dict[str, str]) -> bytes:
    """Download a shared file's bytes from the organization's SharePoint in chunks.

    Locations come from messages written by other people, so the SharePoint token is only ever sent
    to the user's own organization's SharePoint hosts.

    Raises:
        InvalidInputError: The file is not stored in the organization's SharePoint.
    """
    base = entry.get("base", "").rstrip("/")
    url = entry["url"]
    host = urllib.parse.urlsplit(base).hostname or ""
    if (
        not base.startswith("https://")
        or host not in sharepoint_hosts(session)
        or urllib.parse.urlsplit(url).hostname != host
        or not url.startswith(base)
    ):
        raise InvalidInputError(
            f"{entry['name']} is not in your organization's SharePoint ({host or 'unknown host'}); "
            "not downloaded."
        )
    relative = urllib.parse.unquote(url[len(base) :].lstrip("/"))
    for prefix in ("Documents/", "Shared Documents/"):
        relative = relative.removeprefix(prefix)
    item = f"/_api/v2.0/drive/root:/{urllib.parse.quote(relative)}"
    meta = session.request(base, f"{item}?$select=size,eTag", auth=(SHAREPOINT_AUD,)) or {}
    size, etag = int(meta.get("size") or 0), str(meta.get("eTag") or "")
    data = bytearray()
    while len(data) < size:
        end = min(len(data) + DOWNLOAD_CHUNK, size) - 1
        headers = {"Range": f"bytes={len(data)}-{end}"} | ({"If-Match": etag} if etag else {})
        try:
            part = session.download(base, f"{item}:/content", auth=(SHAREPOINT_AUD,), headers=headers)
        except TeamsApiError as exc:
            if exc.status == 412:
                raise BackendUnavailableError(
                    f"{entry['name']} changed while downloading; try again."
                ) from exc
            raise
        if not data and len(part) == size:
            return part
        if len(part) != end - len(data) + 1:
            raise BackendUnavailableError(f"{entry['name']} came back incomplete; try again.")
        data += part
    return bytes(data)
