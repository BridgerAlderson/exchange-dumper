"""Exchange Web Services (EWS) client.

A complete SOAP implementation of the operations the framework needs:
folder/item access, MIME export, search, inbox rules, delegates, OOF,
mail tips, push subscriptions and directory resolution.

Works with Basic/NTLM/Kerberos sessions, Exchange impersonation
(``ApplicationImpersonation``) and delegate access (``FullAccess``).
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any, Mapping, Sequence

from .core import (
    UI,
    AccessDenied,
    AuthenticationError,
    ExDumperError,
    ProtocolError,
    Target,
    get_ui,
)
from .http import ExchangeSession, HttpResponse
from .utils import b64d, b64e, xml_escape

SOAP_NS = "http://schemas.xmlsoap.org/soap/envelope/"
MSG_NS = "http://schemas.microsoft.com/exchange/services/2006/messages"
TYPE_NS = "http://schemas.microsoft.com/exchange/services/2006/types"
ERR_NS = "http://schemas.microsoft.com/exchange/services/2006/errors"

NSMAP = {"s": SOAP_NS, "m": MSG_NS, "t": TYPE_NS, "e": ERR_NS}

for prefix, uri in NSMAP.items():
    ET.register_namespace(prefix, uri)

DISTINGUISHED_FOLDERS = {
    "calendar",
    "contacts",
    "deleteditems",
    "drafts",
    "inbox",
    "journal",
    "notes",
    "outbox",
    "sentitems",
    "tasks",
    "msgfolderroot",
    "root",
    "junkemail",
    "searchfolders",
    "voicemail",
    "recoverableitemsroot",
    "recoverableitemsdeletions",
    "recoverableitemsversions",
    "recoverableitemspurges",
    "archiveroot",
    "archivedeleteditems",
    "archiveinbox",
    "rssfeeds",
    "conversationhistory",
    "scheduled",
    "publicfoldersroot",
    "directory",
    "imcontactlist",
    "peopleconnect",
    "quickcontacts",
    "companycontacts",
    "activities",
    "favorites",
}

SERVER_VERSIONS = {
    "2007": "Exchange2007_SP1",
    "2010": "Exchange2010_SP2",
    "2013": "Exchange2013_SP1",
    "2016": "Exchange2016",
    "2019": "Exchange2016",
}


class EWSError(ExDumperError):
    """A SOAP fault or a non-NoError ResponseCode."""

    def __init__(self, code: str, message: str = "", *, response: "EWSResponse | None" = None):
        super().__init__(f"{code}: {message}" if message else code)
        self.code = code
        self.message = message
        self.response = response

    @property
    def is_not_found(self) -> bool:
        return self.code in {
            "ErrorItemNotFound",
            "ErrorFolderNotFound",
            "ErrorNonExistentMailbox",
            "ErrorInvalidUserPrincipalName",
            "ErrorMailboxNotFound",
        }

    @property
    def is_access_denied(self) -> bool:
        return self.code in {"ErrorAccessDenied", "ErrorImpersonationFailed", "ErrorMissingPermissions"}


def q(tag: str) -> str:
    """Expand ``m:Tag`` / ``t:Tag`` into Clark notation."""
    prefix, _, name = tag.partition(":")
    return f"{{{NSMAP[prefix]}}}{name}"


def _strip_ns(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


@dataclass
class ItemId:
    id: str
    change_key: str = ""

    def xml(self, tag: str = "t:ItemId", mailbox: str | None = None) -> str:
        mailbox_xml = (
            f"<t:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></t:Mailbox>"
            if mailbox
            else ""
        )
        return (
            f'<{tag} Id="{xml_escape(self.id)}" ChangeKey="{xml_escape(self.change_key)}">'
            f"{mailbox_xml}</{tag}>"
        )


@dataclass
class Folder:
    id: str
    change_key: str = ""
    name: str = ""
    parent_id: str = ""
    folder_class: str = ""
    total_count: int = 0
    child_count: int = 0
    unread_count: int = 0
    path: str = ""

    def __str__(self) -> str:  # pragma: no cover - display only
        return self.path or self.name


@dataclass
class Item:
    id: str
    change_key: str = ""
    subject: str = ""
    sender: str = ""
    sender_name: str = ""
    to: list[str] = field(default_factory=list)
    cc: list[str] = field(default_factory=list)
    received: str = ""
    created: str = ""
    item_class: str = ""
    size: int = 0
    is_read: bool = False
    has_attachments: bool = False
    body: str = ""
    body_type: str = "HTML"
    folder_id: str = ""

    @property
    def is_message(self) -> bool:
        return self.item_class.startswith("IPM.Note")

    def to_dict(self) -> dict[str, Any]:
        return {
            "id": self.id,
            "change_key": self.change_key,
            "subject": self.subject,
            "from": self.sender,
            "from_name": self.sender_name,
            "to": self.to,
            "cc": self.cc,
            "received": self.received,
            "created": self.created,
            "class": self.item_class,
            "size": self.size,
            "read": self.is_read,
            "attachments": self.has_attachments,
            "folder_id": self.folder_id,
        }


class EWSResponse:
    """Parsed SOAP response with convenient typed accessors."""

    def __init__(self, http: HttpResponse):
        self.http = http
        self.raw = http.content
        self.root: ET.Element | None = None
        try:
            self.root = ET.fromstring(http.content)
        except ET.ParseError:
            self.root = None
        self.code: str = ""
        self.message: str = ""
        self._parse_status()

    # -- status ----------------------------------------------------------
    def _parse_status(self) -> None:
        if self.root is None:
            self.code = f"HTTP{self.http.status}"
            self.message = self.http.text[:200]
            return
        fault = self.root.find(f".//{q('s:Fault')}")
        if fault is not None:
            code = fault.findtext(f"{q('s:Code')}/{q('s:Value')}") or "soap:Fault"
            reason = fault.findtext(q("s:Reason")) or fault.findtext(".//{*}Text") or ""
            self.code = code.rsplit(":", 1)[-1]
            self.message = reason.strip()
            return
        codes = [el.text or "" for el in self.root.iter(q("m:ResponseCode"))]
        if not codes:
            self.code = "NoError"
            return
        failures = [code for code in codes if code and code != "NoError"]
        if not failures:
            self.code = "NoError"
            return
        # Batch responses can contain several ResponseMessages: the first
        # failure wins, and its MessageText is taken from the owning message.
        self.code = failures[0]
        self.message = ""
        for node in self.root.iter():
            if not str(node.tag).endswith("ResponseMessage"):
                continue
            code_el = node.find(q("m:ResponseCode"))
            if code_el is not None and (code_el.text or "") == self.code:
                text_el = node.find(q("m:MessageText"))
                if text_el is not None:
                    self.message = text_el.text or ""
                break
        if not self.message:
            messages = [el.text or "" for el in self.root.iter(q("m:MessageText"))]
            self.message = messages[0] if messages else ""

    @property
    def ok(self) -> bool:
        return self.code in ("", "NoError")

    @property
    def all_codes(self) -> list[str]:
        if self.root is None:
            return [self.code]
        return [el.text or "" for el in self.root.iter(q("m:ResponseCode"))]

    # -- navigation ------------------------------------------------------
    def find(self, path: str) -> ET.Element | None:
        if self.root is None:
            return None
        return self.root.find(path)

    def findall(self, path: str) -> list[ET.Element]:
        if self.root is None:
            return []
        return self.root.findall(path)

    def text(self, path: str, default: str = "") -> str:
        if self.root is None:
            return default
        return self.root.findtext(path) or default

    def raise_for_status(self) -> "EWSResponse":
        if self.ok:
            return self
        if self.code in ("ErrorAccessDenied", "ErrorImpersonationFailed"):
            raise AccessDenied(f"{self.code}: {self.message}")
        if self.code in ("ErrorInvalidCredentials", "ErrorLogonAsNetworkServiceFailed"):
            raise AuthenticationError(f"{self.code}: {self.message}")
        raise EWSError(self.code, self.message, response=self)


class EWSClient:
    """SOAP client bound to a single Exchange endpoint and mailbox context."""

    def __init__(
        self,
        session: ExchangeSession,
        target: Target,
        *,
        version: str = "Exchange2016",
        impersonate: str | None = None,
        mailbox: str | None = None,
        ui: UI | None = None,
    ) -> None:
        self.session = session
        self.target = target
        self.version = SERVER_VERSIONS.get(version, version)
        self.impersonate = impersonate
        self.mailbox = mailbox  # delegate-access mailbox
        self.ui = ui or get_ui()
        self.url = target.ews_url
        self.last_response: EWSResponse | None = None

    # -- envelope --------------------------------------------------------
    def _headers(self, extra: Mapping[str, str] | None = None) -> str:
        parts = [f'<t:RequestServerVersion Version="{self.version}"/>']
        if self.impersonate:
            parts.append(
                "<t:ExchangeImpersonation><t:ConnectingSID>"
                f"<t:PrimarySmtpAddress>{xml_escape(self.impersonate)}</t:PrimarySmtpAddress>"
                "</t:ConnectingSID></t:ExchangeImpersonation>"
            )
        if extra:
            for name, value in extra.items():
                parts.append(f"<t:{name}>{value}</t:{name}>")
        return "".join(parts)

    def envelope(self, body: str, extra_headers: Mapping[str, str] | None = None) -> str:
        return (
            '<?xml version="1.0" encoding="utf-8"?>'
            f'<s:Envelope xmlns:s="{SOAP_NS}" xmlns:t="{TYPE_NS}" xmlns:m="{MSG_NS}">'
            f"<s:Header>{self._headers(extra_headers)}</s:Header>"
            f"<s:Body>{body}</s:Body>"
            "</s:Envelope>"
        )

    def call(
        self,
        body: str,
        *,
        extra_headers: Mapping[str, str] | None = None,
        timeout: float | None = None,
        raise_on_error: bool = True,
    ) -> EWSResponse:
        payload = self.envelope(body, extra_headers)
        headers = {"Content-Type": "text/xml; charset=utf-8", "Accept": "text/xml"}
        anchor = self.mailbox or self.impersonate
        if anchor:
            headers["X-AnchorMailbox"] = anchor
        response = self.session.post(
            self.url,
            data=payload.encode("utf-8"),
            headers=headers,
            timeout=timeout,
        )
        parsed = EWSResponse(response)
        self.last_response = parsed
        if response.status in (401, 403) and not parsed.ok:
            raise AuthenticationError(
                f"EWS rejected the request (HTTP {response.status})",
                hint="check the credentials, --auth mode and whether the account is mailbox-enabled",
            )
        if response.status >= 500 and parsed.root is None:
            raise ProtocolError(f"EWS returned HTTP {response.status}")
        if raise_on_error:
            parsed.raise_for_status()
        return parsed

    # -- folder helpers --------------------------------------------------
    def _folder_xml(self, folder: str, tag: str = "t:DistinguishedFolderId", mailbox: str | None = None) -> str:
        mailbox = mailbox if mailbox is not None else self.mailbox
        mailbox_xml = (
            f"<t:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></t:Mailbox>"
            if mailbox
            else ""
        )
        if folder.lower() in DISTINGUISHED_FOLDERS:
            return f'<{tag} Id="{folder.lower()}">{mailbox_xml}</{tag}>'
        if folder.startswith("AAMk") or folder.startswith("AQMk") or len(folder) > 40:
            return f'<{tag} Id="{xml_escape(folder)}">{mailbox_xml}</{tag}>'
        # treat as a well-known name anyway; Exchange returns a clear error otherwise
        return f'<{tag} Id="{xml_escape(folder.lower())}">{mailbox_xml}</{tag}>'

    def get_folder(
        self,
        folder: str = "inbox",
        *,
        shape: str = "Default",
        additional: Sequence[str] | None = None,
        mailbox: str | None = None,
    ) -> Folder:
        additional_xml = "".join(f"<t:FieldURI FieldURI=\"{f}\"/>" for f in (additional or []))
        body = (
            "<m:GetFolder>"
            f"<m:FolderShape><t:BaseShape>{shape}</t:BaseShape>"
            f"<t:AdditionalProperties>{additional_xml}</t:AdditionalProperties></m:FolderShape>"
            "<m:FolderIds>"
            f"{self._folder_xml(folder, mailbox=mailbox)}"
            "</m:FolderIds></m:GetFolder>"
        )
        response = self.call(body)
        node = response.find(f".//{q('t:Folder')}")
        if node is None:
            raise EWSError("ErrorFolderNotFound", f"folder {folder!r} not returned", response=response)
        return self._parse_folder(node)

    def find_folders(
        self,
        parent: str = "msgfolderroot",
        *,
        traversal: str = "Deep",
        mailbox: str | None = None,
        page_size: int = 1000,
    ) -> list[Folder]:
        folders: list[Folder] = []
        offset = 0
        while True:
            body = (
                '<m:FindFolder Traversal="%s">' % traversal
                + "<m:FolderShape><t:BaseShape>AllProperties</t:BaseShape></m:FolderShape>"
                + f'<m:IndexedPageFolderView MaxEntriesReturned="{page_size}" Offset="{offset}" BasePoint="Beginning"/>'
                + f"<m:ParentFolderIds>{self._folder_xml(parent, mailbox=mailbox)}</m:ParentFolderIds>"
                + "</m:FindFolder>"
            )
            response = self.call(body)
            root_folder = response.find(f".//{q('m:RootFolder')}")
            if root_folder is None:
                break
            for node in root_folder.findall(q("t:Folders") + "/" + q("t:Folder")):
                folders.append(self._parse_folder(node))
            includes_last = (root_folder.get("IncludesLastItemInRange") or "true").lower() == "true"
            if includes_last or not root_folder.findall(q("t:Folders") + "/" + q("t:Folder")):
                break
            offset += page_size
        self._assign_paths(folders)
        return folders

    def _parse_folder(self, node: ET.Element) -> Folder:
        def txt(path: str, default: str = "") -> str:
            value = node.findtext(q(path))
            return value if value is not None else default

        folder_id = node.find(q("t:FolderId"))
        parent_id = node.find(q("t:ParentFolderId"))
        return Folder(
            id=folder_id.get("Id") if folder_id is not None else "",
            change_key=(folder_id.get("ChangeKey") if folder_id is not None else "") or "",
            name=txt("t:DisplayName"),
            parent_id=(parent_id.get("Id") if parent_id is not None else "") or "",
            folder_class=txt("t:FolderClass"),
            total_count=int(txt("t:TotalCount", "0") or 0),
            child_count=int(txt("t:ChildFolderCount", "0") or 0),
            unread_count=int(txt("t:UnreadCount", "0") or 0),
        )

    @staticmethod
    def _assign_paths(folders: list[Folder]) -> None:
        by_id = {f.id: f for f in folders}
        for folder in folders:
            parts = [folder.name or "(unnamed)"]
            parent = by_id.get(folder.parent_id)
            seen = set()
            while parent is not None and parent.id not in seen:
                seen.add(parent.id)
                parts.append(parent.name or "(unnamed)")
                parent = by_id.get(parent.parent_id)
            folder.path = "/".join(reversed(parts))

    # -- items -----------------------------------------------------------
    def find_items(
        self,
        folder: str = "inbox",
        *,
        query: str | None = None,
        restriction: str | None = None,
        shape: str = "Default",
        max_items: int = 100,
        offset: int = 0,
        order_by: str | None = None,
        mailbox: str | None = None,
        page_size: int = 100,
    ) -> tuple[list[Item], int]:
        items: list[Item] = []
        total = 0
        current = offset
        while len(items) < max_items:
            limit = min(page_size, max_items - len(items))
            view = f'<m:IndexedPageItemView MaxEntriesReturned="{limit}" Offset="{current}" BasePoint="Beginning"/>'
            restriction_xml = f"<m:Restriction>{restriction}</m:Restriction>" if restriction else ""
            query_xml = f"<m:QueryString>{xml_escape(query)}</m:QueryString>" if query else ""
            sort_xml = (
                f"<m:SortOrder><t:FieldOrder Order=\"Descending\"><t:FieldURI FieldURI=\"{order_by}\"/></t:FieldOrder></m:SortOrder>"
                if order_by
                else ""
            )
            body = (
                '<m:FindItem Traversal="Shallow">'
                f"<m:ItemShape><t:BaseShape>{shape}</t:BaseShape>"
                "<t:AdditionalProperties>"
                '<t:FieldURI FieldURI="item:Subject"/>'
                '<t:FieldURI FieldURI="item:DateTimeReceived"/>'
                '<t:FieldURI FieldURI="item:DateTimeCreated"/>'
                '<t:FieldURI FieldURI="message:From"/>'
                '<t:FieldURI FieldURI="message:ToRecipients"/>'
                '<t:FieldURI FieldURI="message:CcRecipients"/>'
                '<t:FieldURI FieldURI="item:Size"/>'
                '<t:FieldURI FieldURI="item:IsRead"/>'
                '<t:FieldURI FieldURI="item:HasAttachments"/>'
                '<t:FieldURI FieldURI="item:ItemClass"/>'
                '<t:FieldURI FieldURI="item:Body"/>'
                "</t:AdditionalProperties></m:ItemShape>"
                f"{view}{query_xml}{sort_xml}{restriction_xml}"
                f"<m:ParentFolderIds>{self._folder_xml(folder, mailbox=mailbox)}</m:ParentFolderIds>"
                "</m:FindItem>"
            )
            response = self.call(body)
            root_folder = response.find(f".//{q('m:RootFolder')}")
            if root_folder is None:
                break
            total = int(root_folder.get("TotalItemsInView") or 0)
            nodes = root_folder.findall(q("t:Items") + "/" + q("t:Message"))
            nodes += root_folder.findall(q("t:Items") + "/" + q("t:CalendarItem"))
            nodes += root_folder.findall(q("t:Items") + "/" + q("t:Contact"))
            nodes += root_folder.findall(q("t:Items") + "/" + q("t:Task"))
            nodes += root_folder.findall(q("t:Items") + "/" + q("t:Item"))
            for node in nodes:
                items.append(self._parse_item(node))
                if len(items) >= max_items:
                    break
            includes_last = (root_folder.get("IncludesLastItemInRange") or "true").lower() == "true"
            if includes_last or not nodes:
                break
            current += len(nodes)
        return items, total

    def _parse_item(self, node: ET.Element) -> Item:
        def txt(path: str) -> str:
            return node.findtext(q(path)) or ""

        item_id = node.find(q("t:ItemId"))
        sender_node = node.find(q("t:From"))
        sender = ""
        sender_name = ""
        if sender_node is not None:
            sender = sender_node.findtext(q("t:Mailbox") + "/" + q("t:EmailAddress")) or ""
            sender_name = sender_node.findtext(q("t:Mailbox") + "/" + q("t:Name")) or ""

        def recipients(tag: str) -> list[str]:
            out = []
            for mb in node.findall(f"{q(tag)}/{q('t:Mailbox')}"):
                address = mb.findtext(q("t:EmailAddress"))
                if address:
                    out.append(address)
            return out

        body_node = node.find(q("t:Body"))
        return Item(
            id=item_id.get("Id") if item_id is not None else "",
            change_key=(item_id.get("ChangeKey") if item_id is not None else "") or "",
            subject=txt("t:Subject"),
            sender=sender,
            sender_name=sender_name,
            to=recipients("t:ToRecipients"),
            cc=recipients("t:CcRecipients"),
            received=txt("t:DateTimeReceived"),
            created=txt("t:DateTimeCreated"),
            item_class=txt("t:ItemClass"),
            size=int(txt("t:Size") or 0),
            is_read=txt("t:IsRead").lower() == "true",
            has_attachments=txt("t:HasAttachments").lower() == "true",
            body=(body_node.text or "") if body_node is not None else "",
            body_type=(body_node.get("BodyType") if body_node is not None else "HTML") or "HTML",
        )

    def get_items(
        self,
        ids: Sequence[ItemId],
        *,
        mime: bool = False,
        shape: str = "Default",
        fields: Sequence[str] | None = None,
        mailbox: str | None = None,
    ) -> list[tuple[Item, bytes | None]]:
        """Return items (and optionally their MIME content)."""
        results: list[tuple[Item, bytes | None]] = []
        for chunk in _chunks(list(ids), 10):
            ids_xml = "".join(item.xml(mailbox=mailbox) for item in chunk)
            fields_xml = "".join(f'<t:FieldURI FieldURI="{f}"/>' for f in (fields or []))
            body = (
                "<m:GetItem><m:ItemShape>"
                f"<t:BaseShape>{shape}</t:BaseShape>"
                f"{'<t:IncludeMimeContent>true</t:IncludeMimeContent>' if mime else ''}"
                f"<t:AdditionalProperties>{fields_xml}</t:AdditionalProperties>"
                "</m:ItemShape>"
                f"<m:ItemIds>{ids_xml}</m:ItemIds></m:GetItem>"
            )
            response = self.call(body, raise_on_error=False)
            nodes = response.findall(f".//{q('m:Items')}/*")
            if not nodes:
                if not response.ok and response.code not in ("ErrorItemNotFound", "ErrorInvalidIdMalformed"):
                    response.raise_for_status()
                self.ui.debug(f"GetItem: no items returned ({response.code})")
                continue
            for node in nodes:
                item = self._parse_item(node)
                mime_node = node.find(q("t:MimeContent"))
                content = b64d(mime_node.text) if mime_node is not None and mime_node.text else None
                results.append((item, content))
        return results

    def get_mime(self, ids: Sequence[ItemId], mailbox: str | None = None) -> list[tuple[Item, bytes]]:
        return [(item, content or b"") for item, content in self.get_items(ids, mime=True, mailbox=mailbox)]

    def get_attachment(self, attachment_id: str) -> tuple[str, bytes]:
        body = (
            "<m:GetAttachment><m:AttachmentIds>"
            f'<t:AttachmentId Id="{xml_escape(attachment_id)}"/>'
            "</m:AttachmentIds></m:GetAttachment>"
        )
        response = self.call(body)
        content_node = response.find(f".//{q('t:Content')}")
        name_node = response.find(f".//{q('t:Name')}")
        if content_node is None or not content_node.text:
            raise EWSError("ErrorAttachmentNotFound", "attachment content missing", response=response)
        return (name_node.text if name_node is not None else "attachment", b64d(content_node.text))

    def list_attachments(self, item_id: ItemId, mailbox: str | None = None) -> list[dict[str, Any]]:
        body = (
            "<m:GetItem><m:ItemShape><t:BaseShape>IdOnly</t:BaseShape>"
            "<t:AdditionalProperties><t:FieldURI FieldURI=\"item:Attachments\"/></t:AdditionalProperties></m:ItemShape>"
            f"<m:ItemIds>{item_id.xml(mailbox=mailbox)}</m:ItemIds></m:GetItem>"
        )
        response = self.call(body, raise_on_error=False)
        attachments = []
        for node in response.findall(f".//{q('t:FileAttachment')}"):
            att_id = node.find(q("t:AttachmentId"))
            attachments.append(
                {
                    "id": att_id.get("Id") if att_id is not None else "",
                    "name": node.findtext(q("t:Name")) or "",
                    "size": int(node.findtext(q("t:Size")) or 0),
                    "content_type": node.findtext(q("t:ContentType")) or "",
                }
            )
        return attachments

    def create_item(self, item_xml: str, *, disposition: str = "SaveOnly", extra_headers: Mapping[str, str] | None = None) -> ItemId:
        body = f'<m:CreateItem MessageDisposition="{disposition}"><m:Items>{item_xml}</m:Items></m:CreateItem>'
        response = self.call(body, extra_headers=extra_headers)
        node = response.find(f".//{q('t:ItemId')}")
        if node is None:
            raise EWSError("ErrorItemNotFound", "CreateItem returned no item id", response=response)
        return ItemId(node.get("Id") or "", node.get("ChangeKey") or "")

    def update_item(
        self,
        item_id: ItemId,
        fields: Sequence[tuple[str, str, str]],
        *,
        disposition: str = "SaveOnly",
        mailbox: str | None = None,
    ) -> ItemId:
        """``fields`` is a sequence of ``(operation, field_uri, value_xml)``."""
        updates = []
        for operation, field_uri, value in fields:
            updates.append(
                f"<t:{operation}><t:FieldURI FieldURI=\"{field_uri}\"/><t:{_field_element(field_uri)}>{value}</t:{_field_element(field_uri)}></t:{operation}>"
            )
        body = (
            f'<m:UpdateItem MessageDisposition="{disposition}" ConflictResolution="AlwaysOverwrite">'
            f"<m:ItemChanges><t:ItemChange>{item_id.xml(mailbox=mailbox)}"
            f"<t:Updates>{''.join(updates)}</t:Updates></t:ItemChange></m:ItemChanges></m:UpdateItem>"
        )
        response = self.call(body)
        node = response.find(f".//{q('t:ItemId')}")
        return ItemId(node.get("Id") if node is not None else item_id.id, node.get("ChangeKey") if node is not None else "")

    def delete_item(self, ids: Sequence[ItemId], delete_type: str = "MoveToDeletedItems", mailbox: str | None = None) -> None:
        self.call(
            '<m:DeleteItem DeleteType="%s" SendMeetingCancellations="SendToAllAndSaveCopy">'
            "<m:ItemIds>%s</m:ItemIds></m:DeleteItem>"
            % (delete_type, "".join(i.xml(mailbox=mailbox) for i in ids))
        )

    def move_item(self, ids: Sequence[ItemId], destination: str) -> None:
        self.call(
            "<m:MoveItem><m:ToFolderId>%s</m:ToFolderId><m:ItemIds>%s</m:ItemIds></m:MoveItem>"
            % (self._folder_xml(destination), "".join(i.xml() for i in ids))
        )

    def send_item(self, item_id: ItemId, save_copy: bool = False) -> None:
        self.call(
            f'<m:SendItem SaveItemToFolder="{str(save_copy).lower()}">'
            f"<m:ItemIds>{item_id.xml()}</m:ItemIds>"
            "<m:SavedItemFolderId><t:DistinguishedFolderId Id=\"sentitems\"/></m:SavedItemFolderId>"
            "</m:SendItem>"
        )

    # -- directory -------------------------------------------------------
    def resolve_names(
        self,
        name: str,
        *,
        scope: str = "ActiveDirectory",
        max_results: int = 100,
        full_contact_data: bool = True,
    ) -> list[dict[str, str]]:
        """Resolve a name/prefix.

        ``ResolveNames`` is not server-side pageable: when
        ``IncludesLastItemInRange`` is false the server already returned its
        maximum (100). Callers that need more should walk prefixes
        (see ``post.dump_gal``).
        """
        body = (
            f'<m:ResolveNames ReturnFullContactData="{str(full_contact_data).lower()}" '
            f'SearchScope="{scope}">'
            f"<m:UnresolvedEntry>{xml_escape(name)}</m:UnresolvedEntry></m:ResolveNames>"
        )
        response = self.call(body, raise_on_error=False)
        if not response.ok:
            if response.code in ("ErrorNameResolutionNoResults", "ErrorNameResolutionNoMailbox"):
                return []
            response.raise_for_status()
        set_node = response.find(f".//{q('m:ResolutionSet')}")
        if set_node is None:
            return []
        results: list[dict[str, str]] = []
        for mailbox in set_node.findall(f"{q('t:Resolution')}/{q('t:Mailbox')}"):
            entry = {
                "name": mailbox.findtext(q("t:Name")) or "",
                "email": mailbox.findtext(q("t:EmailAddress")) or "",
                "routing_type": mailbox.findtext(q("t:RoutingType")) or "",
                "mailbox_type": mailbox.findtext(q("t:MailboxType")) or "",
            }
            if entry["email"]:
                results.append(entry)
        return results[:max_results]

    def expand_dl(self, address: str) -> list[dict[str, str]]:
        body = (
            "<m:ExpandDL><m:Mailbox>"
            f"<t:EmailAddress>{xml_escape(address)}</t:EmailAddress>"
            "</m:Mailbox></m:ExpandDL>"
        )
        response = self.call(body, raise_on_error=False)
        if not response.ok:
            return []
        members = []
        for mailbox in response.findall(f".//{q('t:Mailbox')}"):
            email = mailbox.findtext(q("t:EmailAddress"))
            if email:
                members.append(
                    {
                        "name": mailbox.findtext(q("t:Name")) or "",
                        "email": email,
                        "type": mailbox.findtext(q("t:MailboxType")) or "",
                    }
                )
        return members

    def find_people(self, query: str = "", *, max_results: int = 100, offset: int = 0) -> list[dict[str, str]]:
        body = (
            "<m:FindPeople>"
            f'<m:IndexedPageItemView MaxEntriesReturned="{max_results}" Offset="{offset}" BasePoint="Beginning"/>'
            "<m:PersonaShape><t:BaseShape>IdOnly</t:BaseShape>"
            "<t:AdditionalProperties>"
            '<t:FieldURI FieldURI="persona:DisplayName"/>'
            '<t:FieldURI FieldURI="persona:EmailAddress"/>'
            '<t:FieldURI FieldURI="persona:Title"/>'
            '<t:FieldURI FieldURI="persona:CompanyName"/>'
            '<t:FieldURI FieldURI="persona:Department"/>'
            "</t:AdditionalProperties></m:PersonaShape>"
            f"<m:QueryString>{xml_escape(query)}</m:QueryString>"
            '<m:ParentFolderId><t:DistinguishedFolderId Id="directory"/></m:ParentFolderId>'
            "</m:FindPeople>"
        )
        response = self.call(body, raise_on_error=False)
        if not response.ok:
            return []
        people = []
        for node in response.findall(f".//{q('t:Persona')}"):
            emails = [
                e.text
                for e in node.findall(f"{q('t:EmailAddress')}/{q('t:EmailAddress')}")
                if e.text
            ]
            if not emails:
                single = node.findtext(q("t:EmailAddress"))
                if single:
                    emails = [single]
            people.append(
                {
                    "name": node.findtext(q("t:DisplayName")) or "",
                    "email": emails[0] if emails else "",
                    "title": node.findtext(q("t:Title")) or "",
                    "company": node.findtext(q("t:CompanyName")) or "",
                    "department": node.findtext(q("t:Department")) or "",
                }
            )
        return people

    # -- rules -----------------------------------------------------------
    def get_inbox_rules(self, mailbox: str | None = None) -> dict[str, Any]:
        mailbox_xml = (
            f"<m:MailboxSmtpAddress>{xml_escape(mailbox)}</m:MailboxSmtpAddress>" if mailbox else ""
        )
        response = self.call(f"<m:GetInboxRules>{mailbox_xml}</m:GetInboxRules>")
        rules = []
        for node in response.findall(f".//{q('t:Rule')}"):
            rules.append(_parse_rule(node))
        return {
            "outlook_rule_blob": response.text(f".//{q('m:OutlookRuleBlobExists')}"),
            "rules": rules,
        }

    def update_inbox_rules(self, operations: Sequence[str], mailbox: str | None = None) -> EWSResponse:
        mailbox_xml = (
            f"<m:MailboxSmtpAddress>{xml_escape(mailbox)}</m:MailboxSmtpAddress>" if mailbox else ""
        )
        return self.call(
            "<m:UpdateInboxRules>"
            f"{mailbox_xml}"
            "<m:RemoveOutlookRuleBlob>false</m:RemoveOutlookRuleBlob>"
            f"<m:Operations>{''.join(operations)}</m:Operations>"
            "</m:UpdateInboxRules>"
        )

    def create_rule(
        self,
        *,
        name: str,
        conditions: str = "",
        actions: str = "",
        priority: int = 1,
        enabled: bool = True,
        mailbox: str | None = None,
    ) -> EWSResponse:
        rule = (
            "<t:Rule>"
            f"<t:DisplayName>{xml_escape(name)}</t:DisplayName>"
            f"<t:Priority>{priority}</t:Priority>"
            f"<t:IsEnabled>{str(enabled).lower()}</t:IsEnabled>"
            f"<t:Conditions>{conditions}</t:Conditions>"
            f"<t:Actions>{actions}</t:Actions>"
            "</t:Rule>"
        )
        return self.update_inbox_rules([f"<t:CreateRuleOperation>{rule}</t:CreateRuleOperation>"], mailbox)

    def delete_rule(self, rule_id: str, mailbox: str | None = None) -> EWSResponse:
        return self.update_inbox_rules(
            [f'<t:DeleteRuleOperation><t:RuleId>{xml_escape(rule_id)}</t:RuleId></t:DeleteRuleOperation>'],
            mailbox,
        )

    def set_rule_enabled(self, rule_id: str, enabled: bool, mailbox: str | None = None) -> EWSResponse:
        operation = (
            "<t:SetRuleOperation><t:Rule>"
            f"<t:RuleId>{xml_escape(rule_id)}</t:RuleId>"
            f"<t:IsEnabled>{str(enabled).lower()}</t:IsEnabled>"
            "</t:Rule></t:SetRuleOperation>"
        )
        return self.update_inbox_rules([operation], mailbox)

    # -- delegates -------------------------------------------------------
    def get_delegates(self, mailbox: str | None = None) -> list[dict[str, Any]]:
        mailbox_xml = f"<m:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></m:Mailbox>" if mailbox else ""
        body = f'<m:GetDelegate IncludePermissions="true">{mailbox_xml}</m:GetDelegate>'
        response = self.call(body, raise_on_error=False)
        if not response.ok:
            return []
        delegates = []
        for node in response.findall(f".//{q('t:DelegateUser')}"):
            perms_node = node.find(q("t:DelegatePermissions"))
            perms = {}
            if perms_node is not None:
                for child in list(perms_node):
                    perms[_strip_ns(child.tag).replace("FolderPermissionLevel", "")] = child.text
            delegates.append(
                {
                    "user": node.findtext(f"{q('t:UserId')}/{q('t:PrimarySmtpAddress')}")
                    or node.findtext(f"{q('t:UserId')}/{q('t:SID')}")
                    or "",
                    "permissions": perms,
                    "receive_copies": node.findtext(q("t:ReceiveCopiesOfMeetingMessages")) or "",
                    "view_private": node.findtext(q("t:ViewPrivateAppointments")) or "",
                }
            )
        return delegates

    def add_delegate(
        self,
        delegate: str,
        *,
        mailbox: str | None = None,
        permission_level: str = "Editor",
        deliver_meeting_requests: str = "DelegatesAndMe",
    ) -> EWSResponse:
        mailbox_xml = f"<m:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></m:Mailbox>" if mailbox else ""
        level_xml = f"<t:CalendarFolderPermissionLevel>{permission_level}</t:CalendarFolderPermissionLevel>"
        body = (
            "<m:AddDelegate>"
            f"{mailbox_xml}"
            "<m:DelegateUsers><t:DelegateUser>"
            f"<t:UserId><t:PrimarySmtpAddress>{xml_escape(delegate)}</t:PrimarySmtpAddress></t:UserId>"
            f"<t:DelegatePermissions>{level_xml}</t:DelegatePermissions>"
            "<t:ReceiveCopiesOfMeetingMessages>false</t:ReceiveCopiesOfMeetingMessages>"
            "<t:ViewPrivateAppointments>false</t:ViewPrivateAppointments>"
            "</t:DelegateUser></m:DelegateUsers>"
            f"<m:DeliverMeetingRequests>{deliver_meeting_requests}</m:DeliverMeetingRequests>"
            "</m:AddDelegate>"
        )
        return self.call(body)

    # -- out of office ---------------------------------------------------
    def get_oof(self, mailbox: str | None = None) -> dict[str, Any]:
        mailbox_xml = f"<m:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></m:Mailbox>" if mailbox else ""
        response = self.call(f"<m:GetUserOofSettingsRequest>{mailbox_xml}</m:GetUserOofSettingsRequest>")
        return {
            "state": response.text(f".//{q('t:OofState')}"),
            "external_audience": response.text(f".//{q('t:ExternalAudience')}"),
            "start": response.text(f".//{q('t:StartTime')}"),
            "end": response.text(f".//{q('t:EndTime')}"),
            "internal": response.text(f".//{q('t:InternalReply')}/{q('t:Message')}"),
            "external": response.text(f".//{q('t:ExternalReply')}/{q('t:Message')}"),
        }

    def set_oof(self, state: str = "Enabled", message: str = "", mailbox: str | None = None) -> EWSResponse:
        mailbox_xml = f"<m:Mailbox><t:EmailAddress>{xml_escape(mailbox)}</t:EmailAddress></m:Mailbox>" if mailbox else ""
        body = (
            "<m:SetUserOofSettingsRequest>"
            f"{mailbox_xml}"
            f"<m:OofSettings><t:OofState>{state}</t:OofState>"
            "<t:ExternalAudience>All</t:ExternalAudience>"
            "<t:Duration><t:StartTime>2020-01-01T00:00:00</t:StartTime>"
            "<t:EndTime>2030-01-01T00:00:00</t:EndTime></t:Duration>"
            f"<t:InternalReply><t:Message>{xml_escape(message)}</t:Message></t:InternalReply>"
            f"<t:ExternalReply><t:Message>{xml_escape(message)}</t:Message></t:ExternalReply>"
            "</m:OofSettings></m:SetUserOofSettingsRequest>"
        )
        return self.call(body)

    # -- mail tips -------------------------------------------------------
    def get_mail_tips(self, recipients: Sequence[str], sending_as: str | None = None) -> list[dict[str, str]]:
        recipients_xml = "".join(
            f"<t:Mailbox><t:EmailAddress>{xml_escape(r)}</t:EmailAddress></t:Mailbox>" for r in recipients
        )
        sending_xml = f"<m:SendingAs><t:EmailAddress>{xml_escape(sending_as)}</t:EmailAddress></m:SendingAs>" if sending_as else ""
        body = (
            "<m:GetMailTips>"
            f"{sending_xml}"
            f"<m:Recipients>{recipients_xml}</m:Recipients>"
            "<m:MailTipsRequested>All</m:MailTipsRequested>"
            "</m:GetMailTips>"
        )
        response = self.call(body, raise_on_error=False)
        tips = []
        for node in response.findall(f".//{q('t:MailTips')}"):
            tips.append(
                {
                    "recipient": node.findtext(f"{q('t:RecipientAddress')}/{q('t:EmailAddress')}") or "",
                    "out_of_office": node.findtext(f"{q('t:OutOfOffice')}/{q('t:Message')}") or "",
                    "mailbox_full": node.findtext(q("t:MailboxFull")) or "",
                    "delivery_restricted": node.findtext(q("t:DeliveryRestricted")) or "",
                }
            )
        return tips

    # -- subscriptions ---------------------------------------------------
    def subscribe_push(self, callback_url: str, folder: str = "inbox", *, all_folders: bool = False) -> dict[str, str]:
        folders = (
            '<t:FolderIds><t:DistinguishedFolderId Id="inbox"/></t:FolderIds>'
            if all_folders
            else f"<t:FolderIds>{self._folder_xml(folder)}</t:FolderIds>"
        )
        all_folders_attr = ' SubscribeToAllFolders="true"' if all_folders else ""
        body = (
            "<m:Subscribe><m:PushSubscriptionRequest"
            f"{all_folders_attr}>"
            f"{folders}"
            "<t:EventTypes><t:EventType>NewMailEvent</t:EventType>"
            "<t:EventType>CreatedEvent</t:EventType></t:EventTypes>"
            "<t:StatusFrequency>1</t:StatusFrequency>"
            f"<t:URL>{xml_escape(callback_url)}</t:URL>"
            "</m:PushSubscriptionRequest></m:Subscribe>"
        )
        response = self.call(body, raise_on_error=False)
        if not response.ok:
            raise EWSError(response.code, response.message, response=response)
        return {
            "subscription_id": response.text(f".//{q('m:SubscriptionId')}") or response.text(f".//{q('t:SubscriptionId')}"),
            "watermark": response.text(f".//{q('t:Watermark')}"),
        }

    # -- sync ------------------------------------------------------------
    def sync_folder_items(self, folder: str = "inbox", state: str | None = None, max_items: int = 512) -> dict[str, Any]:
        state_xml = f"<m:SyncState>{xml_escape(state)}</m:SyncState>" if state else ""
        body = (
            "<m:SyncFolderItems>"
            f"<m:ItemShape><t:BaseShape>IdOnly</t:BaseShape>"
            "<t:AdditionalProperties><t:FieldURI FieldURI=\"item:Subject\"/>"
            "<t:FieldURI FieldURI=\"item:DateTimeReceived\"/></t:AdditionalProperties></m:ItemShape>"
            f"<m:SyncFolderId>{self._folder_xml(folder)}</m:SyncFolderId>"
            f"{state_xml}"
            f'<m:MaxChangesReturned>{max_items}</m:MaxChangesReturned>'
            '<m:SyncScope>NormalItems</m:SyncScope>'
            "</m:SyncFolderItems>"
        )
        response = self.call(body)
        return {
            "state": response.text(f".//{q('m:SyncState')}"),
            "includes_last": response.text(f".//{q('m:IncludesLastItemInRange')}"),
            "created": [
                {"id": n.get("Id"), "change_key": n.get("ChangeKey"), "subject": n.findtext(q("t:Subject")) or ""}
                for n in response.findall(f".//{q('t:Create')}/{q('t:Message')}")
            ],
            "updated": [n.get("Id") for n in response.findall(f".//{q('t:Update')}/{q('t:Message')}")],
            "deleted": [n.get("Id") for n in response.findall(f".//{q('t:Delete')}/{q('t:Message')}")],
        }

    # -- mailbox export / upload ----------------------------------------
    def export_items(self, ids: Sequence[ItemId]) -> list[tuple[str, bytes]]:
        payload = "".join(f'<t:ItemId Id="{xml_escape(i.id)}"/>' for i in ids)
        body = f"<m:ExportItems><m:ItemIds>{payload}</m:ItemIds></m:ExportItems>"
        response = self.call(body)
        export = []
        for node in response.findall(f".//{q('m:ExportItemsResponseMessage')}"):
            data = node.findtext(q("t:Data"))
            item_id = node.findtext(q("t:ItemId"))
            if data and item_id:
                export.append((item_id, b64d(data)))
        return export

    def upload_items(self, items: Sequence[tuple[str, bytes]]) -> list[str]:
        payload = "".join(
            f'<t:UploadItem><t:Data>{b64e(data)}</t:Data><t:ParentFolderId Id="{xml_escape(folder)}"/></t:UploadItem>'
            for folder, data in items
        )
        body = f"<m:UploadItems><m:Items>{payload}</m:Items></m:UploadItems>"
        response = self.call(body)
        return [n.get("Id") or "" for n in response.findall(f".//{q('t:ItemId')}")]

    # -- access probing --------------------------------------------------
    def probe_access(self, mailbox: str) -> dict[str, Any]:
        """Determine whether we can reach ``mailbox`` via impersonation or delegation."""
        result = {"mailbox": mailbox, "impersonation": False, "delegate": False, "error": ""}

        saved_impersonate, saved_mailbox = self.impersonate, self.mailbox
        try:
            self.impersonate = mailbox
            self.mailbox = None
            self.get_folder("inbox", shape="IdOnly")
            result["impersonation"] = True
        except (EWSError, AccessDenied, AuthenticationError) as exc:
            result["error"] = str(exc)
        finally:
            self.impersonate, self.mailbox = saved_impersonate, saved_mailbox

        if not result["impersonation"]:
            try:
                self.get_folder("inbox", shape="IdOnly", mailbox=mailbox)
                result["delegate"] = True
            except (EWSError, AccessDenied, AuthenticationError) as exc:
                result["error"] = result["error"] or str(exc)
        result["mode"] = "impersonation" if result["impersonation"] else ("delegate" if result["delegate"] else "none")
        return result

    # -- message construction -------------------------------------------
    def send_message(
        self,
        to: Sequence[str],
        subject: str,
        body: str,
        *,
        body_type: str = "HTML",
        cc: Sequence[str] = (),
        bcc: Sequence[str] = (),
        from_address: str | None = None,
        attachments: Sequence[tuple[str, bytes]] = (),
        save_copy: bool = True,
    ) -> None:
        def recipients(tag: str, addresses: Sequence[str]) -> str:
            if not addresses:
                return ""
            boxes = "".join(
                f"<t:Mailbox><t:EmailAddress>{xml_escape(a)}</t:EmailAddress></t:Mailbox>" for a in addresses
            )
            return f"<t:{tag}>{boxes}</t:{tag}>"

        attachments_xml = "".join(
            "<t:FileAttachment>"
            f"<t:Name>{xml_escape(name)}</t:Name>"
            "<t:ContentType>application/octet-stream</t:ContentType>"
            f"<t:Content>{b64e(content)}</t:Content>"
            "</t:FileAttachment>"
            for name, content in attachments
        )
        attachments_block = f"<t:Attachments>{attachments_xml}</t:Attachments>" if attachments_xml else ""
        from_xml = (
            f"<t:From><t:Mailbox><t:EmailAddress>{xml_escape(from_address)}</t:EmailAddress></t:Mailbox></t:From>"
            if from_address
            else ""
        )
        message = (
            "<t:Message>"
            f"<t:Subject>{xml_escape(subject)}</t:Subject>"
            f'<t:Body BodyType="{body_type}">{xml_escape(body)}</t:Body>'
            f"{from_xml}"
            f"{recipients('ToRecipients', to)}"
            f"{recipients('CcRecipients', cc)}"
            f"{recipients('BccRecipients', bcc)}"
            f"{attachments_block}"
            "</t:Message>"
        )
        item_id = self.create_item(message, disposition="SaveOnly")
        self.send_item(item_id, save_copy=save_copy)


# ---------------------------------------------------------------------------
# Parsing helpers
# ---------------------------------------------------------------------------


def _chunks(seq: list, size: int):
    for i in range(0, len(seq), size):
        yield seq[i : i + size]


def _field_element(field_uri: str) -> str:
    mapping = {
        "item:Subject": "Subject",
        "item:Body": "Body",
        "item:Categories": "Categories",
        "item:Importance": "Importance",
        "item:IsRead": "IsRead",
        "message:From": "From",
        "message:ToRecipients": "ToRecipients",
        "message:CcRecipients": "CcRecipients",
        "message:BccRecipients": "BccRecipients",
        "message:IsReadReceiptRequested": "IsReadReceiptRequested",
        "message:InternetMessageId": "InternetMessageId",
        "calendar:Start": "Start",
        "calendar:End": "End",
        "calendar:Location": "Location",
        "task:Status": "Status",
        "task:DueDate": "DueDate",
    }
    if field_uri in mapping:
        return mapping[field_uri]
    return _strip_ns(field_uri.replace(":", "_")).split("_")[-1]


def _parse_rule(node: ET.Element) -> dict[str, Any]:
    def txt(path: str) -> str:
        return node.findtext(q(path)) or ""

    conditions_node = node.find(q("t:Conditions"))
    actions_node = node.find(q("t:Actions"))

    def describe(parent: ET.Element | None) -> dict[str, Any]:
        if parent is None:
            return {}
        out: dict[str, Any] = {}
        for child in list(parent):
            name = _strip_ns(child.tag)
            if name in ("ContainsSubjectStrings", "ContainsBodyStrings", "ContainsSenderStrings", "ContainsRecipientStrings"):
                out[name] = [s.text for s in child.findall(q("t:String")) if s.text]
            elif name in ("FromAddresses", "SentToAddresses"):
                out[name] = [
                    m.findtext(q("t:EmailAddress"))
                    for m in child.findall(f"{q('t:Mailbox')}")
                    if m.findtext(q("t:EmailAddress"))
                ]
            elif name in ("ForwardToRecipients", "RedirectToRecipients", "ForwardAsAttachmentToRecipients"):
                out[name] = [
                    m.findtext(q("t:EmailAddress"))
                    for m in child.findall(f"{q('t:Mailbox')}")
                    if m.findtext(q("t:EmailAddress"))
                ]
            elif name in ("MoveToFolder", "CopyToFolder"):
                folder_id = child.find(q("t:FolderId"))
                out[name] = folder_id.get("Id") if folder_id is not None else ""
            else:
                out[name] = (child.text or "").strip() or True
        return out

    return {
        "id": txt("t:RuleId"),
        "name": txt("t:DisplayName"),
        "priority": txt("t:Priority"),
        "enabled": txt("t:IsEnabled"),
        "hidden": txt("t:IsHidden").lower() == "true",
        "conditions": describe(conditions_node),
        "actions": describe(actions_node),
    }
