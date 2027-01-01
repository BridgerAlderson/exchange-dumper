"""A small Exchange-compatible HTTP server used by the integration tests.

It implements the subset of OWA, ECP, Autodiscover, EWS, MAPI/HTTP and
ActiveSync behaviour the framework relies on, including a real NTLM
challenge/response handshake validated against the configured password.
All credentials in this module are synthetic lab values, not real secrets.
"""

from __future__ import annotations

import base64
import json
import os
import re
import threading
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
from urllib.parse import parse_qs, unquote, urlparse

from exdumper.ntlm import (
    build_target_info,
    build_type2,
    ntowfv2,
    parse_type3,
)

DOMAIN = "CORP"
USER = "alice"
PASSWORD = "Passw0rd!"
MAILBOX = "alice@corp.local"
SID = "S-1-5-21-1111111111-2222222222-3333333333-1105"

MIME_SAMPLE = (
    "From: Bob <bob@corp.local>\r\n"
    "To: Alice <alice@corp.local>\r\n"
    "Subject: Quarterly numbers\r\n"
    "Date: Mon, 03 Nov 2025 10:00:00 +0000\r\n"
    "MIME-Version: 1.0\r\n"
    "Content-Type: multipart/mixed; boundary=XYZ\r\n"
    "\r\n"
    "--XYZ\r\n"
    "Content-Type: text/plain; charset=utf-8\r\n"
    "\r\n"
    "Please find the numbers attached.\r\n"
    "--XYZ\r\n"
    "Content-Type: application/octet-stream\r\n"
    "Content-Disposition: attachment; filename=numbers.csv\r\n"
    "Content-Transfer-Encoding: base64\r\n"
    "\r\n"
    "YSxiLGMKMSwyLDMK\r\n"
    "--XYZ--\r\n"
)


class MockState:
    def __init__(self, web_root: str) -> None:
        self.web_root = web_root
        self.shells: dict[str, str] = {}
        self.requests: list[dict] = []
        self.ntlm_challenge = os.urandom(8)
        self.target_info = build_target_info(DOMAIN, "EXCH01")
        self.subscribed = False
        self.send_count = 0
        self.lock = threading.Lock()


def _soap(body: str) -> bytes:
    return (
        '<?xml version="1.0" encoding="utf-8"?>'
        '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" '
        'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages" '
        'xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types">'
        f"<s:Body>{body}</s:Body></s:Envelope>"
    ).encode()


class Handler(BaseHTTPRequestHandler):
    protocol_version = "HTTP/1.1"
    server_version = "Microsoft-IIS/10.0"

    def log_message(self, *args):
        pass

    # -- helpers ---------------------------------------------------------
    def _read_body(self) -> bytes:
        length = int(self.headers.get("Content-Length") or 0)
        return self.rfile.read(length) if length else b""

    def _send(self, status: int, body: bytes = b"", headers: dict[str, str] | None = None) -> None:
        self.send_response(status)
        for name, value in (headers or {}).items():
            self.send_header(name, value)
        self.send_header("Content-Length", str(len(body)))
        self.end_headers()
        if body:
            self.wfile.write(body)

    def _record(self, body: bytes = b"") -> None:
        with self.server.state.lock:  # type: ignore[attr-defined]
            self.server.state.requests.append(  # type: ignore[attr-defined]
                {
                    "method": self.command,
                    "path": self.path,
                    "headers": dict(self.headers),
                    "body": body[:4096].decode("latin-1", errors="replace"),
                }
            )

    # -- NTLM ------------------------------------------------------------
    def _ntlm(self, body: bytes) -> bool | None:
        """Return True when authenticated, None when a challenge was sent."""
        header = self.headers.get("Authorization", "")
        if not header.lower().startswith("ntlm "):
            challenge = build_type2(
                server_challenge=self.server.state.ntlm_challenge,  # type: ignore[attr-defined]
                target_name=DOMAIN,
                target_info=self.server.state.target_info,  # type: ignore[attr-defined]
            )
            self._send(
                401,
                b"",
                {
                    "WWW-Authenticate": "Negotiate, NTLM " + base64.b64encode(challenge).decode(),
                },
            )
            return None
        token = base64.b64decode(header.split(" ", 1)[1])
        if token[8:12] != b"\x03\x00\x00\x00":
            challenge = build_type2(
                server_challenge=self.server.state.ntlm_challenge,  # type: ignore[attr-defined]
                target_name=DOMAIN,
                target_info=self.server.state.target_info,  # type: ignore[attr-defined]
            )
            self._send(401, b"", {"WWW-Authenticate": "NTLM " + base64.b64encode(challenge).decode()})
            return None
        parsed = parse_type3(token)
        if parsed["user"].lower() != USER or parsed["domain"].upper() != DOMAIN:
            self._send(401, b"", {"WWW-Authenticate": "NTLM"})
            return False
        key = ntowfv2(PASSWORD, USER, DOMAIN)
        import hashlib
        import hmac

        expected = hmac.new(key, self.server.state.ntlm_challenge + parsed["blob"], hashlib.md5).digest()  # type: ignore[attr-defined]
        if not hmac.compare_digest(expected, parsed["nt_proof"]):
            self._send(401, b"", {"WWW-Authenticate": "NTLM"})
            return False
        return True

    # -- routing ---------------------------------------------------------
    def do_OPTIONS(self):  # noqa: N802
        self._record()
        if self.path.lower().startswith("/microsoft-server-activesync"):
            self._send(
                200,
                b"",
                {
                    "MS-ASProtocolVersions": "2.5,12.0,14.0,14.1,16.0,16.1",
                    "MS-ASProtocolCommands": "Sync,FolderSync,Provision,ItemOperations,Search,SendMail",
                    "MS-Server-ActiveSync": "15.2.1258.12",
                    "Allow": "OPTIONS,POST",
                },
            )
            return
        self._send(200, b"", {"Allow": "GET,POST,OPTIONS"})

    def do_GET(self):  # noqa: N802
        self._handle()

    def do_POST(self):  # noqa: N802
        self._handle()

    def do_RPC_IN_DATA(self):  # noqa: N802
        body = self._read_body()
        self._record(body)
        challenge = build_type2(server_challenge=self.server.state.ntlm_challenge, target_name=DOMAIN, target_info=self.server.state.target_info)  # type: ignore[attr-defined]
        self._send(401, b"", {"WWW-Authenticate": "NTLM " + base64.b64encode(challenge).decode()})

    # -- main dispatch ---------------------------------------------------
    def _handle(self):
        parsed = urlparse(self.path)
        path = parsed.path
        body = self._read_body()
        self.body = body
        self._record(body)

        # SSRF routing for the ProxyLogon mock: the X-BEResource cookie
        # carries the backend path the frontend proxies to.
        cookie = self.headers.get("Cookie", "")
        if "X-BEResource=" in cookie and path.lower().startswith("/ecp/"):
            match = re.search(r"X-BEResource=([^;]+)", cookie)
            if match:
                resource = unquote(match.group(1)).strip()
                inner = resource.split("/", 1)[1] if "/" in resource else ""
                inner_path = "/" + inner.split("?")[0]
                if inner_path.lower().startswith("/autodiscover"):
                    self._autodiscover(body)
                    return
                if inner_path.lower().startswith("/mapi"):
                    self._mapi(body)
                    return
                if inner_path.lower().startswith("/ecp/proxylogon"):
                    self._proxylogon()
                    return
                if inner_path.lower().startswith("/ecp/ddi"):
                    self._ecp_ddi(inner)
                    return

        if path.lower().startswith("/autodiscover") or "/autodiscover/" in path.lower():
            if path.lower().startswith("/autodiscover/autodiscover.json"):
                self._send(200, b'{"Protocol":"ActiveSync","Url":"https://exch01.corp.local/Microsoft-Server-ActiveSync"}', {"Content-Type": "application/json"})
                return
            self._autodiscover(body)
            return

        if path.lower() == "/owa/auth.owa":
            self._owa_login(body)
            return
        if path.lower() == "/owa/auth/logon.aspx":
            reason = parse_qs(parsed.query).get("reason", [""])[0]
            self._send(200, f"<html>logon {reason}</html>".encode())
            return
        if path.lower().startswith("/owa/auth/") and path.lower().endswith(".aspx"):
            name = path.rsplit("/", 1)[-1]
            if name in self.server.state.shells:  # type: ignore[attr-defined]
                self._send(200, b"PONG")
            else:
                self._send(404, b"not found")
            return
        if path.lower() in ("/owa/", "/owa"):
            self._send(200, b"<html>OWA</html>", {"X-OWA-Version": "15.2.1258.12", "X-FEServer": "EXCH01.corp.local"})
            return
        if path.lower() == "/owa/auth/logon.aspx":
            reason = parse_qs(parsed.query).get("reason", [""])[0]
            self._send(200, f"<html>logon {reason}</html>".encode())
            return
        if path.lower() in ("/ecp/", "/ecp/default.aspx"):
            self._ecp_page()
            return
        if path.lower().startswith("/ecp/ddi/"):
            self._ecp_ddi(self.path)
            return
        if path.lower().startswith("/ecp/proxylogon.ecp"):
            self._proxylogon()
            return
        if path.lower() == "/ecp/" or path.lower().endswith(".js"):
            self._send(404, b"")
            return
        if path.lower() == "/ews/exchange.asmx":
            self._ews(body)
            return
        if path.lower().startswith("/mapi/emsmdb"):
            self._mapi(body)
            return
        if path.lower().startswith("/powershell"):
            self._powershell(body)
            return
        if path.lower() in ("/rpc/rpcproxy.dll",):
            challenge = build_type2(server_challenge=self.server.state.ntlm_challenge, target_name=DOMAIN, target_info=self.server.state.target_info)  # type: ignore[attr-defined]
            self._send(401, b"", {"WWW-Authenticate": "NTLM " + base64.b64encode(challenge).decode()})
            return
        self._send(404, b"not found")

    # -- endpoints -------------------------------------------------------
    def _autodiscover(self, body: bytes) -> None:
        response = (
            '<?xml version="1.0" encoding="utf-8"?>'
            '<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a">'
            "<Response><User><DisplayName>Alice</DisplayName>"
            f"<LegacyDN>/o=CORP/ou=Exchange Administrative Group/cn=Recipients/cn={USER}</LegacyDN>"
            f"<AutoDiscoverSMTPAddress>{MAILBOX}</AutoDiscoverSMTPAddress></User>"
            "<Account><AccountType>email</AccountType><Action>settings</Action>"
            "<Protocol><Type>EXCH</Type><Server>EXCH01.corp.local</Server>"
            "<ServerVersion>15.2.1258.012</ServerVersion>"
            "<EwsUrl>https://exch01.corp.local/EWS/Exchange.asmx</EwsUrl>"
            "<OABUrl>https://exch01.corp.local/OAB/abc/</OABUrl></Protocol>"
            "</Account></Response></Autodiscover>"
        ).encode()
        self._send(200, response, {"Content-Type": "text/xml; charset=utf-8"})

    def _owa_login(self, body: bytes) -> None:
        params = parse_qs(body.decode("utf-8", errors="replace"))
        username = (params.get("username", [""])[0] or "").split("\\")[-1].lower()
        password = params.get("password", [""])[0]
        headers = {"Content-Type": "text/html"}
        if username == USER and password == PASSWORD:
            headers["Set-Cookie"] = (
                "cadata=Zm9vYmFy; path=/; HttpOnly, X-OWA-CANARY=CANARY123; path=/, "
                "ASP.NET_SessionId=SESS123; path=/"
            )
            headers["Location"] = "/owa/"
            self._send(302, b"", headers)
        else:
            headers["Location"] = "/owa/auth/logon.aspx?url=%2Fowa%2F&reason=2"
            self._send(302, b"", headers)

    def _ecp_page(self) -> None:
        page = (
            '<html><head></head><body><form>'
            '<input type="hidden" name="__VIEWSTATE" id="__VIEWSTATE" value="dGVzdA==" />'
            '<input type="hidden" name="__VIEWSTATEGENERATOR" id="__VIEWSTATEGENERATOR" value="B97B4E27" />'
            '<input type="hidden" name="__EVENTVALIDATION" id="__EVENTVALIDATION" value="AAAA" />'
            "</form>"
            '<script>var ddi="/ecp/DDI/DDIService.svc/GetList?msExchEcpCanary=CANARY123";</script>'
            "</body></html>"
        )
        self._send(
            200,
            page.encode(),
            {"Content-Type": "text/html", "Set-Cookie": "ASP.NET_SessionId=ECPSESS; path=/"},
        )

    def _proxylogon(self) -> None:
        self._send(
            241,
            b"",
            {
                "Set-Cookie": "ASP.NET_SessionId=PROXYSESS; path=/, msExchEcpCanary=CANARY123; path=/",
                "Content-Type": "text/html",
            },
        )

    def _ecp_ddi(self, path: str) -> None:
        query = parse_qs(urlparse(path).query)
        schema = query.get("schema", [""])[0]
        if schema == "VirtualDirectory":
            payload = {
                "d": {
                    "Output": [
                        {
                            "Server": "EXCH01",
                            "Identity": {"DisplayName": "OAB (Default Web Site)", "RawIdentity": "OAB-ID-1"},
                        }
                    ]
                }
            }
        elif schema in ("OABVirtualDirectory", "ResetOABVirtualDirectory"):
            if schema == "ResetOABVirtualDirectory" and getattr(self, "body", b""):
                try:
                    data = json.loads(self.body.decode())
                    path = data["properties"]["Parameters"].get("FilePathName", "")
                    if path.lower().endswith(".aspx"):
                        self.server.state.shells[path.rsplit("\\", 1)[-1]] = path  # type: ignore[attr-defined]
                except Exception:
                    pass
            payload = {"d": {"Output": {}}}
        else:
            payload = {"d": {}}
        self._send(200, json.dumps(payload).encode(), {"Content-Type": "application/json"})

    def _ews(self, body: bytes) -> None:
        auth = self._ntlm(body)
        if auth is None:
            return
        if not auth:
            return
        text = body.decode("utf-8", errors="replace")
        if "GetFolder" in text:
            response = _soap(
                '<m:GetFolderResponse><m:ResponseMessages><m:GetFolderResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:Folders><t:Folder>"
                '<t:FolderId Id="FOLDER-INBOX" ChangeKey="CK1"/>'
                "<t:DisplayName>Inbox</t:DisplayName><t:TotalCount>2</t:TotalCount>"
                "<t:ChildFolderCount>0</t:ChildFolderCount><t:UnreadCount>1</t:UnreadCount>"
                "<t:FolderClass>IPF.Note</t:FolderClass><t:ParentFolderId Id=\"FOLDER-ROOT\"/>"
                "</t:Folder></m:Folders></m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse>"
            )
        elif "FindFolder" in text:
            response = _soap(
                '<m:FindFolderResponse><m:ResponseMessages><m:FindFolderResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode>"
                '<m:RootFolder TotalItemsInView="1" IncludesLastItemInRange="true"><t:Folders><t:Folder>'
                '<t:FolderId Id="FOLDER-INBOX" ChangeKey="CK1"/><t:DisplayName>Inbox</t:DisplayName>'
                "<t:TotalCount>2</t:TotalCount><t:ChildFolderCount>0</t:ChildFolderCount>"
                "<t:UnreadCount>1</t:UnreadCount><t:FolderClass>IPF.Note</t:FolderClass>"
                '<t:ParentFolderId Id="FOLDER-ROOT"/></t:Folder></t:Folders></m:RootFolder>'
                "</m:FindFolderResponseMessage></m:ResponseMessages></m:FindFolderResponse>"
            )
        elif "GetItem" in text:
            encoded = base64.b64encode(MIME_SAMPLE.encode()).decode()
            response = _soap(
                '<m:GetItemResponse><m:ResponseMessages><m:GetItemResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:Items><t:Message>"
                '<t:ItemId Id="ITEM1" ChangeKey="CK2"/><t:Subject>Quarterly numbers</t:Subject>'
                '<t:MimeContent CharacterSet="UTF-8">' + encoded + "</t:MimeContent>"
                "</t:Message></m:Items></m:GetItemResponseMessage></m:ResponseMessages></m:GetItemResponse>"
            )
        elif "FindItem" in text:
            response = _soap(
                '<m:FindItemResponse><m:ResponseMessages><m:FindItemResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode>"
                '<m:RootFolder TotalItemsInView="1" IncludesLastItemInRange="true"><t:Items>'
                '<t:Message><t:ItemId Id="ITEM1" ChangeKey="CK2"/><t:Subject>Quarterly numbers</t:Subject>'
                "<t:DateTimeReceived>2025-11-03T10:00:00Z</t:DateTimeReceived>"
                "<t:From><t:Mailbox><t:EmailAddress>bob@corp.local</t:EmailAddress>"
                "<t:Name>Bob</t:Name></t:Mailbox></t:From>"
                "<t:ToRecipients><t:Mailbox><t:EmailAddress>alice@corp.local</t:EmailAddress>"
                "</t:Mailbox></t:ToRecipients><t:Size>1234</t:Size><t:IsRead>false</t:IsRead>"
                "<t:HasAttachments>true</t:HasAttachments><t:ItemClass>IPM.Note</t:ItemClass>"
                "</t:Message></t:Items></m:RootFolder>"
                "</m:FindItemResponseMessage></m:ResponseMessages></m:FindItemResponse>"
            )
        elif "GetInboxRules" in text:
            response = _soap(
                '<m:GetInboxRulesResponse><m:ResponseMessages><m:GetInboxRulesResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:OutlookRuleBlobExists>false</m:OutlookRuleBlobExists>"
                "<m:InboxRules><t:Rule><t:RuleId>RULE1</t:RuleId><t:DisplayName>.</t:DisplayName>"
                "<t:Priority>1</t:Priority><t:IsEnabled>true</t:IsEnabled>"
                "<t:Conditions><t:ContainsSubjectStrings><t:String>invoice</t:String></t:ContainsSubjectStrings></t:Conditions>"
                "<t:Actions><t:MoveToFolder><t:FolderId Id=\"FOLDER-RSS\"/></t:MoveToFolder>"
                "<t:MarkAsRead>true</t:MarkAsRead><t:StopProcessingRules>true</t:StopProcessingRules></t:Actions>"
                "</t:Rule></m:InboxRules></m:GetInboxRulesResponseMessage></m:ResponseMessages></m:GetInboxRulesResponse>"
            )
        elif "ResolveNames" in text or "FindPeople" in text:
            response = _soap(
                '<m:ResolveNamesResponse><m:ResponseMessages><m:ResolveNamesResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode>"
                '<m:ResolutionSet TotalItemsInView="1" IncludesLastItemInRange="true"><t:Resolution><t:Mailbox>'
                "<t:Name>Alice</t:Name><t:EmailAddress>alice@corp.local</t:EmailAddress>"
                "<t:RoutingType>SMTP</t:RoutingType><t:MailboxType>Mailbox</t:MailboxType>"
                "</t:Mailbox></t:Resolution></m:ResolutionSet>"
                "</m:ResolveNamesResponseMessage></m:ResponseMessages></m:ResolveNamesResponse>"
            )
        elif "Subscribe" in text:
            with self.server.state.lock:  # type: ignore[attr-defined]
                self.server.state.subscribed = True  # type: ignore[attr-defined]
            response = _soap(
                '<m:SubscribeResponse><m:ResponseMessages><m:SubscribeResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:SubscriptionId>SUB1</m:SubscriptionId>"
                "</m:SubscribeResponseMessage></m:ResponseMessages></m:SubscribeResponse>"
            )
        elif "CreateItem" in text:
            response = _soap(
                '<m:CreateItemResponse><m:ResponseMessages><m:CreateItemResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:Items>"
                '<t:Message><t:ItemId Id="CREATED1" ChangeKey="CK3"/></t:Message>'
                "</m:Items></m:CreateItemResponseMessage></m:ResponseMessages></m:CreateItemResponse>"
            )
        elif "GetDelegate" in text:
            response = _soap(
                '<m:GetDelegateResponse><m:ResponseMessages><m:GetDelegateResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode><m:DelegateUsers><t:DelegateUser>"
                "<t:UserId><t:PrimarySmtpAddress>bob@corp.local</t:PrimarySmtpAddress></t:UserId>"
                "<t:DelegatePermissions><t:CalendarFolderPermissionLevel>Editor</t:CalendarFolderPermissionLevel>"
                "</t:DelegatePermissions><t:ReceiveCopiesOfMeetingMessages>false</t:ReceiveCopiesOfMeetingMessages>"
                "<t:ViewPrivateAppointments>false</t:ViewPrivateAppointments></t:DelegateUser></m:DelegateUsers>"
                "</m:GetDelegateResponseMessage></m:ResponseMessages></m:GetDelegateResponse>"
            )
        else:
            response = _soap(
                '<m:ResponseMessages><m:ResponseMessage ResponseClass="Success">'
                "<m:ResponseCode>NoError</m:ResponseCode></m:ResponseMessage></m:ResponseMessages>"
            )
        self._send(200, response, {"Content-Type": "text/xml; charset=utf-8"})

    def _mapi(self, body: bytes) -> None:
        message = (
            "ProcessFileName,183;MailboxId,1;"
            f"act as owner of a UserMailbox failed with SID {SID} and MasterAccountSid S-1-5-18"
        )
        self._send(200, message.encode(), {"Content-Type": "application/mapi-http", "X-ResponseCode": "0"})

    def _powershell(self, body: bytes) -> None:
        # Minimal WSMan: enough for a Create handshake in tests.
        if b"transfer/Create" in body:
            response = (
                '<s:Envelope xmlns:s="http://www.w3.org/2003/05/soap-envelope" '
                'xmlns:a="http://schemas.xmlsoap.org/ws/2004/08/addressing" '
                'xmlns:w="http://schemas.dmtf.org/wbem/wsman/1/wsman.xsd" '
                'xmlns:rsp="http://schemas.microsoft.com/wbem/wsman/1/windows/shell">'
                '<s:Body><x:ResourceCreated xmlns:x="http://schemas.xmlsoap.org/ws/2004/09/transfer">'
                "<a:ReferenceParameters><w:ResourceURI>http://schemas.microsoft.com/powershell/Microsoft.Exchange"
                "</w:ResourceURI><w:SelectorSet><w:Selector Name=\"ShellId\">SHELL1</w:Selector></w:SelectorSet>"
                "</a:ReferenceParameters></x:ResourceCreated>"
                "<rsp:Shell><rsp:ShellId>SHELL1</rsp:ShellId></rsp:Shell></s:Body></s:Envelope>"
            ).encode()
            self._send(200, response, {"Content-Type": "application/soap+xml"})
            return
        self._send(200, b"<s:Envelope xmlns:s=\"http://www.w3.org/2003/05/soap-envelope\"><s:Body/></s:Envelope>", {"Content-Type": "application/soap+xml"})


def start_server(web_root: str) -> tuple[ThreadingHTTPServer, MockState, str]:
    state = MockState(web_root)
    server = ThreadingHTTPServer(("127.0.0.1", 0), Handler)
    server.state = state  # type: ignore[attr-defined]
    thread = threading.Thread(target=server.serve_forever, daemon=True)
    thread.start()
    host, port = server.server_address
    return server, state, f"http://{host}:{port}"
