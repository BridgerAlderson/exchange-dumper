"""Autodiscover: endpoint discovery, internal URL leakage and LegacyDN recovery."""

from __future__ import annotations

import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any

from .core import UI, ExDumperError, Target, get_ui
from .http import ExchangeSession, HttpResponse
from .utils import xml_escape

AUTODISCOVER_NS = "http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a"
REQUEST_NS = "http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006"

REQUEST_TEMPLATE = """<?xml version="1.0" encoding="utf-8"?>
<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006">
  <Request>
    <EMailAddress>{email}</EMailAddress>
    <AcceptableResponseSchema>http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a</AcceptableResponseSchema>
  </Request>
</Autodiscover>
"""


@dataclass
class AutodiscoverProtocol:
    type: str = ""
    server: str = ""
    server_dn: str = ""
    server_version: str = ""
    mdb_dn: str = ""
    ews_url: str = ""
    emws_url: str = ""
    oab_url: str = ""
    internal_url: str = ""
    external_url: str = ""
    mail_store: str = ""
    public_folder_server: str = ""
    raw: dict[str, str] = field(default_factory=dict)


@dataclass
class AutodiscoverResult:
    email: str = ""
    legacy_dn: str = ""
    display_name: str = ""
    smtp_address: str = ""
    protocols: list[AutodiscoverProtocol] = field(default_factory=list)
    raw_xml: bytes = b""
    source: str = ""

    @property
    def exch(self) -> AutodiscoverProtocol | None:
        for protocol in self.protocols:
            if protocol.type.upper() in ("EXCH", "EXHTTP"):
                return protocol
        return self.protocols[0] if self.protocols else None

    @property
    def ews_url(self) -> str:
        for protocol in self.protocols:
            if protocol.ews_url:
                return protocol.ews_url
        return ""

    @property
    def oab_url(self) -> str:
        for protocol in self.protocols:
            if protocol.oab_url:
                return protocol.oab_url
        return ""

    @property
    def server(self) -> str:
        protocol = self.exch
        return protocol.server if protocol else ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "email": self.email,
            "legacy_dn": self.legacy_dn,
            "display_name": self.display_name,
            "server": self.server,
            "ews_url": self.ews_url,
            "oab_url": self.oab_url,
            "protocols": [p.__dict__ for p in self.protocols],
            "source": self.source,
        }


class AutodiscoverClient:
    def __init__(self, session: ExchangeSession, target: Target, ui: UI | None = None) -> None:
        self.session = session
        self.target = target
        self.ui = ui or get_ui()

    def request_xml(self, email: str) -> HttpResponse:
        return self.session.post(
            self.target.autodiscover_url,
            data=REQUEST_TEMPLATE.format(email=xml_escape(email)).encode("utf-8"),
            headers={"Content-Type": "text/xml; charset=utf-8"},
            allow_redirects=True,
        )

    def pox(self, email: str) -> AutodiscoverResult | None:
        response = self.request_xml(email)
        if response.status in (401, 403):
            raise ExDumperError(
                f"autodiscover requires authentication (HTTP {response.status})",
                hint="pass credentials or use --auth-mode ntlm",
            )
        if not response.ok:
            self.ui.debug(f"autodiscover HTTP {response.status}")
            return None
        result = parse_autodiscover(response.content)
        if result is None:
            return None
        result.source = self.target.autodiscover_url
        return result

    def json_v2(self, email: str, protocol: str = "ActiveSync") -> dict[str, Any] | None:
        response = self.session.get(
            self.target.autodiscover_json_url,
            params={"Email": email, "Protocol": protocol},
            allow_redirects=True,
        )
        if not response.ok:
            return None
        try:
            return response.json()
        except ValueError:
            return None

    def discover(self, email: str) -> AutodiscoverResult | None:
        """Try the on-premises endpoint, then the JSON v2 endpoint."""
        try:
            result = self.pox(email)
        except ExDumperError:
            result = None
        if result and result.legacy_dn:
            return result
        data = self.json_v2(email)
        if data:
            return self._from_json(email, data)
        return result

    def _from_json(self, email: str, data: Any) -> AutodiscoverResult | None:
        result = AutodiscoverResult(email=email, source=self.target.autodiscover_json_url)
        entries = data if isinstance(data, list) else [data]
        for entry in entries:
            if not isinstance(entry, dict):
                continue
            protocol = AutodiscoverProtocol(
                type=str(entry.get("Protocol", "")),
                server=str(entry.get("Server", "")),
                ews_url=str(entry.get("EwsUrl", "") or entry.get("Url", "")),
                internal_url=str(entry.get("InternalUrl", "")),
                external_url=str(entry.get("ExternalUrl", "")),
                oab_url=str(entry.get("OABUrl", "")),
            )
            result.protocols.append(protocol)
        if result.protocols:
            return result
        return None

    # -- DNS -------------------------------------------------------------
    def srv_records(self, domain: str) -> list[str]:
        try:
            import dns.resolver  # type: ignore
        except ImportError:  # pragma: no cover
            return []
        records: list[str] = []
        for name in (f"_autodiscover._tcp.{domain}", f"_autodiscover._tcp.{domain}."):
            try:
                answers = dns.resolver.resolve(name, "SRV", lifetime=5)
            except Exception:  # noqa: BLE001
                continue
            for answer in answers:
                target = str(answer.target).rstrip(".")
                records.append(f"https://{target}/autodiscover/autodiscover.xml")
            break
        return records

    def probe_redirect(self, email: str) -> list[str]:
        """Return redirect targets emitted by autodiscover (federation/SCP hints)."""
        response = self.session.post(
            self.target.autodiscover_url,
            data=REQUEST_TEMPLATE.format(email=xml_escape(email)).encode("utf-8"),
            headers={"Content-Type": "text/xml; charset=utf-8"},
            allow_redirects=False,
        )
        targets = []
        if response.status in (301, 302, 307, 308):
            location = response.header("location")
            if location:
                targets.append(location)
        return targets


def parse_autodiscover(content: bytes) -> AutodiscoverResult | None:
    try:
        root = ET.fromstring(content)
    except ET.ParseError:
        return None
    ns = {"a": AUTODISCOVER_NS}

    result = AutodiscoverResult(raw_xml=content)
    user = root.find(".//a:User", ns)
    if user is not None:
        result.legacy_dn = user.findtext("a:LegacyDN", "", ns) or ""
        result.display_name = user.findtext("a:DisplayName", "", ns) or ""
        result.smtp_address = user.findtext("a:AutoDiscoverSMTPAddress", "", ns) or ""
        if not result.email:
            result.email = result.smtp_address

    for node in root.findall(".//a:Account/a:Protocol", ns):
        values = {child.tag.rsplit("}", 1)[-1]: (child.text or "") for child in list(node)}
        protocol = AutodiscoverProtocol(
            type=values.get("Type", ""),
            server=values.get("Server", ""),
            server_dn=values.get("ServerDN", ""),
            server_version=values.get("ServerVersion", ""),
            mdb_dn=values.get("MdbDN", ""),
            ews_url=values.get("EwsUrl", ""),
            emws_url=values.get("EmwsUrl", ""),
            oab_url=values.get("OABUrl", ""),
            internal_url=values.get("InternalUrl", ""),
            external_url=values.get("ExternalUrl", ""),
            mail_store=values.get("MailStore", ""),
            public_folder_server=values.get("PublicFolderServer", ""),
            raw=values,
        )
        result.protocols.append(protocol)

    if not result.protocols and not result.legacy_dn:
        return None
    return result
