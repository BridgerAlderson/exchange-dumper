"""Reconnaissance: version fingerprinting, virtual-directory enumeration, TLS."""

from __future__ import annotations

import json
import re
import socket
import ssl
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from .core import UI, Target, TransportError, get_ui
from .http import ExchangeSession

DATA_DIR = Path(__file__).parent / "data"

VDIRS = [
    ("/owa/", "Outlook Web App"),
    ("/ecp/", "Exchange Control Panel"),
    ("/ews/exchange.asmx", "Exchange Web Services"),
    ("/autodiscover/autodiscover.xml", "Autodiscover"),
    ("/autodiscover/autodiscover.json", "Autodiscover v2 (JSON)"),
    ("/Microsoft-Server-ActiveSync", "ActiveSync"),
    ("/mapi/emsmdb", "MAPI/HTTP"),
    ("/mapi/nspi", "MAPI Name Service Provider Interface"),
    ("/rpc/rpcproxy.dll", "RPC over HTTP"),
    ("/PowerShell/", "PowerShell remoting"),
    ("/OAB/", "Offline Address Book"),
    ("/oab/", "Offline Address Book (lowercase)"),
    ("/owa/auth/logon.aspx", "OWA logon page"),
    ("/ecp/auth/15.1.2507.6/", "ECP static"),
    ("/aspnet_client/", "IIS aspnet_client"),
    ("/owa/auth/x.js", "OWA boot script"),
]

VERSION_RE = re.compile(r"(\d{1,2}\.\d{1,2}\.\d{3,5}\.\d{1,4})")
BUILD_RE = re.compile(r"\b(1[45]\.\d{1,2}\.\d{1,5}\.\d{1,5})\b")


@dataclass
class VersionInfo:
    raw_version: str = ""
    build: str = ""
    generation: str = ""
    product: str = ""
    cu: str = ""
    release: str = ""
    source: str = ""

    def to_dict(self) -> dict[str, Any]:
        return {
            "raw": self.raw_version,
            "build": self.build,
            "generation": self.generation,
            "product": self.product,
            "cu": self.cu,
            "release": self.release,
            "source": self.source,
        }


@dataclass
class VdirInfo:
    path: str
    name: str
    status: int = 0
    auth: list[str] = field(default_factory=list)
    server: str = ""
    extra: dict[str, str] = field(default_factory=dict)
    error: str = ""

    @property
    def present(self) -> bool:
        return self.status not in (0, 404)

    def to_dict(self) -> dict[str, Any]:
        return {
            "path": self.path,
            "name": self.name,
            "status": self.status,
            "auth": self.auth,
            "server": self.server,
            "extra": self.extra,
            "error": self.error,
        }


@dataclass
class TlsInfo:
    subject: str = ""
    issuer: str = ""
    not_before: str = ""
    not_after: str = ""
    sans: list[str] = field(default_factory=list)
    serial: str = ""
    version: str = ""

    def to_dict(self) -> dict[str, Any]:
        return self.__dict__.copy()


class Fingerprinter:
    def __init__(self, session: ExchangeSession, target: Target, *, ui: UI | None = None) -> None:
        self.session = session
        self.target = target
        self.ui = ui or get_ui()

    # -- version ---------------------------------------------------------
    def version(self) -> VersionInfo:
        info = VersionInfo()
        candidates = [
            ("/owa/", "x-owa-version"),
            ("/owa/auth/logon.aspx", "x-owa-version"),
            ("/ecp/", "x-owa-version"),
            ("/ews/exchange.asmx", "x-owa-version"),
        ]
        for path, header in candidates:
            try:
                response = self.session.get(self.target.url_for(path), allow_redirects=False)
            except TransportError:
                continue
            value = response.header(header)
            if value and VERSION_RE.match(value.strip()):
                info.raw_version = value.strip()
                info.source = f"{path} ({header})"
                break
        if not info.raw_version:
            # Some builds leak the version through the OWA error page or
            # static asset paths; try the logon page body.
            try:
                response = self.session.get(self.target.url_for("/owa/auth/logon.aspx"), allow_redirects=True)
            except TransportError:
                response = None
            if response is not None:
                for pattern in (r"/owa/(\d{2}\.\d\.\d{3,5}\.\d{1,4})/", r"version[\"']?\s*[:=]\s*[\"'](\d{1,2}\.\d{1,2}\.\d{3,5}\.\d{1,4})"):
                    match = re.search(pattern, response.text)
                    if match:
                        info.raw_version = match.group(1)
                        info.source = "/owa/auth/logon.aspx (body)"
                        break
        if info.raw_version:
            info.build = info.raw_version
            info.generation = ".".join(info.raw_version.split(".")[:2])
            product = resolve_product(info.raw_version)
            if product:
                info.product = product.get("name", "")
                info.cu = product.get("cu", "")
                info.release = product.get("release", "")
        return info

    def fe_server(self) -> str:
        try:
            response = self.session.get(self.target.url_for("/owa/"), allow_redirects=False)
        except TransportError:
            return ""
        return response.header("x-feserver") or response.header("x-diaginfo")

    # -- virtual directories --------------------------------------------
    def vdirs(self, *, include_all: bool = False) -> list[VdirInfo]:
        results: list[VdirInfo] = []
        for path, name in VDIRS:
            if not include_all and path in ("/aspnet_client/", "/owa/auth/x.js", "/ecp/auth/15.1.2507.6/"):
                continue
            result = VdirInfo(path=path, name=name)
            for method in ("GET", "OPTIONS"):
                response = self.session.probe(method, self.target.url_for(path), allow_redirects=False, retries=0)
                if response is None:
                    result.error = "connection failed"
                    continue
                result.status = response.status
                result.auth = parse_auth_schemes(response.header("www-authenticate"))
                result.server = response.header("x-feserver") or response.header("x-beserver")
                for header in ("server", "x-owa-version", "x-powered-by", "x-aspnet-version", "content-type"):
                    value = response.header(header)
                    if value:
                        result.extra[header] = value
                if method == "OPTIONS":
                    allow = response.header("allow") or response.header("ms-asprotocolversions")
                    if allow:
                        result.extra["allow"] = allow
                if response.status not in (404, 405):
                    break
            results.append(result)
        return results

    # -- TLS -------------------------------------------------------------
    def tls(self) -> TlsInfo:
        info = TlsInfo()
        if self.target.scheme != "https":
            return info
        try:
            context = ssl.create_default_context()
            context.check_hostname = False
            context.verify_mode = ssl.CERT_NONE
            with socket.create_connection((self.target.host, self.target.port), timeout=self.target.timeout) as sock:
                with context.wrap_socket(sock, server_hostname=self.target.host) as tls_sock:
                    cert = tls_sock.getpeercert(binary_form=False) or {}
                    der = tls_sock.getpeercert(binary_form=True) or b""
                    info.version = tls_sock.version() or ""
        except OSError as exc:
            self.ui.debug(f"TLS probe failed: {exc}")
            return info
        if not cert and der:
            return info
        subject = dict(x[0] for x in cert.get("subject", []))
        issuer = dict(x[0] for x in cert.get("issuer", []))
        info.subject = subject.get("commonName", "")
        info.issuer = issuer.get("commonName", "") or issuer.get("organizationName", "")
        info.serial = cert.get("serialNumber", "")
        info.sans = [value for kind, value in cert.get("subjectAltName", []) if kind == "DNS"]
        info.not_before = cert.get("notBefore", "")
        info.not_after = cert.get("notAfter", "")
        return info

    # -- combined --------------------------------------------------------
    def run(self, *, include_all_vdirs: bool = False) -> dict[str, Any]:
        version = self.version()
        vdirs = self.vdirs(include_all=include_all_vdirs)
        tls = self.tls()
        result = {
            "target": self.target.url,
            "timestamp": datetime.now(timezone.utc).isoformat(),
            "version": version.to_dict(),
            "fe_server": self.fe_server(),
            "tls": tls.to_dict(),
            "vdirs": [v.to_dict() for v in vdirs],
            "auth_schemes": sorted({scheme for v in vdirs for scheme in v.auth}),
            "capabilities": _capabilities(vdirs),
        }
        return result


def _capabilities(vdirs: list[VdirInfo]) -> dict[str, bool]:
    by_path = {v.path.lower(): v for v in vdirs}

    def present(path: str) -> bool:
        item = by_path.get(path.lower())
        return bool(item and item.present)

    return {
        "owa": present("/owa/"),
        "ecp": present("/ecp/"),
        "ews": present("/ews/exchange.asmx"),
        "autodiscover": present("/autodiscover/autodiscover.xml"),
        "activesync": present("/Microsoft-Server-ActiveSync"),
        "mapi_http": present("/mapi/emsmdb"),
        "rpc_http": present("/rpc/rpcproxy.dll"),
        "powershell": present("/powershell/"),
        "oab": present("/oab/"),
    }


def parse_auth_schemes(header: str) -> list[str]:
    if not header:
        return []
    schemes = []
    for part in header.split(","):
        part = part.strip()
        if not part:
            continue
        scheme = part.split(" ", 1)[0].strip()
        if scheme and scheme.lower() not in [s.lower() for s in schemes]:
            schemes.append(scheme)
    return schemes


# ---------------------------------------------------------------------------
# Build database
# ---------------------------------------------------------------------------

_VERSION_DB: dict[str, Any] | None = None


def _load_version_db() -> dict[str, Any]:
    global _VERSION_DB
    if _VERSION_DB is None:
        path = DATA_DIR / "versions.json"
        try:
            _VERSION_DB = json.loads(path.read_text(encoding="utf-8"))
        except (OSError, json.JSONDecodeError):
            _VERSION_DB = {"products": []}
    return _VERSION_DB


def _build_tuple(value: str) -> tuple[int, ...]:
    parts = []
    for part in value.split("."):
        try:
            parts.append(int(part))
        except ValueError:
            parts.append(0)
    return tuple(parts)


def resolve_product(version: str) -> dict[str, str] | None:
    db = _load_version_db()
    target = _build_tuple(version)
    best: dict[str, str] | None = None
    best_key: tuple[int, ...] = ()
    for product in db.get("products", []):
        generation = product.get("generation", "")
        if not version.startswith(generation + "."):
            continue
        for entry in product.get("builds", []):
            build, name = entry[0], entry[1]
            key = _build_tuple(build)
            if key <= target and key >= best_key:
                best_key = key
                best = {
                    "name": product.get("name", ""),
                    "generation": generation,
                    "cu": name,
                    "release": entry[2] if len(entry) > 2 else "",
                }
    return best


def vulnerability_flags(version: str) -> dict[str, bool]:
    """Static CVE applicability based on the build number.

    A build is flagged when it is older than the newest fixed build for its
    generation: custom update branches are cumulative, so anything released
    after the newest patched CU already contains the fix. This is a *hint*
    only: exploitation modules always confirm the behaviour on the target.
    """
    if not version:
        return {}
    build = _build_tuple(version)
    db = _load_version_db()
    flags: dict[str, bool] = {}
    for check in db.get("checks", []):
        thresholds = [
            _build_tuple(value)
            for generation, value in check.get("fixed_at", {}).items()
            if version.startswith(generation + ".")
        ]
        if not thresholds:
            flags[check["id"]] = False
            continue
        flags[check["id"]] = build < max(thresholds)
    return flags
