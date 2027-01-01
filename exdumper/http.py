"""HTTP transport: sessions, authentication, retries and raw sockets."""

from __future__ import annotations

import base64
import json
import socket
import ssl
import time
from dataclasses import dataclass, field
from typing import Any, Iterable, Mapping

import requests
import urllib3
from requests.adapters import HTTPAdapter
from requests.auth import HTTPBasicAuth
from requests.structures import CaseInsensitiveDict

from .core import (
    UI,
    AuthenticationError,
    Credential,
    ExDumperError,
    Target,
    TransportError,
    get_ui,
)
from .ntlm import HttpNegotiateAuth, HttpNtlmAuth
from .utils import jitter_sleep

urllib3.disable_warnings(urllib3.exceptions.InsecureRequestWarning)

RETRY_STATUS = {429, 500, 502, 503, 504}


@dataclass
class HttpResponse:
    """Normalized response object used everywhere in the framework."""

    status: int
    headers: CaseInsensitiveDict
    content: bytes
    url: str
    method: str = "GET"
    elapsed: float = 0.0
    request_headers: dict[str, str] = field(default_factory=dict)
    request_body: bytes | None = None
    reason: str = ""
    history: list["HttpResponse"] = field(default_factory=list)

    @property
    def text(self) -> str:
        encoding = "utf-8"
        ctype = self.headers.get("content-type", "")
        if "charset=" in ctype:
            encoding = ctype.split("charset=", 1)[1].split(";")[0].strip() or "utf-8"
        try:
            return self.content.decode(encoding, errors="replace")
        except LookupError:
            return self.content.decode("utf-8", errors="replace")

    @property
    def ok(self) -> bool:
        return 200 <= self.status < 300

    def json(self) -> Any:
        return json.loads(self.content.decode("utf-8", errors="replace"))

    def header(self, name: str, default: str = "") -> str:
        return self.headers.get(name, default)

    def set_cookies(self) -> dict[str, str]:
        cookies: dict[str, str] = {}
        for raw in self.headers.get("set-cookie", "").split(","):
            part = raw.split(";", 1)[0].strip()
            if "=" in part:
                name, _, value = part.partition("=")
                cookies[name.strip()] = value.strip()
        return cookies

    def __repr__(self) -> str:  # pragma: no cover - display only
        return f"<HttpResponse {self.status} {self.method} {self.url} ({len(self.content)}b)>"


class ExchangeSession:
    """A ``requests`` session wired for Exchange authentication semantics."""

    def __init__(
        self,
        target: Target,
        credential: Credential | None = None,
        *,
        headers: Mapping[str, str] | None = None,
        ui: UI | None = None,
        workspace=None,
        verify: bool | None = None,
    ) -> None:
        self.target = target
        self.credential = credential
        self.ui = ui or get_ui()
        self.workspace = workspace
        self.verify = target.verify if verify is None else verify
        self.session = requests.Session()
        self.session.trust_env = False
        self.session.headers.update(
            {
                "User-Agent": target.user_agent,
                "Accept": "*/*",
                "Connection": "keep-alive",
            }
        )
        if headers:
            self.session.headers.update(dict(headers))
        adapter = HTTPAdapter(pool_connections=10, pool_maxsize=20, max_retries=0)
        self.session.mount("http://", adapter)
        self.session.mount("https://", adapter)
        self._apply_auth()

    # -- auth ------------------------------------------------------------
    def _apply_auth(self) -> None:
        cred = self.credential
        if cred is None:
            return
        mode = (cred.auth or "ntlm").lower()
        if mode == "ntlm":
            self.session.auth = HttpNtlmAuth(
                username=cred.username,
                password=cred.password,
                domain=cred.domain or "",
                nt_hash=cred.nt_hash_bytes,
            )
        elif mode == "basic":
            self.session.auth = HTTPBasicAuth(cred.account, cred.password or "")
        elif mode == "kerberos":
            self.session.auth = HttpNegotiateAuth(hostname=self.target.host)
        elif mode == "oauth":
            self.session.headers["Authorization"] = f"Bearer {cred.token}"
        else:
            raise ExDumperError(f"unsupported auth mode: {mode}")

    def with_credential(self, credential: Credential) -> "ExchangeSession":
        clone = ExchangeSession(
            self.target,
            credential,
            headers=dict(self.session.headers),
            ui=self.ui,
            workspace=self.workspace,
            verify=self.verify,
        )
        clone.session.cookies.update(self.session.cookies)
        return clone

    # -- core request ----------------------------------------------------
    def request(
        self,
        method: str,
        url: str,
        *,
        headers: Mapping[str, str] | None = None,
        params: Mapping[str, Any] | None = None,
        data: Any = None,
        json_body: Any = None,
        content: bytes | None = None,
        allow_redirects: bool = False,
        timeout: float | None = None,
        stream: bool = False,
        retries: int | None = None,
        expected: Iterable[int] | None = None,
    ) -> HttpResponse:
        if url.startswith("/"):
            url = self.target.origin + url
        timeout = self.target.timeout if timeout is None else timeout
        attempts = (self.target.retries if retries is None else retries) + 1
        last_error: Exception | None = None

        for attempt in range(attempts):
            jitter_sleep(self.target.delay, self.target.jitter)
            started = time.monotonic()
            try:
                response = self.session.request(
                    method=method,
                    url=url,
                    headers=dict(headers or {}),
                    params=params,
                    data=data,
                    json=json_body,
                    allow_redirects=allow_redirects,
                    timeout=timeout,
                    stream=stream,
                    verify=self.verify,
                    proxies={"http": self.target.proxy, "https": self.target.proxy} if self.target.proxy else None,
                )
            except requests.exceptions.SSLError as exc:
                raise TransportError(
                    f"TLS failure talking to {url}: {exc}",
                    hint="use --no-verify for self-signed Exchange certificates",
                ) from exc
            except requests.exceptions.ProxyError as exc:
                raise TransportError(f"proxy failure: {exc}") from exc
            except requests.exceptions.ConnectionError as exc:
                last_error = exc
                if attempt + 1 < attempts:
                    time.sleep(1.0 * (attempt + 1))
                    continue
                raise TransportError(f"connection failed for {url}: {exc}") from exc
            except requests.exceptions.Timeout as exc:
                last_error = exc
                if attempt + 1 < attempts:
                    continue
                raise TransportError(f"timeout after {timeout}s for {url}") from exc
            except requests.exceptions.RequestException as exc:
                raise TransportError(f"request failed for {url}: {exc}") from exc

            elapsed = time.monotonic() - started
            body = b"" if stream else response.content
            result = HttpResponse(
                status=response.status_code,
                headers=CaseInsensitiveDict(response.headers),
                content=body,
                url=response.url,
                method=method.upper(),
                elapsed=elapsed,
                request_headers=dict(response.request.headers),
                request_body=response.request.body if isinstance(response.request.body, bytes) else None,
                reason=response.reason or "",
            )
            self._log(result)

            # Only idempotent verbs are retried on a 5xx. Replaying a POST
            # could duplicate side effects (CreateItem, SendItem, rules,
            # New-MailboxExportRequest, PSRP commands).
            if (
                response.status_code in RETRY_STATUS
                and attempt + 1 < attempts
                and method.upper() in {"GET", "HEAD", "OPTIONS"}
            ):
                time.sleep(0.75 * (attempt + 1))
                continue
            return result

        raise TransportError(f"request failed for {url}: {last_error}")

    def get(self, url: str, **kwargs: Any) -> HttpResponse:
        return self.request("GET", url, **kwargs)

    def post(self, url: str, **kwargs: Any) -> HttpResponse:
        return self.request("POST", url, **kwargs)

    def head(self, url: str, **kwargs: Any) -> HttpResponse:
        return self.request("HEAD", url, **kwargs)

    def options(self, url: str, **kwargs: Any) -> HttpResponse:
        return self.request("OPTIONS", url, **kwargs)

    def probe(self, method: str, url: str, **kwargs: Any) -> HttpResponse | None:
        """Like :meth:`request` but returns ``None`` instead of raising."""
        try:
            return self.request(method, url, **kwargs)
        except TransportError as exc:
            self.ui.debug(str(exc))
            return None

    # -- helpers ---------------------------------------------------------
    def _log(self, response: HttpResponse) -> None:
        if self.workspace is not None:
            self.workspace.record(
                "http",
                method=response.method,
                url=response.url,
                status=response.status,
                bytes=len(response.content),
            )
        self.ui.debug(f"{response.method} {response.url} -> {response.status} ({len(response.content)} bytes)")

    def close(self) -> None:
        self.session.close()

    def __enter__(self) -> "ExchangeSession":
        return self

    def __exit__(self, *exc_info: Any) -> None:
        self.close()


# ---------------------------------------------------------------------------
# Raw HTTP/1.1 client
# ---------------------------------------------------------------------------


class RawConnection:
    """Minimal HTTP/1.1 client over a persistent socket.

    Used where ``requests`` hides too much: NTLM relay handshakes that must
    stay on one connection, malformed request lines and absolute-form URIs.
    """

    def __init__(
        self,
        host: str,
        port: int,
        *,
        tls: bool = True,
        timeout: float = 30.0,
        verify: bool = False,
        server_hostname: str | None = None,
    ) -> None:
        self.host = host
        self.port = port
        self.tls = tls
        self.timeout = timeout
        self.verify = verify
        self.server_hostname = server_hostname or host
        self.sock: socket.socket | None = None

    def connect(self) -> None:
        sock = socket.create_connection((self.host, self.port), timeout=self.timeout)
        if self.tls:
            context = ssl.create_default_context()
            if not self.verify:
                context.check_hostname = False
                context.verify_mode = ssl.CERT_NONE
            sock = context.wrap_socket(sock, server_hostname=self.server_hostname)
        self.sock = sock

    def close(self) -> None:
        if self.sock is not None:
            try:
                self.sock.close()
            finally:
                self.sock = None

    def send_request(
        self,
        method: str,
        target: str,
        headers: Mapping[str, str] | None = None,
        body: bytes | str | None = None,
        *,
        read_response: bool = True,
    ) -> tuple[int, CaseInsensitiveDict, bytes, str]:
        if self.sock is None:
            self.connect()
        if isinstance(body, str):
            body = body.encode()
        headers = dict(headers or {})
        headers.setdefault("Host", self.server_hostname if self.port in (80, 443) else f"{self.host}:{self.port}")
        headers.setdefault("Connection", "keep-alive")
        if body is not None:
            headers.setdefault("Content-Length", str(len(body)))
        request = f"{method} {target} HTTP/1.1\r\n"
        request += "".join(f"{k}: {v}\r\n" for k, v in headers.items())
        request += "\r\n"
        assert self.sock is not None
        self.sock.sendall(request.encode("latin-1") + (body or b""))
        if not read_response:
            return 0, CaseInsensitiveDict(), b"", ""
        return self.read_response()

    def read_response(self) -> tuple[int, CaseInsensitiveDict, bytes, str]:
        assert self.sock is not None
        buffer = b""
        while b"\r\n\r\n" not in buffer:
            chunk = self.sock.recv(65536)
            if not chunk:
                raise TransportError("connection closed before response headers")
            buffer += chunk
        head, _, rest = buffer.partition(b"\r\n\r\n")
        lines = head.decode("latin-1").split("\r\n")
        status_line = lines[0].split(" ", 2)
        status = int(status_line[1]) if len(status_line) > 1 else 0
        reason = status_line[2] if len(status_line) > 2 else ""
        headers = CaseInsensitiveDict()
        for line in lines[1:]:
            if ":" in line:
                name, _, value = line.partition(":")
                headers[name.strip()] = value.strip()

        if "content-length" in headers:
            length = int(headers["content-length"])
            body = rest
            while len(body) < length:
                chunk = self.sock.recv(65536)
                if not chunk:
                    break
                body += chunk
            body = body[:length]
        elif headers.get("transfer-encoding", "").lower() == "chunked":
            body = self._read_chunked(rest)
        else:
            body = rest
            while True:
                chunk = self.sock.recv(65536)
                if not chunk:
                    break
                body += chunk
        return status, headers, body, reason

    def _read_chunked(self, initial: bytes) -> bytes:
        assert self.sock is not None
        buffer = initial
        body = b""
        while True:
            while b"\r\n" not in buffer:
                buffer += self.sock.recv(65536)
            line, _, buffer = buffer.partition(b"\r\n")
            size = int(line.split(b";")[0], 16)
            if size == 0:
                break
            while len(buffer) < size + 2:
                buffer += self.sock.recv(65536)
            body += buffer[:size]
            buffer = buffer[size + 2 :]
        return body


def basic_header(username: str, password: str) -> str:
    token = base64.b64encode(f"{username}:{password}".encode()).decode()
    return f"Basic {token}"


def ntlm_type1_header(domain: str = "", workstation: str = "") -> str:
    from .ntlm import build_type1

    return "NTLM " + base64.b64encode(build_type1(domain, workstation)).decode()


def parse_ntlm_challenge(header_value: str) -> bytes | None:
    for part in header_value.split(","):
        part = part.strip()
        if part.lower().startswith("ntlm ") and len(part) > 5:
            try:
                return base64.b64decode(part[5:].strip())
            except Exception:  # noqa: BLE001
                return None
    return None


def require_success(response: HttpResponse, what: str) -> HttpResponse:
    if response.status in (401, 403):
        raise AuthenticationError(
            f"{what}: authentication failed (HTTP {response.status})",
            hint="verify credentials, domain and authentication mode",
        )
    return response
