"""SMTP client: banners, extensions, AUTH (NTLM/LOGIN), user enumeration and relay tests."""

from __future__ import annotations

import socket
import ssl
import time
from dataclasses import dataclass, field
from typing import Iterable

from .core import UI, Credential, TransportError, get_ui
from .utils import b64d, b64e

DEFAULT_HELO = "mail.probe.local"


@dataclass
class SmtpResponse:
    code: int
    lines: list[str] = field(default_factory=list)

    @property
    def text(self) -> str:
        return "\n".join(self.lines)

    @property
    def ok(self) -> bool:
        return 200 <= self.code < 400

    def __bool__(self) -> bool:
        return self.ok


class SmtpClient:
    def __init__(
        self,
        host: str,
        port: int = 25,
        *,
        timeout: float = 15.0,
        tls: bool = False,
        starttls: bool = False,
        helo: str = DEFAULT_HELO,
        ui: UI | None = None,
    ) -> None:
        self.host = host
        self.port = port
        self.timeout = timeout
        self.tls = tls
        self.starttls = starttls
        self.helo = helo
        self.ui = ui or get_ui()
        self.sock: socket.socket | None = None
        self.banner = ""
        self.extensions: dict[str, str] = {}
        self.authenticated = False

    # -- transport -------------------------------------------------------
    def connect(self) -> str:
        try:
            sock = socket.create_connection((self.host, self.port), timeout=self.timeout)
        except OSError as exc:
            raise TransportError(f"SMTP connect to {self.host}:{self.port} failed: {exc}") from exc
        if self.tls:
            context = ssl.create_default_context()
            context.check_hostname = False
            context.verify_mode = ssl.CERT_NONE
            sock = context.wrap_socket(sock, server_hostname=self.host)
        self.sock = sock
        banner = self._read()
        self.banner = banner.text
        if self.starttls and not self.tls:
            self.starttls_session()
        return self.banner

    def starttls_session(self) -> None:
        response = self.command("STARTTLS")
        if not response.ok:
            raise TransportError(f"STARTTLS rejected: {response.code} {response.text}")
        assert self.sock is not None
        context = ssl.create_default_context()
        context.check_hostname = False
        context.verify_mode = ssl.CERT_NONE
        self.sock = context.wrap_socket(self.sock, server_hostname=self.host)
        self.tls = True
        self.ehlo()

    # -- protocol --------------------------------------------------------
    def _read(self) -> SmtpResponse:
        assert self.sock is not None
        data = b""
        while True:
            chunk = self.sock.recv(4096)
            if not chunk:
                break
            data += chunk
            if b"\n" in data:
                # multi-line replies end with "250 <text>" (space after code)
                lines = data.decode("utf-8", errors="replace").splitlines()
                if lines and len(lines[-1]) >= 4 and lines[-1][3:4] == " ":
                    break
                if lines and len(lines[-1]) >= 3 and lines[-1][:3].isdigit() and len(lines[-1]) == 3:
                    break
        text = data.decode("utf-8", errors="replace")
        lines = [line for line in text.splitlines() if line]
        code = int(lines[0][:3]) if lines and lines[0][:3].isdigit() else 0
        return SmtpResponse(code, lines)

    def command(self, line: str) -> SmtpResponse:
        if self.sock is None:
            raise TransportError("SMTP client is not connected")
        self.sock.sendall(line.encode("utf-8", errors="replace") + b"\r\n")
        return self._read()

    def ehlo(self, name: str | None = None) -> dict[str, str]:
        response = self.command(f"EHLO {name or self.helo}")
        if not response.ok:
            response = self.command(f"HELO {name or self.helo}")
        extensions: dict[str, str] = {}
        for line in response.lines[1:]:
            parts = line[4:].strip().split(" ", 1)
            extensions[parts[0].upper()] = parts[1] if len(parts) > 1 else ""
        self.extensions = extensions
        return extensions

    # -- auth ------------------------------------------------------------
    def auth_login(self, username: str, password: str) -> bool:
        response = self.command("AUTH LOGIN")
        if response.code != 334:
            return False
        self.command(b64e(username))
        response = self.command(b64e(password))
        self.authenticated = response.code == 235
        return self.authenticated

    def auth_plain(self, username: str, password: str) -> bool:
        token = b64e(f"\x00{username}\x00{password}")
        response = self.command(f"AUTH PLAIN {token}")
        self.authenticated = response.code == 235
        return self.authenticated

    def auth_ntlm(self, credential: Credential) -> bool:
        from .ntlm import Type2Message, Type3Message, build_type1

        response = self.command(f"AUTH NTLM {b64e(build_type1(credential.domain or '', ''))}")
        if response.code != 334:
            return False
        challenge_b64 = response.lines[0][4:].strip() if len(response.lines[0]) > 4 else ""
        challenge = b64d(challenge_b64)
        type2 = Type2Message.parse(challenge)
        type3 = Type3Message(
            user=credential.username,
            domain=credential.domain or "",
            password=credential.password,
            nt_hash=credential.nt_hash_bytes,
        ).build(type2)
        response = self.command(b64e(type3))
        self.authenticated = response.code == 235
        return self.authenticated

    def authenticate(self, credential: Credential) -> bool:
        if "AUTH" not in self.extensions:
            self.ehlo()
        mechanisms = self.extensions.get("AUTH", "").upper().split()
        if "NTLM" in mechanisms:
            return self.auth_ntlm(credential)
        if "LOGIN" in mechanisms:
            return self.auth_login(credential.account, credential.password or "")
        if "PLAIN" in mechanisms:
            return self.auth_plain(credential.account, credential.password or "")
        return False

    # -- enumeration -----------------------------------------------------
    def vrfy(self, address: str) -> SmtpResponse:
        return self.command(f"VRFY {address}")

    def expn(self, name: str) -> SmtpResponse:
        return self.command(f"EXPN {name}")

    def probe_recipients(self, addresses: Iterable[str], sender: str = "probe@example.invalid") -> dict[str, SmtpResponse]:
        results: dict[str, SmtpResponse] = {}
        mail_from = self.command(f"MAIL FROM:<{sender}>")
        if not mail_from.ok:
            return results
        for address in addresses:
            response = self.command(f"RCPT TO:<{address}>")
            results[address] = response
            if response.code == 421:
                break
        self.command("RSET")
        return results

    def relay_test(self, sender: str, recipient: str) -> SmtpResponse:
        self.command(f"MAIL FROM:<{sender}>")
        response = self.command(f"RCPT TO:<{recipient}>")
        self.command("RSET")
        return response

    # -- delivery --------------------------------------------------------
    def send(
        self,
        sender: str,
        recipients: Iterable[str],
        subject: str,
        body: str,
        *,
        html: bool = False,
        extra_headers: dict[str, str] | None = None,
    ) -> bool:
        recipients = list(recipients)
        response = self.command(f"MAIL FROM:<{sender}>")
        if not response.ok:
            return False
        for recipient in recipients:
            response = self.command(f"RCPT TO:<{recipient}>")
            if not response.ok:
                self.command("RSET")
                return False
        response = self.command("DATA")
        if response.code != 354:
            return False
        headers = {
            "From": sender,
            "To": ", ".join(recipients),
            "Subject": subject,
            "Date": time.strftime("%a, %d %b %Y %H:%M:%S +0000", time.gmtime()),
            "MIME-Version": "1.0",
            "Content-Type": f"text/{'html' if html else 'plain'}; charset=utf-8",
        }
        headers.update(extra_headers or {})
        message = "".join(f"{k}: {v}\r\n" for k, v in headers.items())
        message += "\r\n" + body.replace("\n", "\r\n") + "\r\n."
        response = self.command(message)
        return response.ok

    def close(self) -> None:
        if self.sock is not None:
            try:
                self.command("QUIT")
            except OSError:
                pass
            try:
                self.sock.close()
            finally:
                self.sock = None

    def __enter__(self) -> "SmtpClient":
        self.connect()
        self.ehlo()
        return self

    def __exit__(self, *exc_info) -> None:
        self.close()
