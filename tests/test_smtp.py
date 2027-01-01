"""SMTP client tests against a threaded fake SMTP server."""

from __future__ import annotations

import base64
import hashlib
import hmac
import socket
import threading

import pytest

from exdumper.core import Credential
from exdumper.ntlm import build_target_info, build_type2, ntowfv2, parse_type3
from exdumper.smtp import SmtpClient

DOMAIN = "CORP"
USER = "alice"
PASSWORD = "Passw0rd!"
CHALLENGE = b"\x01\x02\x03\x04\x05\x06\x07\x08"


class FakeSmtpServer(threading.Thread):
    def __init__(self) -> None:
        super().__init__(daemon=True)
        self.sock = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        self.sock.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        self.sock.bind(("127.0.0.1", 0))
        self.sock.listen(5)
        self.port = self.sock.getsockname()[1]
        self.messages: list[str] = []
        self.auth_attempts: list[str] = []
        self._closing = False

    def run(self) -> None:
        while not self._closing:
            try:
                conn, _ = self.sock.accept()
            except OSError:
                return
            threading.Thread(target=self._serve_connection, args=(conn,), daemon=True).start()

    def stop(self) -> None:
        self._closing = True
        self.sock.close()

    # -- protocol --------------------------------------------------------
    def _serve_connection(self, conn: socket.socket) -> None:
        stream = conn.makefile("rb")
        conn.sendall(b"220 mail.test ESMTP ready\r\n")
        recipients: list[str] = []
        while True:
            line = stream.readline()
            if not line:
                break
            command = line.decode("utf-8", errors="replace").strip()
            upper = command.upper()
            if upper.startswith("EHLO") or upper.startswith("HELO"):
                conn.sendall(
                    b"250-mail.test\r\n250-AUTH NTLM LOGIN PLAIN\r\n"
                    b"250-VRFY\r\n250 SIZE 10485760\r\n"
                )
            elif upper.startswith("AUTH NTLM"):
                challenge = build_type2(
                    server_challenge=CHALLENGE,
                    target_name=DOMAIN,
                    target_info=build_target_info(DOMAIN, "MAIL"),
                )
                conn.sendall(b"334 " + base64.b64encode(challenge) + b"\r\n")
                type3 = stream.readline().strip()
                ok = self._check_ntlm(base64.b64decode(type3))
                self.auth_attempts.append("ntlm")
                conn.sendall(b"235 2.7.0 Authentication successful\r\n" if ok else b"535 5.7.8 Authentication failed\r\n")
            elif upper == "AUTH LOGIN":
                conn.sendall(b"334 VXNlcm5hbWU6\r\n")
                username = base64.b64decode(stream.readline().strip()).decode()
                conn.sendall(b"334 UGFzc3dvcmQ6\r\n")
                password = base64.b64decode(stream.readline().strip()).decode()
                ok = username.lower() in (USER, f"{DOMAIN}\\{USER}".lower()) and password == PASSWORD
                self.auth_attempts.append("login")
                conn.sendall(b"235 2.7.0 Authentication successful\r\n" if ok else b"535 5.7.8 Authentication failed\r\n")
            elif upper.startswith("MAIL FROM"):
                recipients = []
                conn.sendall(b"250 2.1.0 Ok\r\n")
            elif upper.startswith("RCPT TO"):
                if "unknown" in command.lower():
                    conn.sendall(b"550 5.1.1 User unknown\r\n")
                else:
                    recipients.append(command)
                    conn.sendall(b"250 2.1.5 Ok\r\n")
            elif upper == "DATA":
                conn.sendall(b"354 End data with <CR><LF>.<CR><LF>\r\n")
                chunks = []
                while True:
                    data = stream.readline()
                    if not data or data.strip() == b".":
                        break
                    chunks.append(data.decode("utf-8", errors="replace"))
                self.messages.append("".join(chunks))
                conn.sendall(b"250 2.0.0 Ok: queued\r\n")
            elif upper == "RSET":
                conn.sendall(b"250 2.0.0 Ok\r\n")
            elif upper.startswith("VRFY"):
                conn.sendall(b"252 2.1.5 Cannot VRFY user\r\n")
            elif upper == "QUIT":
                conn.sendall(b"221 2.0.0 Bye\r\n")
                break
            else:
                conn.sendall(b"502 5.5.2 Command not implemented\r\n")
        conn.close()

    @staticmethod
    def _check_ntlm(type3: bytes) -> bool:
        try:
            parsed = parse_type3(type3)
        except ValueError:
            return False
        if parsed["user"].lower() != USER or parsed["domain"].upper() != DOMAIN:
            return False
        key = ntowfv2(PASSWORD, USER, DOMAIN)
        expected = hmac.new(key, CHALLENGE + parsed["blob"], hashlib.md5).digest()
        return hmac.compare_digest(expected, parsed["nt_proof"])


@pytest.fixture()
def smtp():
    server = FakeSmtpServer()
    server.start()
    yield server
    server.stop()


def test_banner_and_extensions(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    assert "220" in client.banner
    extensions = client.ehlo()
    assert "AUTH" in extensions
    assert "SIZE" in extensions
    client.close()


def test_auth_ntlm_success(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    credential = Credential(f"{DOMAIN}\\{USER}", PASSWORD)
    assert client.auth_ntlm(credential) is True
    assert client.authenticated is True
    client.close()


def test_auth_ntlm_failure(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    assert client.auth_ntlm(Credential(f"{DOMAIN}\\{USER}", "wrong")) is False
    client.close()


def test_auth_login(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    assert client.auth_login(f"{DOMAIN}\\{USER}", PASSWORD) is True
    client.close()


def test_recipient_enumeration(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    results = client.probe_recipients(["alice@corp.local", "unknown@corp.local"])
    assert results["alice@corp.local"].code == 250
    assert results["unknown@corp.local"].code == 550
    client.close()


def test_relay_test(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    response = client.relay_test("a@corp.local", "b@external.example")
    assert response.code == 250
    client.close()


def test_send_message(smtp):
    client = SmtpClient("127.0.0.1", smtp.port, timeout=5)
    client.connect()
    client.ehlo()
    assert client.send("alice@corp.local", ["bob@corp.local"], "Test subject", "Body line") is True
    assert smtp.messages
    assert "Subject: Test subject" in smtp.messages[-1]
    assert "Body line" in smtp.messages[-1]
    client.close()
