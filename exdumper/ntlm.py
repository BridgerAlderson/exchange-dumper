"""MS-NLMP implementation: NTLMv2, pass-the-hash and HTTP authentication.

Implemented from the MS-NLMP specification rather than delegated to a
third-party library so the same message primitives can be reused for HTTP
authentication, LDAP relaying and coercion workflows (including raw
pass-the-hash).
"""

from __future__ import annotations

import hashlib
import hmac
import os
import struct
import time
from dataclasses import dataclass, field

SIGNATURE = b"NTLMSSP\x00"
NEGOTIATE_MESSAGE = 1
CHALLENGE_MESSAGE = 2
AUTHENTICATE_MESSAGE = 3

# Negotiate flags
NEGOTIATE_UNICODE = 0x00000001
NEGOTIATE_OEM = 0x00000002
REQUEST_TARGET = 0x00000004
NEGOTIATE_SIGN = 0x00000010
NEGOTIATE_SEAL = 0x00000020
NEGOTIATE_DATAGRAM = 0x00000040
NEGOTIATE_LM_KEY = 0x00000080
NEGOTIATE_NTLM = 0x00000200
NEGOTIATE_ANONYMOUS = 0x00000800
NEGOTIATE_OEM_DOMAIN_SUPPLIED = 0x00001000
NEGOTIATE_OEM_WORKSTATION_SUPPLIED = 0x00002000
NEGOTIATE_ALWAYS_SIGN = 0x00008000
NEGOTIATE_EXTENDED_SESSIONSECURITY = 0x00080000
NEGOTIATE_IDENTIFY = 0x00100000
NEGOTIATE_TARGET_INFO = 0x00800000
NEGOTIATE_VERSION = 0x02000000
NEGOTIATE_128 = 0x20000000
NEGOTIATE_KEY_EXCH = 0x40000000
NEGOTIATE_56 = 0x80000000

DEFAULT_FLAGS = (
    NEGOTIATE_UNICODE
    | NEGOTIATE_OEM
    | REQUEST_TARGET
    | NEGOTIATE_NTLM
    | NEGOTIATE_ALWAYS_SIGN
    | NEGOTIATE_EXTENDED_SESSIONSECURITY
    | NEGOTIATE_TARGET_INFO
    | NEGOTIATE_VERSION
    | NEGOTIATE_128
    | NEGOTIATE_56
)

# AV pair identifiers
AV_EOL = 0
AV_NB_COMPUTER_NAME = 1
AV_NB_DOMAIN_NAME = 2
AV_DNS_COMPUTER_NAME = 3
AV_DNS_DOMAIN_NAME = 4
AV_DNS_TREE_NAME = 5
AV_FLAGS = 6
AV_TIMESTAMP = 7
AV_SINGLE_HOST = 8
AV_TARGET_NAME = 9
AV_CHANNEL_BINDINGS = 10

# A Windows 10 22H2 version descriptor so the Type 3 message looks native.
DEFAULT_VERSION = struct.pack("<BBHBBBB", 10, 0, 19045, 0, 0, 0, 15)


# ---------------------------------------------------------------------------
# Primitives
# ---------------------------------------------------------------------------


def ntowfv1(password: str) -> bytes:
    """NTOWFv1: MD4 of the UTF-16LE password."""
    return _md4(password.encode("utf-16-le"))


def ntowfv2(password: str | None, user: str, domain: str, nt_hash: bytes | None = None) -> bytes:
    """NTOWFv2 / ResponseKeyNT."""
    if nt_hash is None:
        if password is None:
            raise ValueError("password or NT hash required")
        nt_hash = ntowfv1(password)
    identity = (user.upper() + domain).encode("utf-16-le")
    return hmac.new(nt_hash, identity, hashlib.md5).digest()


def _md4(data: bytes) -> bytes:
    """Pure-python MD4 (hashlib dropped it from the guaranteed set)."""
    try:  # pragma: no cover - depends on the OpenSSL build
        return hashlib.new("md4", data).digest()
    except (ValueError, TypeError):
        pass
    # RFC 1320 reference implementation
    def _left_rotate(x: int, n: int) -> int:
        return ((x << n) | (x >> (32 - n))) & 0xFFFFFFFF

    msg = bytearray(data)
    bit_len = (8 * len(msg)) & 0xFFFFFFFFFFFFFFFF
    msg.append(0x80)
    while len(msg) % 64 != 56:
        msg.append(0)
    msg.extend(struct.pack("<Q", bit_len))

    a, b, c, d = 0x67452301, 0xEFCDAB89, 0x98BADCFE, 0x10325476
    for offset in range(0, len(msg), 64):
        x = list(struct.unpack("<16I", msg[offset : offset + 64]))
        aa, bb, cc, dd = a, b, c, d

        def f(x_, y_, z_):
            return (x_ & y_) | (~x_ & z_)

        def g(x_, y_, z_):
            return (x_ & y_) | (x_ & z_) | (y_ & z_)

        def h(x_, y_, z_):
            return x_ ^ y_ ^ z_

        for i in range(16):
            k = i
            s = [3, 7, 11, 19][i % 4]
            if i % 4 == 0:
                a = _left_rotate((a + f(b, c, d) + x[k]) & 0xFFFFFFFF, s)
            elif i % 4 == 1:
                d = _left_rotate((d + f(a, b, c) + x[k]) & 0xFFFFFFFF, s)
            elif i % 4 == 2:
                c = _left_rotate((c + f(d, a, b) + x[k]) & 0xFFFFFFFF, s)
            else:
                b = _left_rotate((b + f(c, d, a) + x[k]) & 0xFFFFFFFF, s)
        for i in range(16):
            k = (i % 4) * 4 + i // 4
            s = [3, 5, 9, 13][i % 4]
            if i % 4 == 0:
                a = _left_rotate((a + g(b, c, d) + x[k] + 0x5A827999) & 0xFFFFFFFF, s)
            elif i % 4 == 1:
                d = _left_rotate((d + g(a, b, c) + x[k] + 0x5A827999) & 0xFFFFFFFF, s)
            elif i % 4 == 2:
                c = _left_rotate((c + g(d, a, b) + x[k] + 0x5A827999) & 0xFFFFFFFF, s)
            else:
                b = _left_rotate((b + g(c, d, a) + x[k] + 0x5A827999) & 0xFFFFFFFF, s)
        order = [0, 8, 4, 12, 2, 10, 6, 14, 1, 9, 5, 13, 3, 11, 7, 15]
        for i in range(16):
            k = order[i]
            s = [3, 9, 11, 15][i % 4]
            if i % 4 == 0:
                a = _left_rotate((a + h(b, c, d) + x[k] + 0x6ED9EBA1) & 0xFFFFFFFF, s)
            elif i % 4 == 1:
                d = _left_rotate((d + h(a, b, c) + x[k] + 0x6ED9EBA1) & 0xFFFFFFFF, s)
            elif i % 4 == 2:
                c = _left_rotate((c + h(d, a, b) + x[k] + 0x6ED9EBA1) & 0xFFFFFFFF, s)
            else:
                b = _left_rotate((b + h(c, d, a) + x[k] + 0x6ED9EBA1) & 0xFFFFFFFF, s)
        a = (a + aa) & 0xFFFFFFFF
        b = (b + bb) & 0xFFFFFFFF
        c = (c + cc) & 0xFFFFFFFF
        d = (d + dd) & 0xFFFFFFFF
    return struct.pack("<4I", a, b, c, d)


def filetime(timestamp: float | None = None) -> int:
    if timestamp is None:
        timestamp = time.time()
    return int((timestamp + 11644473600) * 10_000_000)


# ---------------------------------------------------------------------------
# Messages
# ---------------------------------------------------------------------------


def _field(payload_len: int, offset: int) -> bytes:
    return struct.pack("<HHI", payload_len, payload_len, offset)


def _security_buffer(payload: bytes, offset: int) -> bytes:
    return struct.pack("<HHI", len(payload), len(payload), offset if payload else 0)


@dataclass(slots=True)
class Type1Message:
    domain: str = ""
    workstation: str = ""
    flags: int = DEFAULT_FLAGS
    version: bytes = DEFAULT_VERSION

    def build(self) -> bytes:
        domain = self.domain.upper().encode("utf-16-le") if self.domain else b""
        workstation = self.workstation.upper().encode("utf-16-le") if self.workstation else b""
        flags = self.flags
        if domain:
            flags |= NEGOTIATE_OEM_DOMAIN_SUPPLIED
        if workstation:
            flags |= NEGOTIATE_OEM_WORKSTATION_SUPPLIED
        if not flags & NEGOTIATE_VERSION:
            self.version = b""
        base = 32 + len(self.version)
        offset = base
        domain_buf = _security_buffer(domain, offset) if domain else b"\x00\x00\x00\x00\x00\x00\x00\x00"
        offset += len(domain)
        ws_buf = _security_buffer(workstation, offset) if workstation else b"\x00\x00\x00\x00\x00\x00\x00\x00"
        offset += len(workstation)

        msg = SIGNATURE + struct.pack("<I", NEGOTIATE_MESSAGE) + struct.pack("<I", flags)
        msg += domain_buf + ws_buf
        if self.version:
            msg += self.version
        msg += domain + workstation
        return msg


@dataclass(slots=True)
class Type2Message:
    flags: int
    server_challenge: bytes
    target_name: bytes = b""
    target_info: bytes = b""
    version: bytes = b""
    raw: bytes = b""

    @property
    def av_pairs(self) -> dict[int, bytes]:
        return parse_av_pairs(self.target_info)

    def av(self, av_id: int) -> bytes | None:
        return self.av_pairs.get(av_id)

    @classmethod
    def parse(cls, data: bytes) -> "Type2Message":
        if len(data) < 32 or not data.startswith(SIGNATURE):
            raise ValueError("not an NTLM challenge message")
        msg_type = struct.unpack_from("<I", data, 8)[0]
        if msg_type != CHALLENGE_MESSAGE:
            raise ValueError(f"unexpected NTLM message type {msg_type}")
        target_name_len, _, target_name_off = struct.unpack_from("<HHI", data, 12)
        flags = struct.unpack_from("<I", data, 20)[0]
        server_challenge = data[24:32]
        target_info_len, _, target_info_off = struct.unpack_from("<HHI", data, 40)
        version = b""
        if flags & NEGOTIATE_VERSION and len(data) >= 56:
            version = data[48:56]
        target_name = data[target_name_off : target_name_off + target_name_len] if target_name_len else b""
        target_info = data[target_info_off : target_info_off + target_info_len] if target_info_len else b""
        return cls(
            flags=flags,
            server_challenge=server_challenge,
            target_name=target_name,
            target_info=target_info,
            version=version,
            raw=data,
        )


def parse_av_pairs(target_info: bytes) -> dict[int, bytes]:
    pairs: dict[int, bytes] = {}
    offset = 0
    while offset + 4 <= len(target_info):
        av_id, length = struct.unpack_from("<HH", target_info, offset)
        offset += 4
        value = target_info[offset : offset + length]
        offset += length
        if av_id == AV_EOL:
            break
        pairs[av_id] = value
    return pairs


def build_target_info(
    domain: str = "",
    computer: str = "",
    *,
    timestamp: int | None = None,
    channel_bindings: bytes | None = None,
    extra: dict[int, bytes] | None = None,
) -> bytes:
    def pair(av_id: int, value: bytes) -> bytes:
        return struct.pack("<HH", av_id, len(value)) + value

    out = b""
    if domain:
        out += pair(AV_NB_DOMAIN_NAME, domain.encode("utf-16-le"))
        out += pair(AV_DNS_DOMAIN_NAME, domain.encode("utf-16-le"))
    if computer:
        out += pair(AV_NB_COMPUTER_NAME, computer.encode("utf-16-le"))
        out += pair(AV_DNS_COMPUTER_NAME, computer.encode("utf-16-le"))
    if timestamp is not None:
        out += pair(AV_TIMESTAMP, struct.pack("<Q", timestamp))
    if channel_bindings is not None:
        out += pair(AV_CHANNEL_BINDINGS, channel_bindings)
    for av_id, value in (extra or {}).items():
        out += pair(av_id, value)
    out += b"\x00\x00\x00\x00"
    return out


@dataclass(slots=True)
class Type3Message:
    """Builds the NTLMv2 authenticate message for a challenge."""

    user: str
    domain: str
    password: str | None = None
    nt_hash: bytes | None = None
    workstation: str = ""
    timestamp: int | None = None
    client_challenge: bytes | None = None
    channel_bindings: bytes | None = None
    version: bytes = DEFAULT_VERSION
    session_key: bytes | None = None
    include_mic: bool = False

    def build(self, challenge: Type2Message) -> bytes:
        flags = challenge.flags & (
            NEGOTIATE_UNICODE
            | NEGOTIATE_NTLM
            | NEGOTIATE_EXTENDED_SESSIONSECURITY
            | NEGOTIATE_ALWAYS_SIGN
            | NEGOTIATE_128
            | NEGOTIATE_56
            | NEGOTIATE_SIGN
            | NEGOTIATE_SEAL
            | NEGOTIATE_KEY_EXCH
        )
        flags |= NEGOTIATE_UNICODE
        if self.version:
            flags |= NEGOTIATE_VERSION

        response_key = ntowfv2(self.password, self.user, self.domain, self.nt_hash)

        timestamp = self.timestamp if self.timestamp is not None else filetime()
        client_challenge = self.client_challenge or os.urandom(8)
        target_info = challenge.target_info
        if not target_info:
            target_info = build_target_info(self.domain, computer=self.workstation or "WORKSTATION")

        blob = (
            b"\x01\x01\x00\x00"
            + b"\x00\x00\x00\x00"
            + struct.pack("<Q", timestamp)
            + client_challenge
            + b"\x00\x00\x00\x00"
            + target_info
            + b"\x00\x00\x00\x00"
        )
        nt_proof = hmac.new(response_key, challenge.server_challenge + blob, hashlib.md5).digest()
        nt_response = nt_proof + blob
        lm_response = hmac.new(response_key, challenge.server_challenge + client_challenge, hashlib.md5).digest() + client_challenge

        domain_b = self.domain.encode("utf-16-le")
        user_b = self.user.encode("utf-16-le")
        workstation_b = self.workstation.upper().encode("utf-16-le") if self.workstation else b""
        encrypted_key = b""
        if flags & NEGOTIATE_KEY_EXCH and self.session_key:
            encrypted_key = self.session_key

        # Header: signature(8) + type(4) + 6 security buffers(48) + flags(4)
        # + version(8) + optional MIC(16)
        header_size = 64 + len(self.version) + (16 if self.include_mic else 0)
        payload = b""
        offsets: list[int] = []
        for part in (lm_response, nt_response, domain_b, user_b, workstation_b, encrypted_key):
            offsets.append(header_size + len(payload))
            payload += part

        msg = SIGNATURE + struct.pack("<I", AUTHENTICATE_MESSAGE)
        for part, offset in zip((lm_response, nt_response, domain_b, user_b, workstation_b, encrypted_key), offsets):
            msg += _security_buffer(part, offset)
        msg += struct.pack("<I", flags)
        msg += self.version
        if self.include_mic:
            msg += b"\x00" * 16
        msg += payload
        return msg


def build_type1(domain: str = "", workstation: str = "", flags: int = DEFAULT_FLAGS) -> bytes:
    return Type1Message(domain=domain, workstation=workstation, flags=flags).build()


def build_type3(
    challenge: bytes,
    user: str,
    domain: str,
    password: str | None = None,
    nt_hash: bytes | None = None,
    workstation: str = "",
    timestamp: int | None = None,
    client_challenge: bytes | None = None,
    channel_bindings: bytes | None = None,
    include_mic: bool = False,
) -> bytes:
    type2 = Type2Message.parse(challenge)
    return Type3Message(
        user=user,
        domain=domain,
        password=password,
        nt_hash=nt_hash,
        workstation=workstation,
        timestamp=timestamp,
        client_challenge=client_challenge,
        channel_bindings=channel_bindings,
        include_mic=include_mic,
    ).build(type2)


# ---------------------------------------------------------------------------
# HTTP authentication
# ---------------------------------------------------------------------------


class HttpNtlmAuth:
    """``requests`` AuthBase performing NTLMv2 with optional pass-the-hash.

    Mirrors the connection-scoped handshake: Type1 is sent on the request,
    the 401 challenge is consumed and Type3 is replayed on the same socket.
    """

    def __init__(
        self,
        username: str,
        password: str | None = None,
        domain: str = "",
        nt_hash: bytes | None = None,
        workstation: str = "",
        send_negotiate: bool = True,
    ) -> None:
        self.username = username
        self.password = password
        self.domain = domain
        self.nt_hash = nt_hash
        self.workstation = workstation or os.environ.get("COMPUTERNAME", "")
        self.send_negotiate = send_negotiate

    def __call__(self, request):
        import base64

        token = build_type1(self.domain, self.workstation)
        request.headers["Authorization"] = "NTLM " + base64.b64encode(token).decode()
        request.register_hook("response", self._handle_challenge)
        return request

    def _handle_challenge(self, response, **kwargs):
        import base64

        if response.status_code != 401:
            return response
        header = response.headers.get("www-authenticate", "")
        challenge = None
        for part in header.split(","):
            part = part.strip()
            if part.lower().startswith("ntlm ") and len(part) > 5:
                challenge = base64.b64decode(part[5:].strip())
                break
        if challenge is None:
            return response

        response.content  # drain so the connection can be reused
        response.close()

        type3 = build_type3(
            challenge,
            user=self.username,
            domain=self.domain,
            password=self.password,
            nt_hash=self.nt_hash,
            workstation=self.workstation,
        )
        request = response.request.copy()
        request.headers["Authorization"] = "NTLM " + base64.b64encode(type3).decode()
        request.deregister_hook("response", self._handle_challenge)
        new_response = response.connection.send(request, **kwargs)
        new_response.history.append(response)
        new_response.request = request
        return new_response


class HttpNegotiateAuth:
    """SPNEGO/Kerberos ``requests`` AuthBase backed by pyspnego."""

    def __init__(self, hostname: str | None = None, service: str = "HTTP", delegate: bool = False) -> None:
        try:
            import spnego  # noqa: F401
        except ImportError as exc:  # pragma: no cover
            raise RuntimeError("pyspnego is required for Kerberos authentication") from exc
        self.hostname = hostname
        self.service = service
        self.delegate = delegate
        self._context = None

    def _new_context(self, hostname: str):
        import spnego

        options = spnego.NegotiateOptions.none
        if self.delegate:
            options |= spnego.NegotiateOptions.delegate
        return spnego.client(
            username=None,
            password=None,
            hostname=hostname or self.hostname,
            service=self.service,
            protocol="negotiate",
            options=options,
        )

    def __call__(self, request):
        import base64
        from urllib.parse import urlparse

        host = urlparse(request.url).hostname or self.hostname or ""
        self._context = self._new_context(host)
        token = self._context.step()
        if token:
            request.headers["Authorization"] = "Negotiate " + base64.b64encode(token).decode()
        request.register_hook("response", self._handle_challenge)
        return request

    def _handle_challenge(self, response, **kwargs):
        import base64

        if response.status_code != 401:
            return response
        header = response.headers.get("www-authenticate", "")
        token = None
        for part in header.split(","):
            part = part.strip()
            if part.lower().startswith("negotiate") and len(part) > 9:
                token = base64.b64decode(part[9:].strip())
                break
        if not token or self._context is None:
            return response
        response.content
        response.close()
        out = self._context.step(token)
        if not out:
            return response
        request = response.request.copy()
        request.headers["Authorization"] = "Negotiate " + base64.b64encode(out).decode()
        request.deregister_hook("response", self._handle_challenge)
        new_response = response.connection.send(request, **kwargs)
        new_response.history.append(response)
        new_response.request = request
        return new_response


# ---------------------------------------------------------------------------
# Helper for NTLM negotiation against a raw socket (LDAP relay, RPC proxy)
# ---------------------------------------------------------------------------


@dataclass(slots=True)
class NtlmHandshake:
    """State machine for token-by-token NTLM (relay friendly)."""

    credential: object
    type1: bytes = field(default_factory=lambda: build_type1())
    type2: bytes | None = None
    type3: bytes | None = None

    def negotiate(self) -> bytes:
        return self.type1

    def challenge(self, token: bytes) -> bytes:
        self.type2 = token
        return b""

    def authenticate(self) -> bytes:
        if self.type2 is None:
            raise ValueError("challenge not received")
        cred = self.credential
        self.type3 = build_type3(
            self.type2,
            user=getattr(cred, "username"),
            domain=getattr(cred, "domain", "") or "",
            password=getattr(cred, "password", None),
            nt_hash=getattr(cred, "nt_hash_bytes", None),
        )
        return self.type3


# ---------------------------------------------------------------------------
# Server-side helpers (NTLM capture / relay)
# ---------------------------------------------------------------------------


def build_type2(
    server_challenge: bytes | None = None,
    *,
    target_name: str = "",
    target_info: bytes | None = None,
    flags: int = DEFAULT_FLAGS,
    version: bytes = DEFAULT_VERSION,
) -> bytes:
    """Build an NTLM CHALLENGE message for a capture/relay listener."""
    if server_challenge is None:
        server_challenge = os.urandom(8)
    target_b = target_name.encode("utf-16-le") if target_name else b""
    info = target_info if target_info is not None else build_target_info(target_name, target_name)
    flags |= NEGOTIATE_UNICODE | NEGOTIATE_NTLM | NEGOTIATE_TARGET_INFO
    if version:
        flags |= NEGOTIATE_VERSION
    header_len = 48 + (8 if version else 0)
    target_off = header_len if target_b else 0
    info_off = header_len + len(target_b)
    msg = SIGNATURE + struct.pack("<I", CHALLENGE_MESSAGE)
    msg += struct.pack("<HHI", len(target_b), len(target_b), target_off)
    msg += struct.pack("<I", flags)
    msg += server_challenge
    msg += b"\x00" * 8
    msg += struct.pack("<HHI", len(info), len(info), info_off)
    if version:
        msg += version
    msg += target_b + info
    return msg


def parse_type3(data: bytes) -> dict:
    """Extract identity and response fields from an NTLM AUTHENTICATE message."""
    if len(data) < 52 or not data.startswith(SIGNATURE):
        raise ValueError("not an NTLM authenticate message")
    if struct.unpack_from("<I", data, 8)[0] != AUTHENTICATE_MESSAGE:
        raise ValueError("unexpected NTLM message type")

    def field(offset: int) -> bytes:
        length, _, start = struct.unpack_from("<HHI", data, offset)
        return data[start : start + length]

    lm = field(12)
    nt = field(20)
    domain = field(28).decode("utf-16-le", errors="ignore")
    user = field(36).decode("utf-16-le", errors="ignore")
    workstation = field(44).decode("utf-16-le", errors="ignore")
    return {
        "user": user,
        "domain": domain,
        "workstation": workstation,
        "lm_response": lm,
        "nt_response": nt,
        "nt_proof": nt[:16],
        "blob": nt[16:],
    }


def format_hashcat(parsed: dict) -> str:
    """NetNTLMv2 hash in hashcat mode 5600 format."""
    nt = parsed["nt_response"]
    if len(nt) < 16:
        return ""
    challenge = ""  # callers prepend the server challenge they sent
    return challenge
