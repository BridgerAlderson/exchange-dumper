"""Small helpers with no framework dependencies."""

from __future__ import annotations

import base64
import hashlib
import ipaddress
import os
import random
import re
import secrets
import string
import struct
import time
import unicodedata
from datetime import datetime, timezone
from pathlib import Path
from typing import Iterable
from urllib.parse import urljoin, urlparse, urlunparse

ALNUM = string.ascii_letters + string.digits
LOWER_ALNUM = string.ascii_lowercase + string.digits


def utcnow() -> datetime:
    return datetime.now(timezone.utc)


def now_iso() -> str:
    return utcnow().isoformat(timespec="milliseconds")


def rand_text(n: int = 8, alphabet: str = ALNUM) -> str:
    return "".join(secrets.choice(alphabet) for _ in range(n))


def rand_lower(n: int = 8) -> str:
    return rand_text(n, LOWER_ALNUM)


def rand_upper(n: int = 8) -> str:
    return rand_text(n, string.ascii_uppercase + string.digits)


def rand_hex(n: int = 8) -> str:
    return secrets.token_hex((n + 1) // 2)[:n].upper()


def rand_int(low: int = 1900000000, high: int = 2147483647) -> int:
    """Large positive integers, used as Exchange cache-busters."""
    return random.randint(low, high)


def random_guid() -> str:
    """Upper-case braced GUID, the format Microsoft clients emit."""
    return "{%s}" % (str(__import__("uuid").uuid4()).upper())


def random_guid_bare() -> str:
    return str(__import__("uuid").uuid4())


def b64e(data: bytes | str) -> str:
    if isinstance(data, str):
        data = data.encode()
    return base64.b64encode(data).decode()


def b64d(data: str | bytes) -> bytes:
    if isinstance(data, str):
        data = data.encode()
    return base64.b64decode(data + b"=" * (-len(data) % 4))


def sha1_hex(data: bytes) -> str:
    return hashlib.sha1(data).hexdigest().upper()


def md5_hex(data: bytes) -> str:
    return hashlib.md5(data).hexdigest().upper()


def slugify(value: str, max_length: int = 60) -> str:
    value = unicodedata.normalize("NFKD", value)
    value = re.sub(r"[^\w\s.-]", "", value, flags=re.ASCII).strip()
    value = re.sub(r"[\s/\\]+", "_", value)
    value = value.strip("._-")
    return (value[:max_length] or "target")


def parse_bool(value: str | bool | None, default: bool = False) -> bool:
    if value is None:
        return default
    if isinstance(value, bool):
        return value
    return value.strip().lower() in {"1", "true", "yes", "y", "on"}


def parse_duration(value: str) -> float:
    """``30s``, ``5m``, ``1h``, ``250ms`` or a bare number of seconds."""
    value = str(value).strip().lower()
    m = re.fullmatch(r"(\d+(?:\.\d+)?)\s*(ms|s|m|h|d)?", value)
    if not m:
        raise ValueError(f"invalid duration: {value!r}")
    amount, unit = float(m.group(1)), m.group(2) or "s"
    return amount * {"ms": 0.001, "s": 1, "m": 60, "h": 3600, "d": 86400}[unit]


def jitter_sleep(base: float, jitter: float = 0.0) -> None:
    delay = max(0.0, base)
    if jitter > 0:
        delay += random.uniform(0, jitter)
    if delay:
        time.sleep(delay)


def human_size(num: float) -> str:
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if abs(num) < 1024.0:
            return f"{num:3.1f}{unit}"
        num /= 1024.0
    return f"{num:.1f}PB"


def human_time(seconds: float) -> str:
    seconds = int(max(0, seconds))
    if seconds < 60:
        return f"{seconds}s"
    if seconds < 3600:
        return f"{seconds // 60}m{seconds % 60:02d}s"
    return f"{seconds // 3600}h{(seconds % 3600) // 60:02d}m"


def truncate(text: str, length: int = 80) -> str:
    text = " ".join(str(text).split())
    return text if len(text) <= length else text[: length - 1] + "\u2026"


def is_ip(value: str) -> bool:
    try:
        ipaddress.ip_address(value)
        return True
    except ValueError:
        return False


def is_ip_network(value: str) -> bool:
    try:
        ipaddress.ip_network(value, strict=False)
        return True
    except ValueError:
        return False


def normalize_url(value: str, default_scheme: str = "https") -> str:
    value = value.strip()
    if not re.match(r"^[a-zA-Z][a-zA-Z0-9+.-]*://", value):
        value = f"{default_scheme}://{value}"
    parsed = urlparse(value)
    if not parsed.netloc:
        raise ValueError(f"invalid target URL: {value!r}")
    return urlunparse((parsed.scheme, parsed.netloc, parsed.path or "/", "", "", "")).rstrip("/")


def join_url(base: str, *parts: str) -> str:
    url = base.rstrip("/") + "/"
    for part in parts:
        url = urljoin(url, part.lstrip("/") + ("/" if part.endswith("/") else ""))
    return url


def strip_port(netloc: str) -> str:
    return netloc.rsplit(":", 1)[0] if netloc.count(":") == 1 else netloc


def domain_from_host(host: str) -> str | None:
    """Best-effort DNS parent domain (``mail.corp.local`` -> ``corp.local``)."""
    if is_ip(host) or "." not in host:
        return None
    parts = host.split(".")
    if len(parts) < 2:
        return None
    return ".".join(parts[-2:])


def chunks(seq, size: int):
    for i in range(0, len(seq), size):
        yield seq[i : i + size]


def hexdump(data: bytes, width: int = 16) -> str:
    lines = []
    for offset in range(0, len(data), width):
        chunk = data[offset : offset + width]
        hexpart = " ".join(f"{b:02x}" for b in chunk)
        text = "".join(chr(b) if 32 <= b < 127 else "." for b in chunk)
        lines.append(f"{offset:08x}  {hexpart:<{width * 3}}  {text}")
    return "\n".join(lines)


def ensure_dir(path: Path) -> Path:
    path.mkdir(parents=True, exist_ok=True)
    return path


def safe_filename(name: str, max_length: int = 120) -> str:
    name = os.path.basename(name.replace("\\", "/"))
    name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", name).strip(" .")
    if not name:
        name = "unnamed"
    stem, dot, ext = name.rpartition(".")
    if not dot:
        return name[:max_length]
    return f"{stem[: max_length - len(ext) - 1]}.{ext}"


def parse_kv(value: str) -> tuple[str, str]:
    if "=" not in value:
        return value, ""
    return tuple(value.split("=", 1))  # type: ignore[return-value]


def xml_escape(value: str) -> str:
    return (
        str(value)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
        .replace("'", "&apos;")
    )


def filetime_now() -> int:
    """Windows FILETIME (100 ns intervals since 1601-01-01)."""
    return int((time.time() + 11644473600) * 10_000_000)


def unpack_filetime(value: int) -> datetime:
    return datetime.fromtimestamp(value / 10_000_000 - 11644473600, tz=timezone.utc)


_FILETIME_RE = re.compile(r"^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})(?:\.\d+)?(Z|[+-]\d{2}:\d{2})?$")


def parse_exchange_datetime(value: str | None) -> datetime | None:
    if not value:
        return None
    try:
        return datetime.fromisoformat(value.replace("Z", "+00:00"))
    except ValueError:
        return None


def chunk_string(value: str, size: int) -> Iterable[str]:
    for i in range(0, len(value), size):
        yield value[i : i + size]


def xor_bytes(a: bytes, b: bytes) -> bytes:
    return bytes(x ^ y for x, y in zip(a, b))


def pack_u32(value: int) -> bytes:
    return struct.pack("<I", value)
