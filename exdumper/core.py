"""Core primitives: errors, console, target, credentials and workspace."""

from __future__ import annotations

import json
import os
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable
from urllib.parse import urlparse

from rich.console import Console
from rich.panel import Panel
from rich.table import Table
from rich.text import Text
from rich.theme import Theme

from .utils import ensure_dir, now_iso, parse_duration, slugify, utcnow

DEFAULT_UA = (
    "Microsoft Office/16.0 (Windows NT 10.0; Microsoft Outlook 16.0.17328; Pro)"
)

# ---------------------------------------------------------------------------
# Errors
# ---------------------------------------------------------------------------


class ExDumperError(Exception):
    """Base class for every framework error."""

    def __init__(self, message: str, *, hint: str | None = None):
        super().__init__(message)
        self.message = message
        self.hint = hint

    def __str__(self) -> str:  # pragma: no cover - trivial
        return self.message


class ConfigurationError(ExDumperError):
    """Invalid operator input / missing option."""


class TransportError(ExDumperError):
    """Network level failure (DNS, TCP, TLS, timeout)."""


class AuthenticationError(ExDumperError):
    """Credentials were rejected."""


class AccessDenied(AuthenticationError):
    """Authenticated, but the principal lacks the required role/permission."""


class ProtocolError(ExDumperError):
    """The remote endpoint answered with something we cannot interpret."""


class NotSupported(ExDumperError):
    """The target does not expose the feature required by this action."""


class NotVulnerable(ExDumperError):
    """The target is patched or otherwise not exploitable."""


class ExploitFailed(ExDumperError):
    """An exploitation step did not produce the expected primitive."""


class Interrupted(ExDumperError):
    """Operator aborted the action."""


# ---------------------------------------------------------------------------
# Console
# ---------------------------------------------------------------------------

_THEME = Theme(
    {
        "ex.info": "cyan",
        "ex.good": "bold green",
        "ex.warn": "bold yellow",
        "ex.error": "bold red",
        "ex.debug": "dim",
        "ex.target": "bold magenta",
        "ex.label": "bold bright_white",
        "ex.value": "bright_white",
        "ex.muted": "grey62",
    }
)


class UI:
    """Thin wrapper around :mod:`rich` that respects verbosity and JSON mode."""

    def __init__(
        self,
        verbosity: int = 0,
        json_mode: bool = False,
        quiet: bool = False,
        no_color: bool = False,
    ) -> None:
        self.verbosity = verbosity
        self.json_mode = json_mode
        self.quiet = quiet
        self.console = Console(
            theme=_THEME,
            no_color=no_color or bool(os.environ.get("NO_COLOR")),
            highlight=False,
            soft_wrap=False,
            stderr=False,
        )
        self.err_console = Console(theme=_THEME, stderr=True, no_color=no_color or bool(os.environ.get("NO_COLOR")))

    # -- logging ---------------------------------------------------------
    def _print(self, message: str, style: str, *, stderr: bool = False) -> None:
        if self.json_mode:
            return
        if self.quiet and style != "ex.error":
            return
        (self.err_console if stderr else self.console).print(message, style=style, markup=False, highlight=False)

    def info(self, message: str) -> None:
        self._print(f"[*] {message}", "ex.info")

    def good(self, message: str) -> None:
        self._print(f"[+] {message}", "ex.good")

    def warn(self, message: str) -> None:
        self._print(f"[!] {message}", "ex.warn", stderr=True)

    def error(self, message: str) -> None:
        self._print(f"[-] {message}", "ex.error", stderr=True)

    def debug(self, message: str) -> None:
        if self.verbosity >= 2:
            self._print(f"[dbg] {message}", "ex.debug")

    def verbose(self, message: str) -> None:
        if self.verbosity >= 1:
            self._print(f"[*] {message}", "ex.muted")

    def status(self, message: str) -> None:
        """A step heading inside a longer action."""
        if self.json_mode or self.quiet:
            return
        self.console.print(f"\n[ex.label]>[/] [ex.value]{message}[/]")

    def kv(self, label: str, value: Any) -> None:
        if self.json_mode:
            return
        text = Text()
        text.append(f"{label:<14}", style="ex.label")
        text.append(str(value), style="ex.value")
        self.console.print(text)

    def raw(self, text: str = "") -> None:
        if self.json_mode:
            return
        self.console.print(text, highlight=False, markup=False)

    def table(self, title: str, columns: Iterable[str], rows: Iterable[Iterable[Any]]) -> None:
        if self.json_mode:
            return
        table = Table(title=title, show_lines=False, header_style="bold cyan", box=None, pad_edge=False)
        for column in columns:
            table.add_column(str(column), overflow="fold")
        for row in rows:
            table.add_row(*[str(c) for c in row])
        self.console.print(table)

    def panel(self, text: str, title: str | None = None) -> None:
        if self.json_mode:
            return
        self.console.print(Panel(text, title=title, border_style="cyan", expand=False))

    def banner(self, version: str) -> None:
        if self.json_mode or self.quiet:
            return
        from . import BANNER

        self.console.print(BANNER, style="bold red", highlight=False)
        self.console.print(
            f"  Exchange attack-surface framework  v{version}\n", style="dim", highlight=False
        )

    # -- machine output --------------------------------------------------
    def emit(self, payload: Any) -> None:
        """Emit a JSON document (always, when in JSON mode; pretty otherwise)."""
        if self.json_mode:
            self.console.file.write(json.dumps(payload, indent=2, default=str) + "\n")
            self.console.file.flush()
        else:
            self.console.print_json(json.dumps(payload, default=str))


UI_SINGLETON: UI | None = None


def get_ui() -> UI:
    global UI_SINGLETON
    if UI_SINGLETON is None:
        UI_SINGLETON = UI()
    return UI_SINGLETON


def set_ui(ui: UI) -> None:
    global UI_SINGLETON
    UI_SINGLETON = ui


# ---------------------------------------------------------------------------
# Target
# ---------------------------------------------------------------------------


@dataclass(slots=True)
class Target:
    """A single Exchange client-access endpoint."""

    url: str
    verify: bool = False
    timeout: float = 30.0
    proxy: str | None = None
    user_agent: str = DEFAULT_UA
    retries: int = 2
    delay: float = 0.0
    jitter: float = 0.0
    vdir_prefix: str = ""

    def __post_init__(self) -> None:
        if "://" not in self.url:
            self.url = "https://" + self.url
        parsed = urlparse(self.url)
        if not parsed.netloc:
            raise ConfigurationError(f"invalid target URL: {self.url!r}")
        self.url = f"{parsed.scheme}://{parsed.netloc}{parsed.path or ''}".rstrip("/")

    # -- basic parts -----------------------------------------------------
    @property
    def parsed(self):
        return urlparse(self.url)

    @property
    def scheme(self) -> str:
        return self.parsed.scheme

    @property
    def netloc(self) -> str:
        return self.parsed.netloc

    @property
    def host(self) -> str:
        return self.parsed.hostname or ""

    @property
    def port(self) -> int:
        if self.parsed.port:
            return self.parsed.port
        return 443 if self.scheme == "https" else 80

    @property
    def base_path(self) -> str:
        path = self.parsed.path.rstrip("/")
        return "" if path in ("", "/") else path

    @property
    def origin(self) -> str:
        return f"{self.scheme}://{self.netloc}"

    @property
    def label(self) -> str:
        return f"{self.host}:{self.port}" if self.port not in (80, 443) else self.host

    # -- URL building ----------------------------------------------------
    def url_for(self, path: str) -> str:
        path = "/" + path.lstrip("/")
        prefix = self.vdir_prefix.strip("/")
        if prefix:
            path = f"/{prefix}{path}"
        return f"{self.origin}{path}"

    @property
    def ews_url(self) -> str:
        return self.url_for("/ews/exchange.asmx")

    @property
    def autodiscover_url(self) -> str:
        return self.url_for("/autodiscover/autodiscover.xml")

    @property
    def autodiscover_json_url(self) -> str:
        return self.url_for("/autodiscover/autodiscover.json")

    @property
    def ecp_url(self) -> str:
        return self.url_for("/ecp/")

    @property
    def owa_url(self) -> str:
        return self.url_for("/owa/")

    @property
    def owa_auth_url(self) -> str:
        return self.url_for("/owa/auth.owa")

    @property
    def mapi_url(self) -> str:
        return self.url_for("/mapi/emsmdb")

    @property
    def rpc_url(self) -> str:
        return self.url_for("/rpc/rpcproxy.dll")

    @property
    def activesync_url(self) -> str:
        return self.url_for("/Microsoft-Server-ActiveSync")

    @property
    def powershell_url(self) -> str:
        return self.url_for("/PowerShell/")

    @property
    def oab_url(self) -> str:
        return self.url_for("/OAB/")

    @property
    def smtp_host(self) -> tuple[str, int]:
        return self.host, (587 if self.scheme == "https" else 25)

    def __str__(self) -> str:  # pragma: no cover - display only
        return self.url


@dataclass(slots=True)
class TargetOptions:
    """Transport options shared by every command (built by the CLI)."""

    verify: bool = False
    timeout: float = 30.0
    proxy: str | None = None
    user_agent: str = DEFAULT_UA
    retries: int = 2
    delay: float = 0.0
    jitter: float = 0.0
    vdir_prefix: str = ""

    def apply(self, target: Target) -> Target:
        target.verify = self.verify
        target.timeout = self.timeout
        target.proxy = self.proxy
        target.user_agent = self.user_agent
        target.retries = self.retries
        target.delay = self.delay
        target.jitter = self.jitter
        target.vdir_prefix = self.vdir_prefix
        return target


# ---------------------------------------------------------------------------
# Credentials
# ---------------------------------------------------------------------------


@dataclass(slots=True)
class Credential:
    """A set of credentials plus the authentication scheme to use."""

    username: str
    password: str | None = None
    domain: str | None = None
    nt_hash: str | None = None
    lm_hash: str | None = None
    auth: str = "ntlm"  # ntlm | basic | kerberos | oauth
    token: str | None = None

    def __post_init__(self) -> None:
        raw = (self.username or "").strip()
        if "\\" in raw:
            dom, _, user = raw.partition("\\")
            self.domain = self.domain or dom
            raw = user
        elif "@" in raw and not self.domain:
            user, _, dom = raw.partition("@")
            self.domain = dom
            raw = user
        self.username = raw
        if self.nt_hash:
            self.nt_hash = self.nt_hash.strip().lower().removeprefix("0x")
            if len(self.nt_hash) != 32:
                raise ConfigurationError("NT hash must be 32 hex characters")
        if not self.username:
            raise ConfigurationError("username may not be empty")
        if not any([self.password, self.nt_hash, self.token]) and self.auth != "kerberos":
            raise ConfigurationError("no password, NT hash or token supplied")

    # -- forms -----------------------------------------------------------
    @property
    def domain_fqdn(self) -> str:
        return self.domain or ""

    @property
    def account(self) -> str:
        """``DOMAIN\\user`` form used by NTLM and Exchange."""
        return f"{self.domain}\\{self.username}" if self.domain else self.username

    @property
    def upn(self) -> str:
        if "@" in self.username:
            return self.username
        if self.domain and "." in self.domain:
            return f"{self.username}@{self.domain}"
        return self.username

    @property
    def sid_user(self) -> str:
        return self.upn if self.domain and "." in self.domain else self.account

    @property
    def nt_hash_bytes(self) -> bytes | None:
        return bytes.fromhex(self.nt_hash) if self.nt_hash else None

    @property
    def lm_hash_bytes(self) -> bytes | None:
        return bytes.fromhex(self.lm_hash) if self.lm_hash else None

    def secret(self) -> str:
        if self.password is not None:
            return self.password
        if self.nt_hash:
            return f"<NT hash {self.nt_hash[:8]}...>"
        if self.token:
            return "<token>"
        return "<none>"

    def describe(self) -> str:
        bits = [self.account]
        if self.auth:
            bits.append(f"auth={self.auth}")
        if self.nt_hash:
            bits.append("pass-the-hash")
        return " ".join(bits)

    def key(self) -> str:
        return f"{self.account}:{self.password or self.nt_hash or self.token or ''}:{self.auth}"

    @classmethod
    def from_options(
        cls,
        username: str | None,
        password: str | None,
        domain: str | None = None,
        nt_hash: str | None = None,
        lm_hash: str | None = None,
        auth: str = "ntlm",
        token: str | None = None,
    ) -> "Credential | None":
        if not username:
            if token:
                return cls(username="oauth", token=token, auth="oauth")
            return None
        return cls(
            username=username,
            password=password,
            domain=domain,
            nt_hash=nt_hash,
            lm_hash=lm_hash,
            auth=auth,
            token=token,
        )


# ---------------------------------------------------------------------------
# Workspace
# ---------------------------------------------------------------------------


class Workspace:
    """Engagement output directory: loot, evidence and state."""

    def __init__(self, root: Path, label: str = ""):
        self.root = Path(root)
        self.label = label
        self.loot_dir = ensure_dir(self.root / "loot")
        self.logs_dir = ensure_dir(self.root / "logs")
        self.evidence_dir = ensure_dir(self.root / "evidence")
        self.state_path = self.root / "state.json"
        self.events_path = self.evidence_dir / "events.jsonl"
        self.state: dict[str, Any] = {}
        self._load_state()

    # -- construction ----------------------------------------------------
    @classmethod
    def create(cls, base: str | Path | None, target: Target | str, label: str | None = None) -> "Workspace":
        base_dir = Path(base) if base else Path.cwd() / "results"
        ensure_dir(base_dir)
        host = target.host if isinstance(target, Target) else str(target)
        name = label or f"{slugify(host, 40)}_{utcnow().strftime('%Y%m%d_%H%M%S')}"
        root = base_dir / name
        ensure_dir(root)
        return cls(root, label=name)

    # -- state -----------------------------------------------------------
    def _load_state(self) -> None:
        if self.state_path.exists():
            try:
                self.state = json.loads(self.state_path.read_text(encoding="utf-8"))
            except (OSError, json.JSONDecodeError):
                self.state = {}

    def flush(self) -> None:
        tmp = self.state_path.with_suffix(".json.tmp")
        tmp.write_text(json.dumps(self.state, indent=2, default=str, sort_keys=True), encoding="utf-8")
        tmp.replace(self.state_path)

    def state_set(self, key: str, value: Any) -> None:
        self.state[key] = value
        self.flush()

    def state_get(self, key: str, default: Any = None) -> Any:
        return self.state.get(key, default)

    # -- artifacts -------------------------------------------------------
    def path_for(self, name: str, subdir: str = "loot", unique: bool = False) -> Path:
        folder = ensure_dir(self.root / subdir) if subdir else self.root
        path = folder / name
        if unique and path.exists():
            stem, suffix = path.stem, path.suffix
            counter = 1
            while path.exists():
                path = folder / f"{stem}_{counter}{suffix}"
                counter += 1
        ensure_dir(path.parent)
        return path

    def save_bytes(self, name: str, data: bytes, subdir: str = "loot", unique: bool = False) -> Path:
        path = self.path_for(name, subdir, unique)
        path.write_bytes(data)
        return path

    def save_text(self, name: str, data: str, subdir: str = "loot", unique: bool = False) -> Path:
        path = self.path_for(name, subdir, unique)
        path.write_text(data, encoding="utf-8")
        return path

    def save_json(self, name: str, data: Any, subdir: str = "loot", unique: bool = False) -> Path:
        return self.save_text(name, json.dumps(data, indent=2, default=str), subdir, unique)

    def record(self, event: str, **fields: Any) -> None:
        """Append an evidence event (JSON lines)."""
        payload = {"ts": now_iso(), "event": event, **fields}
        with self.events_path.open("a", encoding="utf-8") as fh:
            fh.write(json.dumps(payload, default=str) + "\n")

    # -- helpers ---------------------------------------------------------
    def __str__(self) -> str:  # pragma: no cover - display only
        return str(self.root)

    def summary(self) -> dict[str, Any]:
        files = [p for p in self.root.rglob("*") if p.is_file()]
        return {
            "root": str(self.root),
            "files": len(files),
            "bytes": sum(p.stat().st_size for p in files if p.exists()),
        }


# ---------------------------------------------------------------------------
# Misc
# ---------------------------------------------------------------------------


def split_endpoint(value: str) -> tuple[str, int | None]:
    """Parse ``host`` or ``host:port`` into a tuple."""
    if value.count(":") == 1 and not value.startswith("["):
        host, _, port = value.partition(":")
        try:
            return host, int(port)
        except ValueError:
            return value, None
    return value, None


def load_json(path: str | Path) -> Any:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def parse_headers(values: Iterable[str] | None) -> dict[str, str]:
    headers: dict[str, str] = {}
    for item in values or []:
        if ":" not in item:
            raise ConfigurationError(f"invalid header (expected 'Name: value'): {item!r}")
        name, _, value = item.partition(":")
        headers[name.strip()] = value.strip()
    return headers


def resolve_delay(value: str | float | None, default: float = 0.0) -> float:
    if value is None:
        return default
    if isinstance(value, (int, float)):
        return float(value)
    return parse_duration(value)
