"""Exchange ActiveSync (EAS) probing.

Full WBXML mailbox synchronisation is intentionally out of scope: the
framework uses EAS for protocol/version discovery and credential validation,
and performs device management through Exchange PowerShell, which is the
only interface that can enumerate partnerships and issue wipes.
"""

from __future__ import annotations

import base64
from dataclasses import dataclass, field

from .core import UI, Target, get_ui
from .http import ExchangeSession


@dataclass
class ActiveSyncInfo:
    versions: list[str] = field(default_factory=list)
    commands: list[str] = field(default_factory=list)
    server_version: str = ""
    status: int = 0
    authenticated: bool = False
    error: str = ""

    def to_dict(self) -> dict:
        return {
            "versions": self.versions,
            "commands": self.commands,
            "server_version": self.server_version,
            "status": self.status,
            "authenticated": self.authenticated,
            "error": self.error,
        }


class ActiveSyncClient:
    def __init__(self, session: ExchangeSession, target: Target, *, ui: UI | None = None) -> None:
        self.session = session
        self.target = target
        self.ui = ui or get_ui()

    def options(self) -> ActiveSyncInfo:
        response = self.session.options(self.target.activesync_url, allow_redirects=False)
        info = ActiveSyncInfo(status=response.status)
        versions = response.header("ms-asprotocolversions")
        if versions:
            info.versions = [v.strip() for v in versions.split(",") if v.strip()]
        commands = response.header("ms-asprotocolcommands")
        if commands:
            info.commands = [c.strip() for c in commands.split(",") if c.strip()]
        info.server_version = response.header("ms-server-activesync") or response.header("x-owa-version")
        info.authenticated = response.status == 200
        if response.status in (401, 403):
            info.error = f"HTTP {response.status}"
        return info

    def probe(self) -> tuple[bool, str]:
        """Validate the session's credentials against the EAS endpoint."""
        response = self.session.options(self.target.activesync_url, allow_redirects=False, retries=0)
        if response.status == 200:
            info = self.options()
            detail = "EAS accepted"
            if info.versions:
                detail += f" (protocols {','.join(info.versions)})"
            if info.server_version:
                detail += f" build {info.server_version}"
            return True, detail
        return False, f"HTTP {response.status}"

    def version(self) -> str:
        try:
            return self.options().server_version
        except Exception:  # noqa: BLE001
            return ""

    @staticmethod
    def basic_header(username: str, password: str) -> str:
        token = base64.b64encode(f"{username}:{password}".encode()).decode()
        return "Basic " + token
