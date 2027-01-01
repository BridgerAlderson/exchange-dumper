"""OWA: form-based authentication, version fingerprinting and explicit logon."""

from __future__ import annotations

import re
from dataclasses import dataclass
from urllib.parse import quote

from .core import UI, Credential, Target, get_ui
from .http import ExchangeSession, HttpResponse

VERSION_RE = re.compile(r"(\d{2}\.\d{1,2}\.\d{3,5}\.\d{1,4})")


@dataclass
class OwaLoginResult:
    success: bool
    status: int
    reason: str = ""
    cookies: dict[str, str] | None = None
    redirect: str = ""

    def __bool__(self) -> bool:
        return self.success


class OwaClient:
    """Form-based (FBA) OWA client.

    The FBA cookies are also what ProxyOracle decrypts, so they are exposed
    for the padding-oracle workflow.
    """

    def __init__(self, session: ExchangeSession, target: Target, *, ui: UI | None = None) -> None:
        self.session = session
        self.target = target
        self.ui = ui or get_ui()
        self.cookies: dict[str, str] = {}

    # -- fingerprint -----------------------------------------------------
    def version(self) -> str:
        response = self.session.get(self.target.url_for("/owa/auth/logon.aspx"), allow_redirects=False)
        for header in ("X-OWA-Version", "X-FEServer", "X-BEServer"):
            self.ui.debug(f"{header}: {response.header(header, '-')}")
        version = response.header("x-owa-version")
        if version:
            return version
        match = VERSION_RE.search(response.text)
        return match.group(1) if match else ""

    def logon_page(self) -> HttpResponse:
        return self.session.get(self.target.url_for("/owa/auth/logon.aspx"), allow_redirects=True)

    # -- authentication --------------------------------------------------
    def login(self, credential: Credential, destination: str | None = None) -> OwaLoginResult:
        destination = destination or f"{self.target.owa_url}"
        payload = (
            f"destination={quote(destination, safe='')}"
            "&flags=4"
            "&forcedownlevel=0"
            f"&username={quote(credential.account, safe='')}"
            f"&password={quote(credential.password or '', safe='')}"
            "&passwordText="
            "&isUtf8=1"
        )
        # Prime the FBA cookies first, exactly like a browser.
        self.logon_page()
        response = self.session.post(
            self.target.owa_auth_url,
            data=payload.encode(),
            headers={
                "Content-Type": "application/x-www-form-urlencoded",
                "Origin": self.target.origin,
                "Referer": self.target.url_for("/owa/auth/logon.aspx"),
            },
            allow_redirects=False,
        )
        cookies = response.set_cookies()
        location = response.header("location")
        self.cookies = cookies

        if ("cadata" in cookies or any(k.lower() == "cadata" for k in cookies)
                or "X-OWA-CANARY" in cookies):
            return OwaLoginResult(True, response.status, cookies=cookies, redirect=location)
        reason = ""
        if "reason=" in location:
            reason = location.split("reason=", 1)[1].split("&")[0]
        return OwaLoginResult(False, response.status, reason=reason, cookies=cookies, redirect=location)

    def validate(self, credential: Credential) -> bool:
        result = self.login(credential)
        return result.success

    # -- requests --------------------------------------------------------
    def explicit_logon(self, mailbox: str, *, path: str = "/owa/") -> HttpResponse:
        """Access a delegated mailbox through ``X-OWA-ExplicitLogon``."""
        return self.session.get(
            self.target.url_for(path),
            headers={"X-OWA-ExplicitLogonUser": mailbox},
            allow_redirects=False,
        )

    def authenticated(self) -> bool:
        response = self.session.get(self.target.owa_url, allow_redirects=False)
        return response.status in (200, 302) and not response.header("location", "").endswith("logon.aspx")

    def fba_cookies(self) -> dict[str, str]:
        """Collect the FBA credential cookies from the current session."""
        jar = self.session.session.cookies.get_dict()
        return {k: v for k, v in jar.items() if k.lower().startswith("cadata") or k.lower() in ("cadata", "cadatattl", "cadataiv", "cadatakey", "cadasig")}
