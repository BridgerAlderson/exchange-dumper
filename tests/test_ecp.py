"""ECP DDI client tests against the mock Exchange."""

from __future__ import annotations

import json

import pytest

from exdumper.core import Credential, Target
from exdumper.ecp import CANARY_RE, ECPClient, ECPError, ECPIdentity
from exdumper.http import ExchangeSession

from .mock_exchange import PASSWORD, USER, start_server


@pytest.fixture()
def exchange(tmp_path):
    web_root = tmp_path / "webroot"
    web_root.mkdir()
    server, state, url = start_server(str(web_root))
    yield url, state
    server.shutdown()
    server.server_close()


def _client(url: str) -> ECPClient:
    target = Target(url)
    session = ExchangeSession(target, Credential(f"CORP\\{USER}", PASSWORD))
    return ECPClient(session, target, mailbox="alice@corp.local")


def test_bootstrap_discovers_canary(exchange):
    url, _state = exchange
    client = _client(url)
    canary = client.bootstrap()
    assert canary == "CANARY123"
    assert client.ddi_url("GetList", "VirtualDirectory").find("msExchEcpCanary=CANARY123") > 0


def test_get_list_returns_oab(exchange):
    url, _state = exchange
    client = _client(url)
    client.bootstrap()
    entries = client.list_virtual_directories("OAB")
    assert entries
    assert entries[0]["Identity"]["RawIdentity"] == "OAB-ID-1"
    assert entries[0]["Server"] == "EXCH01"


def test_set_object_posts_identity_and_parameters(exchange):
    url, state = exchange
    client = _client(url)
    client.bootstrap()
    identity = ECPIdentity("OAB (Default Web Site)", "OAB-ID-1")
    client.set_object(
        "OABVirtualDirectory",
        identity,
        {"ExternalUrl": "https://example.invalid/"},
        headers={"X-vDirObjectId": "OAB-ID-1"},
    )
    payloads = [request for request in state.requests if "SetObject" in request["path"]]
    assert payloads, "SetObject was not sent"
    body = json.loads(payloads[-1]["body"])
    assert body["identity"]["RawIdentity"] == "OAB-ID-1"
    assert body["properties"]["Parameters"]["ExternalUrl"] == "https://example.invalid/"


def test_extract_sid_helper():
    text = "failed with SID S-1-5-21-1-2-3-1105 and MasterAccountSid"
    assert ECPClient.extract_sid(text) == "S-1-5-21-1-2-3-1105"
    assert ECPClient.extract_sid("no sid here") == ""


def test_canary_regex():
    match = CANARY_RE.search("url?msExchEcpCanary=abc-123_x&a=1")
    assert match and match.group(1) == "abc-123_x"


def test_error_records_raise():
    with pytest.raises(ECPError):
        ECPClient._check_errors({"d": {"ErrorRecords": [{"Message": "access denied"}]}})
