"""Cleanup automation tests."""

from __future__ import annotations

import json

import pytest
from click.testing import CliRunner

from exdumper.cli import main
from exdumper.relay import (
    DS_REPLICATION_GET_CHANGES,
    DS_REPLICATION_GET_CHANGES_ALL,
    _dcsync_ace,
    _filter_dcsync_aces,
)

from .mock_exchange import start_server


@pytest.fixture()
def exchange(tmp_path):
    web_root = tmp_path / "webroot"
    web_root.mkdir()
    server, state, url = start_server(str(web_root))
    yield url, state, tmp_path
    server.shutdown()
    server.server_close()


def _workspace(tmp_path):
    found = list((tmp_path / "out").glob("*/state.json"))
    assert found, "workspace not created"
    return found[0].parent


def test_proxylogon_cleanup_restores_oab(exchange):
    url, state, tmp_path = exchange
    runner = CliRunner()
    result = runner.invoke(
        main,
        ["-t", url, "-o", str(tmp_path / "out"), "exploit", "proxylogon", "--email", "alice@corp.local"],
        catch_exceptions=False,
    )
    assert result.exit_code == 0
    workspace = _workspace(tmp_path)
    assert json.loads((workspace / "state.json").read_text())["proxylogon"]["previous_external_url"] == ""

    result = runner.invoke(
        main,
        ["--json", "cleanup", "-w", str(workspace)],
        catch_exceptions=False,
    )
    assert result.exit_code == 0, result.output
    payload = json.loads(result.output)
    assert payload["proxylogon"]["oab_restored"] is True
    assert (workspace / "loot" / "cleanup.json").exists()

    # the last OAB SetObject must carry the restored (empty) ExternalUrl
    set_objects = [
        request for request in state.requests
        if "SetObject" in request["headers"].get("Cookie", "")
        and "OABVirtualDirectory" in request["headers"].get("Cookie", "")
    ]
    assert set_objects
    assert '"ExternalUrl": ""' in set_objects[-1]["body"]


def test_cleanup_dry_run_does_not_touch_target(exchange):
    url, state, tmp_path = exchange
    runner = CliRunner()
    runner.invoke(
        main,
        ["-t", url, "-o", str(tmp_path / "out"), "exploit", "proxylogon", "--email", "alice@corp.local"],
        catch_exceptions=False,
    )
    workspace = _workspace(tmp_path)
    before = len(state.requests)
    result = runner.invoke(
        main,
        ["--json", "cleanup", "-w", str(workspace), "--dry-run"],
        catch_exceptions=False,
    )
    assert result.exit_code == 0
    payload = json.loads(result.output)
    assert payload["dry_run"] is True
    assert any(item["artifact"] == "proxylogon" for item in payload["plan"])
    assert len(state.requests) == before


def _descriptor_with(aces):
    from impacket.ldap import ldaptypes

    sd = ldaptypes.SR_SECURITY_DESCRIPTOR()
    sd["Revision"] = b"\x01"
    sd["Sbz1"] = b"\x00"
    sd["Control"] = 0x8004
    sd["OwnerSid"] = ldaptypes.LDAP_SID()
    sd["OwnerSid"].fromCanonical("S-1-5-32-544")
    sd["GroupSid"] = ldaptypes.LDAP_SID()
    sd["GroupSid"].fromCanonical("S-1-5-32-544")
    sd["Sacl"] = b""
    acl = ldaptypes.ACL()
    acl["AclRevision"] = 2
    acl["Sbz1"] = 0
    acl["Sbz2"] = 0
    acl.aces = list(aces)
    sd["Dacl"] = acl
    return sd


def test_filter_dcsync_aces_removes_only_target_rights():
    from impacket.ldap import ldaptypes

    sid = "S-1-5-21-9-9-9-1105"
    other = "S-1-5-21-9-9-9-2100"
    sd = _descriptor_with(
        [
            _dcsync_ace(DS_REPLICATION_GET_CHANGES, sid),
            _dcsync_ace(DS_REPLICATION_GET_CHANGES_ALL, sid),
            _dcsync_ace(DS_REPLICATION_GET_CHANGES, other),
        ]
    )
    removed = _filter_dcsync_aces(sd, sid)
    assert removed == 2
    remaining = sd["Dacl"].aces
    assert len(remaining) == 1
    assert remaining[0]["Ace"]["Sid"].formatCanonical() == other
    # still serializes after filtering
    assert ldaptypes.SR_SECURITY_DESCRIPTOR(data=sd.getData())["Dacl"].aces
