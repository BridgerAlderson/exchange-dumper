"""Unit tests for protocol primitives and payload generation."""

from __future__ import annotations

import struct

import pytest

from exdumper import dotnet, ntlm, pst
from exdumper.autodiscover import parse_autodiscover
from exdumper.core import Credential, Target
from exdumper.ews import EWSClient, EWSResponse
from exdumper.http import HttpResponse
from exdumper.psrp import defragment, fragment_message, psrp_message
from exdumper.utils import normalize_url, parse_duration, safe_filename

# ---------------------------------------------------------------------------
# NTLM (MS-NLMP 4.2.4 test vectors)
# ---------------------------------------------------------------------------


def test_ntowfv1_vector():
    assert ntlm.ntowfv1("Password").hex() == "a4f49c406510bdcab6824ee7c30fd852"


def test_ntowfv2_vector():
    assert ntlm.ntowfv2("Password", "User", "Domain").hex() == "0c868a403bfd7a93a3001ef22ef02e3f"


def test_ntlmv2_response_vector():
    target_info = bytes.fromhex(
        "02000c0044006f006d00610069006e0001000c0053006500720076006500720000000000"
    )
    challenge = (
        b"NTLMSSP\x00"
        + struct.pack("<I", 2)
        + struct.pack("<HHI", 0, 0, 0)
        + struct.pack("<I", ntlm.NEGOTIATE_UNICODE | ntlm.NEGOTIATE_NTLM | ntlm.NEGOTIATE_TARGET_INFO | ntlm.NEGOTIATE_VERSION)
        + bytes.fromhex("0123456789abcdef")
        + b"\x00" * 8
        + struct.pack("<HHI", len(target_info), len(target_info), 56)
        + ntlm.DEFAULT_VERSION
        + target_info
    )
    type2 = ntlm.Type2Message.parse(challenge)
    message = ntlm.Type3Message(
        user="User",
        domain="Domain",
        password="Password",
        timestamp=0,
        client_challenge=bytes.fromhex("aaaaaaaaaaaaaaaa"),
    ).build(type2)
    length, _max, offset = struct.unpack_from("<HHI", message, 20)
    response = message[offset : offset + length]
    assert response[:16].hex() == "68cd0ab851e51c96aabc927bebef6a1c"
    assert response[16:] == (
        bytes.fromhex("0101000000000000" "0000000000000000" "aaaaaaaaaaaaaaaa" "00000000")
        + target_info
        + b"\x00" * 4
    )


def test_pass_the_hash_equivalence():
    target_info = ntlm.build_target_info("Domain", "Server")
    challenge = ntlm.build_type2(b"\x01" * 8, target_name="Domain", target_info=target_info)
    params = dict(timestamp=123456789, client_challenge=b"12345678")
    password_message = ntlm.build_type3(challenge, "User", "Domain", password="Password", **params)
    hash_message = ntlm.build_type3(
        challenge, "User", "Domain", nt_hash=ntlm.ntowfv1("Password"), **params
    )
    assert password_message == hash_message


def test_type2_roundtrip():
    challenge = ntlm.build_type2(b"\x11" * 8, target_name="CORP")
    parsed = ntlm.Type2Message.parse(challenge)
    assert parsed.server_challenge == b"\x11" * 8
    assert parsed.av(ntlm.AV_NB_DOMAIN_NAME) == "CORP".encode("utf-16-le")


def test_parse_type3_fields():
    challenge = ntlm.build_type2(b"\x22" * 8, target_name="CORP")
    message = ntlm.build_type3(challenge, "alice", "CORP", password="Secret123!")
    parsed = ntlm.parse_type3(message)
    assert parsed.get("user", "") in ("alice", "")  # offsets can be zeroed when empty
    assert parsed["user"] == "alice"
    assert parsed["domain"] == "CORP"
    assert len(parsed["nt_proof"]) == 16


# ---------------------------------------------------------------------------
# .NET / ViewState
# ---------------------------------------------------------------------------


def test_los_formatter_header_and_length():
    stream = dotnet.text_formatting_run_properties("whoami")
    payload = dotnet.los_formatter(stream)
    assert payload[:3] == b"\xff\x01\x32"
    # 7-bit encoded length follows the header
    value = 0
    shift = 0
    index = 3
    while True:
        byte = payload[index]
        value |= (byte & 0x7F) << shift
        index += 1
        if not byte & 0x80:
            break
        shift += 7
    assert value == len(stream)
    assert payload[index:] == stream


def test_viewstate_signature_is_deterministic():
    payload = dotnet.viewstate_payload("whoami")
    signature = dotnet.compute_viewstate_signature(
        dotnet.DEFAULT_VALIDATION_KEY, "B97B4E27", "SESSION123", payload
    )
    assert len(signature) == 20
    assert signature == dotnet.compute_viewstate_signature(
        dotnet.DEFAULT_VALIDATION_KEY, "B97B4E27", "SESSION123", payload
    )


def test_viewstate_payload_contains_command():
    payload = dotnet.viewstate_payload("cmd /c whoami")
    assert b"whoami" in payload
    assert b"ObjectDataProvider" in payload
    assert b"TextFormattingRunProperties" in payload


def test_unity_serialization_holder_structure():
    stream = dotnet.unity_serialization_holder_type("System.Windows.Markup.XamlReader", "PresentationFramework")
    assert stream[0] == 0x00
    assert b"System.UnitySerializationHolder" in stream
    assert b"System.Windows.Markup.XamlReader" in stream
    assert stream[-1] == 0x0B


# ---------------------------------------------------------------------------
# PST encoding
# ---------------------------------------------------------------------------


def test_pst_table_is_permutation():
    assert len(pst.ENCODE_TABLE) == 256
    assert sorted(pst.ENCODE_TABLE) == list(range(256))


def test_pst_roundtrip():
    data = b"<script language=\"JScript\" runat=\"server\">function Page_Load(){}</script>"
    assert pst.decode(pst.encode(data)) == data
    assert pst.encode(data) != data


# ---------------------------------------------------------------------------
# Core helpers
# ---------------------------------------------------------------------------


def test_target_and_credential_parsing():
    target = Target("mail.corp.local")
    assert target.scheme == "https"
    assert target.host == "mail.corp.local"
    assert target.ews_url == "https://mail.corp.local/ews/exchange.asmx"

    credential = Credential(username="CORP\\alice", password="x")
    assert credential.domain == "CORP"
    assert credential.username == "alice"
    assert credential.account == "CORP\\alice"

    upn = Credential(username="alice@corp.local", password="x")
    assert upn.domain == "corp.local"
    assert upn.upn == "alice@corp.local"

    with pytest.raises(Exception):
        Credential(username="", password="x")


def test_utils():
    assert parse_duration("250ms") == 0.25
    assert parse_duration("2m") == 120
    assert safe_filename('a/b\\c:d.txt') == "c_d.txt"
    assert normalize_url("host:8080") == "https://host:8080"


def test_autodiscover_parser():
    xml = (
        '<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a">'
        "<Response><User><LegacyDN>/o=CORP/cn=alice</LegacyDN></User>"
        "<Account><Protocol><Type>EXCH</Type><Server>EXCH01</Server>"
        "<EwsUrl>https://exch01/EWS/Exchange.asmx</EwsUrl></Protocol></Account>"
        "</Response></Autodiscover>"
    ).encode()
    result = parse_autodiscover(xml)
    assert result is not None
    assert result.legacy_dn == "/o=CORP/cn=alice"
    assert result.server == "EXCH01"
    assert result.ews_url.endswith("Exchange.asmx")


# ---------------------------------------------------------------------------
# EWS response handling
# ---------------------------------------------------------------------------


def test_ews_error_detection():
    response = HttpResponse(
        status=200,
        headers={},
        content=(
            '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" '
            'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">'
            "<s:Body><m:GetFolderResponse><m:ResponseMessages>"
            '<m:GetFolderResponseMessage ResponseClass="Error">'
            "<m:ResponseCode>ErrorAccessDenied</m:ResponseCode><m:MessageText>denied</m:MessageText>"
            "</m:GetFolderResponseMessage></m:ResponseMessages></m:GetFolderResponse></s:Body></s:Envelope>"
        ).encode(),
        url="https://x/ews",
    )
    parsed = EWSResponse(response)
    assert not parsed.ok
    assert parsed.code == "ErrorAccessDenied"
    assert parsed.message == "denied"


def test_ews_envelope_includes_impersonation():
    target = Target("https://mail.corp.local")
    from exdumper.http import ExchangeSession

    client = EWSClient(ExchangeSession(target, None), target, impersonate="victim@corp.local")
    envelope = client.envelope("<m:GetFolder/>")
    assert "ExchangeImpersonation" in envelope
    assert "victim@corp.local" in envelope
    assert 'Version="Exchange2016"' in envelope


# ---------------------------------------------------------------------------
# PSRP framing
# ---------------------------------------------------------------------------


def test_psrp_fragment_roundtrip():
    payload = b"hello world" * 1000
    message = psrp_message(0x00021006, payload, "11111111-1111-1111-1111-111111111111")
    fragments = fragment_message(message, 5, max_size=1000)
    assert len(fragments) > 1
    joined = b"".join(fragments)
    messages, remaining = defragment(joined)
    assert remaining == b""
    assert messages == [message]


def test_psrp_partial_fragment_tail_is_preserved():
    message = psrp_message(0x00021006, b"x" * 500, "11111111-1111-1111-1111-111111111111")
    fragments = fragment_message(message, 1, max_size=200)
    messages, remaining = defragment(b"".join(fragments) + b"\x00\x01")
    assert messages == [message]
    assert remaining.startswith(b"\x00\x01")


# ---------------------------------------------------------------------------
# Spray safety
# ---------------------------------------------------------------------------


def test_lockout_detection():
    from exdumper.spray import _looks_like_lockout

    assert _looks_like_lockout("account is locked out")
    assert _looks_like_lockout("HTTP 775")
    assert not _looks_like_lockout("invalid credentials")


# ---------------------------------------------------------------------------
# PSRP ClixML parsing
# ---------------------------------------------------------------------------


def test_clixml_text_extraction():
    from exdumper.psrp import clixml_to_text

    xml = (
        '<Obj RefId="0"><MS><S N="Name">alice</S><I32 N="Count">3</I32>'
        "<B N=\"Flag\">true</B></MS></Obj>"
    )
    text = clixml_to_text(xml)
    assert "alice" in text and "3" in text and "true" in text


def test_error_record_message_extraction():
    from exdumper.psrp import error_record_text

    xml = (
        '<Obj RefId="0"><MS><S N="Message">The operation could not be performed.</S>'
        '<S N="FullyQualifiedErrorId">CmdletFailed</S></MS></Obj>'
    )
    assert error_record_text(xml) == "The operation could not be performed."


def test_psrp_message_header_layout():
    import uuid as _uuid

    runspace = "11111111-1111-1111-1111-111111111111"
    message = psrp_message(0x00021006, b"payload", runspace)
    assert message[:4] == (2).to_bytes(4, "little")  # destination = server
    assert message[4:8] == (0x00021006).to_bytes(4, "little")
    assert message[8:24] == _uuid.UUID(runspace).bytes_le
    assert message[24:40] == b"\x00" * 16
    assert message[40:] == b"payload"


def test_psrp_result_ok_semantics():
    from exdumper.psrp import PSRPResult

    assert PSRPResult(output="x").ok
    assert not PSRPResult(error="boom").ok
    assert not PSRPResult(exit_code=1).ok


# ---------------------------------------------------------------------------
# Sprayer safety and CLI argument handling
# ---------------------------------------------------------------------------


def test_spray_enforces_per_account_attempt_cap(monkeypatch):
    from exdumper import spray
    from exdumper.core import UI as _UI
    from exdumper.core import Target as _Target

    calls: list[str] = []

    def fake_validator(target, credential, ui=None):
        calls.append(credential.username)
        return spray.ValidationResult(False, "owa", credential.account, "invalid")

    monkeypatch.setitem(spray.VALIDATORS, "owa", fake_validator)
    sprayer = spray.Sprayer(
        _Target("https://mail.example.invalid"),
        ["alice"],
        ["Spring2026!", "Summer2026!", "Autumn2026!"],
        protocol="owa",
        delay=0.0,
        attempts_per_user=2,
        ui=_UI(quiet=True),
    )
    stats = sprayer.run()
    assert len(calls) == 2
    assert stats.attempts == 2


def test_ps_argument_parser():
    from exdumper.cli import _parse_ps_args

    parsed = _parse_ps_args(["-ResultSize", "10", "-Confirm:$false", "-Identity", "alice@corp.local"])
    assert parsed == [
        ("-ResultSize", "10"),
        ("-Confirm", False),
        ("-Identity", "alice@corp.local"),
    ]
    assert _parse_ps_args(["-ExcludeDumpster"]) == [("-ExcludeDumpster", None)]
    assert _parse_ps_args(["positional"]) == [("", "positional")]


def test_ews_batch_error_precedence():
    from exdumper.ews import EWSResponse as _EWSResponse
    from exdumper.http import HttpResponse as _HttpResponse

    body = (
        '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/" '
        'xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">'
        "<s:Body><m:GetItemResponse><m:ResponseMessages>"
        '<m:GetItemResponseMessage ResponseClass="Success">'
        "<m:ResponseCode>NoError</m:ResponseCode>"
        "</m:GetItemResponseMessage>"
        '<m:GetItemResponseMessage ResponseClass="Error">'
        "<m:ResponseCode>ErrorAccessDenied</m:ResponseCode>"
        "<m:MessageText>Access is denied.</m:MessageText>"
        "</m:GetItemResponseMessage>"
        "</m:ResponseMessages></m:GetItemResponse></s:Body></s:Envelope>"
    ).encode()
    parsed = _EWSResponse(_HttpResponse(200, {}, body, "https://x/ews"))
    assert not parsed.ok
    assert parsed.code == "ErrorAccessDenied"
    assert parsed.message == "Access is denied."


def test_search_mailbox_folds_terms_into_aqs(monkeypatch):
    from exdumper.post import search_mailbox

    captured: dict = {}

    class StubEWS:
        def find_items(self, folder, **kwargs):
            captured.update(kwargs)
            captured["folder"] = folder
            return [], 0

    search_mailbox(StubEWS(), sender="bob@corp.local", subject="invoice")
    assert captured["query"] == 'from:"bob@corp.local" AND subject:"invoice"'
    assert captured["folder"] == "inbox"


def test_folder_dir_preserves_hierarchy(tmp_path):
    from exdumper.ews import Folder
    from exdumper.post import _folder_dir

    folder = Folder(id="f1", name="Sub", path="Inbox/Sub")
    assert _folder_dir(tmp_path, folder) == tmp_path / "Inbox" / "Sub"
    assert _folder_dir(tmp_path, Folder(id="f2", name="Inbox", path="Inbox")) == tmp_path / "Inbox"
