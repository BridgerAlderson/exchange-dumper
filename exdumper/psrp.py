"""WSMan + PowerShell Remoting Protocol (MS-PSRP) client.

Self-contained implementation of the transport used by Exchange PowerShell
remoting. It powers:

* ``New-MailboxExportRequest`` style cmdlets for post-exploitation;
* the ProxyShell / OWASSRF chains, where requests are tunnelled through the
  Autodiscover SSRF and authenticated with a forged Common Access Token.

The SSRF mode rewrites ``wsa:To`` to ``http://127.0.0.1/PowerShell/`` and the
resource URI to ``.../powershell/Microsoft.Exchange`` exactly like the
Windows WinRM client does when proxied by Exchange.
"""

from __future__ import annotations

import base64
import struct
import time
import uuid
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field
from typing import Any, Callable, Sequence

from .core import UI, ExDumperError, ProtocolError, get_ui
from .http import ExchangeSession, HttpResponse
from .utils import xml_escape

SOAP_NS = "http://www.w3.org/2003/05/soap-envelope"
WSA_NS = "http://schemas.xmlsoap.org/ws/2004/08/addressing"
WSMAN_NS = "http://schemas.dmtf.org/wbem/wsman/1/wsman.xsd"
WSMV_NS = "http://schemas.microsoft.com/wbem/wsman/1/wsman.xsd"
RSP_NS = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell"
X_NS = "http://schemas.xmlsoap.org/ws/2004/09/transfer"
PS_NS = "http://schemas.microsoft.com/powershell"

ACTION_CREATE = "http://schemas.xmlsoap.org/ws/2004/09/transfer/Create"
ACTION_DELETE = "http://schemas.xmlsoap.org/ws/2004/09/transfer/Delete"
ACTION_COMMAND = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/Command"
ACTION_SEND = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/Send"
ACTION_RECEIVE = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/Receive"
ACTION_SIGNAL = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/Signal"

RESOURCE_CMD = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/cmd"
RESOURCE_POWERSHELL = "http://schemas.microsoft.com/powershell/Microsoft.Exchange"

PROTOCOL_VERSION = "2.2"
PS_VERSION = "2.0"
SERIALIZATION_VERSION = "1.1.0.1"

# PSRP message types (MS-PSRP 2.2.1)
MSG_SESSION_CAPABILITY = 0x00010002
MSG_INIT_RUNSPACEPOOL = 0x00010004
RUNSPACEPOOL_STATE = 0x00021005
MSG_CREATE_PIPELINE = 0x00021006
MSG_PIPELINE_INPUT = 0x00041002
MSG_END_OF_PIPELINE_INPUT = 0x00041003
MSG_PIPELINE_OUTPUT = 0x00041004
MSG_ERROR_RECORD = 0x00041005
MSG_PIPELINE_STATE = 0x00041006
MSG_DEBUG_RECORD = 0x00041007
MSG_VERBOSE_RECORD = 0x00041008
MSG_WARNING_RECORD = 0x00041009
MSG_INFORMATION_RECORD = 0x00041011

DESTINATION_SERVER = 2

RUNSPACE_OPENED = 2
PIPELINE_COMPLETED = 4
PIPELINE_FAILED = 5

MAX_FRAGMENT = 150_000
MAX_ENVELOPE = 512_000

NS = {"s": SOAP_NS, "a": WSA_NS, "w": WSMAN_NS, "p": WSMV_NS, "rsp": RSP_NS, "x": X_NS}


class PSRPError(ExDumperError):
    pass


class RawXml(str):
    """A pre-built ClixML value element injected verbatim as a cmdlet argument."""


class WSManFault(PSRPError):
    def __init__(self, code: str, reason: str):
        super().__init__(f"WSMan fault {code}: {reason}" if code else f"WSMan fault: {reason}")
        self.code = code
        self.reason = reason


@dataclass
class PSRPResult:
    output: str = ""
    error: str = ""
    warning: str = ""
    verbose: str = ""
    debug: str = ""
    exit_code: int = 0
    raw_output: list[str] = field(default_factory=list)

    @property
    def ok(self) -> bool:
        return not self.error and self.exit_code == 0


# ---------------------------------------------------------------------------
# ClixML
# ---------------------------------------------------------------------------


def _collect_text(node: ET.Element, out: list[str]) -> None:
    tag = node.tag.rsplit("}", 1)[-1]
    if tag in {"S", "ToString", "I32", "I64", "U32", "U64", "D", "DT", "B", "G", "URI", "Version", "SB"}:
        if node.text:
            out.append(node.text)
            return
    if tag == "Nil":
        out.append("")
        return
    if tag in {"BA", "SS", "Props", "MS", "TN", "TNRef", "LST", "Obj", "DCT", "En"}:
        if tag == "Obj":
            to_string = node.find("{*}ToString")
            if to_string is not None and to_string.text:
                out.append(to_string.text)
                return
        for child in list(node):
            _collect_text(child, out)
        return
    if node.text and node.text.strip():
        out.append(node.text.strip())
    for child in list(node):
        _collect_text(child, out)


def clixml_to_text(xml_text: str) -> str:
    try:
        node = ET.fromstring(xml_text)
    except ET.ParseError:
        return xml_text
    parts: list[str] = []
    _collect_text(node, parts)
    return " ".join(part for part in parts if part is not None).strip()


def error_record_text(xml_text: str) -> str:
    try:
        node = ET.fromstring(xml_text)
    except ET.ParseError:
        return xml_text
    message = node.find(".//{*}S[@N='Message']")
    if message is not None and message.text:
        return message.text
    return clixml_to_text(xml_text)


# ---------------------------------------------------------------------------
# PSRP packing
# ---------------------------------------------------------------------------


def psrp_message(message_type: int, payload: bytes, runspace_id: str, pipeline_id: str | None = None) -> bytes:
    rpid = uuid.UUID(runspace_id).bytes_le
    pid = uuid.UUID(pipeline_id).bytes_le if pipeline_id else b"\x00" * 16
    return struct.pack("<II", DESTINATION_SERVER, message_type) + rpid + pid + payload


def fragment_message(message: bytes, object_id: int, max_size: int = MAX_FRAGMENT) -> list[bytes]:
    fragments = []
    offset = 0
    fragment_id = 0
    total = len(message)
    while offset < total:
        chunk = message[offset : offset + max_size]
        offset += len(chunk)
        start = fragment_id == 0
        end = offset >= total
        flags = (0x1 if start else 0) | (0x2 if end else 0)
        header = struct.pack(">QQBI", object_id, fragment_id, flags, len(chunk))
        fragments.append(header + chunk)
        fragment_id += 1
    if not fragments:
        header = struct.pack(">QQBI", object_id, 0, 0x3, 0)
        fragments.append(header)
    return fragments


def defragment(data: bytes) -> tuple[list[bytes], bytes]:
    """Reassemble PSRP messages; returns ``(messages, unparsed_tail)``."""
    messages: list[bytes] = []
    buffer: dict[int, dict[str, Any]] = {}
    offset = 0
    while offset + 21 <= len(data):
        object_id, fragment_id, flags = struct.unpack(">QQB", data[offset : offset + 17])
        length = struct.unpack(">I", data[offset + 17 : offset + 21])[0]
        if offset + 21 + length > len(data):
            break
        start = bool(flags & 0x1)
        end = bool(flags & 0x2)
        chunk = data[offset + 21 : offset + 21 + length]
        offset += 21 + length
        if start and end:
            messages.append(chunk)
            buffer.pop(object_id, None)
        elif start:
            buffer[object_id] = {"data": chunk, "last": fragment_id}
        elif object_id in buffer:
            buffer[object_id]["data"] += chunk
            buffer[object_id]["last"] = fragment_id
            if end:
                messages.append(buffer[object_id]["data"])
                del buffer[object_id]
    return messages, data[offset:]


# ---------------------------------------------------------------------------
# ClixML templates
# ---------------------------------------------------------------------------

SESSION_CAPABILITY_XML = (
    '<Obj RefId="0"><MS>'
    f'<Version N="protocolversion">{PROTOCOL_VERSION}</Version>'
    f'<Version N="PSVersion">{PS_VERSION}</Version>'
    f'<Version N="SerializationVersion">{SERIALIZATION_VERSION}</Version>'
    "</MS></Obj>"
)

INIT_RUNSPACEPOOL_XML = (
    '<Obj RefId="0"><MS>'
    '<I32 N="MinRunspaces">1</I32>'
    '<I32 N="MaxRunspaces">1</I32>'
    '<Obj N="PSThreadOptions" RefId="1"><TN RefId="0">'
    "<T>System.Management.Automation.Runspaces.PSThreadOptions</T>"
    "<T>System.Enum</T><T>System.ValueType</T><T>System.Object</T></TN>"
    "<ToString>Default</ToString><I32>0</I32></Obj>"
    '<Obj N="ApartmentState" RefId="2"><TN RefId="1">'
    "<T>System.Threading.ApartmentState</T><T>System.Enum</T>"
    "<T>System.ValueType</T><T>System.Object</T></TN>"
    "<ToString>Unknown</ToString><I32>2</I32></Obj>"
    '<Obj N="HostInfo" RefId="3"><MS>'
    '<B N="_isHostNull">true</B><B N="_isHostUINull">true</B>'
    '<B N="_isHostRawUINull">true</B><B N="_useRunspaceHost">true</B>'
    "</MS></Obj>"
    '<Obj N="ApplicationArguments" RefId="4"><TN RefId="2">'
    "<T>System.Collections.Hashtable</T><T>System.Object</T></TN><DCT /></Obj>"
    "</MS></Obj>"
)

_ENUM_BLOCK = (
    '<Obj N="{name}" RefId="{ref}"><TNRef RefId="1" />'
    "<ToString>None</ToString><I32>0</I32></Obj>"
)


def create_pipeline_xml(cmdlet: str, args: Sequence[tuple[str, Any]]) -> str:
    args_xml = []
    for index, (name, value) in enumerate(args):
        ref = 100 + index
        if value is None:
            value_xml = '<Nil N="V" />'
        elif isinstance(value, RawXml):
            value_xml = str(value)
        elif isinstance(value, bool):
            value_xml = f'<B N="V">{str(value).lower()}</B>'
        else:
            value_xml = f'<S N="V">{xml_escape(str(value))}</S>'
        args_xml.append(f'<Obj RefId="{ref}"><MS><S N="N">{xml_escape(name)}</S>{value_xml}</MS></Obj>')

    merge_blocks = "".join(
        _ENUM_BLOCK.format(name=name, ref=ref)
        for name, ref in (
            ("MergeMyResult", 4),
            ("MergeToResult", 5),
            ("MergePreviousResults", 6),
            ("MergeError", 7),
            ("MergeWarning", 8),
            ("MergeVerbose", 9),
            ("MergeDebug", 10),
        )
    )

    return (
        '<Obj RefId="0"><MS>'
        '<Obj N="PowerShell" RefId="1"><MS>'
        '<Obj N="Cmds" RefId="2"><TN RefId="0">'
        "<T>System.Collections.Generic.List`1[[System.Management.Automation.PSObject, "
        "System.Management.Automation, Version=3.0.0.0, Culture=neutral, "
        "PublicKeyToken=31bf3856ad364e35]]</T><T>System.Object</T></TN><LST>"
        '<Obj RefId="3"><MS>'
        f'<S N="Cmd">{xml_escape(cmdlet)}</S>'
        '<B N="IsScript">false</B><Nil N="UseLocalScope" />'
        f"{merge_blocks}"
        '<Obj N="Args" RefId="11"><TNRef RefId="0" /><LST>'
        f"{''.join(args_xml)}"
        "</LST></Obj>"
        "</MS></Obj>"
        "</LST></Obj>"
        '<B N="IsNested">false</B><Nil N="History" />'
        '<B N="RedirectShellErrorOutputPipe">true</B>'
        "</MS></Obj>"
        '<B N="NoInput">true</B>'
        '<Obj N="ApartmentState" RefId="23"><TN RefId="2">'
        "<T>System.Threading.ApartmentState</T><T>System.Enum</T>"
        "<T>System.ValueType</T><T>System.Object</T></TN>"
        "<ToString>Unknown</ToString><I32>2</I32></Obj>"
        '<Obj N="RemoteStreamOptions" RefId="24"><TN RefId="3">'
        "<T>System.Management.Automation.RemoteStreamOptions</T><T>System.Enum</T>"
        "<T>System.ValueType</T><T>System.Object</T></TN>"
        "<ToString>0</ToString><I32>0</I32></Obj>"
        '<B N="AddToHistory">true</B>'
        '<Obj N="HostInfo" RefId="25"><MS>'
        '<B N="_isHostNull">true</B><B N="_isHostUINull">true</B>'
        '<B N="_isHostRawUINull">true</B><B N="_useRunspaceHost">true</B>'
        "</MS></Obj>"
        '<B N="IsNested">false</B>'
        "</MS></Obj>"
    )


# ---------------------------------------------------------------------------
# Client
# ---------------------------------------------------------------------------

TransportHook = Callable[[str, bytes, dict[str, str]], HttpResponse]


class PSRPClient:
    """Minimal PowerShell Remoting client over WSMan."""

    def __init__(
        self,
        session: ExchangeSession,
        endpoint: str,
        *,
        resource_uri: str = RESOURCE_POWERSHELL,
        transport_hook: TransportHook | None = None,
        ui: UI | None = None,
        operation_timeout: int = 120,
        locale: str = "en-US",
    ) -> None:
        self.session = session
        self.endpoint = endpoint
        self.resource_uri = resource_uri
        self.transport_hook = transport_hook
        self.ui = ui or get_ui()
        self.operation_timeout = operation_timeout
        self.locale = locale
        self.runspace_id = str(uuid.uuid4())
        self.shell_id: str | None = None
        self.command_id: str | None = None
        self._message_counter = 1
        self._incoming = b""
        self._cookies: dict[str, str] = {}

    # -- transport -------------------------------------------------------
    def _post(self, body: bytes, action: str) -> ET.Element:
        headers = {"Content-Type": "application/soap+xml;charset=UTF-8", "Accept": "application/soap+xml"}
        if self.transport_hook is not None:
            response = self.transport_hook(self.endpoint, body, headers)
        else:
            response = self.session.post(self.endpoint, data=body, headers=headers)
        if response.status == 401:
            raise PSRPError(
                "PowerShell endpoint rejected authentication (HTTP 401)",
                hint="the account may lack the Exchange management role or the CAT token is invalid",
            )
        try:
            root = ET.fromstring(response.content)
        except ET.ParseError as exc:
            raise ProtocolError(f"invalid WSMan response ({response.status}): {response.text[:200]}") from exc
        fault = root.find(".//s:Fault", NS)
        if fault is not None:
            code = fault.findtext(".//s:Code/s:Subcode/s:Value", "", NS) or fault.findtext(
                ".//s:Code/s:Value", "", NS
            )
            reason = fault.findtext(".//s:Reason/s:Text", "", NS)
            detail = fault.findtext(".//{*}WSManFault/{*}Message", "", NS)
            raise WSManFault(code or "", (detail or reason or "").strip())
        body_node = root.find("s:Body", NS)
        if body_node is None:
            raise ProtocolError("WSMan response has no SOAP body")
        return body_node

    def _header(self, action: str, extra: str = "") -> str:
        return (
            f'<s:Header>'
            f'<a:Action s:mustUnderstand="true">{action}</a:Action>'
            f'<p:DataLocale s:mustUnderstand="false" xml:lang="{self.locale}"/>'
            f'<w:Locale s:mustUnderstand="false" xml:lang="{self.locale}"/>'
            f'<w:MaxEnvelopeSize s:mustUnderstand="true">{MAX_ENVELOPE}</w:MaxEnvelopeSize>'
            f'<a:MessageID>uuid:{uuid.uuid4().upper()}</a:MessageID>'
            f"<w:OperationTimeout>PT{self.operation_timeout}S</w:OperationTimeout>"
            f'<a:ReplyTo><a:Address s:mustUnderstand="true">'
            f"http://schemas.xmlsoap.org/ws/2004/08/addressing/role/anonymous</a:Address></a:ReplyTo>"
            f'<w:ResourceURI s:mustUnderstand="true">{xml_escape(self.resource_uri)}</w:ResourceURI>'
            f'<p:SessionId s:mustUnderstand="false">uuid:{uuid.uuid4().upper()}</p:SessionId>'
            f"<a:To>{xml_escape(self.endpoint)}</a:To>"
            f"{extra}"
            f"</s:Header>"
        )

    def _envelope(self, action: str, body: str, extra_header: str = "") -> bytes:
        return (
            '<?xml version="1.0" encoding="utf-8"?>'
            f'<s:Envelope xmlns:s="{SOAP_NS}" xmlns:a="{WSA_NS}" xmlns:w="{WSMAN_NS}" '
            f'xmlns:p="{WSMV_NS}" xmlns:rsp="{RSP_NS}" xmlns:x="{X_NS}">'
            f"{self._header(action, extra_header)}"
            f"<s:Body>{body}</s:Body>"
            "</s:Envelope>"
        ).encode("utf-8")

    def _selector(self, command_id: str | None = None) -> str:
        selectors = ""
        if self.shell_id:
            selectors += f'<w:Selector Name="ShellId">{self.shell_id}</w:Selector>'
        return f"<w:SelectorSet>{selectors}</w:SelectorSet>" if selectors else ""

    # -- shell lifecycle -------------------------------------------------
    def open(self) -> None:
        if self.shell_id:
            return
        capability = psrp_message(
            MSG_SESSION_CAPABILITY, SESSION_CAPABILITY_XML.encode("utf-8"), self.runspace_id
        )
        fragments = fragment_message(capability, self._next_object_id())
        creation = base64.b64encode(fragments[0]).decode()
        body = (
            "<rsp:Shell>"
            "<rsp:InputStreams>stdin</rsp:InputStreams>"
            "<rsp:OutputStreams>stdout stderr</rsp:OutputStreams>"
            "<rsp:IdleTimeOut>PT180S</rsp:IdleTimeOut>"
            f'<creationXml xmlns="{PS_NS}">{creation}</creationXml>'
            "</rsp:Shell>"
        )
        options = (
            "<w:OptionSet>"
            f'<w:Option Name="protocolversion" MustComply="true">{PROTOCOL_VERSION}</w:Option>'
            '<w:Option Name="WINRS_NOPROFILE">TRUE</w:Option>'
            '<w:Option Name="WINRS_CODEPAGE">65001</w:Option>'
            "</w:OptionSet>"
        )
        body_node = self._post(self._envelope(ACTION_CREATE, body, options), ACTION_CREATE)
        shell = body_node.find("rsp:Shell", NS)
        if shell is None:
            raise PSRPError("WSMan Create returned no shell")
        shell_id = shell.findtext("rsp:ShellId", "", NS) or shell.get("ShellId", "")
        if not shell_id:
            raise PSRPError("WSMan Create returned no ShellId")
        self.shell_id = shell_id

        # Send the remaining SessionCapability fragments plus INIT_RUNSPACEPOOL.
        for fragment in fragments[1:]:
            self.send(fragment)
        init = psrp_message(MSG_INIT_RUNSPACEPOOL, INIT_RUNSPACEPOOL_XML.encode("utf-8"), self.runspace_id)
        for fragment in fragment_message(init, self._next_object_id()):
            self.send(fragment)

        deadline = time.time() + self.operation_timeout
        while time.time() < deadline:
            for message_type, payload in self._receive_messages(timeout=10):
                if message_type == RUNSPACEPOOL_STATE:
                    state = _first_int(payload)
                    if state == RUNSPACE_OPENED:
                        self.ui.debug("PSRP runspace pool opened")
                        return
                    if state in (3, 5, 6):
                        raise PSRPError(f"runspace pool failed to open (state={state}): {clixml_to_text(payload)}")
        raise PSRPError("timed out waiting for the PowerShell runspace pool")

    def close(self) -> None:
        if not self.shell_id:
            return
        try:
            body = ""  # Delete uses the selector set only
            self._post(self._envelope(ACTION_DELETE, body, self._selector()), ACTION_DELETE)
        except ExDumperError:
            pass
        self.shell_id = None
        self.command_id = None

    # -- WSMan verbs -----------------------------------------------------
    def send(self, fragment: bytes, command_id: str | None = None) -> None:
        payload = base64.b64encode(fragment).decode()
        attrs = 'Name="stdin"'
        if command_id:
            attrs += f' CommandId="{command_id}"'
        body = f"<rsp:Send><rsp:Stream {attrs}>{payload}</rsp:Stream></rsp:Send>"
        self._post(self._envelope(ACTION_SEND, body, self._selector()), ACTION_SEND)

    def receive(self, command_id: str | None = None, timeout: int | None = None) -> tuple[str, int | None, dict[str, bytes]]:
        desired = '<rsp:DesiredStream'
        if command_id:
            desired += f' CommandId="{command_id}"'
        desired += ">stdout stderr</rsp:DesiredStream>"
        body = f"<rsp:Receive>{desired}</rsp:Receive>"
        options = (
            "<w:OptionSet>"
            '<w:Option Name="WSMAN_CMDSHELL_OPTION_KEEPALIVE">TRUE</w:Option>'
            "</w:OptionSet>"
        )
        body_node = self._post(self._envelope(ACTION_RECEIVE, body, options + self._selector()), ACTION_RECEIVE)
        state = "http://schemas.microsoft.com/wbem/wsman/1/windows/shell/CommandState/Pending"
        exit_code: int | None = None
        streams: dict[str, bytes] = {}
        command_state = body_node.find("rsp:ReceiveResponse/rsp:CommandState", NS)
        if command_state is not None:
            state = command_state.get("State", state)
            code = command_state.findtext("rsp:ExitCode", "", NS)
            if code:
                try:
                    exit_code = int(code)
                except ValueError:
                    exit_code = None
        for stream in body_node.findall("rsp:ReceiveResponse/rsp:Stream", NS):
            name = stream.get("Name", "stdout")
            if stream.text:
                streams[name] = streams.get(name, b"") + base64.b64decode(stream.text)
        return state, exit_code, streams

    def command(self, first_fragment: bytes) -> str:
        payload = base64.b64encode(first_fragment).decode()
        body = (
            "<rsp:CommandLine>"
            "<rsp:Command></rsp:Command>"
            f"<rsp:Arguments>{payload}</rsp:Arguments>"
            "</rsp:CommandLine>"
        )
        options = (
            "<w:OptionSet>"
            '<w:Option Name="WINRS_SKIP_CMD_SHELL">FALSE</w:Option>'
            "</w:OptionSet>"
        )
        body_node = self._post(self._envelope(ACTION_COMMAND, body, options + self._selector()), ACTION_COMMAND)
        returned = body_node.findtext("rsp:CommandResponse/rsp:CommandId", "", NS)
        if not returned:
            raise PSRPError("WSMan Command returned no CommandId")
        return returned

    # -- PSRP plumbing ---------------------------------------------------
    def _next_object_id(self) -> int:
        value = self._message_counter
        self._message_counter += 1
        return value

    def _receive_messages(self, timeout: int = 10) -> list[tuple[int, str]]:
        state, exit_code, streams = self.receive(self.command_id, timeout=timeout)
        self._incoming += streams.get("stdout", b"")
        parsed, self._incoming = defragment(self._incoming)
        messages: list[tuple[int, str]] = []
        for message in parsed:
            if len(message) < 40:
                continue
            message_type = struct.unpack("<I", message[4:8])[0]
            payload = message[40:].decode("utf-8", errors="replace")
            if payload.startswith("\ufeff"):
                payload = payload[1:]
            messages.append((message_type, payload))
        return messages

    def execute(self, cmdlet: str, args: Sequence[tuple[str, Any]] = (), *, timeout: int | None = None) -> PSRPResult:
        self.open()
        pipeline_id = str(uuid.uuid4())
        xml = create_pipeline_xml(cmdlet, args)
        message = psrp_message(MSG_CREATE_PIPELINE, xml.encode("utf-8"), self.runspace_id, pipeline_id)
        fragments = fragment_message(message, self._next_object_id())
        self.command_id = self.command(fragments[0])
        for fragment in fragments[1:]:
            self.send(fragment, command_id=self.command_id)

        result = PSRPResult()
        deadline = time.time() + (timeout or self.operation_timeout)
        finished = False
        while time.time() < deadline and not finished:
            messages = self._receive_messages()
            if not messages:
                time.sleep(0.2)
                continue
            for message_type, payload in messages:
                if message_type == MSG_PIPELINE_OUTPUT:
                    text = clixml_to_text(payload)
                    if text:
                        result.raw_output.append(text)
                elif message_type == MSG_ERROR_RECORD:
                    result.error += error_record_text(payload) + "\n"
                elif message_type == MSG_WARNING_RECORD:
                    result.warning += clixml_to_text(payload) + "\n"
                elif message_type == MSG_VERBOSE_RECORD:
                    result.verbose += clixml_to_text(payload) + "\n"
                elif message_type == MSG_DEBUG_RECORD:
                    result.debug += clixml_to_text(payload) + "\n"
                elif message_type == MSG_PIPELINE_STATE:
                    state = _first_int(payload)
                    finished = state in (PIPELINE_COMPLETED, PIPELINE_FAILED)
                    if state == PIPELINE_FAILED and not result.error:
                        result.error = clixml_to_text(payload) or "pipeline failed"
        result.output = "\n".join(result.raw_output)
        result.error = result.error.strip()
        return result

    def run_script(self, script: str, *, timeout: int | None = None) -> PSRPResult:
        """Execute an arbitrary script block (used for chained cmdlets)."""
        return self.execute("powershell", [("-NoProfile", None), ("-Command", script)], timeout=timeout)


def _first_int(xml_text: str) -> int:
    try:
        node = ET.fromstring(xml_text)
    except ET.ParseError:
        return -1
    for tag in ("I32", "I64"):
        value = node.find(f".//{{*}}{tag}")
        if value is not None and value.text:
            try:
                return int(value.text)
            except ValueError:
                return -1
    return -1
