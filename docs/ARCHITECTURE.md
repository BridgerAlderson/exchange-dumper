# Architecture

ExDumper is a protocol-level framework: every feature is expressed as real
Exchange/AD protocol traffic (EWS SOAP, ECP DDI, MAPI/HTTP, WSMan/PSRP,
MS-NLMP, SMTP, LDAP), not as a wrapper around other offensive tools.

## Layers

```
┌──────────────────────────────────────────────────────────────────────┐
│ cli.py            click command tree, AppContext, workspace wiring  │
├──────────────────────────────────────────────────────────────────────┤
│ exploits/         proxylogon, proxyshell, viewstate, proxyoracle,    │
│                   proxynotshell/owassrf, coerce (23397/PrivExchange)  │
│ relay.py          NTLM relay listener -> LDAP / Exchange HTTP        │
│ post.py           mailbox dump/search/GAL/rules/delegates/PS actions │
│ spray.py          credential validation + lockout-safe spraying      │
│ recon.py          build fingerprint, vdirs, TLS, CVE hints           │
├──────────────────────────────────────────────────────────────────────┤
│ ews.py  ecp.py  owa.py  autodiscover.py  mapi.py  activesync.py      │
│ smtp.py  psrp.py  shell.py                                           │
├──────────────────────────────────────────────────────────────────────┤
│ http.py           sessions, NTLM/Kerberos/Basic/OAuth, retries        │
│ ntlm.py           MS-NLMP: NTLMv2, pass-the-hash, capture helpers     │
│ dotnet.py         MS-NRBF BinaryFormatter + LosFormatter gadgets      │
│ pst.py            MRS text encoding                                   │
│ core.py           Target, Credential, Workspace, UI, error hierarchy  │
└──────────────────────────────────────────────────────────────────────┘
```

## Request pipeline

1. `cli.py` builds an `AppContext` (target, credential, workspace, options)
   and a `Target`/`Credential` pair.
2. A command creates an `ExchangeSession` (requests session + authentication
   handler + retry/delay policy).
3. The protocol client (`EWSClient`, `ECPClient`, `PSRPClient`, ...) builds
   the wire payload, sends it through the session and parses the response into
   typed objects or an exception.
4. Evidence and artifacts go to the `Workspace` (`state.json`,
   `evidence/events.jsonl`, `loot/`).

`ExchangeSession` owns transport concerns only: TLS verification, proxies,
timeouts, retries, auth and request logging. Protocol modules never touch
sockets directly except `relay.py` (listener) and `smtp.py` (SMTP socket).

## Authentication model

| Mode | Implementation | Notes |
| --- | --- | --- |
| NTLM | `ntlm.HttpNtlmAuth` | NTLMv2, pass-the-hash (`-H`), responses validated against MS-NLMP vectors |
| Kerberos | `ntlm.HttpNegotiateAuth` | SPNEGO via pyspnego, uses the ambient credential cache |
| Basic | `requests.auth.HTTPBasicAuth` | for endpoints that allow it |
| OAuth | bearer token | Exchange Online only |

Mailbox access uses two distinct mechanisms:

* **Impersonation** — the `ExchangeImpersonation` SOAP header
  (`ApplicationImpersonation` role).
* **Delegation** — the `Mailbox` element on folder/item IDs (`FullAccess`
  mailbox permission, no RBAC change).

`EWSClient.probe_access` tries impersonation first, then delegation, and
reports which is available.

## Exploit lifecycle

```
ExploitContext(target, session, ui, workspace, email, options)
        │
        ├── check()  ── non-destructive probe
        └── run()    ── chain steps, each recorded in ExploitResult.steps
                        │
                        ├── workspace.state_set("<exploit>", artifacts)
                        └── cleanup()  ← reverses the artifacts
```

Artifacts are deliberately stored in workspace state so `exdumper cleanup`
can run later, even in a new process:

* ProxyLogon — backend, SID, OAB identity, previous `ExternalUrl`, shell URL.
* ProxyShell — CAT, mailbox, export name, role, draft subject, shell URL.
* ViewState — marker file name.

`cleanup` restores the OAB URL, removes export requests, role assignments,
staged drafts, shells, ViewState markers and (via `relay --action
revoke-dcsync`) DCSync ACEs.

## Workspace layout

```
results/<target>_<timestamp>/
├── state.json              # parsed artifacts + target URL
├── evidence/events.jsonl   # append-only action log
├── loot/                   # credentials, GAL, shell payloads, cleanup.json
├── mailbox/                # EML files, attachments, index.json
├── logs/                   # reserved for operator output
└── report.html / report.json
```

Credentials are only written to `loot/` when an exploit/action explicitly
succeeds (e.g. ProxyOracle plaintext). `state.json` may contain recovered
secrets; treat the workspace as sensitive.

## Error model

`ExDumperError` subclasses:

* `ConfigurationError` — bad input/option combination.
* `TransportError` — DNS/TCP/TLS/timeout/proxy failure.
* `AuthenticationError` / `AccessDenied` — rejected credentials or missing role.
* `ProtocolError` — unparsable or unexpected response.
* `NotVulnerable` / `ExploitFailed` — chain step did not produce the primitive.

Protocol clients translate HTTP/SOAP/LDAP/WSMan failures into these types;
`cli.py` renders them with an optional hint and emits JSON in `--json` mode.

## Extension points

**New EWS operation** — add a method to `EWSClient` that calls `self.call()`
with the SOAP body; keep response parsing in `EWSResponse` helpers.

**New exploit** — subclass nothing: implement `run() -> ExploitResult` and
`cleanup()`, register the class in `exploits/__init__.py` and add a CLI
command. Use `ExploitContext` for target/session/workspace and store
artifacts with `workspace.state_set`.

**New protocol** — add a module that accepts an `ExchangeSession`, returns
typed results and raises the core error types. Keep wire-level parsing free
of CLI/workspace coupling.

**New cleanup artifact** — extend the `cleanup` command's plan and results,
and write the state key in the exploit's `run()`.

## Design decisions

* **No `exchangelib`** — the framework needs SOAP-level control
  (impersonation, delegate mailbox IDs, MIME export, rules, delegates,
  serialized security context), and a pure implementation keeps the
  dependency surface small.
* **Own NTLM** — pass-the-hash and raw token relay require access to the
  Type 1/2/3 messages, which high-level libraries do not expose.
* **Own PSRP** — Exchange PowerShell remoting is required both for
  post-exploitation and for ProxyShell's `X-Rps-CAT` tunnel; a minimal client
  keeps the SSRF transport hook possible.
* **Own .NET serializer** — the ViewState and XAML-loader gadgets must be
  built without Windows/ysoserial.net; the MS-NRBF record layout is small
  enough to implement directly.
* **Explicit artifacts** — every state-changing exploit records what it
  changed so cleanup is possible; nothing relies on process memory.

## Testing strategy

* `tests/test_units.py` — MS-NLMP vectors, .NET serialization layout, PST
  encoding, EWS parsing, PSRP framing, spray safety, CLI argument parsing.
* `tests/test_integration.py` — mock Exchange server with a real NTLM
  handshake: scan, validate, autodiscover, GAL, dump, rules, ProxyLogon
  end-to-end, ViewState delivery.
* `tests/test_relay.py` — HTTP relay handshake (success and failure), DCSync
  ACE construction, XAML gadget structure.
* `tests/test_smtp.py` — threaded SMTP server: EHLO, AUTH NTLM (HMAC-verified),
  LOGIN, RCPT enumeration, DATA.
* `tests/test_ecp.py`, `tests/test_cleanup.py`, `tests/test_report.py` —
  ECP DDI, cleanup (OAB restore, dry-run), report rendering.

Live validation against a real Exchange deployment is tracked in
[`LAB-VALIDATION.md`](LAB-VALIDATION.md) and is performed during engagements.
