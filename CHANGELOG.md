# Changelog

## 2.0.0 — 2027-01-01

Complete rewrite of the 2021 `ExDumper.py` mailbox dumper into an
Exchange attack-surface framework. Protocol work is covered by unit and mock
integration tests. Live validation of the exploitation chains is performed
per engagement with the checklist in `docs/LAB-VALIDATION.md`.

### Added

- Core: target/credential model, workspace with JSONL evidence, rich CLI,
  HTTP sessions with NTLM / pass-the-hash / Kerberos / OAuth, raw HTTP client.
- Protocols: full EWS SOAP client, ECP DDI, OWA FBA, Autodiscover (POX/JSON/
  SRV), MAPI/HTTP Connect, ActiveSync probing, SMTP (AUTH NTLM), WSMan + PSRP.
- Recon: build fingerprint, virtual-directory enumeration, TLS, build-based
  CVE hints.
- Credentials: protocol-aware validation and lockout-safe spraying.
- Exploits: ProxyLogon, ProxyShell, ViewState (CVE-2020-0688) with a
  pure-Python `TextFormattingRunProperties` gadget, ProxyOracle padding
  oracle, PrivExchange coercion, CVE-2023-23397, ProxyNotShell and OWASSRF
  (pure-Python `XamlReader` gadget).
- Relay: HTTP listener relaying to LDAP (SASL bind, `whoami`, `grant-dcsync`,
  `revoke-dcsync`, `add-computer`) and to Exchange EWS.
- Post-exploitation: MIME-faithful mailbox dump with attachment extraction,
  AQS/structured search, GAL harvest, inbox-rule persistence, delegates, OOF,
  mail sending, PST export, mobile-device management, arbitrary cmdlets.
- Cleanup: restores the OAB URL, removes export requests, role assignments,
  staged drafts, shells and ViewState markers (`cleanup --dry-run` supported).
- Reporting: HTML + JSON engagement report.
- Tooling: 67 tests (58% statement coverage) incl. a mock Exchange server with a
  real NTLM handshake, a fake SMTP server, MS-NLMP test vectors, PSRP framing,
  ECP DDI, relay handshake and report rendering; ruff lint and a 55% coverage
  gate in CI.
- Docs: protocol reference, vulnerability dossier (2020-2026), post-ex matrix,
  architecture, validation status, lab validation plan.

### Changed

- `ExDumper.py` kept as a compatibility entry point; it now produces EML +
  attachments + a JSON index instead of flat text dumps.

### Fixed

- `ews.py` used a Python 3.12-only nested f-string, which made the module
  unimportable on the advertised Python 3.10/3.11 floor. Caught by ruff with
  `target-version = "py310"`; CI now runs 3.10-3.13.
- `spray` did not enforce its per-account attempt cap when multiple passwords
  were supplied; the cap is now tracked per user.
- `ps` now accepts `-Name:Value` arguments (including `-Confirm:$false`).
- ProxyShell retries transient 500s from the PowerShell proxy.
- The SMTP test fixture used `_handle`/`_stop`, which collide with
  `threading.Thread` internals in Python 3.13; only that matrix leg failed.
  Renamed to `_serve_connection`/`_closing`.
- The README/CLI ASCII banner was malformed; replaced with a proper
  slant-figlet rendering.
- POST requests are no longer replayed on HTTP 5xx (GET/HEAD/OPTIONS still
  retry); replaying a SOAP/PSRP POST could duplicate side effects.
- Batch EWS responses now surface the first failing `ResponseCode` (previously
  a `NoError` first entry masked later errors).
- `GetItem` returns partial batches instead of dropping the whole chunk when
  one item is missing.
- `ResolveNames` no longer loops on non-pageable responses.
- Sender/subject search uses AQS (`from:`/`subject:`) instead of an invalid
  `Contains` restriction on `message:From`.
- Mailbox dumps preserve the folder hierarchy instead of flattening it.
- New global `--impersonate` flag for `ApplicationImpersonation` access.
- LDAP relay validates the `ModifyRequest` result and accepts computer SIDs.
- Removed an unused placeholder machine-key constant from `dotnet.py`.

### Known gaps

- Live validation of the exploitation primitives against real Exchange builds
  (plan: `docs/LAB-VALIDATION.md`, executed during engagements).
- EEMS/IBM037 bypass for ProxyNotShell.
- ProxyToken and the 2023-2026 authenticated EoP/RCE family (no public
  exploit code).
