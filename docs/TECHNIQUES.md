# Exchange attack techniques — implementation notes

This document maps the Exchange attack surface to the modules in this
repository and records the mechanics, prerequisites and detection artefacts
of each technique. The detailed protocol and vulnerability references live in
[`reference/`](reference/).

---

## 1. Reconnaissance

| Technique | Module | Notes |
| --- | --- | --- |
| Build fingerprint | `recon.Fingerprinter.version` | `X-OWA-Version` first, then OWA static paths and page bodies. Build → product/CU from `data/versions.json`. |
| Virtual-directory discovery | `recon.Fingerprinter.vdirs` | Probes OWA, ECP, EWS, Autodiscover, EAS, MAPI/HTTP, RPC/HTTP, PowerShell, OAB; records status and `WWW-Authenticate` schemes. |
| TLS certificate | `recon.Fingerprinter.tls` | Subject/SAN/internal names often leak the AD domain. |
| Autodiscover | `autodiscover.AutodiscoverClient` | POX and JSON v2; LegacyDN, `EwsUrl`, `OabUrl`, internal CAS names; DNS SRV fallback. |
| Unauthenticated redirect | `AutodiscoverClient.probe_redirect` | The pre-auth 302 leaks the internal CAS FQDN (MS-OXWSADISC §1.5). |
| Backend discovery | `exploits/proxylogon.rpc_fqdn` | NTLM challenge from `/rpc/rpcproxy.dll` exposes `MsvAvDnsComputerName`. |
| ActiveSync version | `activesync.ActiveSyncClient.options` | Unauthenticated `OPTIONS` returns `MS-ASProtocolVersions` and `MS-Server-ActiveSync`. |

**Detection:** IIS logs (`W3SVC1`), `HttpProxy` logs, ECP/OWA 401 storms.

## 2. Credential attacks

| Technique | Module | Notes |
| --- | --- | --- |
| OWA form-based auth | `owa.OwaClient.login` | `POST /owa/auth.owa` with `flags=4`, `isUtf8=1`; success = `cadata` or `X-OWA-CANARY`. |
| EWS NTLM/Basic | `spray.validate_ews` | NTLM handshake against `/ews/exchange.asmx`; useful when Basic is disabled. |
| Autodiscover | `spray.validate_autodiscover` | Works even when EWS is disabled per-mailbox. |
| ActiveSync | `spray.validate_activesync` | `OPTIONS` with auth; survives EWS disablement. |
| SMTP AUTH | `smtp.SmtpClient.authenticate` | `AUTH NTLM` implemented with the same MS-NLMP engine (no plaintext needed). |
| Spraying | `spray.Sprayer` | Per-user attempt cap, global failure threshold, jitter, lockout detection. |

**OPSEC:** Exchange accumulates bad-password counters per mailbox; `--attempts`
defaults to 2. OWA failures are logged with source IP; EWS failures appear in
the `MSExchange Web Services` log.

## 3. Exploitation

### ProxyLogon — CVE-2021-26855 + CVE-2021-27065 (`exploits/proxylogon.py`)

1. `GET /ecp/<rand>.js` with the `X-BEResource` cookie selects an arbitrary
   backend (`<host>[:port]/<path>?a=~<n>`), which is the SSRF.
2. Autodiscover through the SSRF yields the LegacyDN and mailbox server.
3. MAPI/HTTP `Connect` through the SSRF leaks the mailbox SID in the error
   body.
4. `POST /ecp/proxyLogon.ecp` with a forged `<r at="Negotiate">` body and
   `msExchLogonMailbox`/`msExchTargetMailbox` returns HTTP **241** with an
   `ASP.NET_SessionId` and `msExchEcpCanary` — an authenticated ECP session.
5. ECP DDI `SetObject` writes the script into the OAB `ExternalUrl`, then
   `ResetOABVirtualDirectory` writes it to
   `FrontEnd\HttpProxy\owa\auth\<name>.aspx` via `FilePathName`.

**Result:** JScript shell running as `NT AUTHORITY\SYSTEM` (Exchange app
pools are LocalSystem).

### ProxyShell — CVE-2021-34473 / 34523 / 31207 (`exploits/proxyshell.py`)

1. The Autodiscover JSON path confusion
   (`/Autodiscover/autodiscover.json?a=<x>/<target>`) reaches the backend
   without authentication.
2. SID recovery as in ProxyLogon, then a Common Access Token TLV
   (`V/T/A/L/U/G`) is base64-encoded into `X-Rps-CAT`.
3. PSRP over `/PowerShell/?X-Rps-CAT=` with `wsa:To` rewritten to
   `http://127.0.0.1/PowerShell/` and the `Microsoft.Exchange` resource URI.
4. `New-ManagementRoleAssignment -Role "Mailbox Import Export"` self-assigns
   the export role (not granted to any role group by default).
5. An EWS `CreateItem` with `SerializedSecurityContext` stages a draft whose
   attachment contains the PST-encoded shell.
6. `New-MailboxExportRequest` writes the draft to
   `\\<backend>\c$\...\owa\auth\<name>.aspx`.

### CVE-2020-0688 — ECP ViewState (`exploits/viewstate.py`)

Static machine key (`validationKey` `CB2721AB…`) + `__VIEWSTATEGENERATOR` +
`ASP.NET_SessionId` produce the HMAC-SHA1 signature for a
`TextFormattingRunProperties` LosFormatter payload. Delivery is a GET to
`/ecp/default.aspx?__VIEWSTATE=…&__VIEWSTATEGENERATOR=…`; the ECP worker
deserializes it as `SYSTEM`. `dotnet.py` builds the gadget in pure Python.

### CVE-2021-31195/31196 — ProxyOracle (`exploits/proxyoracle.py`)

The XSS sets the `X-BEResource` cookie so the victim's Exchange session proxies
its static-resource requests (with HttpOnly FBA cookies) to the operator.
`PaddingOracle` then decrypts `cadata` byte-by-byte via the
`reason=0`/`reason=2` oracle. Recovered plaintext is
`Basic base64(user:password)`.

### Coercion — PrivExchange (`exploits/coerce.py`)

`Subscribe` with `PushSubscriptionRequest SubscribeToAllFolders="true"` and a
`<t:URL>` pointing at the listener. Exchange's machine account authenticates
over NTLM; the listener returns a Type2 challenge and records the Type3 in
hashcat mode 5600 format.

### CVE-2023-23397 (`exploits/coerce.py`)

A calendar item carries `PidLidReminderFileParameter` **0x851F** (PSETID_Common)
and `PidLidReminderOverride` **0x851C**, pointing at a UNC/WebDAV path. Outlook
authenticates to that path when it processes the reminder. `\\host@80\…`
triggers the WebDAV redirector, which the built-in HTTP listener can capture.

### NTLM relay (`relay.py`)

The listener terminates NTLM from a coerced principal and replays the tokens
against a target that does not enforce session security/EPA:

| Target | Flow | Actions |
| --- | --- | --- |
| `ldap://` / `ldaps://` | SASL GSS-SPNEGO bind relay (`sicilyNegotiate` → `matchedDN` challenge → `sicilyResponse`) | `whoami` (RFC 4532 control), `grant-dcsync` (two `ACCESS_ALLOWED_OBJECT_ACE` rights on the domain NC head + `nTSecurityDescriptor` modify), `add-computer` |
| `http(s)://…/ews/exchange.asmx` | Type1 → target 401 → Type2 → victim → Type3 → target | `whoami` (EWS `GetFolder` on the authenticated connection) |

`--coerce` drives the PrivExchange subscription itself, so the full chain is:

```
Exchange machine account --NTLM--> relay listener --NTLM--> DC (LDAP)
                                        |
                                        +--> domain nTSecurityDescriptor += DS-Replication-Get-Changes(-All)
```

Then `secretsdump -just-dc` with the granted account. LDAP signing and
channel binding must not be enforced; the relayed principal must hold
`WriteDACL` on the domain object (Exchange Trusted Subsystem pre-Feb-2019,
or CVE-2024-21410-era targets).

### ProxyNotShell / OWASSRF (`exploits/proxynotshell.py`)

`Get-Mailbox -Identity <object>` deserializes the `TargetTypeForDeserialization`
property of a `ServiceController` object; the embedded BinaryFormatter stream
is a `System.UnitySerializationHolder(Type = System.Windows.Markup.XamlReader)`
and the CDATA XAML starts a process through `ObjectDataProvider`. The gadget is
built in pure Python and injected as a raw ClixML argument (`RawXml`).

* `proxynotshell` posts to
  `/Autodiscover/autodiscover.json?<email>/powershell/?&Email=Autodiscover/autodiscover.json?<email>`.
* `owassrf` posts to `/owa/<email>/powershell`, which avoids the EEMS
  mitigation that keys on the `autodiscover` + `powershell` combination.

### Not implemented

- **ProxyToken** (`CVE-2021-33766`) and the 2023–2026 authenticated EoP/RCE
  family: catalogued in the dossier; no public exploit code exists for most.
- **EEMS bypass** (`IBM037`/`X-Up-Devcap-Post-Charset` URI encoding) for
  mitigated ProxyNotShell targets.
- **SMB relay** and RPC/HTTP relay: HTTP→LDAP and HTTP→Exchange are covered.

## 4. Post-exploitation

| Action | Module / command | Mechanics |
| --- | --- | --- |
| Mailbox dump | `post.dump_mailbox` | `FindFolder(Deep)` → `FindItem` paging → `GetItem` with `IncludeMimeContent`; writes `.eml`, extracts attachments, JSON index. |
| Search | `post.search_mailbox` | AQS `QueryString` (`from:`/`subject:`) plus structural `Restriction` (date/attachments). |
| GAL harvest | `post.dump_gal` | `FindPeople` paging + `ResolveNames` prefix sweep. |
| Inbox rules | `post.create_rule` | EWS `UpdateInboxRules` + `CreateRuleOperation`; forward/redirect/move/mark-read/delete. Server-side, survives password reset. |
| Delegates | `ews.add_delegate` | `AddDelegate` calendar permissions; mailbox-wide FullAccess is a PowerShell action. |
| OOF | `ews.get_oof/set_oof` | `GetUserOofSettingsRequest` / `SetUserOofSettingsRequest`; OOF text is good phishing intel. |
| Send mail | `ews.send_message` | `CreateItem` + `SendItem`; `t:From` enables on-behalf-of/SendAs abuse. |
| PST export | `post.export_mailbox` | `New-MailboxExportRequest` over PSRP; MRS runs as LocalSystem and writes to the UNC path. |
| Mobile devices | `post.list_mobile_devices` | `Get-MobileDevice` / `Clear-MobileDevice` over PSRP. |
| Exchange cmdlets | `ps` | Arbitrary cmdlets through the PSRP client. |
| Reporting | `report.write_report` | HTML + JSON from workspace state and evidence. |

### Identity escalation paths (documented in the post-ex reference)

- `ApplicationImpersonation` is carried by **Hygiene Management** by default —
  a direct route to org-wide mailbox access.
- `Mailbox Import Export` is not assigned to any role group; Org Management
  holds it delegating-only, so `New-ManagementRoleAssignment` is required
  before `New-MailboxExportRequest` (this is why ProxyShell performs it).
- Hidden inbox rules cannot be created over EWS: they are FAI items
  (`IPM.Rule.Version2.Message`) written with MAPI `RopModifyRules` and an
  empty `PR_RULE_MSG_NAME`. EWS-created rules are visible in OWA/EAC.

## 4.1 Cleanup

`exdumper cleanup -w <workspace>` reverses what the exploits change:

| Artifact | Action |
| --- | --- |
| ProxyLogon OAB `ExternalUrl` | restored to the value captured before exploitation (via a fresh proxyLogon session, or authenticated ECP) |
| Dropped shell | deleted through its own file-system primitive (`Server.MapPath`) |
| ProxyShell export request | `Remove-MailboxExportRequest` |
| ProxyShell role assignment | `Get-ManagementRoleAssignment … | Remove-ManagementRoleAssignment` |
| Staged draft | `Search-Mailbox -DeleteContent` |
| ViewState marker | `del C:\inetpub\wwwroot\<marker>` through a fresh ViewState payload |
| DCSync ACE | `relay --action revoke-dcsync --grant-user …` (needs a fresh coercion) |

`--dry-run` prints the plan without touching the target. Every cleanup writes
`loot/cleanup.json` into the workspace as evidence.

## 5. Detection artefacts

| Action | Artefact |
| --- | --- |
| ProxyLogon | `UMWorkerProcess.exe`/`w3wp.exe` creating `.aspx` under `FrontEnd\HttpProxy\owa\auth`; ECP `SetObject` on `OABVirtualDirectory`; 241 responses in IIS logs. |
| ProxyShell | `X-Rps-CAT` in the PowerShell URL; `New-ManagementRoleAssignment` and `New-MailboxExportRequest` in admin audit; MRS events. |
| ViewState | POST/GET to `/ecp/default.aspx` with an oversized `__VIEWSTATE`; `w3wp.exe` spawning `cmd.exe`. |
| PrivExchange | `Subscribe` calls in EWS logs; outbound HTTP from the Exchange server to the listener. |
| 23397 | Calendar items with a UNC `PidLidReminderFileParameter`; SMB/WebDAV egress from the victim. |
| Spraying | 4625/4771 on DCs, OWA 401 sequences, IIS log volume. |
| Mailbox export | `New-MailboxExportRequest` (admin audit), `MSExchangeMailboxReplication` events, PST on a share. |
| Rules | `UpdateInboxRules` mailbox audit; `New-InboxRule` admin audit; rules pointing at RSS/Conversation History. |
| Relay | LDAP 4662 (WriteDACL) on the domain NC head, 5136 (`nTSecurityDescriptor`), 4624 type 3 from the Exchange server; EWS 401→200 sequences for the machine account. |

`Get-*` cmdlets are **not** covered by admin audit — enumeration through
`Get-Mailbox`, `Get-Recipient`, `Get-MobileDevice` is effectively unlogged
there (IIS/EWS logs and DC LDAP diagnostics remain).

## 6. Lab validation checklist

Before using an exploit on an engagement, validate it in a lab with the same
build:

1. `scan` — confirm the build and the CVE hints.
2. Run the module with `-vv --json` and keep the workspace.
3. Confirm the primitive (shell URL, captured hash, decrypted credential).
4. Check the detection artefacts above on the defender side.
5. Clean up: `shell remove`, `Remove-MailboxExportRequest`,
   `Remove-ManagementRoleAssignment`, delete test rules/items.
