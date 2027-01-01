# Validation status

This document records how far each module is verified **without a live
Exchange deployment**. It is the companion to
[`LAB-VALIDATION.md`](LAB-VALIDATION.md), which is the plan used when a real
target is available.

## Method

1. **Static review** of every module against the protocol references in
   [`reference/`](reference/) and the public exploit implementations.
2. **Unit tests** for pure logic (NTLM, .NET serialization, PST, PSRP framing,
   parsing, CLI helpers).
3. **Integration tests** against an in-process mock Exchange (real NTLM
   handshake), a fake SMTP server and a mock WSMan endpoint.
4. **Adversarial review** of error handling, batch responses, retries and
   path handling; findings are listed below.

No live Exchange Server, DC or Outlook was available during development.
Items marked *live-untested* must be confirmed during an engagement using
`LAB-VALIDATION.md`.

## Coverage and verification level

Statement coverage from `pytest --cov=exdumper` at the time of writing: **58%**
(CI gate 55%).

| Module | Coverage | Verified by | Live |
| --- | ---: | --- | --- |
| `core.py` | 75% | unit + integration | n/a |
| `utils.py` | 58% | unit | n/a |
| `ntlm.py` | 68% | MS-NLMP vectors, mock Exchange, fake SMTP | n/a |
| `http.py` | 45% | unit + integration (retry semantics) | n/a |
| `ews.py` | 60% | mock EWS + unit (batch errors) | untested |
| `ecp.py` | 74% | mock ECP DDI | untested |
| `owa.py` | 72% | mock OWA FBA | untested |
| `autodiscover.py` | 65% | mock + unit (POX parsing) | untested |
| `mapi.py` | 46% | mock MAPI Connect | untested |
| `activesync.py` | 39% | mock OPTIONS | untested |
| `smtp.py` | 71% | threaded fake SMTP (AUTH NTLM verified) | untested |
| `recon.py` | 78% | mock scan | untested |
| `spray.py` | 65% | unit (attempt cap) | untested |
| `psrp.py` | 44% | framing/unit tests | untested (highest risk) |
| `dotnet.py` | 89% | structural tests | untested |
| `pst.py` | 100% | unit | n/a |
| `shell.py` | 48% | mock shell endpoint | untested |
| `relay.py` | 55% | HTTP relay end-to-end, DCSync ACE unit | LDAP live-untested |
| `post.py` | 54% | mock dump/search + unit | untested |
| `exploits/proxylogon.py` | 76% | full mock chain + cleanup | untested |
| `exploits/proxyshell.py` | 17% | static review | untested |
| `exploits/viewstate.py` | 70% | payload structure + mock delivery | untested |
| `exploits/coerce.py` | 29% | static review + listener code | untested |
| `exploits/proxyoracle.py` | 19% | static review | untested |
| `exploits/proxynotshell.py` | 39% | gadget structure unit | untested |
| `cli.py` | 52% | integration + unit | n/a |
| `report.py` | 93% | unit | n/a |

## Findings fixed during the review

| Finding | Fix |
| --- | --- |
| Batch EWS responses with a mix of `NoError` and an error were treated as success (`ok` only looked at the first code) | first failing `ResponseCode` wins; its `MessageText` is mapped from the owning response message |
| `GetItem` dropped the whole chunk when one item was missing | partial batches are returned; only a chunk with no items and a non-`ItemNotFound` error raises |
| `ResolveNames` re-issued the same query when `IncludesLastItemInRange` was false (no server-side paging) | single-shot call; prefix walking remains in `post.dump_gal` |
| Sender/subject search used `Contains` on `message:From` (complex type, unreliable) | folded into the AQS query (`from:` / `subject:`) |
| Dumping preserved only the leaf folder name (collisions across parents) | folder hierarchy is recreated under the dump root |
| Spraying did not enforce `attempts_per_user` with multiple passwords | per-account attempt counter |
| POST requests were replayed on HTTP 5xx (duplicate side effects) | only GET/HEAD/OPTIONS retry on status |
| ProxyShell did not retry transient 500s from the PowerShell proxy | 3 attempts |
| `ps` could not parse `-Name:Value` (`-Confirm:$false`) | dedicated argument parser + tests |
| No way to use `ApplicationImpersonation` from the CLI | global `--impersonate` flag |
| LDAP modify results were not checked | `resultCode` is validated; user/computer SIDs accepted |
| Unused placeholder machine key in `dotnet.py` | removed |

## Known live-untested areas (in priority order)

1. **PSRP transport** — WSMan `Create/Command/Send/Receive` sequence and
   fragment/message framing. Everything that runs Exchange cmdlets
   (`ps`, ProxyShell, ProxyNotShell, OWASSRF) depends on it.
2. **EWS operation coverage** — `FindPeople`, `GetDelegate`, `GetUserOofSettings`,
   `UpdateInboxRules`, `Subscribe`, `SyncFolderItems` follow the MS-OXWS*
   schemas but have not been executed against a real server.
3. **ProxyShell chain** — CAT construction, `SerializedSecurityContext`,
   `New-ManagementRoleAssignment`, MRS export and the PST-encoded attachment.
4. **LDAP relay** — SASL GSS-SPNEGO bind via impacket, `nTSecurityDescriptor`
   modify, `WriteDACL` preconditions, LDAP signing/channel binding.
5. **ProxyOracle** — oracle semantics (`reason=0` vs `reason=2`) and the
   prepended-block trick for the first ciphertext block.
6. **ViewState** — HMAC derivation and the `TextFormattingRunProperties`
   gadget against a real ASP.NET/ECP endpoint.
7. **CVE-2023-23397** — property IDs (`0x851F`, `0x851C`) and the Outlook
   client trigger.
8. **Edge cases** — malformed HTML/XML from proxies, timeouts, concurrent
   relay connections, very large mailboxes/attachments.
9. **Versions** — Exchange 2013/2016/2019 target paths; Exchange SE
   (`15.2.2562.x`) is in the build database but untested; Exchange Online is
   out of scope.

## What is safe to rely on today

* Read-only discovery and inventory: `scan`, `autodiscover`, `validate`,
  `gal`, `mailbox folders/search`, `mailbox dump`, `report`.
* ProxyLogon pre-auth chain (mock-verified end-to-end).
* Cleanup for the artifacts the framework creates.
* NTLM/pass-the-hash authentication and the HTTP/SMTP transports.

Exploit modules that depend on PSRP or on a relayed LDAP session should be
treated as **code-complete but live-unverified** until the engagement
checklist has been run once on the target build.
