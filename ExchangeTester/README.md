# Exchange Tester

A standalone Windows tool for diagnosing Exchange connectivity — no Outlook, no installation required.

---

## Getting started

**Option A — `ExchangeTester.exe`** from the [release](https://github.com/azitc-ac/exchange-tools/releases): double-click it.

**Option B — Double-click launcher:**
```
ExchangeTester.bat
```

**Option C — PowerShell directly:**
```powershell
powershell.exe -NoProfile -ExecutionPolicy Bypass -File ExchangeTester.ps1
```

The **E-Mail Address** field is pre-filled with the logged-in user's UPN where it can be detected. **On-Prem Mailbox** stays
empty, because an admin account often has no on-premises mailbox; the hint next to it names your domain.

The tool opens on a **start screen** that asks what does not work and offers four tools:

1. **Outlook cannot find Exchange** (E-Mail AutoConfiguration) — replicates Outlook's "Test E-Mail AutoConfiguration" (Ctrl + right-click the Outlook tray icon), plus a per-endpoint connectivity tester.
2. **Mailbox migration to or from Exchange Online fails** (Hybrid Deployment, MRS proxy) — a step-by-step diagnostic of the on-premises mailbox-migration endpoint used by hybrid mailbox moves.
3. **Free/busy is missing** (Free/Busy, cross-premises) — an authenticated availability test in both directions with real mailboxes (On-Prem ↔ Exchange Online).
4. **Not sure? Check all endpoints** (Hybrid Connectivity) — a broad reachability sweep of on-prem + Exchange Online coexistence endpoints (AutoDiscover, OAuth, Free/Busy, vdir health).

Closing any tool returns to the start screen; closing the start screen exits.

![Start screen with the question what does not work](images/start.png)

![Free/busy test with one result per direction](images/freebusy.png)

---

## What it changes

Read-only for Exchange and your mailboxes: the tests only send requests and read the answers. It writes in these cases only:

| When | What |
|---|---|
| **Register App** (under Advanced) | Creates the app registration "Exchange Tester" with service principal and tenant-wide consent in your Entra tenant, and saves its Client ID in `ExchangeTester.config` next to the tool. The tool does not remove it again |
| **Save CSV…**, **Save XML As…** | The file you choose |
| **Copy** and double-clicks | The clipboard |

Sign-in data goes to the servers under test, the token only to Exchange Online, see
[Where the token goes](#where-the-token-goes). With **Verify from Exchange Online** the on-prem migration credentials also
go to Exchange Online.

---

## Result

Each tool shows its results in the window, with a verdict per step or endpoint and a log to read or copy:

| Tool | What you get |
|---|---|
| E-Mail AutoConfiguration | The AutoDiscover settings, the log and the XML answer; **Additional Tests** gives a verdict per URL, also as CSV |
| Hybrid Deployment | OK / WARN / FAIL / INFO per step and an overall verdict in the title |
| Free/Busy | One verdict per direction; the log names what to check next |
| Hybrid Connectivity | A verdict per endpoint, also as CSV |

Nothing is saved unless you save or copy it.

---

## Requirements

| Requirement | Details |
|---|---|
| OS | Windows 10 / 11 / Server 2016+ |
| Runtime | Windows PowerShell 5.1 (built in) |
| .NET | .NET Framework 4.x (built in) |
| DNS SRV lookup | Windows 8.1+ (`Resolve-DnsName`) |

No installation, no admin rights needed for basic AutoDiscover tests.

---

## 1. E-Mail AutoConfiguration

### What it tests

When **Use SCP** is checked (default on domain-joined machines), the tool runs in the same order as Outlook:

| Step | Method | URL / Source |
|------|--------|--------------|
| 1 | AD SCP lookup | Active Directory Service Connection Point *(skipped if Use SCP is off)* |
| 2 | HTTPS POST | `https://outlook.office365.com/autodiscover/autodiscover.xml` |
| 3 | HTTPS POST | `https://<domain>/autodiscover/autodiscover.xml` |
| 4 | HTTPS POST | `https://autodiscover.<domain>/autodiscover/autodiscover.xml` |
| 4a | Redirect follow | If a step answers with an HTTP redirect or with `redirectUrl` |
| 5 | HTTP redirect | `http://autodiscover.<domain>/autodiscover/autodiscover.xml` |
| 6 | DNS SRV | `_autodiscover._tcp.<domain>` |

A step only counts as a success if the answer really holds AutoDiscover settings. A web page or an AutoDiscover error with HTTP 200 is logged as a failure, and the next step runs. If the server redirects the mailbox to another **address** (`redirectAddr`, common for mailboxes moved to Exchange Online), the title shows that address; enter it and test again.

Redirects are followed over HTTPS only, at most five in a row. If the target does not belong to the mail domain, the tool asks before it sends a password or your Windows sign-in there; with **No** the request goes out without sign-in. Exchange Online hosts are exempt from the question.

If every step fails, the log ends with the other sign-in type to try: **Windows Integrated Auth** for on-premises mailboxes, **Modern Auth** for Exchange Online.

Each step is logged with HTTP status codes identical to Outlook's protocol log (`GetLastError=0; httpStatus=401.` etc.). The request sends `X-MapiHttpCapability: 1`, so Exchange returns the **MAPI/HTTP** (`mapiHttp`) protocol block with the MailStore and AddressBook URLs, just like Outlook.

### Authentication

Pick the top-level mode, then a sub-option. Your own app is under **Advanced**, which is open from the start if a Client ID
is saved, and stays open while your own app is selected:

| Mode | Sub-option | Behaviour |
|------|-----------|-----------|
| **Modern Auth (OAuth2)** | Public Office app + **Device Code Flow** *(default)* | Shows a short code; you sign in at `microsoft.com/devicelogin` in any browser (MFA supported). No app registration required. A saved Client ID or Tenant ID of your own app is not used here. |
| **Modern Auth (OAuth2)** | **Advanced** → Own "Exchange Tester" app + **Auth Code Flow (PKCE)** | Opens your browser automatically and redirects to a local listener — no code to copy. Requires a one-time app registration (see below). |
| **Windows Integrated Auth** | Use logged-in user *(default)* | Current Windows credentials via Kerberos / NTLM. |
| **Windows Integrated Auth** | Uncheck + enter password | Sends e-mail address + password as explicit credentials. |

The tenant ID is detected automatically from the e-mail domain. Device Code Flow resolves a concrete tenant (or `/organizations`) and requests the `EWS.AccessAsUser.All` scope, avoiding the `AADSTS50059` "no tenant" error.

### Where the token goes

The Modern Auth token is issued for Exchange Online and opens the whole mailbox. The tool sends it only
to `outlook.office365.com`, `outlook.office.com` and `autodiscover-s.outlook.com`, over HTTPS with a
validated certificate, even if **Ignore certificate errors** is checked. Every other host is probed without
sign-in, also when it asks for a Bearer token or is named in the AutoDiscover response. On-premises
servers with Hybrid Modern Authentication therefore answer 401 here; use **Windows Integrated Auth** for them. The log says so at each such 401.

### Registering your own app (Auth Code Flow)

The **Register App** button (under **Advanced**, shown when "Own 'Exchange Tester' app" is selected) does everything via Microsoft Graph:

1. Enter your e-mail; the **Tenant ID** is detected automatically. An ID you typed yourself is kept.
2. Click **Register App** and sign in as an **Application Administrator** or **Global Admin**.
3. The app is created with redirect URI `http://localhost`, API permissions `EWS.AccessAsUser.All`, `User.Read`, `offline_access`, and **tenant-wide admin consent** granted automatically.
4. The new **Client ID** is filled in and saved to `ExchangeTester.config`.

No portal steps and no manual consent afterwards. Prefer zero setup? Use the default Device Code Flow.

### Additional Tests (per-endpoint connectivity)

After a successful run, **Additional Tests** probes every endpoint in the response and shows a per-URL result, colour-coded by a reachability **verdict** (not pass/fail — a service answering with an auth challenge or redirect is reachable/healthy):

| Verdict | Meaning |
|---|---|
| OK (200) | Reachable |
| Reachable (redirect) | 3xx |
| Reachable — auth required / needs POST | 401 / 405 |
| Not present | 404 |
| Server error | 5xx |
| Unreachable | connection failed |

- **Follows the selected auth mode** (Modern Auth Bearer token, reused for ~55 min; or Windows / explicit credentials).
  The token is only sent to Exchange Online, see [Where the token goes](#where-the-token-goes).
- Every protocol section is shown (EXCH, EXPR, EXHTTP, mapiHttp, WEB).
- **MAPI/HTTP** URLs are probed at their base path with a browser-like request so `/mapi/emsmdb` and `/mapi/nspi` return their friendly "Connectivity Endpoint" page instead of 500.
- **Healthcheck basis test** — `/<vdir>/healthcheck.htm` for the standard vdirs (`autodiscover`, `ews`, `oab`, `owa`, `ecp`, `mapi`, `rpc`, `Microsoft-Server-ActiveSync`) plus any vdir seen in the response.
- **Copy CSV** / **Save CSV…** export the table (semicolon-separated); right-click a row to copy the URL.

### Tabs

| Tab | Content |
|-----|---------|
| **Results** | Parsed settings grouped by section: User, Account, Protocol (EXCH, EXPR, EXHTTP, mapiHttp, WEB…), MailStore/AddressBook URLs, **Alternative Mailboxes** (shared/delegate) and **Public Folder Information** |
| **Log** | Step-by-step protocol log, identical format to Outlook |
| **XML** | Raw AutoDiscover XML response, pretty-printed |

Right-click Log or XML for Copy, Select All, and (XML) **Save XML As…**.

> The `ASUrl` field is labelled **Availability Service URL** — it is the EWS free/busy endpoint, not ActiveSync. The real ActiveSync URL is not part of the Outlook AutoDiscover schema.

---

## 2. Hybrid Deployment (MRS Proxy)

Diagnoses the on-premises **migration endpoint** (`/EWS/mrsproxy.svc`) that Exchange Online uses for hybrid mailbox moves. Enter an on-prem mailbox (the endpoint is discovered via AutoDiscover) or the MRS endpoint FQDN directly, plus the on-prem migration credentials, and run a step-by-step check:

**Endpoint discovery → DNS resolution → TCP 443 → TLS handshake → Certificate trust / name match / validity → MRS Proxy endpoint → MRS Proxy authentication → MRS Proxy SOAP.**

Each step reports **OK / WARN / FAIL / INFO** with details. The title says **OK** only if every step is confirmed, otherwise **Issues found** (a step failed) or **Not fully confirmed** (e.g. the sign-in returned 401, or **Verify from Exchange Online** was not ticked: only that check proves that Microsoft can reach the endpoint). The window is resizable; **hover** a row for a tooltip and **double-click** it to read the full text (also copied to the clipboard). A Log tab shows the raw sequence.

**How the auth check reads results:**

- The endpoint probe returns **401** with a `WWW-Authenticate: NTLM, Negotiate` challenge — that is the healthy "published and reachable" signal.
- The authenticated probe tries **NTLM explicitly** (as Exchange Online does — it can't reach the on-prem KDC for Kerberos) *and* **Negotiate** via WinHTTP, logging each. WinHTTP is used because it can satisfy **Extended Protection** channel binding, which .NET's `HttpWebRequest` cannot.
- **HTTP 400 = authenticated success.** A `GET` to the WCF endpoint returns 400 once the credentials are accepted, because the endpoint expects a SOAP `POST`. This is normal and confirms a working MRS proxy.
- The **SOAP probe** POSTs a real SOAP 1.1 envelope. Because the MRSProxy WCF binding is Microsoft-internal (it rejects standard SOAP 1.1/1.2 with 415/503), a hand-crafted local SOAP call is often inconclusive — the raw server response is written to the Log, and any WCF fault confirms the service is live.

> Use the **on-prem migration credentials** in `DOMAIN\user` or UPN form (leave the field empty to use the logged-in Windows user). Note that a **shared/resource mailbox** usually has a disabled AD account and cannot authenticate.

**Verify from Exchange Online** (checkbox) runs the authoritative `Test-MigrationServerAvailability` inside EXO. It signs in with a device code (as an Exchange admin), passes the on-prem migration credentials to Exchange Online over HTTPS and shows the result Microsoft's servers got from your endpoint. If the interface does not accept the request, the tool shows a ready-to-run PowerShell command instead (double-click the row to copy it):

```powershell
Connect-ExchangeOnline
Test-MigrationServerAvailability -ExchangeRemoteMove -RemoteServer <host> -Credentials (Get-Credential)
```

A successful `New-MigrationEndpoint` in Exchange Online runs the same server-side check and is the definitive end-to-end proof.

---

## 3. Free/Busy (Cross-Premises)

Tests hybrid **availability sharing** with real mailboxes, in both directions, using documented calls: EWS `GetUserAvailability` on-premises and Microsoft Graph `getSchedule` for Exchange Online. Enter just **two mailboxes** — one on-premises and one Exchange Online — then **Test**. Everything else is worked out automatically:

- The **on-prem EWS URL** is discovered via AutoDiscover from the on-prem mailbox. If it can't be determined, the tool asks you for the on-prem host.
- **On-Prem → EXO** runs as the **logged-in Windows user**.
- **EXO → On-Prem** signs you in once via **device code**. Any account with an Exchange Online mailbox will do, e.g. your own; you do not need the password of the EXO mailbox.

| Direction | How | Auth |
|---|---|---|
| **On-Prem → EXO** | on-prem EWS queries the free/busy of the **EXO mailbox** | logged-in Windows user (NTLM/Negotiate via WinHTTP — handles Extended Protection) |
| **EXO → On-Prem** | Microsoft Graph (`getSchedule`) has Exchange Online query the free/busy of the **on-prem mailbox** | OAuth — device-code sign-in with any account that has an Exchange Online mailbox |

**EXO → On-Prem** does not use EWS in Exchange Online, which Microsoft switches off for good on 1 April 2027. Behind the scenes Exchange Online still asks the on-prem server through its EWS endpoint, so that one has to stay published. The sign-in uses the Microsoft app *Microsoft Office* with the Graph permissions Microsoft has preset for it. They include more than reading calendars; the tool only sends this one read request and does not keep the token.

Each row interprets the response:

| Result | Meaning |
|---|---|
| **OK** | `NoError` + availability data (`FreeBusyViewType` or, with Graph, `availabilityView`) → cross-premises free/busy works |
| **WARN** | `NoError` but `FreeBusyViewType None` → call succeeded but no data (missing cross-org access or calendar permission) |
| **FAIL** | an EWS error code / SOAP fault (shown), HTTP 401 (auth failed), or any other answer without free/busy data (e.g. 403, 503, a sign-in page) |

### Tabs

| Tab | Content |
|-----|---------|
| **Results** | One row per direction with the verdict (OK / WARN / FAIL / SKIP) |
| **Log** | What actually happened on the wire — same style as the AutoConfiguration log. Shown while the test runs, then the window returns to **Results** |

The **Log** tab records every step with a timestamp, colour-coded by outcome:

```
14:21:03  AutoDiscover for anna@contoso.com (domain contoso.com), as logged-in Windows user
14:21:03    POST https://autodiscover.contoso.com/autodiscover/autodiscover.xml
14:21:04    GetLastError=0; httpStatus=200.
14:21:04    EwsUrl = https://mail.contoso.com/EWS/Exchange.asmx

14:21:04  Direction A - On-Prem -> EXO: the on-prem server looks up the EXO mailbox
14:21:04  POST https://mail.contoso.com/EWS/Exchange.asmx
14:21:04    SOAP action : GetUserAvailability (Exchange2013), target = user@contoso.onmicrosoft.com, window = 7 days, view = DetailedMerged
14:21:04    Time zone    : (UTC+01:00) Amsterdam, Berlin, Bern, Rome, Stockholm, Vienna - all times below are local times of this computer
14:21:04    Authorization: logged-in Windows user, SetAutoLogonPolicy(0) - NTLM/Negotiate via WinHTTP (handles Extended Protection)
14:21:05    GetLastError=0; httpStatus=200. OK  (412 ms, 8214 bytes)
14:21:05    Server header: Microsoft-IIS/10.0
14:21:05    ResponseCode : NoError
14:21:05    FreeBusyViewType: DetailedMerged
14:21:05    MergedFreeBusy: 11 of 168 hourly slots not free
```

So you can see which endpoint was contacted, which authentication was used, what HTTP status
came back, how long it took, and how the EWS answer was interpreted. On a 401 the
`WWW-Authenticate` header is logged as well — that tells you which schemes the endpoint offered.
The device-code sign-in logs its client ID, scope, token endpoint and the point at which the
access token arrived; the token itself is never written out, only its length.

Right-click the log for **Copy** (selection or everything), **Select All** and **Clear**.

### What the log cannot show — and why that matters

Each direction sends **one** request to **one** endpoint. The interesting part happens after
that, server-to-server, and leaves no trace here. For **On-Prem → EXO** the chain is:

1. the on-prem Availability service receives `GetUserAvailability` for a cloud address
2. it finds the tenant via the `IntraOrganizationConnector` (`TargetAddressDomains`). The old
   `OrganizationRelationship` / DAuth route no longer reaches Exchange Online.
3. it gets a token for the **dedicated Exchange hybrid app** in Entra ID. The shared service
   principal has been blocked since 31 October 2025.
4. **it** asks Exchange Online: via Microsoft Graph (`getSchedule`) on Exchange SE
   15.2.2562.41 or later with the `EnableRouteThroughMSGraphFeature` override, otherwise via EWS
   at `outlook.office365.com`
5. Exchange Online checks the calendar permissions of the mailbox and answers
6. the on-prem server hands the result back to us

So a green row for On-Prem → EXO means the whole chain worked, including a hop you never see —
with the Graph route as well, because this tool only talks to the on-prem EWS. The log prints
these steps before each direction so the single HTTP line underneath is read in the right
context. On OK the log also asks you to compare a few appointments with the real calendar: on
the Graph route a known issue (KB 5125804, fixed in KB5121608) shifted busy times by the
requester's UTC offset without any error.

Source: [Deploy dedicated Exchange hybrid app](https://learn.microsoft.com/en-us/exchange/hybrid-deployment/deploy-dedicated-hybrid-app) (Microsoft Learn).

### When the answer comes back empty

An empty answer (`NoError` but `FreeBusyViewType None`, no busy hours, no appointments) is the
most instructive case: connectivity and authentication are proven good — the lookup reached the
other side and returned cleanly. The log then names the candidates in order of likelihood:

- the mailbox really has nothing in the next 7 days (retest against a known-busy mailbox)
- **calendar permission** of the target mailbox — `Get-MailboxFolderPermission <mbx>:\Calendar`;
  the `Default` entry must be at least `AvailabilityOnly`
- **sharing level** on the answering side — `Get-OrganizationRelationship | fl Name,Enabled,`
  `FreeBusyAccessEnabled,FreeBusyAccessLevel,DomainNames`; `AvailabilityOnly` returns busy/free
  without detail, `None` returns nothing at all. For On-Prem → EXO this is known for the EWS
  route; whether the Graph route honours it is not verified.
- EXO → On-Prem only: `Get-IntraOrganizationConnector` — enabled, and the on-prem domain listed

For a hard error the hints depend on the direction:

- **On-Prem → EXO**: the on-prem server could not query Exchange Online. The log lists the
  checks in order: `Get-SettingOverride` (SectionName `ExchangeOnpremAsThirdPartyAppId`,
  `Enabled=true` — the HCW creates the dedicated hybrid app but does not enable it; allow up to
  60 minutes after enabling), `Get-AuthServer` (the EvoSts entry carries the app ID),
  `Test-OAuthConnectivity -Service EWS -TargetUri https://outlook.office365.com` (`Detail.FullId`
  contains `L:<app ID>-AS:`), the EWS log for `EXNL-GraphWebRequestProcessingException`, and
  outbound HTTPS to `login.microsoftonline.com` and `graph.microsoft.com`. Partner application
  and `LinkedAccount` do not apply to this direction. [HybridFreeBusyCheck](../HybridFreeBusyCheck/)
  runs all these checks on the Exchange server and names the first broken step.
- **EXO → On-Prem**: wording with proxy, partner, OAuth or access denied points at hybrid OAuth
  on-prem (`Get-PartnerApplication | fl Name,Enabled,LinkedAccount` — an empty `LinkedAccount`
  breaks exactly this call, plus `Test-OAuthConnectivity` to verify and the app-pool recycle that
  any change needs).

  If Graph refuses the request itself (any HTTP status other than 200), the on-prem side was not
  tested. The usual cause is a sign-in with an account that has no mailbox in Exchange Online.

A 401 means the request never got past authentication, and no HTTP response at all points at
name resolution, firewall or TLS.

Hover a row for the raw response; **double-click** to view it in full (and copy it to the clipboard). The On-Prem → EXO direction runs as your logged-in Windows user.

---

## 4. Hybrid Connectivity

A broad reachability sweep across on-prem + Exchange Online coexistence endpoints, using the **current Windows user**. Enter an e-mail (its domain drives discovery) and optionally an on-prem host, then **Test**:

| Category | Endpoints |
|---|---|
| AutoDiscover | on-prem (`autodiscover.<domain>` + root), Exchange Online V1 and V2 (`autodiscover.json`) |
| OAuth | on-prem auth-metadata (`/autodiscover/metadata/json/1`), tenant OpenID configuration |
| Free/Busy (EWS) | on-prem and Exchange Online `EWS/Exchange.asmx` |
| Health | `/<vdir>/healthcheck.htm` for the standard on-prem virtual directories |

Results use the same reachability verdict, colouring and CSV export as Additional Tests. On-prem endpoints authenticate with the current Windows user (**200 OK**); **Exchange Online** endpoints return **"Reachable — auth required"** (401 with a Bearer challenge) — this is the expected, healthy result for an unauthenticated probe, not an error. To probe Exchange Online endpoints *authenticated*, use the E-Mail AutoConfiguration test's Modern Auth + Additional Tests.

---

## Options (shared)

| Option | Description |
|--------|-------------|
| Ignore certificate errors | Bypasses TLS certificate validation — for on-premises Exchange with self-signed / untrusted certificates. (TLS trust failures also surface a hint to enable this.) Applies per request only, never process-wide. Also allows TLS 1.0/1.1 for very old servers; unchecked, the tool uses TLS 1.2 only. |
| Use SCP (domain-joined) | AutoConfiguration only: runs the AD Service Connection Point lookup first, like Outlook on domain-joined machines |

---

## Files

```
ExchangeTester.exe      — The tool as one file (only in the release)
ExchangeTester.bat      — Double-click launcher
ExchangeTester.ps1      — Main script (PowerShell 5.1, WinForms)
ExchangeTester.config   — Saved Client ID (created by Register App)
```

`ExchangeTester.bat` and `ExchangeTester.ps1` must be in the same folder.
