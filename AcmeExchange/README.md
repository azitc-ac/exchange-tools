# AcmeExchange - certificates for Exchange Server

Gets certificates from Let's Encrypt, or takes a PFX file from any other CA, installs them on all your
**Exchange servers on-premises** (2016/2019/SE) and from then on does it by itself.

The domain is validated via **DNS-01** with [Posh-ACME](https://github.com/rmbolger/Posh-ACME). **Azure DNS** is set
up completely by the tool and leaves no secret behind; **Cloudflare, Route 53, GoDaddy, DigitalOcean and IONOS**
work with an API token.

## Getting started

Two ways to use it: **`AcmeExchange.exe`**, one file with everything inside - what most admins want - or the
engine (`Invoke-AcmeExchangeCert.ps1`) on the command line. The window collects the settings and starts the
engine; the engine does the work.

### What you need

* Windows PowerShell 5.1 on an Exchange 2016/2019/SE mailbox server, elevated, with an account that may manage
  Exchange certificates and connectors (for example a member of *Organization Management*)
* For Let's Encrypt: write access to the public DNS zone of your domain
  * **Azure DNS:** once, for the sign-in, an account that is **Global Administrator** in Entra ID **and Owner** of the
    subscription with the zone. If the roles are only eligible (PIM), activate them first. A colleague with these
    roles can enter the code on another device; pass it on to that person only
  * **Cloudflare, Route 53, GoDaddy, DigitalOcean, IONOS:** an API token or key, see [DNS providers](#dns-providers)
* For a PFX file: private key and intermediate certificates in the file, and its password
* Outbound HTTPS from the server, see [Requirements](#requirements)

### With AcmeExchange.exe: first run

![Assistant, page with the names found in Exchange](images/assistant.png)

1. Get `AcmeExchange.exe` from the [release](https://github.com/azitc-ac/exchange-tools/releases) and start it on
   an Exchange mailbox server. It asks for administrative rights.
2. Choose Let's Encrypt or your own PFX file. **Next** puts the program files into `C:\Program Files\AcmeExchange` and
   reads servers, names and the certificates in use from Exchange. It also recognises the DNS provider.
   You choose the names, sign in once to Azure (or enter the API token of another provider) and say who gets a mail
   when something goes wrong.
3. The summary shows what will happen: a new certificate or only stored settings, the servers, the connectors and the
   old certificates that will be removed. **Rehearsal** gets a test certificate and changes nothing on the servers.
4. **Set up now** gets the certificate, installs it on all chosen servers and creates the scheduled task. From then
   on it renews by itself. You may delete the EXE; start it again to look at the overview or to change something.

For a certificate from another CA choose **Your own PFX file** on the first page, see
[Importing a PFX instead of using ACME](#importing-a-pfx-instead-of-using-acme).

### Coming from version 1.x (Setup.exe)

1. Start `AcmeExchange.exe` on the server that has the scheduled task. It finds the configuration you use, also in
   another folder if the task names it, and opens with the overview. Nothing has to be entered again.
2. If the overview says that the task still starts from an old folder, click **Move**. The task is created again and
   starts from `C:\Program Files\AcmeExchange`. Until you do that, it goes on running the old version.
3. The page then says whether the old folder may be deleted. Keep it if your configuration, logs or PFX files are in
   it (`C:\Tools\AcmeExchange` always stays).

Servers, names, connectors and the Azure app stay as they are, and no new certificate is requested. New in 2.0: names
or a DNS provider changed in the configuration take effect at the next run.

### Which names it suggests

| Source in Exchange | Names |
|---|---|
| OWA, EWS, ActiveSync, MAPI, OAB, Outlook Anywhere | internal and external address |
| Autodiscover | the internal address (SCP), and `autodiscover.<domain>` for every accepted domain if DNS leads to the same address as your Exchange servers or client names |
| Enabled send and receive connectors | the FQDN, unless the connector names a certificate of its own |
| POP and IMAP | the certificate name in their settings |
| Certificate in use | its other names, without a tick |

Left out are internal names such as `.local`, the server names in connectors and POP/IMAP, and mail domains whose
autodiscover leads to Exchange Online or a web server. Names known only to a load balancer, a reverse proxy or a
client cannot be found this way, and neither can an autodiscover name with an address of its own: add them by hand.

### Coming from win-acme or from certificates installed by hand

1. Run the assistant as above, up to a green overview. Certificates with another main name are not touched.
2. **Switch off the old automation.** For win-acme this is the task `win-acme renew (acme-v02.api.letsencrypt.org)` in
   the Task Scheduler. Left on, it gets its own certificate at some point and binds it in place of this one. The same
   goes for scripts of your own. The overview and a mail remind you as long as a win-acme task is active on one of the
   servers.
3. Certificates with the same main name (`CN=`) are removed after the installation; the summary lists them. If you want
   to keep them, clear the tick under **Advanced**.
4. Connectors that name a certificate with the same main name are moved to the new one. If a connector names a
   certificate with another main name, change it yourself, or choose the names so that the first one stays the same.

### On the command line: first run

On an Exchange mailbox server, in an elevated PowerShell:

```powershell
.\Invoke-AcmeExchangeCert.ps1 -Setup            # preparation, installs nothing
.\Invoke-AcmeExchangeCert.ps1 -Renew -Staging   # optional dry run against the LE staging CA, installs nothing
.\Invoke-AcmeExchangeCert.ps1 -Renew            # issue and install
.\Invoke-AcmeExchangeCert.ps1 -InstallTask      # renew every day by itself
.\Invoke-AcmeExchangeCert.ps1 -Status
```

For the **Azure** provider, the wizard signs you in with a **device code** (sign in from any
device, no browser needed on the server). Use an account that is **Global Administrator** (to
create the app registration) and **Owner** of the subscription that hosts the DNS zone (to create
the custom role and assignment). After setup, none of those rights are needed anymore: the renewal
job uses only the app's certificate credential with TXT-record rights on the zone.

## What it changes

| When | What |
|---|---|
| Setup | Creates the folder `C:\Tools\AcmeExchange` for logs, certificates and backups, `POSHACME_HOME` and `config.json`; for Azure also an app registration, a DNS role with its assignment and a sign-in certificate. The full list is under [What the wizard creates](#what-the-wizard-creates) |
| Get or renew a certificate | Writes a temporary TXT record for validation into your DNS zone and the certificate into `C:\Tools\AcmeExchange\Posh-ACME`. With **Staging** it ends here |
| Install (renewal or PFX import) | On **every configured server**: imports the certificate, assigns the services and runs a short `iisreset`; restarts the transport service if port 25 still presents the old certificate. Moves connectors to the new certificate and **removes superseded certificates** of the same name. Details: [How a renewal is installed](#how-a-renewal-is-installed) |
| PFX mode | Stores the password encrypted and moves installed files from the drop folder to `archive` |
| **Next** on the first page of `AcmeExchange.exe`, or opening the overview | Puts the engine and `lib\` into `C:\Program Files\AcmeExchange`; removed when you close the window, unless a task uses it. The assistant writes `config.draft.json` |
| Create task | Copies the engine and `lib\` to `C:\Program Files\AcmeExchange` and registers a scheduled task that runs from there daily as SYSTEM and installs without asking. A `config.json` next to the script moves to `C:\Tools\AcmeExchange` |
| Every run | Log file, and the event source `AcmeExchangeCert` in the Application log when there is something to report |

Two settings in `config.json` limit this: `Exchange.RemoveOldCertificate` and `Exchange.UpdateConnectors`.
`-Status` only reads. `-Teardown` removes what setup created, see [Complete removal](#complete-removal-fresh-start).

## Result

All configured servers present the new certificate on port 443, and on port 25 if SMTP is selected
(exception: [Default SMTP certificate](#default-smtp-certificate)). The run checks this with real TLS handshakes; if a check fails, it ends with exit code 1 and an error mail.

| Where | What |
|---|---|
| `AcmeExchange.exe`, page **Overview**, or `.\Invoke-AcmeExchangeCert.ps1 -Status` | Certificates in use, days left, connectors, scheduled task |
| `C:\Tools\AcmeExchange\logs\` (button **Log**) | Log of every run |
| `C:\Tools\AcmeExchange\backup\` | The last installed certificates as PFX |
| Mail and event log | Success, errors and expiry warnings, see [Notifications](#notifications) |

## Requirements

* The accounts and access rights listed under [What you need](#what-you-need)
* Outbound HTTPS from the server to Let's Encrypt (`acme-v02.api.letsencrypt.org`) and to the API of your DNS provider
  (for **Azure**: `login.microsoftonline.com`, `management.azure.com`, `graph.microsoft.com`). Nothing has to be
  reachable from outside
* No module installation (Posh-ACME is bundled under `lib/`)

## The window (AcmeExchange.exe)

German or English, following Windows; the link at the bottom left switches.

![Overview with one point that needs attention](images/overview.png)

Once there is a configuration, the window opens with the **overview**. Every server is asked for the certificate it
presents. Points that need you are at the top, with a button that solves them.

| Button | What it does |
|---|---|
| **Renew now** / **Install a new file** | Shows the summary first, then gets a new certificate or installs a PFX file |
| **Settings** | Services, connectors and old certificates (applies from the next renewal on), mail, warning days, warnings about names and win-acme, time of the daily check. **Open assistant** changes certificate source, names, DNS or servers. **Switch off automatic renewal** removes the task |
| **Retry EX02 only** | A server that does not present the new certificate yet gets it. The others are left alone and no further certificate is requested |
| **Certificate details** | All names, issuer and thumbprint per server |
| **Send test mail** | "Handed over" means the mail server took it. Look into the mailbox |
| **Check again**, **Log** | Reads the state again; opens the folder with the log |

![A server could not be reached: what was done and what you can do](images/failure.png)

If something fails, the page says what was changed on the servers and what you can do. **Retry** only touches the
servers that are not finished and does not request a second certificate. The original message is one click away.

- **Names are missing in the certificate:** the overview compares the names Exchange uses
  ([list](#which-names-it-suggests)) with the certificate in use. Tick them in the assistant. A name you leave without a
  tick there is not reported again; the list is in the settings under **Names without a warning**. For connectors,
  POP and IMAP another valid certificate with that service is enough.
- **win-acme is still active:** the task can replace this certificate with its own. Disable it in the Task Scheduler, or
  switch the warning off in the settings if you need the task for something else. It is not shown with PFX files,
  because win-acme may be what creates them. Other servers are asked through WinRM; if that fails, the log says so.
- The assistant works on a draft. Until you press **Set up now** the configuration in use, and with it the nightly
  renewal, stays as it is. One exception: signing in to Azure again replaces the key of the app, so the new one is
  put into use immediately.
- A sign-in to Azure can be cancelled while the window waits for you. An installation cannot: if you close
  the window, the current step continues without it and the following ones, such as creating the task, are left out.
- Everything the window does not show, for example IMAP/POP services or `BackupKeep`, keeps its value.
- The warning days are limited to 14 for Let's Encrypt, because a renewal only starts when about a third of the
  lifetime is left: 30 days of 90, 21 of 64 (new certificates from February 2027), 15 of 45 (from February 2028). A
  higher value in an older configuration keeps working, but it can warn before the regular renewal.
- **Where the files are:** with the first **Next**, or when it opens the overview, the EXE puts the engine and `lib\` into `C:\Program Files\AcmeExchange`, where
  only administrators can write. If no scheduled task uses the folder, it is removed when you close the window. A
  newer EXE updates it, an older one refuses to replace it.
- Without the EXE: `AcmeExchange.ps1` from the ZIP is the same window. It starts the engine next to it.

The EXE is not kept in the repository - the release workflow builds it. To build it yourself, from the repository
root (needs the build-time module `ps2exe`):

```powershell
.\build\Build-ToolExe.ps1 -Tool AcmeExchange
```

## Command line (Invoke-AcmeExchangeCert.ps1)

Started **without a mode**, the engine shows a menu: status (Enter), rehearsal, renew, import a PFX,
create the task, set up. Before it installs anything it lists the servers, the interruption and the
certificates that will be removed, and asks; Enter means No. Without administrative rights it restarts
itself with them. In an unattended session a mode is required: without one the engine stops and changes
nothing. With a mode it runs without that question, as the scheduled task does.

Settings come from `-ConfigPath`, else from `config.json` next to the script, else from
`C:\Tools\AcmeExchange\config.json`, where the window keeps them. Every run logs the file in use.

The engine is one script with these modes:

| Mode           | What it does |
|----------------|--------------|
| `-Setup`       | Interactive, re-runnable wizard - **preparation only**. For **Azure**: creates an Entra app registration with a **certificate credential (no secret)** and a least-privilege **DNS TXT Contributor** role scoped to your DNS zone(s); for the other providers it only prepares Exchange and config. Collects Exchange and mail settings and writes `config.json`. It does **not** issue a certificate or register the task - that is `-Renew` and `-InstallTask`. |
| `-DnsOnly`     | With `-Setup`: prepares the DNS/cloud side and writes `config.json` only (for **Azure** the app registration, certificate credential and DNS role), then stops **before** the Exchange and mail questions. Lets whoever holds the cloud rights do that part; the Exchange settings are added later with `-Setup` again. |
| `-Renew`       | Runs daily as SYSTEM. Renews when due (Posh-ACME `Submit-Renewal`), or at once if names or DNS provider in the configuration have changed, installs on all configured Exchange servers, verifies with real TLS handshakes, updates connector `TlsCertificateName`, removes the superseded certificate, sends a success mail. Otherwise checks expiry and warns. |
| `-ForceRenew`  | Force a new certificate now (also re-installs everywhere). |
| `-PlanOnly`    | With `-Renew`, `-ForceRenew` or `-ImportPfx`: only shows whether a new certificate is needed, on which servers it will be installed and which old ones will be removed. |
| `-SkipInstall` | With `-Renew`, `-ForceRenew` or `-ImportPfx`: gets or checks the certificate, but installs it on no server. |
| `-Events`      | With any mode: additional lines `EVENT:{json}` for programs, the window uses them. |
| `-ImportPfx`   | **Install a PFX issued elsewhere - no ACME, no DNS, no Azure.** Takes `-PfxPath`, or the newest `*.pfx` in the drop folder, and runs the exact same deployment pipeline as `-Renew`. With `-PlanOnly` it only checks the file and prints what would change (one line of JSON after `PLAN:`). Unattended: the password comes from `-SetPfxPassword`. See [Importing a PFX instead of using ACME](#importing-a-pfx-instead-of-using-acme). |
| `-SetPfxPassword` | Store the PFX password once, DPAPI-encrypted for this machine, so the SYSTEM task can read it without a prompt. |
| `-Discover`    | Lists servers, names and certificates in use and the DNS provider. Reads only, needs no configuration. |
| `-Status`      | Presented certificates per server (probe) vs. Exchange metadata, names missing in the certificate, active win-acme tasks, connectors, order state, task state. |
| `-TestMail`    | Send a test notification. |
| `-InstallTask` | (Re-)register the scheduled task. |
| `-RemoveTask`  | Remove the scheduled task again - the counterpart to `-InstallTask`. Leaves the certificate on the servers in place. |
| `-Staging`     | Use the Let's Encrypt staging environment (`-Renew -Staging` for a dry run). A staging certificate is **never installed** on a server, not even by the scheduled task. |
| `-Teardown`    | **Remove everything the tool created** for a clean slate: Entra app registration + service principal, the role assignment(s) on the zone(s), the custom role, the local auth certificate, the scheduled task, `POSHACME_HOME`, and the state folder (moved aside as a backup). Needs an interactive admin sign-in; add `-Yes` to skip the prompt. The certificate already bound on the Exchange servers is left in place. |

**Only dependency:** Posh-ACME. For the **Azure** provider, Azure Resource Manager and Microsoft
Graph are called via plain REST during `-Setup` (`Az.Accounts` is only an optional sign-in
fallback, installed for your user when it is needed); the other providers need no Azure access at all, just their DNS API token.

## Importing a PFX instead of using ACME

Not every certificate comes from Let's Encrypt. If yours is issued by a commercial CA, an internal
PKI or another ACME client, `-ImportPfx` deploys it through the **same** pipeline the ACME mode
uses - import, enable, loopback binding, `iisreset`, TLS verification, connector
`TlsCertificateName`, removal of the superseded certificate, backup, notification mail. Nothing
about Azure, DNS or Posh-ACME is touched.

### In the window

1. Choose **Your own PFX file**, pick the file and type its password. The file is checked at once. The password is
   stored encrypted for this computer; it is never written to the log and never appears on a command line.
2. The summary shows certificate, servers and the certificates that will be removed. Until **Install now** nothing
   has changed.
3. The scheduled task is created as well: from then on every new PFX in the drop folder is installed without asking.

### One-time setup on the command line

```powershell
# 1. store the PFX password for this machine (once; the SYSTEM task reads it back)
#    without a config.json it first asks for servers and mail recipients - no Azure sign-in
.\Invoke-AcmeExchangeCert.ps1 -SetPfxPassword          # prompts
#    or, non-interactive:
.\Invoke-AcmeExchangeCert.ps1 -SetPfxPassword -PfxPassword (Read-Host 'pw' -AsSecureString)

# 2. rehearsal: validate the PFX without installing anything
.\Invoke-AcmeExchangeCert.ps1 -ImportPfx -SkipInstall

# 3. real run
.\Invoke-AcmeExchangeCert.ps1 -ImportPfx

# 4. let the daily task watch the drop folder from now on
.\Invoke-AcmeExchangeCert.ps1 -InstallTask
```

### How it works day to day

Drop the new PFX into `<Home>\pfx` (default `C:\Tools\AcmeExchange\pfx`) whenever you have one.
The daily task picks up the newest file, installs it, and moves it to `<Home>\pfx\archive`.
Everything else is automatic - there is no prompt anywhere in the path.

| | |
|---|---|
| **Drop folder** | `<Home>\pfx` - created with SYSTEM + Administrators ACL, the archive alongside it |
| **Password** | `<Home>\pfxpass.dat`, DPAPI machine scope, same ACL, useless on another machine |
| **Same password every time** | The stored password must match the PFX. Changing the export password means re-running `-SetPfxPassword`. |
| **Idempotent** | A certificate already presented by every configured server is **not** reinstalled - so the daily run does not trigger `iisreset` over and over. |
| **`-PfxPath`** | Installs one specific file and leaves it where it is (no archiving). |

### What is refused before anything is installed

- wrong password, or a file that is not a PFX
- no private key in the file
- expired, or not yet valid
- **incomplete chain** - a PFX without its intermediate would bind fine in Exchange but be rejected
  by clients. An untrusted root (internal CA) or an unreachable CRL is only logged, not refused.

### Honest limits

- **Local administrators can decrypt the password file.** DPAPI machine scope protects it against
  other users and against copying it to another machine, not against someone who is already admin
  on this one - who could export the private key from the certificate store anyway
  (`PrivateKeyExportable` is on by default). If that matters, keep the PFX off this machine and run
  `-ImportPfx -PfxPath` manually with the file on removable media.
- **No expiry automation.** The tool cannot renew a certificate it did not issue. It warns by mail
  before expiry (`Notify.WarnDaysBeforeExpiry`), but producing the new PFX stays your job.
- **`-Setup` is not needed** for this mode. `-SetPfxPassword` and `-ImportPfx` ask for the few settings
  if there is no `config.json` yet. Only `Exchange`, `Notify`, `Pfx`, `Paths` and `Task` are used.

### Tests

`tests\Test-PfxMode.ps1` covers this mode without touching an Exchange server (everything that
would talk to Exchange is stubbed). `-Mutate` additionally removes each guard from a copy of the
script and checks that the matching test then fails - a test that still passes proves nothing.

```powershell
.\tests\Test-PfxMode.ps1 -Mutate
```

## DNS providers

The provider is chosen in `Acme.DnsProvider` (in the window: page **DNS**). DNS-01
validation itself is done by Posh-ACME.

| Provider | `-Setup` does | Credentials |
|----------|---------------|-------------|
| **Azure** (default) | Full cloud bootstrap: app registration, non-exportable auth certificate, custom `DNS TXT Contributor` role scoped to the zone. | none stored - certificate credential only |
| **Cloudflare** | Prepares Exchange + config only; you create the DNS API token. | API token |
| **Route 53** | Prepares Exchange + config only. | access key + secret key |
| **GoDaddy** | Prepares Exchange + config only. | key + secret |
| **DigitalOcean** | Prepares Exchange + config only. | API token |
| **IONOS** | Prepares Exchange + config only; create the key at developer.hosting.ionos.de (DNS API). | key prefix + secret |

`tests\Test-DnsProviders.ps1` checks every entry against the bundled Posh-ACME plugin (field names,
mandatory parameters, secret vs. plain) and against this table - a new provider is one entry in
`Get-DnsProviders` plus one row here.

For the non-Azure providers, only the **non-secret** arguments are stored in `config.json`
(`Acme.DnsPluginArgs`); the **secret** (token / secret key) is handed to the engine once and then
kept **encrypted by Posh-ACME** in its store - it never lands in `config.json`. In the window you type
it on the page **DNS**; on the command line the
engine reads secrets for that run from a JSON file pointed to by the `ACME_PLUGIN_SECRETS`
environment variable (the window does this for you).

The secret is encrypted with a per-account AES key in the Posh-ACME home (ACL: SYSTEM +
Administrators), not with the user's DPAPI key - so the admin who enters it in the window and the
SYSTEM renewal task can both use it. Accounts created by older versions are switched over on the
next `-Renew` run by that admin. Later runs merge new arguments over the stored ones, so a
renewal never drops the secret. `tests\Test-PluginEncryption.ps1` checks both.

## What the wizard creates

This is the **Azure** provider. The other providers create nothing in the cloud - you supply a DNS
API token instead (see [DNS providers](#dns-providers)).

| Where | What | Why |
|-------|------|-----|
| Entra ID | App registration `ACME-DNS-<zone>` + service principal | Identity for DNS-01 validation |
| Local machine store | Self-signed auth certificate `CN=ACME-DNS-<zone>`, legacy CSP (Microsoft Enhanced RSA and AES), **non-exportable**, 3 years | Credential for the app. No secret exists anywhere. |
| Azure RBAC | Custom role `DNS TXT Contributor` (`dnsZones/read`, `dnsZones/TXT/*`) | Least privilege |
| Azure RBAC | Assignment of that role to the app **on the DNS zone** (not the RG or subscription) | Least privilege |
| `C:\Tools\AcmeExchange\` | `Posh-ACME\` state (account, order, private key), `logs\`, `backup\` | ACL restricted to SYSTEM + Administrators |
| Machine env | `POSHACME_HOME` | SYSTEM task and interactive admins share the same state |
| `C:\Program Files\AcmeExchange\` | Engine and `lib\` for the task, written by the EXE and by `-InstallTask` | Only administrators can write there; independent of the download |
| Task Scheduler | `ACME Exchange Certificate Renewal`, SYSTEM, daily 03:00 + random delay | Unattended renewal |
| `config.json` | Everything above, **no secrets** | Re-runnable setup |

Everything is idempotent: re-running `-Setup` finds existing resources by name and reuses them.

**Auth-certificate renewal.** The 3-year auth certificate cannot be rotated unattended (the renewal
job runs as SYSTEM with only DNS rights, no Graph permission to change the app registration). The
daily job checks it and, from `Azure.AuthCertWarnDays` days before expiry (default 60) - or if the
certificate is missing - sends a warning mail (event 9003, at most one per week). Re-running
`-Setup` then creates and registers a fresh certificate and replaces the old key; Step 1 reuses the
existing certificate only while more than 90 days remain, so a re-run inside that window rotates it.

## How a renewal is installed

The install pipeline follows the Exchange-native path and verifies the result with real handshakes:

```
Submit-Renewal                      (Posh-ACME renews only inside the renewal window)
└─ new certificate
   for each server (local first):
     0. already presents the certificate, all services assigned?  -> next server, no iisreset
     1. Import-ExchangeCertificate -Server X -FileData ...   (works remotely, no WinRM)
     2. Enable-ExchangeCertificate  -Server X -Services IIS,SMTP -Force
        -> this is the step that grants NETWORK SERVICE read access to the private key
           (Transport runs as Network Service; "could not load the certificate ..." otherwise)
        -> -Force also makes the certificate the internal transport certificate (Exchange
           default behaviour; see "Default SMTP certificate" to switch it off). Expect event 12017 "internal transport certificate
           will expire soon" with 90-day certificates; the renewal job keeps it from expiring.
     3. manual 127.0.0.1:443 http.sys binding updated if one exists
     4. iisreset X /noforce                                   (remote via RPC)
     5. verify: SslStream against :443 and STARTTLS against :25 must present the new thumbprint
        - SMTP still stale?  -> restart MSExchangeTransport once, re-check
        - HTTPS fails?       -> fallback: remove, re-import with Import-PfxCertificate, which
                                creates the key anew (WinRM needed for remote servers), re-check
   connectors: every Send/Receive connector whose TlsCertificateName ends with <S>CN=<domain>
               is rewritten to "<I><new issuer><S><subject>"
   remove superseded certificates with the same subject (never self-signed ones)
     - Remove-ExchangeCertificate refuses while a send connector references the issuer and
       subject of the certificate being removed; such a connector is pointed to the new
       certificate first, then the script waits for AD replication. References are never cleared
   backup PFX (last N kept), event log 9000, success mail
any failure -> event log 9001, error mail, exit 1; no old certificate is removed if installing fails,
               servers that were already done keep the new one and are skipped by the next run
```

### Default SMTP certificate

Exchange servers encrypt mail between each other with the default SMTP certificate (internal transport
certificate). By default each new certificate takes over this role. Microsoft considers the self-signed
one sufficient: *"Typically, you don't need to replace the default certificate with a certificate from a
commercial CA for the purpose of encrypting internal SMTP traffic."*
([Enable-ExchangeCertificate](https://learn.microsoft.com/powershell/module/exchangepowershell/enable-exchangecertificate))

Set `Exchange.KeepDefaultSmtpCertificate` to `true` in `config.json`, tick **Leave the default SMTP
certificate unchanged** under **Advanced**, or answer Yes in `-Setup`, and `-Renew` and `-ImportPfx` leave that
role alone. Without the entry, also in older config files, the behaviour is unchanged. With it:

- The new certificate still gets SMTP and the right to read its key. Exchange is asked **without**
  `-Force` in a place where nobody can answer its question about overwriting, so the default stays.
- The default is read from AD before and after. Should it have changed anyway, it is set back.
- An old certificate that still is the default is not removed.
- Connectors without a `TlsCertificateName` may keep presenting the default on port 25. That is not
  reported as an error. Hybrid connectors name their certificate and use the new one.
- Nobody renews the default for you. If it is not a long-lived self-signed one, log and mail say so. Move
  the role once with `Repair-ExchangeSmtpCertificate.ps1 -RestoreSelfSignedDefault`
  ([ExchangeCertFix](../ExchangeCertFix/)).

### Why the connector step matters

Let's Encrypt rotates intermediate CAs (R10/R11 -> R12/R13 -> ...). Exchange stores the
**issuer** in `TlsCertificateName`. After a renewal with a new intermediate, a hybrid
send connector still pointing at the old issuer fails TLS silently; the
`Transport.ServerCertMismatch` monitor turns unhealthy and mail to Exchange Online queues.
The script rewrites those references on every renewal.

### Why Import-/Enable-ExchangeCertificate and not Import-PfxCertificate

Observed behaviour on Exchange 2019 CU15:

* `Import-ExchangeCertificate` honours the key provider stored in the PFX; a PFX without
  Microsoft provider attributes (Posh-ACME, OpenSSL, certbot) lands in the legacy CSP
  *Microsoft Enhanced Cryptographic Provider v1.0*. That is fine for Schannel - a TLS 1.3
  handshake with such a key works.
* `Import-ExchangeCertificate` does **not** set the private-key ACL. `Enable-ExchangeCertificate
  -Services SMTP` does (NETWORK SERVICE read). Importing via MMC or `Import-PfxCertificate`
  and then binding in IIS Manager skips that step - the classic "Exchange could not load the
  certificate from the personal store" failure.
* The handshake verification plus the KSP fallback exist because a corrupted key object can
  still slip through; re-creating the key heals it. A PFX without provider attributes then lands in
  the CNG Key Storage Provider; a PFX that names a provider (possible with `-ImportPfx`) stays in
  that one. The PFX password is passed as a SecureString, never on a command line.

## If something goes wrong

The window explains the cause and has the original message one click away. Log: `C:\Tools\AcmeExchange\logs\`.

| Message or symptom | Cause and what to do |
|---|---|
| `too many certificates`, `rateLimited` | Let's Encrypt issues at most 5 certificates per week for the same names. The message names the time from which it works again. Until then test with **Rehearsal** (`-Renew -Staging`), it does not count |
| `CAA record ... prevents issuance` | Your zone allows other CAs only. Add a CAA record `0 issue "letsencrypt.org"`, for star names also `0 issuewild "letsencrypt.org"` if there are `issuewild` records |
| `AuthorizationFailed`, `Insufficient privileges` | The account lacks a role: Global Administrator **and** Owner of the subscription, see [Requirements](#requirements). Eligible roles (PIM) have to be active |
| `No Azure DNS zone found` | The zone is in a subscription the account cannot see, or it is not hosted in Azure. `Resolve-DnsName contoso.com -Type NS` shows the name servers in charge |
| `NXDOMAIN`, `No TXT record found` | Let's Encrypt asks the public name servers. Check that the chosen provider hosts the public zone, not only an internal one of the same name |
| `Names already covered by a star name` | `*.contoso.com` and `mail.contoso.com` cannot be in one certificate. Remove the single name; `contoso.com` itself and `a.b.contoso.com` are not covered by the star |
| `remote name could not be resolved`, `Unable to connect` | Firewall or proxy. The scheduled task runs as SYSTEM and does not use the proxy settings of your account. For SYSTEM: `bitsadmin /util /setieproxy localsystem MANUAL_PROXY proxy.contoso.com:8080 "<local>"` |
| A server was switched off | The others get the certificate. Connectors and old certificates are left until every server is done. Start the server, then **Retry**, or wait for the daily check |
| Certificate changes back after some days | Another program still renews, see [Coming from win-acme](#coming-from-win-acme-or-from-certificates-installed-by-hand) |

## Multi-server

List all mailbox servers in `Exchange.Servers`. The script runs on one of them (the one with the
scheduled task) and manages the others through `-Server` parameters of the Exchange cmdlets and
remote `iisreset`, which need **no WinRM**. WinRM is only needed for the optional loopback
binding, the KSP fallback and the look for win-acme tasks; if it is not reachable the script logs a warning and
continues.

Running as SYSTEM works remotely because the computer account of an Exchange server is a member
of *Exchange Trusted Subsystem*, which is a local administrator on every Exchange server and has
write access to the Exchange configuration in AD.

## Notifications

Plain SMTP (`System.Net.Mail`), default `localhost:25` anonymous, which Exchange accepts for
recipients in accepted domains. External recipients need a relay connector or authentication.

| Event | Mail | Event log (Application, source `AcmeExchangeCert`) |
|-------|------|------|
| Successful renewal | yes (`Notify.SendSuccessMail`) | 9000 Information |
| Error during renewal | yes | 9001 Error |
| Presented certificate expires within `WarnDaysBeforeExpiry` or differs from the Exchange configuration, or a server cannot be reached, and no renewal happened. The subject says which; the other servers are checked all the same | yes | 9002 Warning |
| Azure app **auth** certificate expires within `Azure.AuthCertWarnDays` (default 60) or is missing - re-run `-Setup` to rotate it (mail throttled to one per week) | yes | 9003 Warning |
| Exchange uses names that are missing in the certificate (`Notify.IgnoreNames` lists exceptions), or a win-acme task is active on a server (`Notify.WarnOtherRenewals`: `false` switches it off). Checked daily when nothing is renewed; one mail, and another one only when something is added | yes | 9004 Warning |

## Security notes

* No client secret exists. The app authenticates with a non-exportable certificate in the
  machine store; Posh-ACME signs the token request locally.
* The app can only read DNS zones and write TXT records in the configured zone(s).
* `C:\Tools\AcmeExchange\Posh-ACME` contains the ACME account key and the certificate private
  keys in PEM. The wizard restricts the folder to SYSTEM and Administrators; keep it that way.
* `config.json` is safe to commit or share; it holds ids and thumbprints only.
* The first-party bootstrap client id (Azure PowerShell) is only used interactively during
  `-Setup`. If Microsoft restricts device-code sign-in for it, the wizard falls back to
  `Az.Accounts`.

## Bundled dependencies (no module install)

Posh-ACME is shipped inside this tool under `lib/Posh-ACME/` and imported by path, so
**nothing needs to be installed from the PowerShell Gallery** and there is no
per-user vs. AllUsers module problem - the SYSTEM scheduled task uses the same bundled
copy. If the bundle is ever missing, the script falls back to an installed Posh-ACME.
See `THIRD-PARTY-NOTICES.md`.

## Complete removal (fresh start)

To stop the automatic renewal only: **Settings**, **Switch off automatic renewal**. To undo everything and start as if
the tool had never run, in an elevated PowerShell on the server with the task:

```powershell
$engine = 'C:\Program Files\AcmeExchange\Invoke-AcmeExchangeCert.ps1'   # or the one from the ZIP
powershell -ExecutionPolicy Bypass -File $engine -Teardown          # prompts before removing anything
powershell -ExecutionPolicy Bypass -File $engine -Teardown -Yes     # no prompt
```

A script does not delete the folder it runs from: if you started it from `C:\Program Files\AcmeExchange`, delete that
folder yourself afterwards.

It signs you in interactively (Global Administrator / Owner) and removes the Entra app registration
and service principal, the role assignment(s) on the zone(s), the custom role, the local auth
certificate, the scheduled task with `C:\Program Files\AcmeExchange` (see above), and `POSHACME_HOME`, moves the state folder aside as a
timestamped backup and deletes `config.json`. If the Azure part fails, folder and `config.json` stay for another try. The certificate already bound on the Exchange servers is left in place (so TLS
keeps working); a fresh `-Setup` + `-Renew` installs a new one. Non-Azure providers only have the
local parts to remove.

## Third-party code

`lib\Posh-ACME\` contains an unmodified copy of **[Posh-ACME](https://github.com/rmbolger/Posh-ACME)**
by Ryan Bolger, version 4.34.0, so the tool runs on a server without internet access to the
PowerShell Gallery. Posh-ACME is MIT-licensed; its own licence file ships with the copy. Example
hosts, addresses and credentials found inside that folder belong to Posh-ACME's documentation,
not to this repository.

## License

MIT
