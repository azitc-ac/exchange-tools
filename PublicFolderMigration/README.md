# Public Folder to Shared Mailbox Migration (On-Premises Exchange)

Robust PowerShell toolset for migrating Exchange public folder structure and content to shared mailboxes on-premises using EWS Managed API.

## Overview

This project provides two complementary scripts for public folder migration:

- **`Migrate-PublicFolders.ps1`** – Orchestrator script. Orchestrates the end-to-end migration: folder hierarchy creation, item copying, permission migration, and mailflow cutover.
- **`PFmig-Functions.ps1`** – Function library. Provides helpers for EWS connectivity, folder management, item copying, and error handling.

**Key Features:**
- ✅ Interactive public folder and OU selection (with caching)
- ✅ Automatic shared mailbox creation with SMTP provisioning
- ✅ Per-item error handling (one item failure doesn't abort migration)
- ✅ Oversized/corrupt item filtering via `MaxItemSize` (skipped, not failed)
- ✅ Incremental item copying via CSV deduplication log
- ✅ Folder hierarchy and traversal permission management
- ✅ Mail-enabled PF address migration and mailflow cutover
- ✅ Active mailbox access testing with retry logic
- ✅ Robust error classification (auth vs. transient vs. store unavailability)
- ✅ Full transcript logging and CSV report generation
- ✅ PowerShell 5.1 compatible

## Requirements

### Software
- **PowerShell 5.1** or later (on Windows)
- **EWS Managed API 2.2** (Microsoft.Exchange.WebServices.dll)
  - Separate component – **not** installed with Exchange Server by default
  - The old Microsoft download (`details.aspx?id=42951`) has been **retired**; obtain the DLL via **NuGet** (see [Installing the EWS Managed API](#installing-the-ews-managed-api))
- **Windows Integrated Authentication** with Exchange

### Permissions
- **ApplicationImpersonation RBAC role** assigned to running user account
  ```powershell
  New-ManagementRoleAssignment -Role ApplicationImpersonation -User <domain\username>
  ```
  (RBAC cache can take ~15 minutes to propagate)
- Read access to source public folders
- Mailbox creation rights in target OU

### Environment
- Exchange 2013 SP1 or later (on-premises)
- Running on Exchange server or with Management Tools installed

## Installation

```powershell
git clone https://github.com/azitc-ac/exchange-tools.git
cd exchange-tools\PublicFolderMigration
```

Then install the EWS Managed API (see below).

## Installing the EWS Managed API

The Microsoft download page for the EWS Managed API 2.2 MSI has been retired. The assembly is now distributed via **NuGet** (`Microsoft.Exchange.WebServices`, v2.2.0).

The script's loader (`Load-EWSManagedAPI`) searches for `Microsoft.Exchange.WebServices.dll` in this order:
1. Explicit path passed to the function (`-DllPath`)
2. Environment variable `EWS_MANAGED_API_DLL`
3. **Next to the scripts** (script folder)
4. A **`lib`** subfolder next to the scripts
5. Legacy MSI install (registry `HKLM\SOFTWARE\Microsoft\Exchange\Web Services`)

So the simplest setup is: get the DLL via NuGet and drop it into the repo's `lib` folder.

### Option A – `nuget.exe` (no admin rights needed)
```powershell
# Download nuget.exe if you don't have it: https://www.nuget.org/downloads
.\nuget.exe install Microsoft.Exchange.WebServices -Version 2.2.0 -OutputDirectory .\packages

# Copy the DLL into a lib folder next to the scripts
New-Item -ItemType Directory -Force -Path .\lib | Out-Null
Copy-Item .\packages\Microsoft.Exchange.WebServices.2.2.0\lib\40\Microsoft.Exchange.WebServices.dll .\lib\
```

### Option B – PowerShell `Install-Package` (PackageManagement)
```powershell
# Register the NuGet source once if needed:
# Register-PackageSource -Name nuget.org -Location https://api.nuget.org/v3/index.json -ProviderName NuGet

Install-Package Microsoft.Exchange.WebServices -RequiredVersion 2.2.0 -Source nuget.org -Scope CurrentUser -Force

# Locate and copy the DLL into the lib folder
$pkg = (Get-Package Microsoft.Exchange.WebServices).Source | Split-Path
New-Item -ItemType Directory -Force -Path .\lib | Out-Null
Copy-Item (Join-Path $pkg 'lib\40\Microsoft.Exchange.WebServices.dll') .\lib\
```

### Option C – point to an existing DLL
If the DLL already exists somewhere on the machine (e.g. an old MSI install or another app):
```powershell
$env:EWS_MANAGED_API_DLL = 'C:\Path\To\Microsoft.Exchange.WebServices.dll'
```

> **Important – unblock the DLL.** A DLL downloaded from the internet (NuGet) is marked as blocked by Windows and .NET will refuse to load it. Clear the mark of the web:
> ```powershell
> Unblock-File .\lib\Microsoft.Exchange.WebServices.dll
> ```

### Verify it loads
```powershell
. .\PFmig-Functions.ps1
Load-EWSManagedAPI -Verbose
# -> "EWS Managed API loaded from: ...\lib\Microsoft.Exchange.WebServices.dll"
```

## Usage

### Basic (Interactive)
```powershell
.\Migrate-PublicFolders.ps1
```
Prompts for folder selection, mailbox name, and target OU.

### With Mailflow Cutover
```powershell
.\Migrate-PublicFolders.ps1 -CutoverMailflow
```
Disables each mail-enabled PF and moves its addresses to the target mailbox right away. Addresses the
mailbox already has are kept. The folder's internal Exchange address (LegacyExchangeDN) is added as an X500
address, so that replies to old internal mails still arrive. Before a folder is changed, its addresses are written to
`PFMig_<timestamp>_addresses.csv`. The mailbox is read back afterwards; if an address is missing or the
run is interrupted with Ctrl+C, the folder gets its addresses back and the run stops before the next folder.

Exchange does not accept an address that another recipient still has, so the folder must be disabled first.
Between the two steps the addresses belong to no one, normally for seconds. Run the cutover at a quiet time.

### Undo a Cutover
```powershell
.\Migrate-PublicFolders.ps1 -RollbackCutover .\PFMig_<timestamp>_addresses.csv -WhatIf
.\Migrate-PublicFolders.ps1 -RollbackCutover .\PFMig_<timestamp>_addresses.csv
```
Mail-enables the folders again and takes the addresses back from the mailbox. Also use it if the PowerShell window
was closed or the connection broke during a cutover. It can be repeated. Items and permissions in the mailbox stay.

- Mail that arrived in the mailbox after the cutover stays there.
- Send-As rights and other settings of the mail-enabled folder (e.g. alias, delivery restrictions) are **not** restored.
- Files written by version 1.1.0 do not name the mailbox; add `-TargetMailboxName`.

### Incremental (Skip Already-Copied Items)
```powershell
# Run multiple times; CSV dedup log skips already-copied items
.\Migrate-PublicFolders.ps1
```

### Specific Folder
```powershell
.\Migrate-PublicFolders.ps1 `
  -PublicFolderPath '\Folder1\Folder1.1' `
  -TargetMailboxName 'SharedMBX_Folder1.1' `
  -OUforMBX 'OU=SharedMailboxes,DC=example,DC=com'
```

## Parameters

| Name | Type | Default | Description |
|------|------|---------|-------------|
| PublicFolderPath | string | (OGV select) | Source PF path |
| OUforMBX | string | (OGV select) | OU for shared mailbox (cached) |
| TargetMailboxName | string | (auto-derived) | Mailbox name |
| DoNotCopyItems | switch | false | Folder structure only |
| CopyOnly | switch | false | Skip permissions |
| CutoverMailflow | switch | false | Disable PF, assign addresses |
| RollbackCutover | string | (none) | Address file of a cutover; gives the folders their addresses back and ends, see [Undo a Cutover](#undo-a-cutover) |
| PermissionMode | string | FullMailbox | `FullMailbox`: FullAccess for everyone who has Owner, PublishingEditor or Editor (or the same single rights) on **every** migrated folder; all others keep their rights per folder. `FolderACL`: rights per folder for everyone |
| Url | string | https://COMPUTERNAME/EWS/Exchange.asmx | Explicit EWS endpoint (defaults to local server) |
| AutodiscoverUrl | string | (auto-derive) | Explicit Autodiscover URL |
| AdditionalAdminSam | string | (none) | Additional Owner |
| MaxItemSize | long | 10MB | Items larger than this are skipped (logged as oversized) and do not abort the run |
| PassThru | switch | false | Return an object with the outcome (`Status`: OK, Incomplete, Preview or Cancelled, and the counters) |
| SkipCertificateCheck | switch | false | Accept an invalid (e.g. self-signed) server certificate – for the Exchange host only, see [Certificate validation](#certificate-validation) |

## Certificate validation

> **Behavior change in 1.1.0:** self-signed Exchange certificates now need `-SkipCertificateCheck`.
> Up to 1.0.0 the script switched certificate validation off for the whole PowerShell process on every run.

The server certificate is validated by default. Certificates issued by an internal CA that the server trusts
(e.g. AD CS on domain-joined machines) keep working without any switch. If the run stops with
*"The server certificate of the Exchange server is not trusted"*, run again with `-SkipCertificateCheck`:

```powershell
.\Migrate-PublicFolders.ps1 -PublicFolderPath '\Projects' -SkipCertificateCheck
.\Migrate-PublicFolders-BatchLevel1.ps1 -SkipCertificateCheck
```

The exception applies **only** to the Exchange host(s) used for EWS (the `-Url` host, `localhost`, the
local computer name and FQDN, and a host returned by Autodiscover). Every other connection made from the same
session – for example to Microsoft sign-in endpoints – is still validated, and the previous setting is restored
when the script ends, also after an error.

## Handling Oversized / Corrupt Items

Large or corrupt items can cause EWS `Copy()` to fail with **"Fehler beim Verschiebungs- oder Kopiervorgang"** ("Error during the move or copy operation"). To prevent these from aborting the run, the script pre-checks each item's size:

- Items larger than `-MaxItemSize` (default **10 MB**) are **skipped** and counted as *oversized* (not as failures).
- The next run checks them again, so a higher `-MaxItemSize` takes effect.
- Items that still fail to copy (e.g. genuinely corrupt) are listed in `PFMig_<timestamp>_failed.csv` and tried again by the next run.

**Raise or lower the threshold** as needed:
```powershell
# Allow items up to 20 MB
.\Migrate-PublicFolders.ps1 -PublicFolderPath '\Projects' -MaxItemSize 20MB
```

After the run, review which items were skipped:
```powershell
Import-Csv .\PFMig_<timestamp>_oversized.csv | Format-Table Subject, Size
Import-Csv .\PFMig_<timestamp>_failed.csv   | Format-Table Subject, ErrorMessage
```

## Output

- **Console:** Concise status with per-folder item counts (copied / skipped / oversized / failed)
- **Transcript:** `PFMig_<timestamp>.log` – full details
- **Report:** `PFMig_<timestamp>_report.csv` – status per folder
- **Oversized Report:** `PFMig_<timestamp>_oversized.csv` – items skipped for exceeding `MaxItemSize`
- **Failed Report:** `PFMig_<timestamp>_failed.csv` – items that could not be copied, with error message
- **Copy log:** `PFMig_copied_<mailbox-guid>.csv` in the script folder – the items already copied. Keep it until the
  migration is finished, otherwise the next run copies everything again. Logs of version 1.1.0 and older
  (`<mailbox-smtp>.csv`) are still read. They can contain failed items without a mark; to retry those, delete their
  rows using the UIDs in `PFMig_<timestamp>_failed.csv`

## Permissions on parent folders

Outlook only shows a folder when all folders above it are visible. The script therefore gives `Default` the right
`FolderVisible` on the parent folders if it has no visible role there. Everyone sees the folder names, not the items.

## Troubleshooting

### EWS connection failed
```powershell
.\Migrate-PublicFolders.ps1 -Url 'https://localhost/EWS/Exchange.asmx'
```

### ApplicationImpersonation denied (401)
```powershell
New-ManagementRoleAssignment -Role ApplicationImpersonation -User "$env:USERDOMAIN\$env:USERNAME"
# Wait ~15 minutes
```

### Quick Check: Verify ApplicationImpersonation Works
Before running a full migration, verify that ApplicationImpersonation is functioning:

```powershell
# Load EWS Managed API (adjust path to where you placed the DLL, e.g. .\lib\)
Add-Type -Path '.\lib\Microsoft.Exchange.WebServices.dll'

# Connect to EWS with default credentials (Windows Integrated Auth)
$service = New-Object Microsoft.Exchange.WebServices.Data.ExchangeService([Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2013_SP1)
$service.UseDefaultCredentials = $true
$service.Url = [System.Uri]'https://localhost/EWS/Exchange.asmx'

# Test impersonation: try to access target mailbox folder
try {
    $rootId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
        [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, 
        'target-mailbox@domain.com'  # Replace with target mailbox SMTP
    )
    [void][Microsoft.Exchange.WebServices.Data.Folder]::Bind($service, $rootId)
    Write-Host "✅ ApplicationImpersonation is working!" -ForegroundColor Green
} catch {
    Write-Host "❌ ApplicationImpersonation failed: $($_.Exception.Message)" -ForegroundColor Red
    exit 1
}
```

If this fails with `401 Unauthorized`, the RBAC role assignment hasn't propagated yet or the user doesn't have the role. Wait 15 minutes and retry.

### Mailbox Store temporarily unavailable
- Wait 2–5 minutes
- Re-run script (uses existing mailbox, retries access)
- Check service health:
  ```powershell
  Get-Service MSExchangeIS | Format-Table Name, Status
  Get-MailboxDatabase -Status | Format-Table Name, Mounted
  ```

### No items copied
1. Check source permissions
2. Verify source folder not empty: `Get-PublicFolder <path> -ResultSize Unlimited | Get-PublicFolderItem`
3. Check the copy log: `PFMig_copied_<mailbox-guid>.csv`

### "Fehler beim Verschiebungs- oder Kopiervorgang" (Error during move/copy)
Usually caused by items that are too large or corrupt for EWS `Copy()`.
- The script skips items above `-MaxItemSize` (default 10 MB) automatically – see [Handling Oversized / Corrupt Items](#handling-oversized--corrupt-items).
- If many items still fail, lower the threshold or inspect `PFMig_<timestamp>_failed.csv`.
  ```powershell
  .\Migrate-PublicFolders.ps1 -PublicFolderPath '\YourFolder' -MaxItemSize 5MB
  ```

## Architecture

**Two separate scripts:**
- `PFmig-Functions.ps1` – Pure helpers (EWS, folders, items, error handling)
- `Migrate-PublicFolders.ps1` – Orchestration only (preflight, mailbox, permissions, reports)

**Error handling:**
- **Auth failures** → Fail fast with diagnostic hints
- **Transient errors** → Retry with backoff
- **Per-item failures** → Log warning, skip item, continue

**Two EWS connections:**
- `$service` – PF access (with routing headers)
- `$targetService` – Mailbox access (with impersonation)

## Known Limitations

1. **Exchange on a domain controller:** mailbox store provisioning is often delayed (configuration not supported by Microsoft); the script retries access, a re-run continues with the existing mailbox
2. **Certificate exception per process:** the EWS Managed API has no per-request certificate hook, so `-SkipCertificateCheck` uses the process-wide callback, restricted to the Exchange host and reset at the end; a TLS connection to that host that is already open stays reusable within the same session
3. **No hierarchy-only:** Parent folders must be migrated first

## License

[MIT](LICENSE)

## Authors

- **Glen Scales** – Original EWS migration scripts
- **Alexander Zarenko** – robustness, English translation, documentation

---

**Version:** 2.0 (Refactored, English, Production-Ready)  
**Updated:** 2026-06-16
