# Public Folder to Shared Mailbox Migration (On-Premises Exchange)

Copies public folders of an on-premises Exchange organization with items and permissions into shared mailboxes. It can be
repeated for new items, switches the mail flow of the folders to the mailbox when you are ready, and can undo that switch.

![Window after a copy run: folder tree, target mailboxes, settings and summary](images/window.png)

## Getting started

```powershell
.\Start-PublicFolderMigration.ps1        # window
.\Migrate-PublicFolders.ps1              # asks in the console
.\Migrate-PublicFolders.ps1 -PublicFolderPath '\Projects' -TargetMailboxName 'PF_Projects' -WhatIf
```
Run it in Windows PowerShell on an Exchange server. Start with the preview: it changes nothing in Exchange and shows what
would be copied. Get the files from the [release](https://github.com/azitc-ac/exchange-tools/releases) or with git:

```powershell
git clone https://github.com/azitc-ac/exchange-tools.git
cd exchange-tools\PublicFolderMigration
```

### Window
```powershell
.\Start-PublicFolderMigration.ps1
```
Choose the task (preview, copy, switch mail flow, undo a switch), check one or more folders in the tree and adjust the
target mailboxes, OU, EWS address, size limit and permissions. The command for these settings is always visible and can
be copied.

- Before a change the plan shows number and size of the items. **Cancel** is preselected; **Preview only** runs the same
  command with `-WhatIf`. Switching the mail flow also asks for the name of the mailbox.
- Each folder is migrated by `Migrate-PublicFolders.ps1` in a process of its own, one after the other. The log appears
  while it runs.
- **Stop run** ends a copy after the current item and leaves out the remaining folders. The next run continues there.
  Moving the addresses of a folder is never interrupted halfway.
- At the end the window shows a summary; **Open reports** opens the folder with logs and CSV files.

### Basic (Interactive)
```powershell
.\Migrate-PublicFolders.ps1
```
Without parameters the script asks what to do (preview, copy, switch mail flow, undo a switch), then for the folder,
the mailbox name and, for a new mailbox, the OU. It shows the plan and copies only after you confirm. The command for
the next time is printed. Switching mail flow and undoing it are only previewed here; run the printed command to do it.

With parameters nothing is confirmed. A run without anyone to answer stops and names the missing parameter.
Folder list, mailbox access and certificate are checked before the mailbox is created.

### All Top-Level Folders
```powershell
.\Migrate-PublicFolders-BatchLevel1.ps1
.\Migrate-PublicFolders-BatchLevel1.ps1 -PublicFolderPath '\Sales','\HR' -OUforMBX 'OU=Shared,DC=contoso,DC=com'
```
Without parameters you choose the folders from a list and confirm the plan. The OU is asked once for the whole batch.
With `-Confirm`, a folder answered with No is skipped. An unattended run without `-PublicFolderPath` takes all folders.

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

## What it changes

The public folders are only read, except when you switch the mail flow. `-WhatIf` changes nothing in Exchange.

| Where | What |
|---|---|
| Active Directory / Exchange | Creates the shared mailbox if it does not exist and gives your account FullAccess to it |
| Target mailbox | Creates the folders and copies the items. Items stay in the public folders |
| Permissions of the mailbox | Transfers FullAccess, folder permissions and Send-As, unless you use `-CopyOnly`. Makes parent folders visible for everyone, see [Permissions on parent folders](#permissions-on-parent-folders) |
| Mail flow, only with `-CutoverMailflow` | Mail-disables the public folders, moves their addresses to the mailbox, sets its primary address and switches off its e-mail address policy. `-RollbackCutover` gives the folders their addresses back |
| Script folder | Log, CSV reports, the list of copied items and the chosen OU (`PFMig.OU.config`). If the EWS Managed API is missing, its DLL in `lib` after you agree |

## Result

- **Console:** Concise status with per-folder item counts (copied / skipped / oversized / failed)
- **Transcript:** `PFMig_<timestamp>.log` – full details
- **Report:** `PFMig_<timestamp>_report.csv` – status per folder
- **Oversized Report:** `PFMig_<timestamp>_oversized.csv` – items skipped for exceeding `MaxItemSize`
- **Failed Report:** `PFMig_<timestamp>_failed.csv` – items that could not be copied, with error message
- **Copy log:** `PFMig_copied_<mailbox-guid>.csv` in the script folder – the items already copied. Keep it until the
  migration is finished, otherwise the next run copies everything again. Logs of version 1.1.0 and older
  (`<mailbox-smtp>.csv`) are still read. They can contain failed items without a mark; to retry those, delete their
  rows using the UIDs in `PFMig_<timestamp>_failed.csv`

## Requirements

### Software
- **Windows PowerShell 5.1** – PowerShell 7 cannot load the Exchange snap-in
- **EWS Managed API 2.2** (Microsoft.Exchange.WebServices.dll)
  - Every Exchange server has it in its `Bin` folder, the script finds it there
  - Elsewhere the script offers to download it, see [EWS Managed API](#ews-managed-api)
- **Windows Integrated Authentication** with Exchange

### Permissions
- **ApplicationImpersonation RBAC role** assigned to running user account
  ```powershell
  New-ManagementRoleAssignment -Name 'PFMig-Impersonation' -Role ApplicationImpersonation -User <domain\username>
  ```
  (RBAC cache can take ~15 minutes to propagate)
- Read access to source public folders
- Mailbox creation rights in target OU
- **An on-premises mailbox for the running account** - the script reaches EWS through that mailbox; without one even the preview stops with 'Admin mailbox not found'

### Environment
- Exchange 2013 SP1 or later (on-premises)
- Running on Exchange server or with Management Tools installed

## EWS Managed API

On an Exchange server there is nothing to do. The script looks for `Microsoft.Exchange.WebServices.dll` in this order:
1. Explicit path passed to `Load-EWSManagedAPI` (`-DllPath`)
2. Environment variable `EWS_MANAGED_API_DLL`
3. Next to the scripts and in the `lib` subfolder
4. Legacy MSI install (registry `HKLM\SOFTWARE\Microsoft\Exchange\Web Services`)
5. `Bin` folder of the Exchange server

If it is missing, the script asks whether to download the official package `Microsoft.Exchange.WebServices` 2.2.0 from
nuget.org to `lib`. The DLL is only used if it has a valid Microsoft signature. An unattended run does not download
anything and stops with a message.

Without internet access, download the package on another computer, open the `.nupkg` as a ZIP file and copy
`lib\40\Microsoft.Exchange.WebServices.dll` to `lib` next to the scripts, then:
```powershell
Unblock-File .\lib\Microsoft.Exchange.WebServices.dll
```

### Verify it loads
```powershell
. .\PFmig-Functions.ps1
Load-EWSManagedAPI -Verbose
# -> "EWS Managed API loaded from: ...\lib\Microsoft.Exchange.WebServices.dll"
```

## Overview

This project provides a window, two scripts and their function library for public folder migration:

- **`Start-PublicFolderMigration.ps1`** – Window. Choose folders, see the plan, copy, switch the mail flow, undo. It calls `Migrate-PublicFolders.ps1` and shows the command.
- **`Migrate-PublicFolders.ps1`** – Orchestrator script. Orchestrates the end-to-end migration: folder hierarchy creation, item copying, permission migration, and mailflow cutover.
- **`Migrate-PublicFolders-BatchLevel1.ps1`** – Batch script. Runs the migration once per top-level folder, each into its own mailbox.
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

## Parameters

| Name | Type | Default | Description |
|------|------|---------|-------------|
| PublicFolderPath | string | (OGV select) | Source PF path |
| OUforMBX | string | (OGV select) | OU for shared mailbox (cached) |
| TargetMailboxName | string | (auto-derived) | Mailbox name |
| DoNotCopyItems | switch | false | Folder structure only |
| CopyOnly | switch | false | Folders and items only: the permissions of the public folders are not transferred. On a new mailbox your own account still gets FullAccess |
| CutoverMailflow | switch | false | Disable PF, assign addresses |
| RollbackCutover | string | (none) | Address file of a cutover; gives the folders their addresses back and ends, see [Undo a Cutover](#undo-a-cutover) |
| PermissionMode | string | FullMailbox | `FullMailbox`: FullAccess for everyone who has Owner, PublishingEditor or Editor (or the same single rights) on **every** migrated folder; all others keep their rights per folder. `FolderACL`: rights per folder for everyone |
| Url | string | (first that answers) | EWS endpoint. Without it the script tries the local server by short name and FQDN, then the internal URLs from Exchange |
| AutodiscoverUrl | string | (auto-derive) | Explicit Autodiscover URL |
| AdditionalAdminSam | string | (none) | Additional Owner |
| MaxItemSize | long | 48MB | Items larger than this are skipped (logged as oversized) and do not abort the run |
| PassThru | switch | false | Return an object with the outcome (`Status`: OK, Incomplete, Preview, Stopped or Cancelled, and the counters) |
| SkipCertificateCheck | switch | false | Accept an invalid (e.g. self-signed) server certificate – for the Exchange host only, see [Certificate validation](#certificate-validation) |

## Certificate validation

> **Behavior change in 1.1.0:** self-signed Exchange certificates now need `-SkipCertificateCheck`.
> Up to 1.0.0 the script switched certificate validation off for the whole PowerShell process on every run.

The server certificate is validated by default. Certificates issued by an internal CA that the server trusts
(e.g. AD CS on domain-joined machines) keep working without any switch. If the run stops with
*"The server certificate of the Exchange server is not trusted"*, use `-Url` with a name that is in the certificate, or run again with `-SkipCertificateCheck`:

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

- Items larger than `-MaxItemSize` (default **48 MB**) are **skipped** and counted as *oversized* (not as failures).
- The next run checks them again, so a higher `-MaxItemSize` takes effect.
- Items that still fail to copy (e.g. genuinely corrupt) are listed in `PFMig_<timestamp>_failed.csv` and tried again by the next run.

The plan names the largest item and how many items are over the limit before anything is copied. A folder whose items
cannot be read is named, not counted as empty. If the target mailbox has a `MaxSendSize` or `MaxReceiveSize`, the plan
also shows how many items are larger than that.

**Why 48 MB:** Exchange accepts EWS requests of [64 MB](https://learn.microsoft.com/exchange/architecture/client-access/client-message-size-limits)
by default, and encoding adds about a third, so a message of about 48 MB is the largest that a client could store over
EWS. The copy itself runs inside Exchange and sends only the ids of the items. Microsoft documents neither a size limit
for that nor whether the limits of the mailbox apply, so a higher value can work. An item that Exchange refuses is
listed as failed and does not stop the run.

`-WhatIf` prints one line per folder with number and size of the items it would copy.

**Raise or lower the threshold** as needed:
```powershell
# Allow items up to 100 MB
.\Migrate-PublicFolders.ps1 -PublicFolderPath '\Projects' -MaxItemSize 100MB
```

After the run, review which items were skipped:
```powershell
Import-Csv .\PFMig_<timestamp>_oversized.csv | Format-Table Subject, Size
Import-Csv .\PFMig_<timestamp>_failed.csv   | Format-Table Subject, ErrorMessage
```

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
New-ManagementRoleAssignment -Name 'PFMig-Impersonation' -Role ApplicationImpersonation -User "$env:USERDOMAIN\$env:USERNAME"
# Wait ~15 minutes
```

### Quick Check: Verify ApplicationImpersonation Works
Before running a full migration, verify that ApplicationImpersonation is functioning:

```powershell
# Load EWS Managed API. On an Exchange server it is in the Bin folder (same place the tool looks):
Add-Type -Path (Join-Path $env:ExchangeInstallPath 'Bin\Microsoft.Exchange.WebServices.dll')
# (elsewhere adjust the path to where you placed the DLL, e.g. .\lib\Microsoft.Exchange.WebServices.dll)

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
2. Verify source folder not empty: `Get-PublicFolder <path> -ResultSize Unlimited | Get-PublicFolderItemStatistics`
3. Check the copy log: `PFMig_copied_<mailbox-guid>.csv`

### "Fehler beim Verschiebungs- oder Kopiervorgang" (Error during move/copy)
Usually caused by items that are too large or corrupt for EWS `Copy()`.
- The script skips items above `-MaxItemSize` (default 48 MB) automatically – see [Handling Oversized / Corrupt Items](#handling-oversized--corrupt-items).
- If many items still fail, lower the threshold or inspect `PFMig_<timestamp>_failed.csv`.
  ```powershell
  .\Migrate-PublicFolders.ps1 -PublicFolderPath '\YourFolder' -MaxItemSize 5MB
  ```

## Architecture

**Separate files:**
- `PFmig-Functions.ps1` – Pure helpers (EWS, folders, items, error handling)
- `Migrate-PublicFolders.ps1` – Orchestration only (preflight, mailbox, permissions, reports)
- `Start-PublicFolderMigration.ps1` and `Migrate-PublicFolders-BatchLevel1.ps1` – call `Migrate-PublicFolders.ps1`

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

## License

[MIT](LICENSE)

## Authors

- **Glen Scales** – Original EWS migration scripts
- **Alexander Zarenko** – robustness, English translation, documentation
