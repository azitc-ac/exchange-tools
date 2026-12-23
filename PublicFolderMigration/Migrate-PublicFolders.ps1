<#
    Orchestration script for Public Folder migration (on-prem, WIA)
    Refactor: 2026-01
    Requires: PFmig-Functions.ps1 in same directory
    Notes:
      - PS 5.1 compatible, supports -WhatIf / -Confirm
      - OGV for PF/OU selection retained
      - TLS certificates are validated; -SkipCertificateCheck accepts an invalid
        certificate for the Exchange host only (since 1.1.0)
#>

[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [string]$PublicFolderPath,
    [string]$OUforMBX,
    [string]$TargetMailboxName,
    [switch]$DoNotCopyItems,
    [switch]$CopyOnly,
    [switch]$CutoverMailflow,
    # Undo a cutover: PFMig_<timestamp>_addresses.csv. Nothing else is done in this run.
    [string]$RollbackCutover,
    [ValidateSet('FullMailbox','FolderACL')][string]$PermissionMode = 'FullMailbox',
    [string]$Url,
    [string]$AutodiscoverUrl,
    [string]$AdditionalAdminSam,
    [long]$MaxItemSize = 10MB,  # Skip items larger than this (10MB default)
    # Accept an invalid (e.g. self-signed) certificate, but only for the Exchange host.
    [switch]$SkipCertificateCheck,
    # Return an object with the outcome (used by the batch script)
    [switch]$PassThru
)

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.1.0'


# Load functions
. "$PSScriptRoot\PFmig-Functions.ps1"

# Relative to the caller's folder, before the location changes
if ($RollbackCutover) { $RollbackCutover = (Resolve-Path -LiteralPath $RollbackCutover -ErrorAction Stop).ProviderPath }

cd $PSScriptRoot
$start = Get-Date
$log   = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}.log" -f $start)
Start-Transcript -Path $log -Append | Out-Null

# Version-aware CSV encoding: PS 5.1 writes 'UTF8' with BOM already,
# PS 6+/7 needs 'utf8BOM' for same result
$csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

try {
    Write-Host ("`nPublic Folder Migration  -  {0:yyyy-MM-dd HH:mm}" -f $start) -ForegroundColor Green

    # Prepare Exchange cmdlets (snapin if needed)
    $snapin = Get-PSSnapin -Registered Microsoft.Exchange.Management.PowerShell.E* -ErrorAction SilentlyContinue
    if ($snapin -eq $null) { Write-Warning "Snapin not available" }
    else {
        $cmd = Get-Command "Get-Mailbox" -ErrorAction SilentlyContinue
        if ($cmd -eq $null) {
            Write-Verbose "Loading Exchange Commands"
            Add-PSSnapin $snapin -ErrorAction SilentlyContinue
        } else {
            Write-Verbose "Exchange Snapin is already loaded"
        }
    }

    Set-ADServerSettings -ViewEntireForest:$true

    if ($RollbackCutover) {
        Write-Host ("Restoring mail addresses from {0}" -f $RollbackCutover)
        Undo-MailflowCutover -BackupPath $RollbackCutover -MailboxName $TargetMailboxName
        if ($PassThru) { [pscustomobject]@{ Status = $(if ($WhatIfPreference) { 'Preview' } else { 'OK' }) } }
        return
    }

    $adminSam = "$env:USERDOMAIN\$env:USERNAME"
    $adminUser = Get-User -Identity $adminSam
    $adminUPN  = $adminUser.UserPrincipalName
    Write-Verbose "Running as [$adminSam]"

# Get PF path (OGV retained, robust)
if (-not $PublicFolderPath) {
    # Materialize list completely (prevents timing/lazy loading issues)
    $pfList = @(
        Get-PublicFolder -Recurse -ResultSize Unlimited -ErrorAction Stop |
        Where-Object { $_.ParentPath } |
        Select-Object Name, ParentPath
    )

    # Capture selection explicitly
    $selection = $pfList | Out-GridView -PassThru -Title "Select the source PF structure"

    if (-not $selection) { Write-Host "Cancelled."; if ($PassThru) { [pscustomobject]@{ Status = 'Cancelled' } }; return }

    # If multiple were selected → use first one
    if ($selection -is [System.Array]) {
        $selection = $selection | Select-Object -First 1
    }

    # Determine path
    if ($selection.Name -eq "IPM_SUBTREE") {
        $PublicFolderPath = "\"
    } else {
        if ($selection.ParentPath -ne "\") {
            $PublicFolderPath = ($selection.ParentPath + "\" + $selection.Name)
        } else {
            $PublicFolderPath = "\" + $selection.Name
        }
    }

    Write-Verbose ("Source PF path: {0}" -f $PublicFolderPath)
}

    # Derive/create target mailbox
    if (-not $TargetMailboxName) {
        $last = ($PublicFolderPath.Split("\") | Select-Object -Last 1)
        if ([string]::IsNullOrWhiteSpace($last)) { $last = "ROOT" }
        $TargetMailboxName = ("PF_{0}" -f $last) `
            -ireplace 'ä','ae' -ireplace 'ö','oe' -ireplace 'ü','ue' -ireplace 'ß','ss' `
            -ireplace ' ', '' -ireplace '\\','_'
    }

    Write-Verbose "Checking/creating target mailbox..."
    $mailboxJustCreated = $false
    $mbx = Get-Mailbox -Identity $TargetMailboxName -ErrorAction SilentlyContinue
    if (-not $mbx) {
        $mailboxJustCreated = $true
        if (-not $OUforMBX) {
            # No OU-DN per parameter → offer saved path or OGV selection
            # (see Get-TargetOU). Selection is persisted to this config file.
            $ouConfig = Join-Path $PSScriptRoot 'PFMig.OU.config'
            $ouDn = Get-TargetOU -ConfigPath $ouConfig
            if (-not $ouDn) { Write-Host "Cancelled."; if ($PassThru) { [pscustomobject]@{ Status = 'Cancelled' } }; return }
        }
        else {
            $ouDn = $OUforMBX
        }
        if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Create in OU '{0}'" -f $ouDn))) {
            #New-Mailbox -Name $TargetMailboxName -OrganizationalUnit $ouDn -Shared -Database "DB01" | Out-Null
            New-Mailbox -Name $TargetMailboxName -OrganizationalUnit $ouDn -Shared -ErrorAction Stop | Out-Null
        } else {
            Write-Host ("The target mailbox '{0}' does not exist and is not created now. The run ends here; folders and items can only be previewed once it exists." -f $TargetMailboxName) -ForegroundColor Yellow
            if ($PassThru) { [pscustomobject]@{ Status = 'Preview' } }
            return
        }

        # wait until resolvable
        $mbx = Wait-TargetMailbox -Name $TargetMailboxName

        # admin FullAccess (no automapping)
        if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),"Grant FullAccess to current admin")) {
            Add-MailboxPermission -Identity $TargetMailboxName -User $adminSam -AccessRights FullAccess -AutoMapping:$false -WarningAction SilentlyContinue | Out-Null
        }
    } else {
        Write-Verbose "Using existing mailbox [$TargetMailboxName]"
    }

    # Robustly determine SMTP: WindowsEmailAddress may be empty on newly created mailboxes → fallback to PrimarySmtpAddress
    function Resolve-MailboxSmtp {
        param($Mailbox)
        $smtp = $null
        if ($Mailbox.WindowsEmailAddress -and $Mailbox.WindowsEmailAddress.Address) {
            $smtp = $Mailbox.WindowsEmailAddress.Address
        }
        if ([string]::IsNullOrWhiteSpace($smtp) -and $Mailbox.PrimarySmtpAddress) {
            $smtp = $Mailbox.PrimarySmtpAddress.ToString()
        }
        return $smtp
    }

    $targetAlias = $mbx.Alias

    # Wait for valid target SMTP (address policy can take a few seconds to apply)
    $targetSmtp = Resolve-MailboxSmtp -Mailbox $mbx
    $waited = 0
    while ([string]::IsNullOrWhiteSpace($targetSmtp) -and $waited -lt 60) {
        Write-Verbose "Waiting for target mailbox SMTP address..."
        Start-Sleep 5; $waited += 5
        $mbx = Get-Mailbox -Identity $TargetMailboxName -ErrorAction SilentlyContinue
        $targetSmtp = Resolve-MailboxSmtp -Mailbox $mbx
    }
    if ([string]::IsNullOrWhiteSpace($targetSmtp)) {
        throw ("Could not determine SMTP address for target mailbox '{0}'." -f $TargetMailboxName)
    }

    $adminMbx = Get-Mailbox -Identity $adminSam -ErrorAction SilentlyContinue
    if (-not $adminMbx) { throw ("Admin mailbox '{0}' not found (EWS connection requires a mailbox)." -f $adminSam) }
    $adminMbxSmtp = Resolve-MailboxSmtp -Mailbox $adminMbx
    if ([string]::IsNullOrWhiteSpace($adminMbxSmtp)) {
        throw ("Could not determine SMTP address for admin mailbox '{0}'." -f $adminSam)
    }

    # PF folders to process
    $folders = @(Get-PublicFolder $PublicFolderPath -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath })
    Write-Verbose (($folders | Format-Table | Out-String))

    Write-Host ""
    Write-Host ("Source : {0}" -f $PublicFolderPath)
    Write-Host ("Target : {0}  ({1})" -f $TargetMailboxName, $targetSmtp)

    # For Hybrid setups: use explicit local EWS endpoint by default
    # (Autodiscover may route to cloud, breaking on-prem ApplicationImpersonation)
    if ([string]::IsNullOrWhiteSpace($Url)) {
        $Url = "https://$env:COMPUTERNAME/EWS/Exchange.asmx"
        Write-Verbose ("Using default local EWS endpoint: {0}" -f $Url)
    }

    # Two separate EWS instances
    # $service      → PF access (with PF routing headers set)
    # $targetService → target mailbox access with impersonation
    $service       = Connect-Exchange -MailboxName $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck
    $targetService = Connect-Exchange -MailboxName $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck

    # Set impersonation on target mailbox (requires ApplicationImpersonation role)
    $targetService.ImpersonatedUserId = New-Object Microsoft.Exchange.WebServices.Data.ImpersonatedUserId(
        [Microsoft.Exchange.WebServices.Data.ConnectingIdType]::SmtpAddress,
        $targetSmtp
    )
    Write-Verbose ("EWS impersonation set for [{0}]" -f $targetSmtp)

    # Derive Autodiscover URL once from working EWS host (if not explicitly provided via -AutodiscoverUrl)
    if (-not $AutodiscoverUrl) {
        $AutodiscoverUrl = Resolve-AutodiscoverUrl -Service $service
        if ($AutodiscoverUrl) {
            Write-Verbose ("Autodiscover URL derived: {0}" -f $AutodiscoverUrl)
        } else {
            Write-Warning "No Autodiscover URL derivable - PF routing headers will be attempted via SCP lookup."
        }
    } else {
        Write-Verbose ("Autodiscover-URL (Parameter): {0}" -f $AutodiscoverUrl)
    }

    # PREFLIGHT 1: Check ApplicationImpersonation role (warn, don't fail – effective user resolution can be unreliable)
    try {
        $impAssign = Get-ManagementRoleAssignment -Role ApplicationImpersonation -GetEffectiveUsers -ErrorAction Stop |
                     Where-Object { $_.EffectiveUserName -eq $adminUser.Name -or $_.EffectiveUserName -eq $adminSam }
        if (-not $impAssign) {
            Write-Warning (("Could not confirm ApplicationImpersonation role for [{0}]. " -f $adminSam) +
                "If target access fails: New-ManagementRoleAssignment -Role ApplicationImpersonation -User '$adminSam' (RBAC cache ~15 min).")
        } else {
            Write-Verbose ("ApplicationImpersonation role confirmed for [{0}]." -f $adminSam)
        }
    } catch {
        Write-Verbose ("RBAC preflight skipped: {0}" -f $_.Exception.Message)
    }

    # PREFLIGHT 2: Actively test EWS access to target (Bind + Retry)
    # Waits for Store provisioning of newly created mailbox AND validates impersonation
    # On permanent 401/impersonation error: fail fast with clear message instead of cryptic downstream errors
    Write-Verbose "Testing EWS access to target mailbox (impersonation)..."
    # Newly created mailboxes take longer for Store to provision → larger time window (~5 min) vs standard 2 min
    $accessAttempts = if ($mailboxJustCreated) { 30 } else { 12 }
    Test-EwsMailboxAccess -Service $targetService -MailboxSmtp $targetSmtp -Context 'Target mailbox' -MaxAttempts $accessAttempts | Out-Null

    Write-Host ""
    Write-Host ("Migrating {0} folders..." -f $folders.Count)
    $folderIndex = 0

    # Cutover: every address is written here before its folder is mail-disabled
    $addressBackup = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_addresses.csv" -f $start)

    # Copy log: named after the mailbox GUID, because the cutover changes the address.
    # Older versions named it after the address; those files are still read.
    $copyLog = Join-Path $PSScriptRoot ("PFMig_copied_{0}.csv" -f $mbx.Guid)
    $oldCopyLogs = @(@($targetSmtp) + @($mbx.EmailAddresses | ForEach-Object { "$_" } | Where-Object { $_ -like 'smtp:*' } | ForEach-Object { $_.Substring(5) }) |
        Sort-Object -Unique | ForEach-Object { Join-Path $PSScriptRoot ("{0}.csv" -f ($_ -replace '[^a-zA-Z0-9._-]','_')) })

    # Read all folder permissions first: FullAccess depends on the rights on every folder
    $folderPerms = @{}
    $fullAccessUsers = @()
    $permsComplete = $true
    foreach ($f in $folders) {
        $path = (($f.ParentPath + "\" + $f.Name).Replace("\\","\"))
        try { $folderPerms[$path] = @(Get-PublicFolderClientPermission -Identity $path -ErrorAction Stop) }
        catch {
            $permsComplete = $false; $folderPerms[$path] = @()
            Write-Warning ("Permissions of '{0}' cannot be read and are not transferred: {1}" -f $path, $_.Exception.Message)
        }
    }
    if ($PermissionMode -eq 'FullMailbox') {
        if ($permsComplete) { $fullAccessUsers = @(Get-FullAccessUser @($folderPerms.Values)) }
        else { Write-Warning 'FullAccess is not granted to anyone because the permissions are incomplete. Folder permissions are used instead.' }
        foreach ($who in $fullAccessUsers) {
            if ($CopyOnly) { Write-Verbose "CopyOnly: would grant FullAccess to '$who'"; continue }
            if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Grant FullAccess to '{0}'" -f $who))) {
                Add-MailboxPermission -Identity $TargetMailboxName -AccessRights FullAccess -User $who -WarningAction SilentlyContinue | Out-Null
            }
        }
    }
    $traversal = New-Object System.Collections.Generic.List[string]
    $traversal.Add('\')

    # Collect pf addresses during loop
    [System.Collections.ArrayList]$pfAddresses = @()
    $primarySmtp = $null

    # Endabrechnung: pro verarbeitetem Ordner ein Ergebnisobjekt + neu erstellte Elternordner
    $migrationResults = New-Object System.Collections.ArrayList
    $createdParents   = New-Object System.Collections.Generic.List[string]

    foreach ($f in $folders) {
        $folderIndex++
        $fullPath = (($f.ParentPath + "\" + $f.Name).Replace("\\","\"))  # normalized
        $class    = $f.FolderClass

        Write-Verbose ("[{0}/{1}] Processing [{2}] - FolderClass [{3}]" -f $folderIndex, $folders.Count, $fullPath, $class)

        # Redetermine PF routing headers per iteration (prevents stale headers if folders in different PF mailboxes)
        foreach ($hdr in @('X-AnchorMailbox','X-PublicFolderMailbox')) {
            # [void]: .Remove() returns bool, suppress from output stream
            if ($service.HttpHeaders.ContainsKey($hdr)) { [void]$service.HttpHeaders.Remove($hdr) }
        }


        # Create parent folder chain; it is made visible after the last folder
        $parentPath = $f.ParentPath

        if ($parentPath -and $parentPath -ne '\') {
            # Split path safely. Explicit [string[]] typing prevents PS 5.1 scalar coercion
            # when Where-Object returns single element. Example: '\Folder1\Folder1.2' → @('Folder1','Folder1.2')
            [string[]]$segments = $parentPath.Trim('\').Split('\') | Where-Object { $_ -ne '' } | ForEach-Object { [string]$_ }

            $parentAgg = ''     # cumulated path: '\Folder1', then '\Folder1\Folder1.2'
            foreach ($seg in $segments) {
                # Create parent folder (idempotent) via targetService (no PF routing)
                $cfParent = Create-Folder -MailboxName $targetSmtp -Service $targetService -NewFolderName $seg -ParentFolder $(if ($parentAgg) { $parentAgg } else { '\' })
                $parentAgg = $parentAgg + "\" + $seg
                if (-not $traversal.Contains($parentAgg)) { $traversal.Add($parentAgg) }

                # Track newly created parent folders for final summary
                if ($cfParent -and $cfParent.Created -and -not $createdParents.Contains($parentAgg)) {
                    $createdParents.Add($parentAgg)
                }
            }
        }


        # Copy content (or just ensure folder exists) – Ergebnis fuer Endabrechnung erfassen
        $pfiResult = Get-PublicFolderItems -Service $service `
            -TargetService $targetService `
            -AdminMailboxSmtp $adminMbxSmtp `
            -PublicFolderPath $fullPath `
            -TargetMailboxSmtp $targetSmtp `
            -ParentPath $f.ParentPath `
            -FolderName $f.Name `
            -FolderClass $class `
            -AutodiscoverUrl $AutodiscoverUrl `
            -DoNotCopyItems:$DoNotCopyItems `
            -CopyLogPath $copyLog `
            -OldCopyLogPath $oldCopyLogs `
            -MaxItemSize $MaxItemSize
        # Defensive: nur echte Ergebnisobjekte aufnehmen (falls eine EWS-Methode wider
        # Erwarten doch einmal etwas in den Output-Stream leakt).
        $pfiResult = @($pfiResult) |
            Where-Object { $_ -and ($_.PSObject.Properties.Name -contains 'ItemsCopied') } |
            Select-Object -Last 1
        if ($pfiResult) {
            [void]$migrationResults.Add($pfiResult)

            # Quiet status line per folder. Color only on problem.
            $problem = ($pfiResult.ItemsFailed -gt 0) -or ($pfiResult.Status -notin @('OK','FolderOnly'))
            $mark    = if ($problem) { '!' } else { 'ok' }
            $line = ("  [{0}/{1}] {2,-40} copied {3}, skipped {4}, failed {5}  {6}" -f `
                        $folderIndex, $folders.Count, $fullPath, `
                        $pfiResult.ItemsCopied, $pfiResult.ItemsSkipped, $pfiResult.ItemsFailed, $mark)
            if ($problem) { Write-Host $line -ForegroundColor Yellow } else { Write-Host $line }
        }

        # Mail-enabled PF?
        Write-Verbose "Collecting mail addresses..."
        try {
            $mailpf = Get-MailPublicFolder -Identity $fullPath -ErrorAction Stop
        } catch {
            $mailpf = $null
            Write-Verbose ("Get-MailPublicFolder: {0}" -f $_.Exception.Message)
        }

        if ($mailpf) {
            $asStrings = [string]::Join(';', ($mailpf.EmailAddresses.AddressString))
            Write-Verbose ("Folder [{0}] has these mail addresses: [{1}]" -f $fullPath,$asStrings)
            foreach ($smtp in $mailpf.EmailAddresses) { [void]$pfAddresses.Add("$smtp") }
            if ($mailpf.LegacyExchangeDN) { [void]$pfAddresses.Add("X500:$($mailpf.LegacyExchangeDN)") }
            $primarySmtp = $mailpf.WindowsEmailAddress.Address

            # Send-As perms
            Write-Verbose "Reading and copying SendAs permissions..."
            $perms = $mailpf | Get-ADPermission
            $sendAs = $perms | Where-Object { $_.ExtendedRights -like "Send-As" }
            foreach ($p in $sendAs) {
                $user = $p.User
                Write-Verbose ("Copying Send-As permission for [{0}] to [{1}]" -f $user, $targetAlias)
                $mbxDn = (Get-Mailbox -Identity $TargetMailboxName).DistinguishedName
                if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Grant Send-As to '{0}'" -f $user))) {
                    Add-ADPermission -Identity $mbxDn -ExtendedRights 'Send-As' -User $user -WarningAction SilentlyContinue | Out-Null
                }
            }
        }

        # Folder permissions
        Write-Verbose "Migrating / Copying folder permissions..."
        foreach ($perm in $folderPerms[$fullPath]) {
            $user = $perm.User
            $rights = $perm.AccessRights

            # Default/Anonymous are set on folder (not mailbox)
            if ($user.DisplayName -in @('None','Default','Standard','Anonymous','Anonym')) {
                $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
                if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Set permission for '{0}'" -f $user))) {
                    try {
                        Set-MailboxFolderPermission -Identity $pathForCmd -User $user -AccessRights $rights -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null
                    } catch {
                        Write-Warning $_.Exception.Message
                    }
                }
            } else {
                # Named entries: whoever got FullAccess needs no folder permission
                if ($CopyOnly) { continue }
                $who = Get-PermissionAddress $user
                if ($who -and $fullAccessUsers -contains $who) { continue }
                $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
                if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Add folder permission for '{0}'" -f $user))) {
                    Grant-FolderRight -Identity $pathForCmd -User $user -AccessRights $rights
                }
            }
        }

        # Additional admin as Owner (optional)
        if ($AdditionalAdminSam) {
            $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
            if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Grant Owner to '{0}'" -f $AdditionalAdminSam))) {
                try {
                    Add-MailboxFolderPermission -Identity $pathForCmd -User $AdditionalAdminSam -AccessRights Owner -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null
                } catch {
                    Write-Warning $_.Exception.Message
                }
            }
        }

        # Mailflow Cutover: disable the mail-enabled PF and move its addresses in one step
        if ($mailpf) {
            if ($CutoverMailflow) {
                Write-Verbose ("Moving mail addresses of PF [{0}]..." -f $fullPath)
                if ($PSCmdlet.ShouldProcess(("Mail Public Folder '{0}'" -f $fullPath),("Disable and move its addresses to mailbox '{0}'" -f $TargetMailboxName))) {
                    Move-MailFolderAddress -MailFolder $mailpf -FolderPath $fullPath -MailboxName $TargetMailboxName -BackupPath $addressBackup
                }
            } else {
                Write-Verbose "WHATIF: would disable mail PF [$fullPath]"
            }
        }
    } # foreach folder

    # Parent folders: after all permissions are set, so that nothing overwrites it again
    foreach ($path in $traversal) { Enable-FolderTraversal -Identity ('{0}:{1}' -f $targetAlias, $path) }

    # The addresses are already on the mailbox (Move-MailFolderAddress); only the primary one is left
    if ($CutoverMailflow) {
        if ($primarySmtp) {
            if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Set primary SMTP '{0}'" -f $primarySmtp))) {
                Set-Mailbox -Identity $TargetMailboxName -WindowsEmailAddress $primarySmtp -ErrorAction Stop
            }
        }
    } else {
        if ($pfAddresses.Count -gt 0) {
            $sim = $pfAddresses -join '; '
            Write-Verbose ("WHATIF: would set EmailAddresses on [{0}] to: {1}" -f $TargetMailboxName,$sim)
        }
    }

    # ============================ SUMMARY ============================
    # Collect newly created folders (parents + leaf)
    $allCreated = New-Object System.Collections.Generic.List[string]
    foreach ($p in $createdParents) { if (-not $allCreated.Contains($p)) { $allCreated.Add($p) } }
    foreach ($r in $migrationResults) {
        if ($r.FolderCreated -and -not $allCreated.Contains($r.TargetPath)) { $allCreated.Add($r.TargetPath) }
    }

    # Calculate totals
    $sumCopied = 0; $sumSkipped = 0; $sumFailed = 0; $sumOversized = 0
    $allOversizedItems = @()
    $allFailedItems = @()
    foreach ($r in $migrationResults) {
        if ($null -eq $r) { continue }
        $sumCopied     += [int]$r.ItemsCopied
        $sumSkipped    += [int]$r.ItemsSkipped
        $sumFailed     += [int]$r.ItemsFailed
        $sumOversized  += [int]$r.ItemsOversized
        if ($r.OversizedList -and $r.OversizedList.Count -gt 0) {
            $allOversizedItems += $r.OversizedList
        }
        if ($r.FailedList -and $r.FailedList.Count -gt 0) {
            $allFailedItems += $r.FailedList
        }
    }

    # Detail table only with -Verbose
    if ($migrationResults.Count -gt 0) {
        Write-Verbose (($migrationResults |
            Select-Object @{N='Source';E={$_.SourcePath}}, @{N='Target';E={$_.TargetPath}},
                          @{N='Created';E={$_.FolderCreated}}, @{N='Copied';E={$_.ItemsCopied}},
                          @{N='Skipped';E={$_.ItemsSkipped}}, @{N='Failed';E={$_.ItemsFailed}},
                          @{N='Status';E={$_.Status}} |
            Format-Table -AutoSize | Out-String))
    }

    Write-Host "`nSummary"
    Write-Host ("  Folders processed  : {0}" -f $migrationResults.Count)
    if ($allCreated.Count -gt 0) {
        Write-Host ("  New folders        : {0}" -f $allCreated.Count)
        foreach ($c in $allCreated) { Write-Host ("      + {0}" -f $c) }
    } else {
        Write-Host  "  New folders        : 0 (all already existed)"
    }
    Write-Host ("  Items copied       : {0}  (skipped {1}, failed {2}, oversized {3})" -f $sumCopied, $sumSkipped, $sumFailed, $sumOversized) `
        -ForegroundColor $(if ($sumFailed -gt 0 -or $sumOversized -gt 0) { 'Yellow' } else { 'Green' })

    if ($sumFailed -gt 0) {
        Write-Host ("  WARNING            : {0} item(s) failed to copy (EWS errors)" -f $sumFailed) -ForegroundColor Red
        Write-Host "                       Details saved to: PFMig_[timestamp]_failed.csv" -ForegroundColor Red
    }

    if ($sumOversized -gt 0) {
        Write-Host ("  WARNING            : {0} item(s) exceeding MaxItemSize ({1} MB) were skipped" -f $sumOversized, ($MaxItemSize / 1MB)) -ForegroundColor Yellow
        Write-Host "                       These items may be corrupted or contain large embedded data."
        Write-Host ("                       Details saved to: PFMig_{0:yyyyMMdd_HHmmss}_oversized.csv" -f $start) -ForegroundColor Yellow
    }

    if ($DoNotCopyItems) {
        Write-Host "  Note               : -DoNotCopyItems active (folder structure only)."
    } elseif ($sumCopied -eq 0 -and $sumSkipped -eq 0 -and $sumOversized -eq 0) {
        Write-Host "  WARNING            : NOTHING copied (0 items). Check source access/permissions, or source folder empty." -ForegroundColor Red
    } elseif ($sumCopied -eq 0 -and $sumSkipped -gt 0) {
        Write-Host "  Note               : 0 newly copied - all items already exist per copy log."
    }

    $failedFolders = @($migrationResults | Where-Object { $_.Status -notin @('OK','FolderOnly','PartiallyFailed') })
    if ($failedFolders.Count -gt 0) {
        Write-Host ("  Ordner mit Fehlern : {0}" -f $failedFolders.Count) -ForegroundColor Red
        foreach ($ff in $failedFolders) {
            Write-Host ("      ! {0}  [{1}] {2}" -f $ff.SourcePath, $ff.Status, $ff.Error) -ForegroundColor Red
        }
    }

    # 4) Report als CSV neben das Transcript schreiben
    $reportCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_report.csv" -f $start)
    $reportRows = New-Object System.Collections.ArrayList
    # neu erstellte Elternordner als eigene Zeilen aufnehmen (sonst nicht in den Ergebnissen)
    foreach ($p in $createdParents) {
        [void]$reportRows.Add([pscustomobject]@{
            SourcePath = '(Elternordner)'; TargetPath = $p; FolderCreated = $true
            ItemsCopied = 0; ItemsSkipped = 0; ItemsFailed = 0
            Status = 'ElternordnerErstellt'; Error = $null
        })
    }
    foreach ($r in $migrationResults) { [void]$reportRows.Add($r) }

    if ($reportRows.Count -gt 0) {
        try {
            $reportRows |
                Select-Object SourcePath, TargetPath, FolderCreated, ItemsCopied, ItemsSkipped, ItemsFailed, Status, Error |
                Export-Csv -Path $reportCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ("  Report             : {0}" -f $reportCsv)
        } catch {
            Write-Warning ("Could not write report '{0}': {1}" -f $reportCsv, $_.Exception.Message)
        }
    }

    # Report for failed items (separate CSV)
    if ($allFailedItems.Count -gt 0) {
        $failedCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_failed.csv" -f $start)
        try {
            $allFailedItems |
                Select-Object Subject, Size, ErrorMessage, UID |
                Export-Csv -Path $failedCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ("  Failed items       : {0}" -f $failedCsv) -ForegroundColor Red
        } catch {
            Write-Warning ("Could not write failed report '{0}': {1}" -f $failedCsv, $_.Exception.Message)
        }
    }

    # Report for oversized items (separate CSV)
    if ($allOversizedItems.Count -gt 0) {
        $oversizedCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_oversized.csv" -f $start)
        try {
            $allOversizedItems |
                Select-Object Subject, Size, MaxAllowed, UID |
                Export-Csv -Path $oversizedCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ("  Oversized items    : {0}" -f $oversizedCsv) -ForegroundColor Yellow
        } catch {
            Write-Warning ("Could not write oversized report '{0}': {1}" -f $oversizedCsv, $_.Exception.Message)
        }
    }
    # =======================================================================

    $end = Get-Date
    $dur = $end - $start
    Write-Host ("  Dauer              : {0:00}:{1:00}:{2:00}" -f $dur.Hours,$dur.Minutes,$dur.Seconds)
    Write-Host "Fertig." -ForegroundColor Green
    if ($PassThru) {
        [pscustomobject]@{
            Status         = $(if ($sumFailed -or $sumOversized -or $failedFolders.Count) { 'Incomplete' } else { 'OK' })
            ItemsCopied    = $sumCopied
            ItemsFailed    = $sumFailed
            ItemsOversized = $sumOversized
            FoldersFailed  = $failedFolders.Count
        }
    }
}
catch {
    # The first EWS call - wherever it happens - surfaces a certificate problem.
    if (-not $SkipCertificateCheck -and (Test-CertificateFailure $_)) {
        $hint = "The server certificate of the Exchange server is not trusted ({0}). " +
                "For a self-signed Exchange certificate run again with -SkipCertificateCheck " +
                "(accepted for the Exchange host only)."
        throw ($hint -f $_.Exception.Message)
    }
    throw
}
finally {
    Restore-CertificateValidation
    Stop-Transcript | Out-Null
}
