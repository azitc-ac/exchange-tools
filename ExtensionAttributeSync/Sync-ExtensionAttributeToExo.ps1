<#
.SYNOPSIS
    One-way mirror for extensionAttribute1-15: Active Directory -> Exchange Online (CustomAttribute1-15).

.DESCRIPTION
    Once a mailbox is cloud-managed (IsExchangeCloudManaged = True), changes to extensionAttribute1-15
    in AD no longer reach Exchange Online. This script copies them.

    Rule: AD always wins. Every difference is overwritten in Exchange Online, and an empty value in AD
    clears the value in Exchange Online. The script never writes to AD.

    IMPORTANT: Remove extensionAttribute1-15 from the attribute mapping of the Cloud Sync job
    "EXO to AD attribute sync" first. Otherwise the writeback can overwrite a new AD value with the old
    cloud value before this script runs, and that old value would then "win". The script does not check
    the mapping.

    Only directory-synced, cloud-managed mailboxes are touched. The script asks before each mailbox;
    -Confirm:$false turns that off, e.g. for a scheduled task.

.PARAMETER Identity
    One or more mailboxes (UPN or primary address). Start with one test user.

.PARAMETER All
    All directory-synced, cloud-managed mailboxes.

.PARAMETER AttributeNumber
    Which of the 15 attributes to mirror. Default: all.

.PARAMETER MaxChanges
    Safety stop: if more mailboxes than this would change, nothing is written (exit code 2).

.PARAMETER AdServer
    Domains or domain controllers to search. Default: all domains of the current forest.

.PARAMETER LogPath
    CSV with old and new value of every difference. Default: next to the script.

.PARAMETER AppId
    App-only sign-in, together with -CertificateThumbprint and -Organization (*.onmicrosoft.com).
    Without it, an existing session is used or an interactive sign-in is started.

.EXAMPLE
    .\Sync-ExtensionAttributeToExo.ps1 -Identity test.user@contoso.com -WhatIf

.EXAMPLE
    .\Sync-ExtensionAttributeToExo.ps1 -All -WhatIf

.NOTES
    UNTESTED: not yet run against a real Active Directory or Exchange Online.
    Exit codes: 0 = done, 1 = at least one mailbox failed, 2 = stopped by -MaxChanges.
    Requires Windows PowerShell 5.1, ExchangeOnlineManagement 3.6.0 or later and the ActiveDirectory module.
    Proof of concept, not a Microsoft-supported procedure.
#>
[CmdletBinding(SupportsShouldProcess = $true, ConfirmImpact = 'High', DefaultParameterSetName = 'Identity')]
param(
    [Parameter(Mandatory = $true, ParameterSetName = 'Identity', Position = 0)]
    [string[]]$Identity,

    [Parameter(Mandatory = $true, ParameterSetName = 'All')]
    [switch]$All,

    [ValidateRange(1, 15)]
    [int[]]$AttributeNumber = (1..15),

    [ValidateRange(1, 100000)]
    [int]$MaxChanges = 25,

    [string[]]$AdServer,

    [string]$LogPath,

    [string]$AppId,
    [string]$CertificateThumbprint,
    [string]$Organization
)

$ErrorActionPreference = 'Stop'
$script:MinimumExoModuleVersion = '3.6.0'

function Find-AdUser {
    # Returns every AD user that matches the mailbox by Exchange GUID, Entra object ID or UPN.
    param($Mailbox, [string[]]$Server, [string[]]$Property)

    $terms = @()
    $guid = [guid]$Mailbox.ExchangeGuid
    if ($guid -ne [guid]::Empty) {
        $hex = ($guid.ToByteArray() | ForEach-Object { '\{0:x2}' -f $_ }) -join ''
        $terms += "(msExchMailboxGuid=$hex)"
    }
    if ($Mailbox.ExternalDirectoryObjectId) {
        $terms += "(msDS-ExternalDirectoryObjectId=User_$($Mailbox.ExternalDirectoryObjectId))"
    }
    $upn = [string]$Mailbox.UserPrincipalName
    if ($upn) {
        $upn = $upn.Replace('\', '\5c').Replace('*', '\2a').Replace('(', '\28').Replace(')', '\29')
        $terms += "(userPrincipalName=$upn)"
    }
    $filter = "(|$($terms -join ''))"
    foreach ($s in $Server) {
        Get-ADUser -LDAPFilter $filter -Server $s -Properties $Property -ErrorAction Stop
    }
}

function Compare-ExtensionAttribute {
    # One object per attribute whose value differs. AD is the source.
    param($AdUser, $Mailbox, [int[]]$Number)
    foreach ($n in $Number) {
        $ad  = ([string]$AdUser."extensionAttribute$n").Trim()
        $exo = ([string]$Mailbox."CustomAttribute$n").Trim()
        if ($ad -cne $exo) {
            [pscustomobject]@{ Number = $n; Old = $exo; New = $ad }
        }
    }
}

# --- Sign-in --------------------------------------------------------------------------------

Import-Module ActiveDirectory -ErrorAction Stop
Import-Module ExchangeOnlineManagement -ErrorAction Stop
$exoModule = Get-Module ExchangeOnlineManagement | Sort-Object Version -Descending | Select-Object -First 1
if ($exoModule.Version -lt [Version]$script:MinimumExoModuleVersion) {
    throw "ExchangeOnlineManagement $($script:MinimumExoModuleVersion) or later is required, loaded: $($exoModule.Version)."
}

$ownSession = $false
if ($AppId -or $CertificateThumbprint -or $Organization) {
    if (-not ($AppId -and $CertificateThumbprint -and $Organization)) {
        throw 'App-only sign-in needs -AppId, -CertificateThumbprint and -Organization.'
    }
    if (@(Get-ConnectionInformation).Count) {
        throw 'There already is an Exchange Online session. Run Disconnect-ExchangeOnline first.'
    }
    Connect-ExchangeOnline -AppId $AppId -CertificateThumbprint $CertificateThumbprint -Organization $Organization -ShowBanner:$false
    $ownSession = $true
}
elseif (-not @(Get-ConnectionInformation).Count) {
    Connect-ExchangeOnline -ShowBanner:$false
    $ownSession = $true
}

$exitCode = 0
try {
    $connection = @(Get-ConnectionInformation)
    if ($connection.Count -ne 1) {
        throw "Expected exactly one Exchange Online session, found $($connection.Count)."
    }
    Write-Host "Exchange Online: $($connection[0].Organization) as $($connection[0].UserPrincipalName)" -ForegroundColor Cyan

    # --- Read -------------------------------------------------------------------------------

    if ($All) {
        $mailboxes = @(Get-Mailbox -ResultSize Unlimited -Filter 'IsDirSynced -eq $true' -ErrorAction Stop)
    }
    else {
        $mailboxes = @(foreach ($id in $Identity) { Get-Mailbox -Identity $id -ErrorAction Stop })
    }

    $candidates = @($mailboxes | Where-Object {
        [string]$_.IsDirSynced -eq 'True' -and [string]$_.IsExchangeCloudManaged -eq 'True'
    })
    Write-Host "Mailboxes read: $($mailboxes.Count), cloud-managed: $($candidates.Count)"
    if (-not $All) {
        $mailboxes | Where-Object { $candidates -notcontains $_ } | ForEach-Object {
            Write-Warning "$($_.UserPrincipalName): not directory-synced or not cloud-managed, skipped."
        }
    }

    if (-not $AdServer) { $AdServer = @((Get-ADForest -ErrorAction Stop).Domains) }
    $numbers = @($AttributeNumber | Sort-Object -Unique)
    $adProperties = @($numbers | ForEach-Object { "extensionAttribute$_" })

    # --- Compare ----------------------------------------------------------------------------

    $plan = @()
    foreach ($mbx in $candidates) {
        $adUser = @(Find-AdUser -Mailbox $mbx -Server $AdServer -Property $adProperties |
            Group-Object -Property ObjectGUID | ForEach-Object { $_.Group[0] })
        if ($adUser.Count -ne 1) {
            Write-Warning "$($mbx.UserPrincipalName): $($adUser.Count) matching AD users, expected 1. Skipped."
            $exitCode = 1
            continue
        }
        $diff = @(Compare-ExtensionAttribute -AdUser $adUser[0] -Mailbox $mbx -Number $numbers)
        if ($diff.Count) {
            $plan += [pscustomobject]@{ Mailbox = $mbx; Diff = $diff }
        }
    }

    foreach ($item in $plan) {
        Write-Host $item.Mailbox.UserPrincipalName -ForegroundColor Yellow
        foreach ($d in $item.Diff) {
            Write-Host "  CustomAttribute$($d.Number): '$($d.Old)' -> '$($d.New)'"
        }
    }
    Write-Host "Mailboxes with differences: $($plan.Count)"

    # --- Write ------------------------------------------------------------------------------

    if ($plan.Count -gt $MaxChanges -and -not $WhatIfPreference) {
        Write-Warning "$($plan.Count) mailboxes would change, the limit is $MaxChanges. Nothing was written. Check the list, then raise -MaxChanges."
        $exitCode = 2
    }
    elseif ($plan.Count) {
        if (-not $LogPath) {
            $folder = if ($PSScriptRoot) { $PSScriptRoot } else { (Get-Location).Path }
            $LogPath = Join-Path $folder ('ExtensionAttributeSync_{0:yyyyMMdd_HHmmss}.csv' -f (Get-Date))
        }
        # Written before the first change, so that the old cloud values are saved in any case.
        $plan | ForEach-Object {
            $item = $_
            $item.Diff | Select-Object @{ n = 'Time'; e = { Get-Date -Format 's' } },
                @{ n = 'Mailbox'; e = { $item.Mailbox.UserPrincipalName } },
                @{ n = 'Attribute'; e = { "CustomAttribute$($_.Number)" } },
                @{ n = 'OldValueExo'; e = { $_.Old } },
                @{ n = 'NewValueAd'; e = { $_.New } },
                @{ n = 'WhatIf'; e = { [bool]$WhatIfPreference } }
        } | Export-Csv -Path $LogPath -NoTypeInformation -Encoding UTF8 -WhatIf:$false
        Write-Host "Planned changes and old values: $LogPath"

        $written = 0
        foreach ($item in $plan) {
            $upn = $item.Mailbox.UserPrincipalName
            $names = ($item.Diff | ForEach-Object { "CustomAttribute$($_.Number)" }) -join ', '
            if (-not $PSCmdlet.ShouldProcess($upn, "Set $names")) { continue }

            $change = @{}
            foreach ($d in $item.Diff) {
                $change["CustomAttribute$($d.Number)"] = if ($d.New) { $d.New } else { $null }
            }
            try {
                Set-Mailbox -Identity ([string]$item.Mailbox.Guid) @change -ErrorAction Stop
                $written++
            }
            catch {
                Write-Warning "$upn : $($_.Exception.Message)"
                $exitCode = 1
            }
        }
        Write-Host "Mailboxes written: $written of $($plan.Count)" -ForegroundColor Green
    }
}
finally {
    if ($ownSession) { Disconnect-ExchangeOnline -Confirm:$false -WhatIf:$false }
}
exit $exitCode
