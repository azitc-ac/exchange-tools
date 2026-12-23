#Requires -Version 5.1

<#
.SYNOPSIS
    Checks the on-premises side of hybrid free/busy (on-premises -> Exchange Online) step by step.

.DESCRIPTION
    Walks the prerequisites an Exchange server needs to look up free/busy of an Exchange Online
    mailbox with the dedicated Exchange hybrid app, bottom-up. The step numbers match the
    decision tree in the README:

      2  target is a remote mailbox routed to the tenant        (only with -ExoMailbox)
      3  IntraOrganizationConnector enabled for the tenant domain
      4  server build supports the dedicated hybrid app (and Graph)
      5  dedicated hybrid app enabled (setting override)
      6  EvoSts auth server points to the app ID
      7  Exchange gets a token for that app, auth certificate valid, login.microsoftonline.com reachable
      8  Graph or EWS route (configured, and actually used according to the EWS log), endpoints
         reachable, recent errors in the EWS log

    Started without parameters, the script asks for the two mailboxes. The last line names the
    first broken step, or what was not checked.

    Steps 1 and 9 are the client's view - use ExchangeTester (Free/Busy, On-Prem -> EXO) for those.

    The script only reads. Commands to fix a finding are printed as suggestions.
    The OAuth test, the EWS log and the auth certificate are checked on THIS server; run the
    script on each Mailbox server that answers availability requests.

.PARAMETER OnPremMailbox
    An on-premises mailbox for Test-OAuthConnectivity (step 7). Without it, step 7 skips the token test.

.PARAMETER ExoMailbox
    An Exchange Online mailbox (its on-premises remote mailbox object) for step 2. Also used to
    filter the EWS log (by this address, the primary address and the remote routing address, because
    the log names the routing address).

.PARAMETER OutputPath
    Also write all results to this CSV file.

.PARAMETER SkipNetwork
    Skip the TCP 443 tests.

.PARAMETER EwsLogFiles
    Number of most recent EWS log files to search. Default 3. Exchange starts a new file
    about every hour; raise it if the last lookup is older.

.PARAMETER PassThru
    Return the result objects.

.EXAMPLE
    .\Test-HybridFreeBusy.ps1
    .\Test-HybridFreeBusy.ps1 -OnPremMailbox anna@contoso.com -ExoMailbox ben@contoso.com
    .\Test-HybridFreeBusy.ps1 -OnPremMailbox anna@contoso.com -OutputPath C:\Temp\fb-check.csv

.NOTES
    Exchange Server 2016/2019/SE, Windows PowerShell 5.1, Exchange Management Shell.
    Exit code: 0 = no FAIL, 1 = at least one FAIL.
    Source for builds, override and OAuth test: Microsoft Learn, "Deploy dedicated Exchange hybrid app".
#>
[CmdletBinding()]
param(
    [string]$OnPremMailbox,
    [string]$ExoMailbox,
    [string]$OutputPath,
    [switch]$SkipNetwork,
    [ValidateRange(1, 50)][int]$EwsLogFiles = 3,
    [switch]$PassThru
)

$script:Version = '1.1.0'
$ErrorActionPreference = 'Stop'
# Keep the window open after "Run with PowerShell", so that the reason can be read.
trap { Write-Host "$_" -ForegroundColor Red; Wait-ToolWindow; break }

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-ExchangeServer', 'Get-IntraOrganizationConnector', 'Get-SettingOverride', 'Get-AuthServer', 'Get-AuthConfig')
$script:ToolIsGui       = $false
$script:ToolLanguage = 'en'
# <prolog:start v1 - Quelle: build/Prolog.Start.ps1, eingefügt von build/Sync-Prolog.ps1.
#                    NICHT von Hand ändern - build/Test-Prolog.ps1 meldet jede Abweichung.>
# Erwartet davor gesetzt:
#   $script:ToolLanguage = 'de'|'en'      (Sprache der Rückfragen, Vorgabe de)
#   $script:ToolIsGui    = $true|$false   (bei $true keine Konsolenausgabe)

function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }

# Kann hier jemand antworten? Geplante Aufgaben, Dienste, -NonInteractive und umgeleitete Eingaben nicht.
function Test-ToolInteractive {
    if (-not [Environment]::UserInteractive) { return $false }
    if (@([Environment]::GetCommandLineArgs() | Where-Object { $_ -match '^[-/]noni' }).Count) { return $false }
    try { return -not [Console]::IsInputRedirected } catch { return $true }
}

# Fragt einen Wert ab, bis er passt. -Check gibt bei einem Fehler den Hinweistext zurück, sonst nichts.
function Read-ToolValue {
    param(
        [Parameter(Mandatory)][string]$Prompt,
        [string]$Default,
        [scriptblock]$Check,
        [switch]$Optional,
        [string]$ParameterName
    )
    if (-not (Test-ToolInteractive)) {
        if ($Optional -or $Default) { return $Default }
        throw (Get-ToolText "Ohne Rückfrage muss die Angabe als Parameter -$ParameterName kommen. Es fehlt: $Prompt" `
                            "Without a prompt, the value must be passed as parameter -$ParameterName. Missing: $Prompt")
    }
    $hint = if ($Default) { " [$Default]" } elseif ($Optional) { Get-ToolText ' (leer = überspringen)' ' (empty = skip)' } else { '' }
    while ($true) {
        # Anführungszeichen entfernen: "Als Pfad kopieren" im Explorer setzt sie um den Pfad.
        $value = "$(Read-Host "$Prompt$hint")".Trim().Trim('"')
        if (-not $value) { $value = $Default }
        if (-not $value) {
            if ($Optional) { return '' }
            Write-Host (Get-ToolText '  Hier wird eine Angabe gebraucht.' '  A value is needed here.') -ForegroundColor Yellow
            continue
        }
        $problem = if ($Check) { & $Check $value }
        if (-not $problem) { return $value }
        Write-Host "  $problem" -ForegroundColor Yellow
    }
}

# Auswahl aus einer nummerierten Liste, gibt den Index ab 0 zurück.
function Read-ToolChoice {
    param(
        [Parameter(Mandatory)][string]$Prompt,
        [Parameter(Mandatory)][string[]]$Options,
        [int]$Default = 0,
        [string]$ParameterName
    )
    if (-not (Test-ToolInteractive)) {
        throw (Get-ToolText "Ohne Rückfrage muss die Auswahl als Parameter kommen: $ParameterName. Es fehlt: $Prompt" `
                            "Without a prompt, the choice must be passed as a parameter: $ParameterName. Missing: $Prompt")
    }
    Write-Host "`n$Prompt" -ForegroundColor Cyan
    for ($i = 0; $i -lt $Options.Count; $i++) { Write-Host ('  {0}  {1}' -f ($i + 1), $Options[$i]) }
    while ($true) {
        $value = "$(Read-Host "$(Get-ToolText 'Nummer' 'Number') [$($Default + 1)]")".Trim()
        if (-not $value) { return $Default }
        $number = 0
        if ([int]::TryParse($value, [ref]$number) -and $number -ge 1 -and $number -le $Options.Count) { return $number - 1 }
        Write-Host (Get-ToolText "  Bitte eine Zahl von 1 bis $($Options.Count)." "  Please enter a number from 1 to $($Options.Count).") -ForegroundColor Yellow
    }
}

# Ja/Nein-Frage. Ohne Bediener gilt die Vorgabe, deshalb bei Änderungen -DefaultYes weglassen.
function Read-ToolYesNo {
    param([Parameter(Mandatory)][string]$Prompt, [switch]$DefaultYes)
    if (-not (Test-ToolInteractive)) { return [bool]$DefaultYes }
    $hint = if ($DefaultYes) { Get-ToolText '[J/n]' '[Y/n]' } else { Get-ToolText '[j/N]' '[y/N]' }
    while ($true) {
        $value = "$(Read-Host "$Prompt $hint")".Trim()
        if (-not $value) { return [bool]$DefaultYes }
        if ($value -match '^(j|ja|y|yes)$') { return $true }
        if ($value -match '^(n|nein|no)$') { return $false }
    }
}

# Bietet am Ende an, einen Bericht oder Ordner zu öffnen. Ohne Bediener geschieht nichts.
function Open-ToolResult([string]$Path) {
    if (-not (Test-ToolInteractive) -or -not (Test-Path -LiteralPath $Path)) { return }
    if (Read-ToolYesNo -Prompt (Get-ToolText 'Ergebnis jetzt öffnen?' 'Open the result now?') -DefaultYes) { Invoke-Item -LiteralPath $Path }
}

# Sorgt dafür, dass ein Modul aus der PowerShell Gallery in ausreichender Fassung da ist.
# Fehlt es, wird es für den angemeldeten Benutzer installiert. Gibt das Modul zurück, sonst Abbruch mit Grund.
function Install-ToolModule {
    param([Parameter(Mandatory)][string]$Name, [string]$MinimumVersion = '0.0')
    $find = { Get-Module -ListAvailable $Name | Where-Object { $_.Version -ge [Version]$MinimumVersion } |
              Sort-Object Version -Descending | Select-Object -First 1 }
    $module = & $find
    if ($module) { return $module }

    $text = Get-ToolText "Das Modul $Name fehlt oder ist zu alt und wird jetzt für deinen Benutzer installiert. Das dauert etwa eine Minute." `
                         "The module $Name is missing or too old and is now being installed for your user. This takes about a minute."
    if (-not $script:ToolIsGui) { Write-Host $text -ForegroundColor Cyan }
    Write-Progress -Activity $Name -Status $text
    try {
        if ($PSVersionTable.PSEdition -ne 'Core') {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            # Ohne diesen Anbieter fragt Install-Module nach, in einem Fenster ohne Konsole bliebe es dabei stehen.
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [Version]'2.8.5.201' })) {
                $null = Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop
            }
        }
        Install-Module -Name $Name -MinimumVersion $MinimumVersion -Scope CurrentUser -Repository PSGallery -Force -AllowClobber -ErrorAction Stop
    } catch {
        throw (Get-ToolText "Das Modul $Name ließ sich nicht installieren: $($_.Exception.Message)`n`nOhne Internetzugang auf einem anderen Rechner laden (Save-Module $Name) und in einen Ordner aus `$env:PSModulePath kopieren." `
                            "The module $Name could not be installed: $($_.Exception.Message)`n`nWithout internet access, download it on another computer (Save-Module $Name) and copy it to a folder in `$env:PSModulePath.")
    } finally { Write-Progress -Activity $Name -Completed }

    $module = & $find
    if (-not $module) {
        throw (Get-ToolText "Das Modul $Name wurde installiert, ist aber nicht auffindbar. Bitte ein neues PowerShell-Fenster öffnen und erneut starten." `
                            "The module $Name was installed but cannot be found. Please open a new PowerShell window and start again.")
    }
    $module
}

# Nach "Mit PowerShell ausführen" schließt sich das Fenster sofort. Dann auf Enter warten, sonst nicht.
function Wait-ToolWindow {
    if (-not (Test-ToolInteractive)) { return }
    try {
        $me = Get-CimInstance Win32_Process -Filter "ProcessId=$PID" -ErrorAction Stop
        $parent = Get-Process -Id $me.ParentProcessId -ErrorAction Stop
        if ($parent.ProcessName -ne 'explorer' -or $me.CommandLine -notmatch '\.ps1' -or $me.CommandLine -match '-noe') { return }
    } catch { return }
    $null = Read-Host (Get-ToolText "`nFertig. Enter schließt das Fenster" "`nDone. Press Enter to close the window")
}
# </prolog:start>
# <prolog:onprem v2 - Quelle: build/Prolog.OnPrem.ps1, eingefügt von build/Sync-Prolog.ps1.
#                     NICHT von Hand ändern - build/Test-Prolog.ps1 meldet jede Abweichung.>
# Erwartet davor gesetzt:
#   $script:RequiredCmdlets = @('Get-Queue')      (Cmdlets, die das Werkzeug wirklich braucht)
#   $script:ToolIsGui       = $true|$false        (bei $true kommen Fehler als MessageBox)
#   Start-Prolog                                  (liefert Get-ToolText)
function Initialize-OnPremPrerequisite {
    [CmdletBinding()]
    param(
        [string[]]$Cmdlets = $script:RequiredCmdlets,
        [bool]$Gui         = [bool]$script:ToolIsGui
    )

    function Stop-WithReason([string]$Text) {
        # Eine mit -noConsole gebaute EXE hat kein Fenster für Write-Host oder throw;
        # ohne MessageBox bliebe der Start wortlos erfolglos.
        if ($Gui) {
            try {
                Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
                [void][System.Windows.Forms.MessageBox]::Show($Text, (Get-ToolText 'Voraussetzung fehlt' 'Prerequisite missing'), 'OK', 'Warning')
            } catch { Write-Warning $Text }
        }
        throw $Text
    }

    # 1. Das Exchange-Snap-in ist .NET-Framework-Code und lädt nur in Windows PowerShell 5.1.
    #    In PowerShell 7 scheitert Add-PSSnapin mit einer Meldung, die das nicht verrät.
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Stop-WithReason (Get-ToolText ("Dieses Werkzeug braucht die Exchange-Verwaltungsshell und läuft deshalb nur in " +
                         "Windows PowerShell 5.1, nicht in PowerShell $($PSVersionTable.PSVersion).`n`n" +
                         'Über "Exchange Management Shell" starten oder powershell.exe statt pwsh.exe verwenden.') `
                         ("This tool needs the Exchange Management Shell and therefore only runs in " +
                         "Windows PowerShell 5.1, not in PowerShell $($PSVersionTable.PSVersion).`n`n" +
                         'Start it from the "Exchange Management Shell" or use powershell.exe instead of pwsh.exe.'))
    }

    # 2. Snap-in laden, falls die Sitzung es noch nicht hat (etwa beim Start per Doppelklick
    #    oder aus einer EXE heraus - dort ist die EMS-Umgebung nicht vorhanden).
    if (-not (Get-PSSnapin -Name Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction SilentlyContinue)) {
        if (-not (Get-PSSnapin -Registered -Name Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction SilentlyContinue)) {
            Stop-WithReason (Get-ToolText ("Auf diesem Rechner ist keine Exchange-Verwaltungsshell installiert.`n`n" +
                             'Dieses Werkzeug gehört auf einen Exchange-Server oder einen Rechner mit den Exchange-Verwaltungswerkzeugen.') `
                             ("The Exchange Management Shell is not installed on this computer.`n`n" +
                             'Run this tool on an Exchange server or on a computer with the Exchange management tools.'))
        }
        try { Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop }
        catch { Stop-WithReason (Get-ToolText "Das Exchange-Snap-in ließ sich nicht laden: $($_.Exception.Message)" "The Exchange snap-in could not be loaded: $($_.Exception.Message)") }
    }

    # 3. Snap-in geladen heißt noch nicht berechtigt: auch on-premises blendet RBAC
    #    Cmdlets aus, für die die Rolle nicht reicht.
    $fehlt = @($Cmdlets | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) })
    if ($fehlt) {
        Stop-WithReason ((Get-ToolText "Die Exchange-Verwaltungsshell ist geladen, aber diese Cmdlets fehlen:`n" `
                                        "The Exchange Management Shell is loaded, but these cmdlets are missing:`n") +
                         ("    " + ($fehlt -join "`n    ")) +
                         (Get-ToolText "`n`nDas ist eine Frage der RBAC-Rolle, nicht der Installation." `
                                       "`n`nThis is a matter of the RBAC role, not of the installation."))
    }

    # 4. Exchange gibt Datumsangaben und Zahlen in der Sprache des Servers zurück.
    #    Ohne feste Kultur brechen Vergleiche und Parser auf deutschen Systemen.
    [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
}
Initialize-OnPremPrerequisite
# </prolog:onprem>

# ---------------------------------------------------------------------------------------------
# Pure evaluation functions: plain objects in, result rows out. No Exchange calls in here, so
# tests can feed them with mock objects.
# ---------------------------------------------------------------------------------------------

$script:FirstPartyAppId = '00000002-0000-0ff1-ce00-000000000000'
$script:GraphMinBuild   = [version]'15.2.2562.41'

function New-CheckResult {
    param([int]$Step, [string]$Check, [ValidateSet('OK', 'WARN', 'FAIL', 'INFO', 'SKIP')][string]$Status,
          [string]$Finding, [string]$Fix = '')
    [pscustomobject]@{ Step = $Step; Status = $Status; Check = $Check; Finding = $Finding; Fix = $Fix }
}

function ConvertTo-ExchangeBuild {
    # "Version 15.2 (Build 2562.17)" -> 15.2.2562.17; a plain "15.2.2562.17" also works.
    param($Value)
    $s = "$Value"
    $m = [regex]::Match($s, 'Version\s+(\d+)\.(\d+)\s+\(Build\s+(\d+)\.(\d+)\)')
    if ($m.Success) { return [version]('{0}.{1}.{2}.{3}' -f $m.Groups[1].Value, $m.Groups[2].Value, $m.Groups[3].Value, $m.Groups[4].Value) }
    $m = [regex]::Match($s, '(\d+)\.(\d+)\.(\d+)\.(\d+)')
    if ($m.Success) { return [version]$m.Value }
    $null
}

function Get-DedicatedAppMinBuild {
    # Minimum builds from Microsoft Learn, "Supported Exchange Server versions".
    # Returns the minimum for the build's product line, or $null when that line has none.
    param([version]$Build)
    if (-not $Build) { return $null }
    if ($Build.Major -ne 15) { return $null }
    if ($Build.Minor -eq 2 -and $Build.Build -ge 2562) { return [version]'15.2.2562.17' }   # SE
    if ($Build.Minor -eq 2 -and $Build.Build -eq 1748) { return [version]'15.2.1748.24' }   # 2019 CU15 + Apr 2025 HU
    if ($Build.Minor -eq 2 -and $Build.Build -eq 1544) { return [version]'15.2.1544.25' }   # 2019 CU14 + Apr 2025 HU
    if ($Build.Minor -eq 1 -and $Build.Build -eq 2507) { return [version]'15.1.2507.55' }   # 2016 CU23 + Apr 2025 HU
    $null
}

function Test-ServerBuild {
    # Step 4. $Servers: objects with Name, DisplayBuild ([version]), FileBuild ([version] or $null).
    # FileBuild comes from ExSetup.exe on this server; AdminDisplayVersion does not include
    # hotfix updates, so a low DisplayBuild alone is only a warning.
    param([object[]]$Servers)
    foreach ($s in $Servers) {
        if (-not $s.FileBuild -and -not $s.DisplayBuild) {
            New-CheckResult 4 "Build $($s.Name)" 'WARN' 'Build could not be read' 'Check ExSetup.exe on that server: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion'
            continue
        }
        $build  = if ($s.FileBuild) { [version]$s.FileBuild } else { [version]$s.DisplayBuild }
        $source = if ($s.FileBuild) { 'ExSetup.exe' } else { 'AdminDisplayVersion' }
        $min    = Get-DedicatedAppMinBuild $build
        $graph  = if ($build -ge $script:GraphMinBuild) { 'Graph route supported' } else { 'EWS route only (Graph needs 15.2.2562.41)' }
        $check  = "Build $($s.Name)"
        if (-not $min) {
            if ($s.FileBuild) {
                New-CheckResult 4 $check 'FAIL' "$build ($source) cannot use the dedicated hybrid app" 'Update to a supported build: SE, 2019 CU14/CU15 or 2016 CU23 with the April 2025 HU or later.'
            } else {
                New-CheckResult 4 $check 'WARN' "$build ($source) is not a known dedicated-app build line" 'AdminDisplayVersion does not show hotfix updates - check ExSetup.exe on that server: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion'
            }
        } elseif ($build -ge $min) {
            New-CheckResult 4 $check 'OK' "$build ($source) - dedicated app supported, $graph"
        } elseif ($s.FileBuild) {
            New-CheckResult 4 $check 'FAIL' "$build ($source) is below $min - the shared service principal is blocked since 31 Oct 2025" "Install the hotfix update that brings the server to $min or later."
        } else {
            New-CheckResult 4 $check 'WARN' "$build ($source) is below $min, but AdminDisplayVersion does not show hotfix updates" 'Check ExSetup.exe on that server: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion'
        }
    }
}

function Get-TenantRoutingDomain {
    # *.mail.onmicrosoft.com from the connector domains or a remote routing address.
    param([string[]]$Candidates)
    @($Candidates | ForEach-Object { "$_".Trim().TrimStart('*').TrimStart('.') } |
      Where-Object { $_ -match '\.mail\.onmicrosoft\.com$' } | Select-Object -Unique)
}

function Test-RemoteRouting {
    # Step 2. $Recipient: Get-RemoteMailbox output (RemoteRoutingAddress) or $null.
    param($Recipient, [string]$Address)
    if (-not $Address) { return New-CheckResult 2 'Target is a remote mailbox' 'SKIP' 'Pass -ExoMailbox to check the target object.' }
    if (-not $Recipient) {
        return New-CheckResult 2 'Target is a remote mailbox' 'FAIL' "$Address is not a remote mailbox on-premises" 'Free/busy for a cloud mailbox needs an on-premises remote mailbox object (Enable-RemoteMailbox / directory sync).'
    }
    $rra = "$($Recipient.RemoteRoutingAddress)" -replace '^(?i)smtp:', ''
    if ($rra -match '@[^@]+\.mail\.onmicrosoft\.com$') {
        New-CheckResult 2 'Target is a remote mailbox' 'OK' "$Address routes to $rra"
    } else {
        New-CheckResult 2 'Target is a remote mailbox' 'FAIL' "$Address routes to '$rra', not to <tenant>.mail.onmicrosoft.com" "Set-RemoteMailbox '$Address' -RemoteRoutingAddress <alias>@<tenant>.mail.onmicrosoft.com"
    }
}

function Test-IntraOrgConnector {
    # Step 3. $Connectors: objects with Name, Enabled, TargetAddressDomains, DiscoveryEndpoint.
    # $RoutingDomain: the tenant routing domain of the target, if known.
    param([object[]]$Connectors, [string]$RoutingDomain)
    $check = 'IntraOrganizationConnector'
    $all = @($Connectors | Where-Object { $_ })
    if (-not $all) {
        return New-CheckResult 3 $check 'FAIL' 'No IntraOrganizationConnector - lookups fall back to the organization relationship (DAuth), which no longer reaches Exchange Online' 'Run the Hybrid Configuration Wizard with "OAuth, Intra Organization Connector and Organization Relationship".'
    }
    $enabled = @($all | Where-Object { "$($_.Enabled)" -eq 'True' })
    if (-not $enabled) {
        return New-CheckResult 3 $check 'FAIL' "Connector(s) disabled: $(@($all.Name) -join ', ')" "Set-IntraOrganizationConnector '$($all[0].Name)' -Enabled `$true"
    }
    $want = if ($RoutingDomain) { $RoutingDomain } else { $null }
    $hit = @($enabled | Where-Object {
        $doms = Get-TenantRoutingDomain @($_.TargetAddressDomains | ForEach-Object { "$_" })
        if ($want) { $doms -contains $want } else { $doms.Count -gt 0 }
    })
    if ($hit) {
        $c = $hit[0]
        New-CheckResult 3 $check 'OK' ("'{0}' enabled for {1}, discovery {2}" -f $c.Name, ((@($c.TargetAddressDomains) | ForEach-Object { "$_" }) -join ', '), $c.DiscoveryEndpoint)
    } else {
        $missing = if ($want) { $want } else { '<tenant>.mail.onmicrosoft.com' }
        New-CheckResult 3 $check 'FAIL' "No enabled connector lists $missing" "Set-IntraOrganizationConnector '$($enabled[0].Name)' -TargetAddressDomains @{Add='$missing'}"
    }
}

function Test-DedicatedAppOverride {
    # Step 5. $Overrides: Get-SettingOverride output. Matched by section, never by name:
    # the name is free text and differs between HCW, script and hand-made overrides.
    param([object[]]$Overrides, [datetime]$Now = (Get-Date))
    $check = 'Dedicated hybrid app enabled'
    $ov = @($Overrides | Where-Object { "$($_.SectionName)" -eq 'ExchangeOnpremAsThirdPartyAppId' })
    $enable = 'New-SettingOverride -Name "EnableExchangeHybrid3PAppFeature" -Component Global -Section ExchangeOnpremAsThirdPartyAppId -Parameters @("Enabled=true") -Reason "Enable dedicated Exchange hybrid app"; Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh'
    if (-not $ov) {
        return New-CheckResult 5 $check 'FAIL' 'No setting override for section ExchangeOnpremAsThirdPartyAppId - Exchange still uses the shared service principal (blocked since 31 Oct 2025). HCW creates the app but does not enable it.' $enable
    }
    $on = @($ov | Where-Object { @($_.Parameters | ForEach-Object { "$_" }) -match '^\s*Enabled\s*=\s*true\s*$' })
    if (-not $on) {
        return New-CheckResult 5 $check 'FAIL' "Override '$($ov[0].Name)' exists but is not Enabled=true" "Set-SettingOverride '$($ov[0].Name)' -Parameters @('Enabled=true'), then refresh VariantConfiguration."
    }
    $o = $on[0]
    $scope = @($o.Server | Where-Object { "$_" })
    if ($scope) {
        return New-CheckResult 5 $check 'WARN' "Override '$($o.Name)' applies only to: $($scope -join ', ')" 'Other servers still use the shared service principal - create the override without -Server.'
    }
    if ($o.WhenChanged -and ($Now - [datetime]$o.WhenChanged).TotalMinutes -lt 60) {
        $min = [int]($Now - [datetime]$o.WhenChanged).TotalMinutes
        return New-CheckResult 5 $check 'WARN' "Override '$($o.Name)' enabled, but changed only $min minute(s) ago" 'Exchange can take up to 60 minutes to pick it up. Refresh VariantConfiguration, recycle MSExchangeServicesAppPool, test again later.'
    }
    New-CheckResult 5 $check 'OK' "Override '$($o.Name)' enabled organization-wide"
}

function Test-AuthServerAppId {
    # Step 6. $AuthServers: Get-AuthServer output. Returns the result rows; the app IDs found
    # are in the Finding text and also returned by Get-DedicatedAppId.
    param([object[]]$AuthServers)
    $check = 'EvoSts auth server app ID'
    $evo = @($AuthServers | Where-Object { "$($_.Name)" -like '*EvoSts*' })
    if (-not $evo) {
        return New-CheckResult 6 $check 'FAIL' 'No EvoSts auth server - hybrid OAuth is not configured' 'Run the Hybrid Configuration Wizard (OAuth), then ConfigureExchangeHybridApplication.ps1.'
    }
    foreach ($a in $evo) {
        $id = "$($a.ApplicationIdentifier)".Trim()
        if ("$($a.Enabled)" -ne 'True') {
            New-CheckResult 6 $check 'FAIL' "'$($a.Name)' is disabled" "Set-AuthServer '$($a.Name)' -Enabled `$true"
        } elseif (-not $id) {
            New-CheckResult 6 $check 'FAIL' "'$($a.Name)' has no ApplicationIdentifier - Exchange requests tokens as the shared first-party app" '.\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication (or -ConfigureAuthServer -CustomAppId <appId> -TenantId <tenantId>)'
        } elseif ($id -eq $script:FirstPartyAppId) {
            New-CheckResult 6 $check 'FAIL' "'$($a.Name)' points to the shared first-party app $id" '.\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication'
        } else {
            New-CheckResult 6 $check 'OK' "'$($a.Name)' uses app $id"
        }
    }
}

function Get-DedicatedAppId {
    param([object[]]$AuthServers)
    @($AuthServers | Where-Object { "$($_.Name)" -like '*EvoSts*' -and "$($_.Enabled)" -eq 'True' } |
      ForEach-Object { "$($_.ApplicationIdentifier)".Trim() } |
      Where-Object { $_ -and $_ -ne $script:FirstPartyAppId })
}

function Get-OAuthAppId {
    # Microsoft Learn: Detail.FullId contains "L:<appId>-AS:" for the app the token was issued to.
    param($Result)
    $full = if ($Result.Detail -and $Result.Detail.PSObject.Properties['FullId']) { "$($Result.Detail.FullId)" } else { "$($Result.Detail)" }
    $m = [regex]::Match($full, 'L:(?<guid>[0-9a-fA-F-]{36})-AS:')
    if ($m.Success) { $m.Groups['guid'].Value } else { $null }
}

function Test-OAuthResult {
    # Step 7. $Result: Test-OAuthConnectivity output (ResultType, Detail). $ExpectedAppIds from step 6.
    param($Result, [string[]]$ExpectedAppIds, [string]$Mailbox, [string]$ErrorText)
    $check = 'Token for the dedicated app'
    if (-not $Mailbox) { return New-CheckResult 7 $check 'SKIP' 'Pass -OnPremMailbox to run Test-OAuthConnectivity.' }
    if ($ErrorText) { return New-CheckResult 7 $check 'FAIL' "Test-OAuthConnectivity failed: $ErrorText" 'Run it by hand and read $r.Detail.FullId.' }
    $type = "$($Result.ResultType)"
    $app  = Get-OAuthAppId $Result
    $certHint = 'Check: auth certificate uploaded to the app (ConfigureExchangeHybridApplication.ps1 -UpdateCertificate), API permissions consented, outbound login.microsoftonline.com, Entra service principal sign-ins / Conditional Access.'
    if ($type -ne 'Success') {
        $detail = ("$($Result.Detail)" -replace '\s+', ' ').Trim()
        if ($detail.Length -gt 300) { $detail = $detail.Substring(0, 300) + '...' }
        return New-CheckResult 7 $check 'FAIL' "ResultType $type. $detail" $certHint
    }
    if (-not $app) {
        return New-CheckResult 7 $check 'WARN' 'Success, but no app ID found in Detail.FullId' 'Read $r.Detail.FullId by hand.'
    }
    if ($app -eq $script:FirstPartyAppId) {
        return New-CheckResult 7 $check 'FAIL' "Token issued to the shared first-party app $app" 'Enable the dedicated app (step 5) and set the auth server app ID (step 6).'
    }
    if ($ExpectedAppIds -and ($ExpectedAppIds -notcontains $app)) {
        return New-CheckResult 7 $check 'FAIL' "Token issued to $app, but the EvoSts auth server names $($ExpectedAppIds -join ', ')" 'Check which app is configured; rerun ConfigureExchangeHybridApplication.ps1.'
    }
    New-CheckResult 7 $check 'OK' "Success, token issued to app $app (tested from this server)"
}

function Test-AuthCertificate {
    # Step 7. $AuthConfig: Get-AuthConfig output. $Certificates: certificates of this server
    # (Thumbprint, NotAfter).
    param($AuthConfig, [object[]]$Certificates, [datetime]$Now = (Get-Date))
    $check = 'Auth certificate'
    $tp = "$($AuthConfig.CurrentCertificateThumbprint)".Trim()
    if (-not $tp) { return New-CheckResult 7 $check 'FAIL' 'Get-AuthConfig has no CurrentCertificateThumbprint' 'Create and publish a new auth certificate (Microsoft Learn: Maintain the Exchange Server OAuth certificate).' }
    $c = @($Certificates | Where-Object { "$($_.Thumbprint)" -eq $tp })
    if (-not $c) { return New-CheckResult 7 $check 'WARN' "Auth certificate $tp is not in this server's store" 'Every server needs the auth certificate - check Get-ExchangeCertificate -Thumbprint on this server.' }
    $days = [int]([datetime]$c[0].NotAfter - $Now).TotalDays
    if ($days -lt 0) { return New-CheckResult 7 $check 'FAIL' "Auth certificate $tp expired $(-$days) day(s) ago" 'Renew the auth certificate, then ConfigureExchangeHybridApplication.ps1 -UpdateCertificate.' }
    $next = "$($AuthConfig.NextCertificateThumbprint)".Trim()
    if ($days -lt 30) {
        $extra = if ($next) { " Next certificate $next is staged - upload it to the app as well." } else { '' }
        return New-CheckResult 7 $check 'WARN' "Auth certificate $tp expires in $days day(s).$extra" 'Renew it and run ConfigureExchangeHybridApplication.ps1 -UpdateCertificate.'
    }
    New-CheckResult 7 $check 'OK' "Auth certificate $tp valid for $days more day(s)"
}

function Get-GraphOverride {
    # The Graph override is matched by name or section, because Microsoft documents only its name.
    param([object[]]$Overrides, [switch]$EnabledOnly)
    $g = @($Overrides | Where-Object { "$($_.Name)" -match 'RouteThroughMSGraph' -or "$($_.SectionName)" -match 'RouteThroughMSGraph' })
    if ($EnabledOnly) { $g = @($g | Where-Object { @($_.Parameters | ForEach-Object { "$_" }) -match '^\s*Enabled\s*=\s*true\s*$' }) }
    $g
}

function Test-GraphRoute {
    # Step 8. Which route is configured to Exchange Online? Test-EwsLogRoute shows the one used.
    param([object[]]$Overrides, [object[]]$Servers)
    $check = 'Route to Exchange Online'
    $g = @(Get-GraphOverride $Overrides)
    $on = @(Get-GraphOverride $Overrides -EnabledOnly)
    # Below the Graph build for sure (ExSetup.exe on this server) or only by AdminDisplayVersion,
    # which does not include hotfix updates - the second is only a warning.
    $lowSure   = @($Servers | Where-Object { $_.FileBuild -and [version]$_.FileBuild -lt $script:GraphMinBuild })
    $lowUnsure = @($Servers | Where-Object { -not $_.FileBuild -and (-not $_.DisplayBuild -or [version]$_.DisplayBuild -lt $script:GraphMinBuild) })
    if ($on) {
        if ($lowSure) {
            return New-CheckResult 8 $check 'FAIL' "Graph route enabled, but below 15.2.2562.41: $(@($lowSure.Name) -join ', ')" 'Install the May 2026 HU (or later) on every server, or remove the override.'
        }
        if ($lowUnsure) {
            return New-CheckResult 8 $check 'WARN' "Graph route enabled; AdminDisplayVersion shows below 15.2.2562.41 for: $(@($lowUnsure.Name) -join ', ')" 'AdminDisplayVersion does not show hotfix updates - check ExSetup.exe on those servers, or run this script there.'
        }
        return New-CheckResult 8 $check 'OK' "Graph route enabled ('$($on[0].Name)') - lookups go to graph.microsoft.com"
    }
    $how = if ($g) { "Graph override '$($g[0].Name)' is not Enabled=true" } else { 'No Graph override' }
    $fix = if ($lowSure) { 'Graph needs Exchange SE with the May 2026 HU (15.2.2562.41) on all servers.' } else { 'To switch to Graph: .\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication (adds Graph permissions and the override).' }
    New-CheckResult 8 $check 'INFO' "$how - lookups use EWS in Exchange Online (outlook.office365.com)" $fix
}

function Test-EndpointResult {
    # Steps 7/8. $Results: objects with Host, Ok (bool), Error. $Proxy: InternetWebProxy, if set -
    # then a failed direct test is expected and only a warning.
    param([object[]]$Results, [string]$Proxy)
    foreach ($r in $Results) {
        $step = if ($r.Host -eq 'login.microsoftonline.com') { 7 } else { 8 }
        $check = "TCP 443 $($r.Host)"
        if ($r.Ok) { New-CheckResult $step $check 'OK' 'reachable directly' }
        elseif ($Proxy) { New-CheckResult $step $check 'WARN' "not reachable directly ($($r.Error)); InternetWebProxy is $Proxy" 'Direct test only - verify the proxy allows this host and does not inspect TLS.' }
        else { New-CheckResult $step $check 'FAIL' "not reachable ($($r.Error))" 'Allow outbound 443 to this host (firewall, proxy, TLS inspection).' }
    }
}

function Test-ContainsAddress {
    # Does the text contain one of the addresses as a whole (ben@ must not match ruben@)?
    param([string]$Text, [string[]]$Addresses)
    foreach ($a in @($Addresses | Where-Object { $_ })) {
        if ($Text -match ('(?i)(?<![\w.+-])' + [regex]::Escape($a) + '(?![\w-])')) { return $true }
    }
    $false
}

function Get-NewestLog {
    # Newest logs, oldest first. The name decides (..._2026122302-1.LOG): the directory shows an old
    # LastWriteTime for files that are still open.
    param([object[]]$Files, [int]$Count = 1)
    $Files | Where-Object { $_ } | Sort-Object `
        @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { $Matches[1].PadRight(10, '0') } else { '' } } },
        @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { [int]$Matches[2] } else { 0 } } },
        LastWriteTime | Select-Object -Last $Count
}

function Get-EwsLogLookup {
    # GetUserAvailability lines -> one object per lookup to Exchange Online. AS.ReqStats holds one
    # section per target: "Target-<URL>|AT-<PII>address</PII>|...|QT-FederatedCrossForest|...|;".
    # Targets on other hosts (on-premises servers, other organizations) are not counted.
    param([object[]]$Lines)
    foreach ($l in @($Lines | Where-Object { $_ })) {
        $text = "$($l.Line)"
        if ($text -notmatch 'GetUserAvailability' -or $text -notmatch 'AS\.ReqStats=') { continue }
        $time = $null
        $m = [regex]::Match($text, '^(\d{4}-\d\d-\d\dT[\d:.]+Z)')
        if ($m.Success) {
            $time = [datetime]::Parse($m.Groups[1].Value, [Globalization.CultureInfo]::InvariantCulture, [Globalization.DateTimeStyles]::RoundtripKind)
        }
        $stats = $text.Substring($text.IndexOf('AS.ReqStats='))
        foreach ($t in [regex]::Matches($stats, 'Target-(?<url>https?://[^|;\s]+)(?<rest>(?:(?!Target-http)[^;])*)')) {
            $u = $null
            if (-not [uri]::TryCreate($t.Groups['url'].Value, [UriKind]::Absolute, [ref]$u)) { continue }
            $route = switch ($u.Host) { 'graph.microsoft.com' { 'Graph' } 'outlook.office365.com' { 'EWS' } default { $null } }
            if (-not $route) { continue }
            [pscustomobject]@{ Route = $route; HostName = $u.Host; Time = $time; Filename = $l.Filename; LineNumber = $l.LineNumber; Section = $t.Value }
        }
    }
}

function Test-EwsLogRoute {
    # Step 8. Which route did the last lookup really take? $Lines: Select-String results, oldest
    # first. $Addresses: the target's addresses - the log names the routing address, not the
    # primary one. $Overrides: Get-SettingOverride output; -OverridesUnknown when it failed.
    param([object[]]$Lines, [int]$FileCount, [string[]]$Addresses, [object[]]$Overrides, [switch]$OverridesUnknown)
    $check = 'Route used (EWS log, this server)'
    $again = 'Trigger a lookup On-Prem -> EXO through this server (Outlook, or ExchangeTester Free/Busy), then run the check again; -EwsLogFiles searches further back.'
    if ($FileCount -eq 0) { return New-CheckResult 8 $check 'SKIP' 'No EWS log files found on this server.' }
    $all = @(Get-EwsLogLookup $Lines)
    if (-not $all) { return New-CheckResult 8 $check 'SKIP' "No lookup to Exchange Online in the last $FileCount file(s). $again" }
    $hit = $all
    if (@($Addresses | Where-Object { $_ })) {
        $hit = @($all | Where-Object { Test-ContainsAddress $_.Section $Addresses })
        if (-not $hit) { return New-CheckResult 8 $check 'SKIP' "$($all.Count) lookup(s) to Exchange Online in the last $FileCount file(s), none for $($Addresses[0]). $again" }
    }
    $last = $hit[-1]
    $when = if ($last.Time) { $last.Time.ToString('yyyy-MM-dd HH:mm:ss') + ' UTC' } else { 'time unknown' }
    $what = "Last lookup used $($last.Route) ($($last.HostName), $when, $($last.Filename):$($last.LineNumber))"
    if ($OverridesUnknown) { return New-CheckResult 8 $check 'INFO' "$what; the configured route is unknown" }
    $on = @(Get-GraphOverride $Overrides -EnabledOnly)
    if ($on) {
        if ($last.Route -eq 'Graph') { return New-CheckResult 8 $check 'OK' "$what - matches the Graph override" }
        $changed = if ($on[0].WhenChanged) { ([datetime]$on[0].WhenChanged).ToUniversalTime() } else { $null }
        if ($changed -and $last.Time -and $last.Time -lt $changed) {
            return New-CheckResult 8 $check 'WARN' "$what, but the Graph override was changed later ($($changed.ToString('yyyy-MM-dd HH:mm:ss')) UTC)" "The log entry is older than the override. $again"
        }
        return New-CheckResult 8 $check 'WARN' "$what, although the Graph override is enabled" 'The override has not taken effect on this server, or not when that lookup ran: refresh VariantConfiguration (Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh), recycle MSExchangeServicesAppPool, allow some time, trigger a new lookup. Check the build of this server (step 4) as well.'
    }
    if ($last.Route -eq 'Graph') {
        return New-CheckResult 8 $check 'WARN' "$what, but no Graph override is enabled" "Either the override was removed after that lookup, or it has a name this script does not know. $again"
    }
    New-CheckResult 8 $check 'INFO' "$what - matches the configuration (no Graph override)"
}

function Test-EwsLogHit {
    # Step 8. $Hits: Select-String results (Line, Filename, LineNumber). $FileCount: files searched.
    # $Addresses: the target's addresses, the first one is shown.
    param([object[]]$Hits, [int]$FileCount, [string[]]$Addresses)
    $check = 'EWS log errors (this server)'
    if ($FileCount -eq 0) { return New-CheckResult 8 $check 'SKIP' 'No EWS log files found on this server.' }
    $h = @($Hits | Where-Object { $_ })
    $adr = @($Addresses | Where-Object { $_ })
    if ($adr) { $h = @($h | Where-Object { Test-ContainsAddress "$($_.Line)" $adr }) }
    $scope = if ($adr) { " for $($adr[0])" } else { '' }
    if (-not $h) { return New-CheckResult 8 $check 'OK' "No EXNL/ErrorProxy/Forbidden entries$scope in the last $FileCount file(s)" }
    $graph = @($h | Where-Object { "$($_.Line)" -match 'GraphWebRequest' }).Count
    $last = $h[-1]
    $line = ("$($last.Line)" -replace '\s+', ' ')
    if ($line.Length -gt 250) { $line = $line.Substring(0, 250) + '...' }
    $fix = if ($graph) { 'Graph request errors: check Graph API permissions/consent on the app and outbound graph.microsoft.com; delegate scenario see KB 5127092.' } else { 'Read the full lines in the EWS log; the inner error names the failing hop.' }
    New-CheckResult 8 $check 'WARN' ("{0} hit(s){1}, {2} Graph-related. Last: {3}:{4} {5}" -f $h.Count, $scope, $graph, $last.Filename, $last.LineNumber, $line) $fix
}

function Get-ResultLine {
    # The last line of the report. $Results in the order of the steps, $NotChecked: anything left out
    # that has no row of its own.
    param([object[]]$Results, [string[]]$NotChecked)
    $first = $Results | Where-Object Status -eq 'FAIL' | Select-Object -First 1
    if ($first) { return "RESULT: first broken step is $($first.Step) ($($first.Check)). Fix this first, then run again." }
    $open = @($Results | Where-Object Status -eq 'SKIP' | ForEach-Object { "$($_.Check) (step $($_.Step))" }) + @($NotChecked | Where-Object { $_ })
    $warn = @($Results | Where-Object Status -eq 'WARN').Count
    $line = if ($warn) { "RESULT: no failure, $warn warning(s)" } else { 'RESULT: no failure' }
    if ($open) { return "$line, but NOT CHECKED: $($open -join '; ')." }
    if ($warn) { "$line. Read them above." } else { "$line, everything on this side is in place." }
}

function Get-OverallExitCode {
    param([object[]]$Results)
    if (@($Results | Where-Object Status -eq 'FAIL').Count) { 1 } else { 0 }
}

# ---------------------------------------------------------------------------------------------
# Collection: Exchange calls. Each block is guarded - one failing cmdlet must not hide the rest.
# ---------------------------------------------------------------------------------------------

# The block must use -ErrorAction Stop: imported cmdlets (Exchange Management Shell, remote session)
# ignore $ErrorActionPreference of this script, and a failed query would look like an empty answer.
function Invoke-Guarded {
    param([scriptblock]$Block)
    try { , @(& $Block) } catch { $script:LastGuardError = $_.Exception.Message; $null }
}

function Get-LocalExSetupBuild {
    $exe = if ($env:ExchangeInstallPath) { Join-Path $env:ExchangeInstallPath 'Bin\ExSetup.exe' } else { $null }
    if ($exe -and (Test-Path $exe)) {
        try { return ConvertTo-ExchangeBuild (Get-Item $exe).VersionInfo.ProductVersion } catch { }
    }
    $null
}

function Get-EwsLogData {
    # Reads the newest EWS logs. Error is set if folder or files cannot be read; the other results
    # must survive that.
    param([string]$LogDir, [int]$Count)
    $d = @{ Files = @(); Hits = @(); Lookups = @(); Error = '' }
    if (-not $LogDir) { return $d }
    try {
        if (-not (Test-Path $LogDir -ErrorAction Stop)) { return $d }
        $d.Files = @(Get-NewestLog @(Get-ChildItem $LogDir -Filter *.log -ErrorAction Stop) $Count)
        if ($d.Files) {
            $d.Hits    = @($d.Files | Select-String -Pattern 'EXNL|ErrorProxy|Forbidden' -ErrorAction Stop)
            $d.Lookups = @($d.Files | Select-String -Pattern 'GetUserAvailability.*AS\.ReqStats=.*Target-http' -ErrorAction Stop)
        }
    } catch { $d.Error = $_.Exception.Message }
    $d
}

function Read-MailboxInput {
    # Asks for the two mailboxes. Both are optional, without them parts of the check are skipped.
    Write-Host 'The check needs two mailboxes to be complete.' -ForegroundColor Cyan
    $own = $null
    try { $own = "$((Get-Mailbox -Identity "$env:USERDOMAIN\$env:USERNAME" -ErrorAction Stop).PrimarySmtpAddress)" } catch { }
    $checkOnPrem = {
        param($v)
        if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) { return }
        try { $null = Get-Mailbox -Identity $v -ErrorAction Stop } catch { "No on-premises mailbox: $($_.Exception.Message)" }
    }
    # A missing remote mailbox object is a finding of step 2, so only the format is checked here.
    $checkExo = { param($v) if ($v -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { 'Please enter an e-mail address, e.g. ben@contoso.com.' } }
    $a = Read-ToolValue -Prompt 'On-premises mailbox for the token test' -Default $own -Check $checkOnPrem -Optional -ParameterName OnPremMailbox
    $b = Read-ToolValue -Prompt 'Exchange Online mailbox whose free/busy is missing' -Check $checkExo -Optional -ParameterName ExoMailbox
    $cmd = '.\Test-HybridFreeBusy.ps1'
    if ($a) { $cmd += " -OnPremMailbox '$($a -replace "'", "''")'" }
    if ($b) { $cmd += " -ExoMailbox '$($b -replace "'", "''")'" }
    if ($a -or $b) { Write-Host "Next time directly: $cmd" -ForegroundColor DarkGray }
    @{ OnPremMailbox = $a; ExoMailbox = $b }
}

function Test-Tcp443 {
    param([string]$HostName, [int]$TimeoutMs = 4000)
    $c = New-Object System.Net.Sockets.TcpClient
    try {
        $iar = $c.BeginConnect($HostName, 443, $null, $null)
        if (-not $iar.AsyncWaitHandle.WaitOne($TimeoutMs)) { return [pscustomobject]@{ Host = $HostName; Ok = $false; Error = 'timeout' } }
        $c.EndConnect($iar)
        [pscustomobject]@{ Host = $HostName; Ok = $true; Error = '' }
    } catch {
        $msg = if ($_.Exception.InnerException) { $_.Exception.InnerException.Message } else { $_.Exception.Message }
        [pscustomobject]@{ Host = $HostName; Ok = $false; Error = $msg }
    } finally { $c.Close() }
}

function Invoke-HybridFreeBusyCheck {
    $results = New-Object System.Collections.Generic.List[object]
    $add = { param($r) foreach ($x in @($r)) { if ($x) { $results.Add($x) } } }
    $local = $env:COMPUTERNAME

    Write-Host "Hybrid free/busy check $script:Version on $local" -ForegroundColor Cyan

    # Step 4 data: all Mailbox servers.
    $servers = @()
    $exs = Invoke-Guarded { Get-ExchangeServer -ErrorAction Stop | Where-Object { "$($_.ServerRole)" -match 'Mailbox' } }
    if ($null -eq $exs) { & $add (New-CheckResult 4 'Server builds' 'FAIL' "Get-ExchangeServer failed: $script:LastGuardError") }
    else {
        $localBuild = Get-LocalExSetupBuild
        $servers = @($exs | ForEach-Object {
            [pscustomobject]@{
                Name         = "$($_.Name)"
                DisplayBuild = ConvertTo-ExchangeBuild $_.AdminDisplayVersion
                FileBuild    = if ("$($_.Name)" -eq $local) { $localBuild } else { $null }
                Proxy        = "$($_.InternetWebProxy)"
            } })
    }

    # Step 2
    $routing = $null
    $addresses = @($ExoMailbox | Where-Object { $_ })
    if ($ExoMailbox) {
        if (Get-Command Get-RemoteMailbox -ErrorAction SilentlyContinue) {
            $rm = Invoke-Guarded { Get-RemoteMailbox -Identity $ExoMailbox -ErrorAction Stop }
            $rmObj = if ($rm) { $rm[0] } else { $null }
            & $add (Test-RemoteRouting -Recipient $rmObj -Address $ExoMailbox)
            if ($rmObj) {
                $addresses = @(@($ExoMailbox, "$($rmObj.PrimarySmtpAddress)", ("$($rmObj.RemoteRoutingAddress)" -replace '^(?i)smtp:', '')) | Where-Object { $_ } | Select-Object -Unique)
                $routing = @(Get-TenantRoutingDomain @(("$($rmObj.RemoteRoutingAddress)" -replace '^(?i)smtp:', '' -split '@')[-1]))[0]
            }
        } else {
            & $add (New-CheckResult 2 'Target is a remote mailbox' 'SKIP' 'Get-RemoteMailbox is not available (RBAC role).')
        }
    } else { & $add (Test-RemoteRouting -Recipient $null -Address '') }

    # Step 3
    $ioc = Invoke-Guarded { Get-IntraOrganizationConnector -ErrorAction Stop }
    if ($null -eq $ioc) { & $add (New-CheckResult 3 'IntraOrganizationConnector' 'FAIL' "Get-IntraOrganizationConnector failed: $script:LastGuardError") }
    else { & $add (Test-IntraOrgConnector -Connectors $ioc -RoutingDomain $routing) }

    # Step 4
    if ($servers) { & $add (Test-ServerBuild -Servers $servers) }

    # Step 5 + 8 data
    $ov = Invoke-Guarded { Get-SettingOverride -ErrorAction Stop }
    if ($null -eq $ov) { & $add (New-CheckResult 5 'Dedicated hybrid app enabled' 'FAIL' "Get-SettingOverride failed: $script:LastGuardError") }
    else { & $add (Test-DedicatedAppOverride -Overrides $ov) }

    # Step 6
    $as = Invoke-Guarded { Get-AuthServer -ErrorAction Stop }
    $appIds = @()
    if ($null -eq $as) { & $add (New-CheckResult 6 'EvoSts auth server app ID' 'FAIL' "Get-AuthServer failed: $script:LastGuardError") }
    else { & $add (Test-AuthServerAppId -AuthServers $as); $appIds = Get-DedicatedAppId -AuthServers $as }

    # Step 7: token, certificate, login endpoint
    if ($OnPremMailbox) {
        if (Get-Command Test-OAuthConnectivity -ErrorAction SilentlyContinue) {
            Write-Host "Running Test-OAuthConnectivity for $OnPremMailbox ..." -ForegroundColor DarkGray
            $oa = Invoke-Guarded { Test-OAuthConnectivity -Service EWS -TargetUri 'https://outlook.office365.com' -Mailbox $OnPremMailbox -ErrorAction Stop }
            if ($null -eq $oa) { & $add (Test-OAuthResult -Mailbox $OnPremMailbox -ErrorText $script:LastGuardError) }
            else { & $add (Test-OAuthResult -Result $oa[0] -ExpectedAppIds $appIds -Mailbox $OnPremMailbox) }
        } else {
            & $add (New-CheckResult 7 'Token for the dedicated app' 'SKIP' 'Test-OAuthConnectivity is not available (RBAC role).')
        }
    } else { & $add (Test-OAuthResult -Mailbox '') }

    $ac = Invoke-Guarded { Get-AuthConfig -ErrorAction Stop }
    if ($null -eq $ac) { & $add (New-CheckResult 7 'Auth certificate' 'FAIL' "Get-AuthConfig failed: $script:LastGuardError") }
    else {
        $certs = @(Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue | Select-Object Thumbprint, NotAfter)
        & $add (Test-AuthCertificate -AuthConfig $ac[0] -Certificates $certs)
    }

    # Step 8: route, endpoints, EWS log
    if ($null -ne $ov) { & $add (Test-GraphRoute -Overrides $ov -Servers $servers) }

    if (-not $SkipNetwork) {
        $proxy = @($servers | Where-Object Name -eq $local | ForEach-Object Proxy | Where-Object { $_ })[0]
        $net = foreach ($h in 'login.microsoftonline.com', 'graph.microsoft.com', 'outlook.office365.com', 'autodiscover-s.outlook.com') { Test-Tcp443 $h }
        & $add (Test-EndpointResult -Results $net -Proxy $proxy)
    }

    $logDir = if ($env:ExchangeInstallPath) { Join-Path $env:ExchangeInstallPath 'Logging\Ews' } else { $null }
    $log = Get-EwsLogData -LogDir $logDir -Count $EwsLogFiles
    if ($log.Error) {
        foreach ($c in 'Route used (EWS log, this server)', 'EWS log errors (this server)') {
            & $add (New-CheckResult 8 $c 'SKIP' "EWS log not readable: $($log.Error) If access is denied, run the shell as administrator.")
        }
    } else {
        & $add (Test-EwsLogRoute -Lines $log.Lookups -FileCount $log.Files.Count -Addresses $addresses -Overrides $ov -OverridesUnknown:($null -eq $ov))
        & $add (Test-EwsLogHit -Hits $log.Hits -FileCount $log.Files.Count -Addresses $addresses)
    }

    # Sort-Object is not stable in Windows PowerShell 5.1: group by step, keep the order inside.
    $sorted = @(foreach ($st in @($results | ForEach-Object Step | Sort-Object -Unique)) { $results | Where-Object Step -eq $st })
    $sorted | Format-Table Step, Status, Check, Finding -AutoSize -Wrap | Out-Host
    $todo = @($sorted | Where-Object { $_.Status -in 'FAIL', 'WARN' -and $_.Fix })
    if ($todo) {
        Write-Host 'What to do:' -ForegroundColor Yellow
        foreach ($t in $todo) {
            $col = if ($t.Status -eq 'FAIL') { 'Red' } else { 'Yellow' }
            Write-Host ("  [{0}] {1}: {2}" -f $t.Step, $t.Check, $t.Fix) -ForegroundColor $col
        }
    }
    Write-Host 'Not checked here: steps 1 and 9 (client view) - use ExchangeTester, Free/Busy, On-Prem -> EXO.' -ForegroundColor DarkGray

    if ($OutputPath) {
        $dir = Split-Path $OutputPath -Parent
        if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $sorted | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
        Write-Host "CSV: $OutputPath" -ForegroundColor DarkGray
    }
    $line = Get-ResultLine -Results $sorted -NotChecked $(if ($SkipNetwork) { 'TCP 443 tests (-SkipNetwork)' })
    Write-Host "`n$line" -ForegroundColor $(if ($line -match 'broken') { 'Red' } elseif ($line -match 'warning|NOT CHECKED') { 'Yellow' } else { 'Green' })
    $sorted
}

if ($PSBoundParameters.Count -eq 0 -and (Test-ToolInteractive)) {
    $eingabe = Read-MailboxInput
    $OnPremMailbox = $eingabe.OnPremMailbox
    $ExoMailbox    = $eingabe.ExoMailbox
}
$all = Invoke-HybridFreeBusyCheck
if ($PassThru) { $all }
Wait-ToolWindow
exit (Get-OverallExitCode $all)
