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

$script:Version = '1.3.0'
$ErrorActionPreference = 'Stop'
# Keep the window open after "Run with PowerShell", so that the reason can be read.
trap { Write-Host "$_" -ForegroundColor Red; Wait-ToolWindow; break }

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-ExchangeServer', 'Get-IntraOrganizationConnector', 'Get-SettingOverride', 'Get-AuthServer', 'Get-AuthConfig')
$script:ToolIsGui       = $false
# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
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
    $fixExSetup = Get-ToolText 'ExSetup.exe auf diesem Server prüfen: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion' `
                               'Check ExSetup.exe on that server: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion'
    foreach ($s in $Servers) {
        if (-not $s.FileBuild -and -not $s.DisplayBuild) {
            New-CheckResult 4 "Build $($s.Name)" 'WARN' (Get-ToolText 'Build nicht lesbar' 'Build could not be read') $fixExSetup
            continue
        }
        $build  = if ($s.FileBuild) { [version]$s.FileBuild } else { [version]$s.DisplayBuild }
        $source = if ($s.FileBuild) { 'ExSetup.exe' } else { 'AdminDisplayVersion' }
        $min    = Get-DedicatedAppMinBuild $build
        $graph  = if ($build -ge $script:GraphMinBuild) { Get-ToolText 'Graph-Weg unterstützt' 'Graph route supported' } else { Get-ToolText 'nur EWS-Weg (Graph braucht 15.2.2562.41)' 'EWS route only (Graph needs 15.2.2562.41)' }
        $check  = "Build $($s.Name)"
        if (-not $min) {
            if ($s.FileBuild) {
                New-CheckResult 4 $check 'FAIL' (Get-ToolText "$build ($source) kann die dedizierte Hybrid-App nicht nutzen" "$build ($source) cannot use the dedicated hybrid app") (Get-ToolText 'Auf einen unterstützten Build aktualisieren: SE, 2019 CU14/CU15 oder 2016 CU23 mit dem April-2025-HU oder neuer.' 'Update to a supported build: SE, 2019 CU14/CU15 or 2016 CU23 with the April 2025 HU or later.')
            } else {
                New-CheckResult 4 $check 'WARN' (Get-ToolText "$build ($source) ist keine bekannte Build-Linie der dedizierten App" "$build ($source) is not a known dedicated-app build line") (Get-ToolText 'AdminDisplayVersion zeigt keine Hotfix-Updates - ExSetup.exe auf diesem Server prüfen: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion' 'AdminDisplayVersion does not show hotfix updates - check ExSetup.exe on that server: (Get-Command ExSetup.exe).FileVersionInfo.ProductVersion')
            }
        } elseif ($build -ge $min) {
            New-CheckResult 4 $check 'OK' (Get-ToolText "$build ($source) - dedizierte App unterstützt, $graph" "$build ($source) - dedicated app supported, $graph")
        } elseif ($s.FileBuild) {
            New-CheckResult 4 $check 'FAIL' (Get-ToolText "$build ($source) liegt unter $min - der gemeinsame Dienstprinzipal ist seit 31.10.2025 gesperrt" "$build ($source) is below $min - the shared service principal is blocked since 31 Oct 2025") (Get-ToolText "Installiere das Hotfix-Update, das den Server auf $min oder neuer bringt." "Install the hotfix update that brings the server to $min or later.")
        } else {
            New-CheckResult 4 $check 'WARN' (Get-ToolText "$build ($source) liegt unter $min, aber AdminDisplayVersion zeigt keine Hotfix-Updates" "$build ($source) is below $min, but AdminDisplayVersion does not show hotfix updates") $fixExSetup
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
    $check = Get-ToolText 'Ziel ist ein Remote-Postfach' 'Target is a remote mailbox'
    if (-not $Address) { return New-CheckResult 2 $check 'SKIP' (Get-ToolText 'Gib -ExoMailbox an, um das Zielobjekt zu prüfen.' 'Pass -ExoMailbox to check the target object.') }
    if (-not $Recipient) {
        return New-CheckResult 2 $check 'FAIL' (Get-ToolText "$Address ist on-premises kein Remote-Postfach" "$Address is not a remote mailbox on-premises") (Get-ToolText 'Frei/Gebucht für ein Cloud-Postfach braucht ein on-premises Remote-Postfach-Objekt (Enable-RemoteMailbox / Verzeichnissynchronisierung).' 'Free/busy for a cloud mailbox needs an on-premises remote mailbox object (Enable-RemoteMailbox / directory sync).')
    }
    $rra = "$($Recipient.RemoteRoutingAddress)" -replace '^(?i)smtp:', ''
    if ($rra -match '@[^@]+\.mail\.onmicrosoft\.com$') {
        New-CheckResult 2 $check 'OK' (Get-ToolText "$Address leitet nach $rra" "$Address routes to $rra")
    } else {
        New-CheckResult 2 $check 'FAIL' (Get-ToolText "$Address leitet nach '$rra', nicht nach <tenant>.mail.onmicrosoft.com" "$Address routes to '$rra', not to <tenant>.mail.onmicrosoft.com") "Set-RemoteMailbox '$Address' -RemoteRoutingAddress <alias>@<tenant>.mail.onmicrosoft.com"
    }
}

function Test-IntraOrgConnector {
    # Step 3. $Connectors: objects with Name, Enabled, TargetAddressDomains, DiscoveryEndpoint.
    # $RoutingDomain: the tenant routing domain of the target, if known.
    param([object[]]$Connectors, [string]$RoutingDomain)
    $check = 'IntraOrganizationConnector'
    $all = @($Connectors | Where-Object { $_ })
    if (-not $all) {
        return New-CheckResult 3 $check 'FAIL' (Get-ToolText 'Kein IntraOrganizationConnector - Abfragen fallen auf die Organisationsbeziehung (DAuth) zurück, die Exchange Online nicht mehr erreicht' 'No IntraOrganizationConnector - lookups fall back to the organization relationship (DAuth), which no longer reaches Exchange Online') (Get-ToolText 'Den Hybrid Configuration Wizard mit "OAuth, Intra Organization Connector and Organization Relationship" ausführen.' 'Run the Hybrid Configuration Wizard with "OAuth, Intra Organization Connector and Organization Relationship".')
    }
    $enabled = @($all | Where-Object { "$($_.Enabled)" -eq 'True' })
    if (-not $enabled) {
        return New-CheckResult 3 $check 'FAIL' (Get-ToolText "Connector(s) deaktiviert: $(@($all.Name) -join ', ')" "Connector(s) disabled: $(@($all.Name) -join ', ')") "Set-IntraOrganizationConnector '$($all[0].Name)' -Enabled `$true"
    }
    $want = if ($RoutingDomain) { $RoutingDomain } else { $null }
    $hit = @($enabled | Where-Object {
        $doms = Get-TenantRoutingDomain @($_.TargetAddressDomains | ForEach-Object { "$_" })
        if ($want) { $doms -contains $want } else { $doms.Count -gt 0 }
    })
    if ($hit) {
        $c = $hit[0]
        New-CheckResult 3 $check 'OK' (Get-ToolText `
            ("'{0}' aktiviert für {1}, Discovery {2}" -f $c.Name, ((@($c.TargetAddressDomains) | ForEach-Object { "$_" }) -join ', '), $c.DiscoveryEndpoint) `
            ("'{0}' enabled for {1}, discovery {2}" -f $c.Name, ((@($c.TargetAddressDomains) | ForEach-Object { "$_" }) -join ', '), $c.DiscoveryEndpoint))
    } else {
        $missing = if ($want) { $want } else { '<tenant>.mail.onmicrosoft.com' }
        New-CheckResult 3 $check 'FAIL' (Get-ToolText "Kein aktivierter Connector führt $missing" "No enabled connector lists $missing") "Set-IntraOrganizationConnector '$($enabled[0].Name)' -TargetAddressDomains @{Add='$missing'}"
    }
}

function Test-DedicatedAppOverride {
    # Step 5. $Overrides: Get-SettingOverride output. Matched by section, never by name:
    # the name is free text and differs between HCW, script and hand-made overrides.
    param([object[]]$Overrides, [datetime]$Now = (Get-Date))
    $check = Get-ToolText 'Dedizierte Hybrid-App aktiviert' 'Dedicated hybrid app enabled'
    $ov = @($Overrides | Where-Object { "$($_.SectionName)" -eq 'ExchangeOnpremAsThirdPartyAppId' })
    $enable = 'New-SettingOverride -Name "EnableExchangeHybrid3PAppFeature" -Component Global -Section ExchangeOnpremAsThirdPartyAppId -Parameters @("Enabled=true") -Reason "Enable dedicated Exchange hybrid app"; Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh'
    if (-not $ov) {
        return New-CheckResult 5 $check 'FAIL' (Get-ToolText 'Kein Setting-Override für die Sektion ExchangeOnpremAsThirdPartyAppId - Exchange nutzt weiter den gemeinsamen Dienstprinzipal (seit 31.10.2025 gesperrt). HCW legt die App an, aktiviert sie aber nicht.' 'No setting override for section ExchangeOnpremAsThirdPartyAppId - Exchange still uses the shared service principal (blocked since 31 Oct 2025). HCW creates the app but does not enable it.') $enable
    }
    $on = @($ov | Where-Object { @($_.Parameters | ForEach-Object { "$_" }) -match '^\s*Enabled\s*=\s*true\s*$' })
    if (-not $on) {
        return New-CheckResult 5 $check 'FAIL' (Get-ToolText "Override '$($ov[0].Name)' ist vorhanden, aber nicht Enabled=true" "Override '$($ov[0].Name)' exists but is not Enabled=true") (Get-ToolText "Set-SettingOverride '$($ov[0].Name)' -Parameters @('Enabled=true'), danach VariantConfiguration aktualisieren." "Set-SettingOverride '$($ov[0].Name)' -Parameters @('Enabled=true'), then refresh VariantConfiguration.")
    }
    $o = $on[0]
    $scope = @($o.Server | Where-Object { "$_" })
    if ($scope) {
        return New-CheckResult 5 $check 'WARN' (Get-ToolText "Override '$($o.Name)' gilt nur für: $($scope -join ', ')" "Override '$($o.Name)' applies only to: $($scope -join ', ')") (Get-ToolText 'Andere Server nutzen weiter den gemeinsamen Dienstprinzipal - den Override ohne -Server anlegen.' 'Other servers still use the shared service principal - create the override without -Server.')
    }
    if ($o.WhenChanged -and ($Now - [datetime]$o.WhenChanged).TotalMinutes -lt 60) {
        $min = [int]($Now - [datetime]$o.WhenChanged).TotalMinutes
        return New-CheckResult 5 $check 'WARN' (Get-ToolText "Override '$($o.Name)' aktiviert, aber erst vor $min Minute(n) geändert" "Override '$($o.Name)' enabled, but changed only $min minute(s) ago") (Get-ToolText 'Exchange kann bis zu 60 Minuten brauchen, um ihn zu übernehmen. VariantConfiguration aktualisieren, MSExchangeServicesAppPool neu starten, später erneut testen.' 'Exchange can take up to 60 minutes to pick it up. Refresh VariantConfiguration, recycle MSExchangeServicesAppPool, test again later.')
    }
    New-CheckResult 5 $check 'OK' (Get-ToolText "Override '$($o.Name)' organisationsweit aktiviert" "Override '$($o.Name)' enabled organization-wide")
}

function Test-AuthServerAppId {
    # Step 6. $AuthServers: Get-AuthServer output. Returns the result rows; the app IDs found
    # are in the Finding text and also returned by Get-DedicatedAppId.
    param([object[]]$AuthServers)
    $check = Get-ToolText 'App-ID des EvoSts-AuthServers' 'EvoSts auth server app ID'
    $evo = @($AuthServers | Where-Object { "$($_.Name)" -like '*EvoSts*' })
    if (-not $evo) {
        return New-CheckResult 6 $check 'FAIL' (Get-ToolText 'Kein EvoSts-AuthServer - Hybrid-OAuth ist nicht konfiguriert' 'No EvoSts auth server - hybrid OAuth is not configured') (Get-ToolText 'Den Hybrid Configuration Wizard (OAuth) ausführen, danach ConfigureExchangeHybridApplication.ps1.' 'Run the Hybrid Configuration Wizard (OAuth), then ConfigureExchangeHybridApplication.ps1.')
    }
    foreach ($a in $evo) {
        $id = "$($a.ApplicationIdentifier)".Trim()
        if ("$($a.Enabled)" -ne 'True') {
            New-CheckResult 6 $check 'FAIL' (Get-ToolText "'$($a.Name)' ist deaktiviert" "'$($a.Name)' is disabled") "Set-AuthServer '$($a.Name)' -Enabled `$true"
        } elseif (-not $id) {
            New-CheckResult 6 $check 'FAIL' (Get-ToolText "'$($a.Name)' hat keinen ApplicationIdentifier - Exchange fordert Token als gemeinsame First-Party-App an" "'$($a.Name)' has no ApplicationIdentifier - Exchange requests tokens as the shared first-party app") '.\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication (or -ConfigureAuthServer -CustomAppId <appId> -TenantId <tenantId>)'
        } elseif ($id -eq $script:FirstPartyAppId) {
            New-CheckResult 6 $check 'FAIL' (Get-ToolText "'$($a.Name)' zeigt auf die gemeinsame First-Party-App $id" "'$($a.Name)' points to the shared first-party app $id") '.\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication'
        } else {
            New-CheckResult 6 $check 'OK' (Get-ToolText "'$($a.Name)' nutzt App $id" "'$($a.Name)' uses app $id")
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
    $check = Get-ToolText 'Token für die dedizierte App' 'Token for the dedicated app'
    if (-not $Mailbox) { return New-CheckResult 7 $check 'SKIP' (Get-ToolText 'Gib -OnPremMailbox an, um Test-OAuthConnectivity auszuführen.' 'Pass -OnPremMailbox to run Test-OAuthConnectivity.') }
    if ($ErrorText) { return New-CheckResult 7 $check 'FAIL' (Get-ToolText "Test-OAuthConnectivity ist gescheitert: $ErrorText" "Test-OAuthConnectivity failed: $ErrorText") (Get-ToolText 'Von Hand ausführen und $r.Detail.FullId lesen.' 'Run it by hand and read $r.Detail.FullId.') }
    $type = "$($Result.ResultType)"
    $app  = Get-OAuthAppId $Result
    $certHint = Get-ToolText 'Prüfe: Auth-Zertifikat in der App hinterlegt (ConfigureExchangeHybridApplication.ps1 -UpdateCertificate), API-Berechtigungen zugestimmt, ausgehend login.microsoftonline.com, Entra-Dienstprinzipal-Anmeldungen / Conditional Access.' `
                           'Check: auth certificate uploaded to the app (ConfigureExchangeHybridApplication.ps1 -UpdateCertificate), API permissions consented, outbound login.microsoftonline.com, Entra service principal sign-ins / Conditional Access.'
    if ($type -ne 'Success') {
        $detail = ("$($Result.Detail)" -replace '\s+', ' ').Trim()
        if ($detail.Length -gt 300) { $detail = $detail.Substring(0, 300) + '...' }
        return New-CheckResult 7 $check 'FAIL' "ResultType $type. $detail" $certHint
    }
    if (-not $app) {
        return New-CheckResult 7 $check 'WARN' (Get-ToolText 'Success, aber keine App-ID in Detail.FullId gefunden' 'Success, but no app ID found in Detail.FullId') (Get-ToolText 'Von Hand $r.Detail.FullId lesen.' 'Read $r.Detail.FullId by hand.')
    }
    if ($app -eq $script:FirstPartyAppId) {
        return New-CheckResult 7 $check 'FAIL' (Get-ToolText "Token für die gemeinsame First-Party-App $app ausgestellt" "Token issued to the shared first-party app $app") (Get-ToolText 'Die dedizierte App aktivieren (Schritt 5) und die App-ID des AuthServers setzen (Schritt 6).' 'Enable the dedicated app (step 5) and set the auth server app ID (step 6).')
    }
    if ($ExpectedAppIds -and ($ExpectedAppIds -notcontains $app)) {
        return New-CheckResult 7 $check 'FAIL' (Get-ToolText "Token für $app ausgestellt, aber der EvoSts-AuthServer nennt $($ExpectedAppIds -join ', ')" "Token issued to $app, but the EvoSts auth server names $($ExpectedAppIds -join ', ')") (Get-ToolText 'Prüfen, welche App konfiguriert ist; ConfigureExchangeHybridApplication.ps1 erneut ausführen.' 'Check which app is configured; rerun ConfigureExchangeHybridApplication.ps1.')
    }
    New-CheckResult 7 $check 'OK' (Get-ToolText "Erfolg, Token für App $app ausgestellt (von diesem Server getestet)" "Success, token issued to app $app (tested from this server)")
}

function Test-AuthCertificate {
    # Step 7. $AuthConfig: Get-AuthConfig output. $Certificates: certificates of this server
    # (Thumbprint, NotAfter).
    param($AuthConfig, [object[]]$Certificates, [datetime]$Now = (Get-Date))
    $check = Get-ToolText 'Auth-Zertifikat' 'Auth certificate'
    $tp = "$($AuthConfig.CurrentCertificateThumbprint)".Trim()
    if (-not $tp) { return New-CheckResult 7 $check 'FAIL' (Get-ToolText 'Get-AuthConfig hat keinen CurrentCertificateThumbprint' 'Get-AuthConfig has no CurrentCertificateThumbprint') (Get-ToolText 'Ein neues Auth-Zertifikat erstellen und veröffentlichen (Microsoft Learn: Maintain the Exchange Server OAuth certificate).' 'Create and publish a new auth certificate (Microsoft Learn: Maintain the Exchange Server OAuth certificate).') }
    $c = @($Certificates | Where-Object { "$($_.Thumbprint)" -eq $tp })
    if (-not $c) { return New-CheckResult 7 $check 'WARN' (Get-ToolText "Auth-Zertifikat $tp ist nicht im Speicher dieses Servers" "Auth certificate $tp is not in this server's store") (Get-ToolText 'Jeder Server braucht das Auth-Zertifikat - Get-ExchangeCertificate -Thumbprint auf diesem Server prüfen.' 'Every server needs the auth certificate - check Get-ExchangeCertificate -Thumbprint on this server.') }
    $days = [int]([datetime]$c[0].NotAfter - $Now).TotalDays
    if ($days -lt 0) { return New-CheckResult 7 $check 'FAIL' (Get-ToolText "Auth-Zertifikat $tp ist vor $(-$days) Tag(en) abgelaufen" "Auth certificate $tp expired $(-$days) day(s) ago") (Get-ToolText 'Das Auth-Zertifikat erneuern, danach ConfigureExchangeHybridApplication.ps1 -UpdateCertificate.' 'Renew the auth certificate, then ConfigureExchangeHybridApplication.ps1 -UpdateCertificate.') }
    $next = "$($AuthConfig.NextCertificateThumbprint)".Trim()
    if ($days -lt 30) {
        $extra = if ($next) { Get-ToolText " Das nächste Zertifikat $next liegt bereit - lade es ebenfalls in die App." " Next certificate $next is staged - upload it to the app as well." } else { '' }
        return New-CheckResult 7 $check 'WARN' (Get-ToolText "Auth-Zertifikat $tp läuft in $days Tag(en) ab.$extra" "Auth certificate $tp expires in $days day(s).$extra") (Get-ToolText 'Erneuern und ConfigureExchangeHybridApplication.ps1 -UpdateCertificate ausführen.' 'Renew it and run ConfigureExchangeHybridApplication.ps1 -UpdateCertificate.')
    }
    New-CheckResult 7 $check 'OK' (Get-ToolText "Auth-Zertifikat $tp noch $days Tag(e) gültig" "Auth certificate $tp valid for $days more day(s)")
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
    $check = Get-ToolText 'Weg nach Exchange Online' 'Route to Exchange Online'
    $g = @(Get-GraphOverride $Overrides)
    $on = @(Get-GraphOverride $Overrides -EnabledOnly)
    # Below the Graph build for sure (ExSetup.exe on this server) or only by AdminDisplayVersion,
    # which does not include hotfix updates - the second is only a warning.
    $lowSure   = @($Servers | Where-Object { $_.FileBuild -and [version]$_.FileBuild -lt $script:GraphMinBuild })
    $lowUnsure = @($Servers | Where-Object { -not $_.FileBuild -and (-not $_.DisplayBuild -or [version]$_.DisplayBuild -lt $script:GraphMinBuild) })
    if ($on) {
        if ($lowSure) {
            return New-CheckResult 8 $check 'FAIL' (Get-ToolText "Graph-Weg aktiviert, aber unter 15.2.2562.41: $(@($lowSure.Name) -join ', ')" "Graph route enabled, but below 15.2.2562.41: $(@($lowSure.Name) -join ', ')") (Get-ToolText 'Das Mai-2026-HU (oder neuer) auf jedem Server installieren oder den Override entfernen.' 'Install the May 2026 HU (or later) on every server, or remove the override.')
        }
        if ($lowUnsure) {
            return New-CheckResult 8 $check 'WARN' (Get-ToolText "Graph-Weg aktiviert; AdminDisplayVersion zeigt unter 15.2.2562.41 für: $(@($lowUnsure.Name) -join ', ')" "Graph route enabled; AdminDisplayVersion shows below 15.2.2562.41 for: $(@($lowUnsure.Name) -join ', ')") (Get-ToolText 'AdminDisplayVersion zeigt keine Hotfix-Updates - ExSetup.exe auf diesen Servern prüfen oder dieses Skript dort ausführen.' 'AdminDisplayVersion does not show hotfix updates - check ExSetup.exe on those servers, or run this script there.')
        }
        return New-CheckResult 8 $check 'OK' (Get-ToolText "Graph-Weg aktiviert ('$($on[0].Name)') - Abfragen gehen an graph.microsoft.com" "Graph route enabled ('$($on[0].Name)') - lookups go to graph.microsoft.com")
    }
    $how = if ($g) { Get-ToolText "Graph-Override '$($g[0].Name)' ist nicht Enabled=true" "Graph override '$($g[0].Name)' is not Enabled=true" } else { Get-ToolText 'Kein Graph-Override' 'No Graph override' }
    $fix = if ($lowSure) { Get-ToolText 'Graph braucht Exchange SE mit dem Mai-2026-HU (15.2.2562.41) auf allen Servern.' 'Graph needs Exchange SE with the May 2026 HU (15.2.2562.41) on all servers.' } else { Get-ToolText 'Auf Graph umstellen: .\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication (fügt Graph-Berechtigungen und den Override hinzu).' 'To switch to Graph: .\ConfigureExchangeHybridApplication.ps1 -FullyConfigureExchangeHybridApplication (adds Graph permissions and the override).' }
    New-CheckResult 8 $check 'INFO' (Get-ToolText "$how - Abfragen nutzen EWS in Exchange Online (outlook.office365.com)" "$how - lookups use EWS in Exchange Online (outlook.office365.com)") $fix
}

function Test-EndpointResult {
    # Steps 7/8. $Results: objects with Host, Ok (bool), Error. $Proxy: InternetWebProxy, if set -
    # then a failed direct test is expected and only a warning.
    param([object[]]$Results, [string]$Proxy)
    foreach ($r in $Results) {
        $step = if ($r.Host -eq 'login.microsoftonline.com') { 7 } else { 8 }
        $check = "TCP 443 $($r.Host)"
        if ($r.Ok) { New-CheckResult $step $check 'OK' (Get-ToolText 'direkt erreichbar' 'reachable directly') }
        elseif ($Proxy) { New-CheckResult $step $check 'WARN' (Get-ToolText "nicht direkt erreichbar ($($r.Error)); InternetWebProxy ist $Proxy" "not reachable directly ($($r.Error)); InternetWebProxy is $Proxy") (Get-ToolText 'Nur Direkttest - prüfen, ob der Proxy diesen Host erlaubt und kein TLS aufbricht.' 'Direct test only - verify the proxy allows this host and does not inspect TLS.') }
        else { New-CheckResult $step $check 'FAIL' (Get-ToolText "nicht erreichbar ($($r.Error))" "not reachable ($($r.Error))") (Get-ToolText 'Ausgehend 443 zu diesem Host erlauben (Firewall, Proxy, TLS-Inspektion).' 'Allow outbound 443 to this host (firewall, proxy, TLS inspection).') }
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
    $check = Get-ToolText 'Benutzter Weg (EWS-Log, dieser Server)' 'Route used (EWS log, this server)'
    $again = Get-ToolText 'Löse eine Abfrage On-Prem -> EXO über diesen Server aus (Outlook oder ExchangeTester Frei/Gebucht), dann die Prüfung erneut ausführen; -EwsLogFiles sucht weiter zurück.' `
                          'Trigger a lookup On-Prem -> EXO through this server (Outlook, or ExchangeTester Free/Busy), then run the check again; -EwsLogFiles searches further back.'
    if ($FileCount -eq 0) { return New-CheckResult 8 $check 'SKIP' (Get-ToolText 'Keine EWS-Logdateien auf diesem Server gefunden.' 'No EWS log files found on this server.') }
    $all = @(Get-EwsLogLookup $Lines)
    if (-not $all) { return New-CheckResult 8 $check 'SKIP' (Get-ToolText "Keine Abfrage an Exchange Online in den letzten $FileCount Datei(en). $again" "No lookup to Exchange Online in the last $FileCount file(s). $again") }
    $hit = $all
    if (@($Addresses | Where-Object { $_ })) {
        $hit = @($all | Where-Object { Test-ContainsAddress $_.Section $Addresses })
        if (-not $hit) { return New-CheckResult 8 $check 'SKIP' (Get-ToolText "$($all.Count) Abfrage(n) an Exchange Online in den letzten $FileCount Datei(en), keine für $($Addresses[0]). $again" "$($all.Count) lookup(s) to Exchange Online in the last $FileCount file(s), none for $($Addresses[0]). $again") }
    }
    $last = $hit[-1]
    $when = if ($last.Time) { $last.Time.ToString('yyyy-MM-dd HH:mm:ss') + ' UTC' } else { Get-ToolText 'Zeit unbekannt' 'time unknown' }
    $what = Get-ToolText "Letzte Abfrage nutzte $($last.Route) ($($last.HostName), $when, $($last.Filename):$($last.LineNumber))" `
                         "Last lookup used $($last.Route) ($($last.HostName), $when, $($last.Filename):$($last.LineNumber))"
    if ($OverridesUnknown) { return New-CheckResult 8 $check 'INFO' (Get-ToolText "$what; der konfigurierte Weg ist unbekannt" "$what; the configured route is unknown") }
    $on = @(Get-GraphOverride $Overrides -EnabledOnly)
    if ($on) {
        if ($last.Route -eq 'Graph') { return New-CheckResult 8 $check 'OK' (Get-ToolText "$what - passt zum Graph-Override" "$what - matches the Graph override") }
        $changed = if ($on[0].WhenChanged) { ([datetime]$on[0].WhenChanged).ToUniversalTime() } else { $null }
        if ($changed -and $last.Time -and $last.Time -lt $changed) {
            return New-CheckResult 8 $check 'WARN' (Get-ToolText "$what, aber der Graph-Override wurde später geändert ($($changed.ToString('yyyy-MM-dd HH:mm:ss')) UTC)" "$what, but the Graph override was changed later ($($changed.ToString('yyyy-MM-dd HH:mm:ss')) UTC)") (Get-ToolText "Der Log-Eintrag ist älter als der Override. $again" "The log entry is older than the override. $again")
        }
        return New-CheckResult 8 $check 'WARN' (Get-ToolText "$what, obwohl der Graph-Override aktiviert ist" "$what, although the Graph override is enabled") (Get-ToolText 'Der Override greift auf diesem Server nicht, oder griff nicht, als diese Abfrage lief: VariantConfiguration aktualisieren (Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh), MSExchangeServicesAppPool neu starten, etwas warten, eine neue Abfrage auslösen. Auch den Build dieses Servers prüfen (Schritt 4).' 'The override has not taken effect on this server, or not when that lookup ran: refresh VariantConfiguration (Get-ExchangeDiagnosticInfo -Process Microsoft.Exchange.Directory.TopologyService -Component VariantConfiguration -Argument Refresh), recycle MSExchangeServicesAppPool, allow some time, trigger a new lookup. Check the build of this server (step 4) as well.')
    }
    if ($last.Route -eq 'Graph') {
        return New-CheckResult 8 $check 'WARN' (Get-ToolText "$what, aber kein Graph-Override ist aktiviert" "$what, but no Graph override is enabled") (Get-ToolText "Entweder wurde der Override nach dieser Abfrage entfernt, oder er hat einen Namen, den dieses Skript nicht kennt. $again" "Either the override was removed after that lookup, or it has a name this script does not know. $again")
    }
    New-CheckResult 8 $check 'INFO' (Get-ToolText "$what - passt zur Konfiguration (kein Graph-Override)" "$what - matches the configuration (no Graph override)")
}

function Test-EwsLogHit {
    # Step 8. $Hits: Select-String results (Line, Filename, LineNumber). $FileCount: files searched.
    # $Addresses: the target's addresses, the first one is shown.
    param([object[]]$Hits, [int]$FileCount, [string[]]$Addresses)
    $check = Get-ToolText 'EWS-Log-Fehler (dieser Server)' 'EWS log errors (this server)'
    if ($FileCount -eq 0) { return New-CheckResult 8 $check 'SKIP' (Get-ToolText 'Keine EWS-Logdateien auf diesem Server gefunden.' 'No EWS log files found on this server.') }
    $h = @($Hits | Where-Object { $_ })
    $adr = @($Addresses | Where-Object { $_ })
    if ($adr) { $h = @($h | Where-Object { Test-ContainsAddress "$($_.Line)" $adr }) }
    $scope = if ($adr) { Get-ToolText " für $($adr[0])" " for $($adr[0])" } else { '' }
    if (-not $h) { return New-CheckResult 8 $check 'OK' (Get-ToolText "Keine EXNL/ErrorProxy/Forbidden-Einträge$scope in den letzten $FileCount Datei(en)" "No EXNL/ErrorProxy/Forbidden entries$scope in the last $FileCount file(s)") }
    $graph = @($h | Where-Object { "$($_.Line)" -match 'GraphWebRequest' }).Count
    $last = $h[-1]
    $line = ("$($last.Line)" -replace '\s+', ' ')
    if ($line.Length -gt 250) { $line = $line.Substring(0, 250) + '...' }
    $fix = if ($graph) { Get-ToolText 'Graph-Anfragefehler: Graph-API-Berechtigungen/Zustimmung der App und ausgehend graph.microsoft.com prüfen; delegiertes Szenario siehe KB 5127092.' 'Graph request errors: check Graph API permissions/consent on the app and outbound graph.microsoft.com; delegate scenario see KB 5127092.' } else { Get-ToolText 'Die vollständigen Zeilen im EWS-Log lesen; der innere Fehler nennt den fehlschlagenden Schritt.' 'Read the full lines in the EWS log; the inner error names the failing hop.' }
    New-CheckResult 8 $check 'WARN' (Get-ToolText ("{0} Treffer{1}, {2} Graph-bezogen. Letzter: {3}:{4} {5}" -f $h.Count, $scope, $graph, $last.Filename, $last.LineNumber, $line) ("{0} hit(s){1}, {2} Graph-related. Last: {3}:{4} {5}" -f $h.Count, $scope, $graph, $last.Filename, $last.LineNumber, $line)) $fix
}

function Get-ResultLine {
    # The last line of the report. $Results in the order of the steps, $NotChecked: anything left out
    # that has no row of its own.
    param([object[]]$Results, [string[]]$NotChecked)
    $first = $Results | Where-Object Status -eq 'FAIL' | Select-Object -First 1
    if ($first) { return Get-ToolText "ERGEBNIS: erste gebrochene Stufe ist Schritt $($first.Step) ($($first.Check)). Zuerst diese beheben, dann erneut ausführen." "RESULT: first broken step is $($first.Step) ($($first.Check)). Fix this first, then run again." }
    $open = @($Results | Where-Object Status -eq 'SKIP' | ForEach-Object { Get-ToolText "$($_.Check) (Schritt $($_.Step))" "$($_.Check) (step $($_.Step))" }) + @($NotChecked | Where-Object { $_ })
    $warn = @($Results | Where-Object Status -eq 'WARN').Count
    $line = if ($warn) { Get-ToolText "ERGEBNIS: kein Fehlschlag, $warn Warnung(en)" "RESULT: no failure, $warn warning(s)" } else { Get-ToolText 'ERGEBNIS: kein Fehlschlag' 'RESULT: no failure' }
    if ($open) { return Get-ToolText "$line, aber NICHT GEPRÜFT: $($open -join '; ')." "$line, but NOT CHECKED: $($open -join '; ')." }
    if ($warn) { Get-ToolText "$line. Siehe oben." "$line. Read them above." } else { Get-ToolText "$line, auf dieser Seite ist alles vorhanden." "$line, everything on this side is in place." }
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
    Write-Host (Get-ToolText 'Für eine vollständige Prüfung braucht es zwei Postfächer.' 'The check needs two mailboxes to be complete.') -ForegroundColor Cyan
    $own = $null
    try { $own = "$((Get-Mailbox -Identity "$env:USERDOMAIN\$env:USERNAME" -ErrorAction Stop).PrimarySmtpAddress)" } catch { }
    $checkOnPrem = {
        param($v)
        if (-not (Get-Command Get-Mailbox -ErrorAction SilentlyContinue)) { return }
        try { $null = Get-Mailbox -Identity $v -ErrorAction Stop } catch { Get-ToolText "Kein on-premises Postfach: $($_.Exception.Message)" "No on-premises mailbox: $($_.Exception.Message)" }
    }
    # A missing remote mailbox object is a finding of step 2, so only the format is checked here.
    $checkExo = { param($v) if ($v -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Get-ToolText 'Bitte eine E-Mail-Adresse eingeben, z. B. ben@contoso.com.' 'Please enter an e-mail address, e.g. ben@contoso.com.' } }
    $a = Read-ToolValue -Prompt (Get-ToolText 'On-premises-Postfach für den Token-Test' 'On-premises mailbox for the token test') -Default $own -Check $checkOnPrem -Optional -ParameterName OnPremMailbox
    $b = Read-ToolValue -Prompt (Get-ToolText 'Exchange-Online-Postfach, dessen Frei/Gebucht fehlt' 'Exchange Online mailbox whose free/busy is missing') -Check $checkExo -Optional -ParameterName ExoMailbox
    $cmd = '.\Test-HybridFreeBusy.ps1'
    if ($a) { $cmd += " -OnPremMailbox '$($a -replace "'", "''")'" }
    if ($b) { $cmd += " -ExoMailbox '$($b -replace "'", "''")'" }
    if ($a -or $b) { Write-Host (Get-ToolText "Nächstes Mal direkt: $cmd" "Next time directly: $cmd") -ForegroundColor DarkGray }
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

    Write-Host (Get-ToolText "Hybrid-Frei/Gebucht-Prüfung $script:Version auf $local" "Hybrid free/busy check $script:Version on $local") -ForegroundColor Cyan

    # Step 4 data: all Mailbox servers.
    $servers = @()
    $exs = Invoke-Guarded { Get-ExchangeServer -ErrorAction Stop | Where-Object { "$($_.ServerRole)" -match 'Mailbox' } }
    if ($null -eq $exs) { & $add (New-CheckResult 4 (Get-ToolText 'Server-Builds' 'Server builds') 'FAIL' (Get-ToolText "Get-ExchangeServer ist gescheitert: $script:LastGuardError" "Get-ExchangeServer failed: $script:LastGuardError")) }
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
            & $add (New-CheckResult 2 (Get-ToolText 'Ziel ist ein Remote-Postfach' 'Target is a remote mailbox') 'SKIP' (Get-ToolText 'Get-RemoteMailbox ist nicht verfügbar (RBAC-Rolle).' 'Get-RemoteMailbox is not available (RBAC role).'))
        }
    } else { & $add (Test-RemoteRouting -Recipient $null -Address '') }

    # Step 3
    $ioc = Invoke-Guarded { Get-IntraOrganizationConnector -ErrorAction Stop }
    if ($null -eq $ioc) { & $add (New-CheckResult 3 'IntraOrganizationConnector' 'FAIL' (Get-ToolText "Get-IntraOrganizationConnector ist gescheitert: $script:LastGuardError" "Get-IntraOrganizationConnector failed: $script:LastGuardError")) }
    else { & $add (Test-IntraOrgConnector -Connectors $ioc -RoutingDomain $routing) }

    # Step 4
    if ($servers) { & $add (Test-ServerBuild -Servers $servers) }

    # Step 5 + 8 data
    $ov = Invoke-Guarded { Get-SettingOverride -ErrorAction Stop }
    if ($null -eq $ov) { & $add (New-CheckResult 5 (Get-ToolText 'Dedizierte Hybrid-App aktiviert' 'Dedicated hybrid app enabled') 'FAIL' (Get-ToolText "Get-SettingOverride ist gescheitert: $script:LastGuardError" "Get-SettingOverride failed: $script:LastGuardError")) }
    else { & $add (Test-DedicatedAppOverride -Overrides $ov) }

    # Step 6
    $as = Invoke-Guarded { Get-AuthServer -ErrorAction Stop }
    $appIds = @()
    if ($null -eq $as) { & $add (New-CheckResult 6 (Get-ToolText 'App-ID des EvoSts-AuthServers' 'EvoSts auth server app ID') 'FAIL' (Get-ToolText "Get-AuthServer ist gescheitert: $script:LastGuardError" "Get-AuthServer failed: $script:LastGuardError")) }
    else { & $add (Test-AuthServerAppId -AuthServers $as); $appIds = Get-DedicatedAppId -AuthServers $as }

    # Step 7: token, certificate, login endpoint
    if ($OnPremMailbox) {
        if (Get-Command Test-OAuthConnectivity -ErrorAction SilentlyContinue) {
            Write-Host (Get-ToolText "Führe Test-OAuthConnectivity für $OnPremMailbox aus ..." "Running Test-OAuthConnectivity for $OnPremMailbox ...") -ForegroundColor DarkGray
            $oa = Invoke-Guarded { Test-OAuthConnectivity -Service EWS -TargetUri 'https://outlook.office365.com' -Mailbox $OnPremMailbox -ErrorAction Stop }
            if ($null -eq $oa) { & $add (Test-OAuthResult -Mailbox $OnPremMailbox -ErrorText $script:LastGuardError) }
            else { & $add (Test-OAuthResult -Result $oa[0] -ExpectedAppIds $appIds -Mailbox $OnPremMailbox) }
        } else {
            & $add (New-CheckResult 7 (Get-ToolText 'Token für die dedizierte App' 'Token for the dedicated app') 'SKIP' (Get-ToolText 'Test-OAuthConnectivity ist nicht verfügbar (RBAC-Rolle).' 'Test-OAuthConnectivity is not available (RBAC role).'))
        }
    } else { & $add (Test-OAuthResult -Mailbox '') }

    $ac = Invoke-Guarded { Get-AuthConfig -ErrorAction Stop }
    if ($null -eq $ac) { & $add (New-CheckResult 7 (Get-ToolText 'Auth-Zertifikat' 'Auth certificate') 'FAIL' (Get-ToolText "Get-AuthConfig ist gescheitert: $script:LastGuardError" "Get-AuthConfig failed: $script:LastGuardError")) }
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
        foreach ($c in (Get-ToolText 'Benutzter Weg (EWS-Log, dieser Server)' 'Route used (EWS log, this server)'), (Get-ToolText 'EWS-Log-Fehler (dieser Server)' 'EWS log errors (this server)')) {
            & $add (New-CheckResult 8 $c 'SKIP' (Get-ToolText "EWS-Log nicht lesbar: $($log.Error) Bei verweigertem Zugriff die Shell als Administrator ausführen." "EWS log not readable: $($log.Error) If access is denied, run the shell as administrator."))
        }
    } else {
        & $add (Test-EwsLogRoute -Lines $log.Lookups -FileCount $log.Files.Count -Addresses $addresses -Overrides $ov -OverridesUnknown:($null -eq $ov))
        & $add (Test-EwsLogHit -Hits $log.Hits -FileCount $log.Files.Count -Addresses $addresses)
    }

    # Sort-Object is not stable in Windows PowerShell 5.1: group by step, keep the order inside.
    $sorted = @(foreach ($st in @($results | ForEach-Object Step | Sort-Object -Unique)) { $results | Where-Object Step -eq $st })
    # Spaltenkoepfe zweisprachig, die Feldwerte (Step/Status/Check/Finding) bleiben unveraendert.
    $sorted | Format-Table `
        @{ Label = (Get-ToolText 'Schritt' 'Step');  Expression = { $_.Step } },
        @{ Label = 'Status';                         Expression = { $_.Status } },
        @{ Label = (Get-ToolText 'Prüfung' 'Check'); Expression = { $_.Check } },
        @{ Label = (Get-ToolText 'Befund' 'Finding'); Expression = { $_.Finding } } -AutoSize -Wrap | Out-Host
    $todo = @($sorted | Where-Object { $_.Status -in 'FAIL', 'WARN' -and $_.Fix })
    if ($todo) {
        Write-Host (Get-ToolText 'Zu tun:' 'What to do:') -ForegroundColor Yellow
        foreach ($t in $todo) {
            $col = if ($t.Status -eq 'FAIL') { 'Red' } else { 'Yellow' }
            Write-Host ("  [{0}] {1}: {2}" -f $t.Step, $t.Check, $t.Fix) -ForegroundColor $col
        }
    }
    Write-Host (Get-ToolText 'Hier nicht geprüft: Schritte 1 und 9 (Client-Sicht) - ExchangeTester, Frei/Gebucht, On-Prem -> EXO verwenden.' 'Not checked here: steps 1 and 9 (client view) - use ExchangeTester, Free/Busy, On-Prem -> EXO.') -ForegroundColor DarkGray

    if ($OutputPath) {
        $dir = Split-Path $OutputPath -Parent
        if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Path $dir -Force | Out-Null }
        $sorted | Export-Csv -Path $OutputPath -NoTypeInformation -Encoding UTF8
        Write-Host "CSV: $OutputPath" -ForegroundColor DarkGray
    }
    $line = Get-ResultLine -Results $sorted -NotChecked $(if ($SkipNetwork) { Get-ToolText 'TCP-443-Tests (-SkipNetwork)' 'TCP 443 tests (-SkipNetwork)' })
    # Farbe aus den Ergebnissen ableiten, nicht aus dem (sprachabhaengigen) Text.
    $color = if (@($sorted | Where-Object Status -eq 'FAIL').Count) { 'Red' }
             elseif (@($sorted | Where-Object { $_.Status -in 'WARN', 'SKIP' }).Count -or $SkipNetwork) { 'Yellow' }
             else { 'Green' }
    Write-Host "`n$line" -ForegroundColor $color
    $sorted
}

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Hybrid Frei/Gebucht prüfen' 'Hybrid free/busy check') + "  -  $script:BlogUrl" } catch { }

if ($PSBoundParameters.Count -eq 0 -and (Test-ToolInteractive)) {
    $eingabe = Read-MailboxInput
    $OnPremMailbox = $eingabe.OnPremMailbox
    $ExoMailbox    = $eingabe.ExoMailbox
}
$all = Invoke-HybridFreeBusyCheck
if ($PassThru) { $all }
Wait-ToolWindow
exit (Get-OverallExitCode $all)
