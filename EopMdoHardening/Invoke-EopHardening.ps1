#Requires -Version 5.1

<#
.SYNOPSIS
    Setzt die Baseline des EOP-/MDO-Hardening-Standards.

.DESCRIPTION
    WICHTIG: Das Skript läuft standardmäßig im Vorschaumodus. Ohne den Schalter
    -Execute wird NICHTS am Tenant geändert - es wird je Einstellung "Ist -> Soll"
    angezeigt, dazu der Befehl. Was schon passt, wird nur gezählt.

    Empfohlener Ablauf:
      1. Invoke-EopAudit.ps1                (Ist-Zustand bewerten)
      2. Invoke-EopHardening.ps1            (Vorschau, zeigt jede geplante Änderung)
      3. Mit dem Kunden durchgehen
      4. Invoke-EopHardening.ps1 -Execute   (Umsetzung)

    Die IDs in der Ausgabe entsprechen der Assessment-Checkliste und dem
    Best Practice Guide.

    Es gibt in EOP/MDO keine Rollback-Funktion. Vor der ersten Änderung schreibt das
    Skript deshalb die jetzigen Werte in eine Datei EOP-Sicherung_<Organisation>_<Zeit>.json
    neben das Protokoll. Lässt sich ein Wert nicht lesen oder die Datei nicht schreiben,
    wird nichts geändert. Wie man damit zurückkommt, steht im README.

.PARAMETER Execute
    Führt die Änderungen tatsächlich aus. Ohne diesen Schalter passiert nichts.
    Zuerst kommt die Vorschau, danach fragt das Skript mit Angabe der Organisation nach.
    Ohne Bediener (geplante Aufgabe, -NonInteractive) bricht es ab, ohne etwas zu ändern.

.PARAMETER BaselineProfile
    Baseline    Der in diesem Standard dokumentierte Zielzustand (Standard-Preset-Niveau
                mit den begründeten Abweichungen). Empfohlen.
    Strict      Zusätzlich Spam in Quarantäne, Bulk in Quarantäne, Phishing-Schwellwert 4.
    Legacy2023  Wie Baseline, aber Phishing, Spoofing und High Confidence Spam in einer
                Quarantäne nur für Administratoren, Phishing-Schwellwert 2, höchstens
                200 Empfänger je Benutzer und Tag.

.PARAMETER ContentFilterPolicy
    Name der Anti-Spam-Policy. Standard: "Default".

.PARAMETER AntiPhishPolicy
    Name der Anti-Phishing-Policy. Standard: "Office365 AntiPhish Default".

.PARAMETER MalwareFilterPolicy
    Name der Anti-Malware-Policy. Standard: "Default".

.PARAMETER OutboundSpamPolicy
    Name der Outbound-Spam-Policy. Standard: "Default".

.PARAMETER SafeLinksPolicy
    Name der Safe-Links-Policy. Ohne Angabe wird der Safe-Links-Teil übersprungen.

.PARAMETER SafeAttachmentPolicy
    Name der Safe-Attachments-Policy. Ohne Angabe wird der Teil übersprungen.

.PARAMETER ProtectedUsers
    Zu schützende Benutzer im Format "Anzeigename;E-Mail-Adresse".
    Beispiel: @("Max Mustermann;max@contoso.com","Erika Beispiel;erika@contoso.com")

.PARAMETER ProtectedDomains
    Zu schützende Fremd-Domänen, z. B. @("fabrikam.com","bank.example")

.PARAMETER SkipSections
    Abschnitte überspringen. Gültig: AntiSpam, ASF, ConnectionFilter, Outbound,
    AntiPhish, Impersonation, AntiMalware, SafeLinks, SafeAttachments, Quarantine,
    ExternalTag, Teams
    Hinweis: Impersonation umfasst auch IMP-08 Priority Account Protection. Das ist ein
    organisationsweiter Schalter (Set-EmailTenantSettings), kein Teil einer Anti-Phishing-
    Policy. Wer Impersonation überspringt, lässt damit auch IMP-08 aus.
    Mehrere als Komma-Liste in einer PowerShell-Sitzung: -SkipSections ASF,ExternalTag.
    Beim Aufruf über powershell.exe -File wird "ASF,ExternalTag" ein einziger Wert und
    scheitert an der Prüfung; dann -Command '& ".\Invoke-EopHardening.ps1" -SkipSections ASF,ExternalTag' verwenden.

.PARAMETER SkipConnect
    Baut unter keinen Umständen eine Verbindung auf, auch dann nicht, wenn keine
    besteht. Im Normalfall nicht nötig: das Skript erkennt eine bestehende Verbindung
    von selbst und verwendet sie weiter.

.PARAMETER ForceNewConnection
    Trennt eine bestehende Verbindung und meldet sich neu an. Sinnvoll beim Wechsel
    zwischen Kundentenants im selben PowerShell-Fenster.

.PARAMETER UserPrincipalName
    UPN für die Anmeldung.

.PARAMETER LogFile
    Pfad für das Protokoll. Standard: EOP-Hardening_<Datum>.log im aktuellen Ordner.
    Im selben Ordner liegt bei -Execute die Sicherung.

.PARAMETER PassThru
    Gibt die geplanten bzw. ausgeführten Änderungen zusätzlich als Objekte zurück.

.EXAMPLE
    .\Invoke-EopHardening.ps1
    Fragt Profil und Policies ab und zeigt die Vorschau. Es wird nichts geändert.

.EXAMPLE
    .\Invoke-EopHardening.ps1 -Execute -ProtectedUsers @("Max Mustermann;max.mustermann@contoso.com")

.EXAMPLE
    .\Invoke-EopHardening.ps1 -Execute -BaselineProfile Strict -SkipSections ASF,ExternalTag

.NOTES
    Benötigte Rollen: Security Administrator (EOP/MDO-Policies) und
    Exchange Administrator (Set-ExternalInOutlook).

    Alle Cmdlets und Parameter sind gegen die Microsoft-Learn-Referenz
    (Stand August 2026) geprüft. Vor -Execute immer zuerst die Vorschau ansehen
    und mit dem Kunden abstimmen.
#>

[CmdletBinding()]
param(
    [switch]$Execute,

    [ValidateSet('Baseline','Strict','Legacy2023')]
    [string]$BaselineProfile = 'Baseline',

    [string]$ContentFilterPolicy  = 'Default',
    [string]$AntiPhishPolicy      = 'Office365 AntiPhish Default',
    [string]$MalwareFilterPolicy  = 'Default',
    [string]$OutboundSpamPolicy   = 'Default',
    [string]$ConnectionFilterPolicy = 'Default',
    [string]$SafeLinksPolicy      = '',
    [string]$SafeAttachmentPolicy = '',

    [string[]]$ProtectedUsers   = @(),
    [string[]]$ProtectedDomains = @(),

    [ValidateSet('AntiSpam','ASF','ConnectionFilter','Outbound','AntiPhish','Impersonation',
                 'AntiMalware','SafeLinks','SafeAttachments','Quarantine','ExternalTag','Teams')]
    [string[]]$SkipSections = @(),

    [switch]$SkipConnect,
    [switch]$ForceNewConnection,
    [string]$UserPrincipalName,
    [string]$LogFile,
    [switch]$PassThru
)

# Rückfragen und Modulinstallation: Block aus build/Prolog.Start.ps1, gepflegt von build/Sync-Prolog.ps1.
# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
$script:ToolIsGui    = $false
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


$ErrorActionPreference = 'Continue'

# Mindestversion des Moduls ExchangeOnlineManagement. Gleicher Wert wie in
# Invoke-EopAudit.ps1; build/Test-Prolog.ps1 wacht darüber, dass beide ihn erzwingen.
$script:MinimumExoModuleVersion = '3.6.0'

# Ändern nur, wenn jemand die Organisation am Bildschirm bestätigen kann.
if ($Execute -and -not (Test-ToolInteractive)) {
    throw (Get-ToolText '-Execute braucht eine Bestätigung am Bildschirm. Ohne Bediener wird nichts geändert.' `
                        '-Execute needs a confirmation on screen. Without an operator nothing is changed.')
}

# Ohne Parameter fragt das Skript ab, was es für die Vorschau braucht. Geändert wird dabei nie.
$script:Fragen = $PSBoundParameters.Count -eq 0 -and (Test-ToolInteractive)
if ($script:Fragen) {
    Write-Host ''
    Write-Host (Get-ToolText 'Das Skript zeigt eine Vorschau, geändert wird nichts.' 'The script shows a preview, nothing is changed.') -ForegroundColor Yellow
    $namen = 'Baseline', 'Strict', 'Legacy2023'
    $BaselineProfile = $namen[(Read-ToolChoice -Prompt (Get-ToolText 'Welches Profil?' 'Which profile?') -ParameterName '-BaselineProfile' -Options @(
        (Get-ToolText 'Baseline    empfohlen, Standard-Niveau mit begründeten Abweichungen' 'Baseline    recommended, standard level with justified deviations')
        (Get-ToolText 'Strict      strenger: Spam und Massenmails in Quarantäne' 'Strict      stricter: spam and bulk mail in quarantine')
        (Get-ToolText 'Legacy2023  Quarantäne nur für Administratoren, höchstens 200 Empfänger je Tag' 'Legacy2023  quarantine for administrators only, at most 200 recipients per day')))]
}

# ===================================================================================
#  Baseline-Werte je Profil
# ===================================================================================

$B = @{}

# --- gemeinsam ---------------------------------------------------------------------
$B['BulkThreshold']                    = 6
$B['SpamAction']                       = 'MoveToJmf'
$B['HighConfidenceSpamAction']         = 'Quarantine'
$B['PhishSpamAction']                  = 'Quarantine'
$B['HighConfidencePhishAction']        = 'Quarantine'
$B['BulkSpamAction']                   = 'MoveToJmf'
$B['SpamQuarantineTag']                = 'DefaultFullAccessWithNotificationPolicy'
$B['HighConfidenceSpamQuarantineTag']  = 'DefaultFullAccessWithNotificationPolicy'
$B['PhishQuarantineTag']               = 'DefaultFullAccessWithNotificationPolicy'
$B['HighConfidencePhishQuarantineTag'] = 'AdminOnlyAccessPolicy'
$B['BulkQuarantineTag']                = 'DefaultFullAccessWithNotificationPolicy'
$B['QuarantineRetentionPeriod']        = 30
$B['PhishThresholdLevel']              = 3
$B['AuthenticationFailAction']         = 'Quarantine'
$B['SpoofQuarantineTag']               = 'DefaultFullAccessWithNotificationPolicy'
$B['DmarcRejectAction']                = 'Reject'
$B['ImpersonationAction']              = 'Quarantine'
$B['MailboxIntelligenceAction']        = 'MoveToJmf'
$B['RecipientLimitExternalPerHour']    = 500
$B['RecipientLimitInternalPerHour']    = 1000
$B['RecipientLimitPerDay']             = 1000
$B['NotificationFrequency']            = '04:00:00'

switch ($BaselineProfile) {
    'Strict' {
        $B['BulkThreshold']                 = 5
        $B['SpamAction']                    = 'Quarantine'
        $B['BulkSpamAction']                = 'Quarantine'
        $B['PhishThresholdLevel']           = 4
        $B['MailboxIntelligenceAction']     = 'Quarantine'
        $B['RecipientLimitExternalPerHour'] = 400
        $B['RecipientLimitInternalPerHour'] = 800
        $B['RecipientLimitPerDay']          = 800
    }
    'Legacy2023' {
        # Quarantäne nur für Administratoren; 0 je Stunde heißt: Grenze des Dienstes.
        $B['HighConfidenceSpamQuarantineTag'] = 'AdminOnlyAccessPolicy'
        $B['PhishQuarantineTag']              = 'AdminOnlyAccessPolicy'
        $B['SpoofQuarantineTag']              = 'AdminOnlyAccessPolicy'
        $B['PhishThresholdLevel']             = 2
        $B['RecipientLimitPerDay']            = 200
        $B['RecipientLimitExternalPerHour']   = 0
        $B['RecipientLimitInternalPerHour']   = 0
    }
}

# ===================================================================================
#  Infrastruktur
# ===================================================================================

if ([string]::IsNullOrWhiteSpace($LogFile)) {
    $LogFile = Join-Path (Get-Location).Path ('EOP-Hardening_' + (Get-Date -Format 'yyyyMMdd-HHmm') + '.log')
}
# Relative Angaben gelten ab dem PowerShell-Ort, nicht ab dem Arbeitsverzeichnis von .NET.
$LogFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($LogFile)

$script:Planned  = New-Object System.Collections.ArrayList
$script:Applied  = 0
$script:Failed   = 0
$script:Skipped  = 0
$script:Passend  = 0      # Einstellungen, die schon den Sollwert haben
$script:Anders   = 0      # Einstellungen, die sich ändern
$script:Ist      = @{}    # gelesene Objekte je Set-Cmdlet und Identity
$script:Verwaltet = @()   # angegebene Policies, die Microsoft verwaltet und das Skript auslässt
$script:Organisation = 'unbekannt'
$script:Gelesen  = New-Object System.Collections.ArrayList   # Vorher-Werte für die Sicherung

function Write-Log {
    param([string]$Text, [string]$Color = 'Gray')
    Write-Host $Text -ForegroundColor $Color
    try { Add-Content -Path $LogFile -Value ((Get-Date -Format 'HH:mm:ss') + '  ' + $Text) -Encoding UTF8 -ErrorAction Stop }
    catch {
        # Einmal sagen genügt, der Lauf geht ohne Protokoll weiter.
        if (-not $script:ProtokollFehlt) { $script:ProtokollFehlt = $true; Write-Warning ((Get-ToolText 'Protokoll nicht schreibbar: ' 'Log not writable: ') + $_.Exception.Message) }
    }
}

function Write-Section {
    param([string]$Text)
    Write-Host ''
    Write-Log ('== ' + $Text) 'Cyan'
}

function Test-SectionSkipped {
    param([string]$Name)
    if ($SkipSections -contains $Name) {
        Write-Log ((Get-ToolText '   Abschnitt ' '   Section ') + $Name + (Get-ToolText ' übersprungen (-SkipSections).' ' skipped (-SkipSections).')) 'DarkGray'
        return $true
    }
    return $false
}

function Invoke-Change {
    <#
        Führt eine Änderung aus oder zeigt sie nur an.
        Der Aufrufer übergibt eine Beschreibung und einen Scriptblock.
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Id,
        [Parameter(Mandatory=$true)][string]$Description,
        [Parameter(Mandatory=$true)][string]$CommandText,
        [Parameter(Mandatory=$true)][scriptblock]$Action,
        [string[]]$Unterschiede
    )

    [void]$script:Planned.Add([pscustomobject]@{
        ID          = $Id
        Beschreibung= $Description
        Aenderung   = ($Unterschiede -join '; ')
        Befehl      = $CommandText
    })

    if (-not $Execute) {
        Write-Log ((Get-ToolText '[VORSCHAU] ' '[PREVIEW]  ') + $Id + '  ' + $Description) 'Yellow'
        foreach ($u in $Unterschiede) { Write-Log ('             ' + $u) 'White' }
        Write-Log ('           ' + $CommandText) 'DarkGray'
        $script:Skipped++
        return
    }

    Write-Log ((Get-ToolText '[SETZE]    ' '[APPLYING] ') + $Id + '  ' + $Description) 'White'
    foreach ($u in $Unterschiede) { Write-Log ('             ' + $u) 'Gray' }
    try {
        # Fehler einsammeln statt nur abfangen: Die Cmdlets melden sie meist, ohne abzubrechen,
        # und ein ErrorActionPreference von hier wirkt in deren Modul nicht.
        $gemeldet = @(& $Action 2>&1 | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] })
        if ($gemeldet.Count -gt 0) { throw (($gemeldet | ForEach-Object { $_.Exception.Message }) -join ' / ') }
        Write-Log ('           OK') 'Green'
        $script:Applied++
    }
    catch {
        Write-Log ((Get-ToolText '           FEHLER: ' '           ERROR: ') + $_.Exception.Message) 'Red'
        $script:Failed++
    }
}


function Get-SafeProperty {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($null -eq $p) { return $null }
    return $p.Value
}

function ConvertTo-SettingValue {
    <# Einheitliche Form zum Vergleichen und Sichern: Wahrheitswerte und Zahlen bleiben, Listen werden Textlisten, der Rest Text. #>
    param($Value)
    if ($null -eq $Value -or $Value -is [bool] -or $Value -is [int]) { return $Value }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $liste = [string[]]@($Value | ForEach-Object { [string]$_ })
        return ,$liste
    }
    return [string]$Value
}

function ConvertTo-SettingText {
    param($Value)
    $text = @($Value | ForEach-Object { [string]$_ } | Sort-Object) -join ', '
    if ($text) { $text } else { Get-ToolText '(leer)' '(empty)' }
}

function ConvertTo-SettingArgument {
    <# Wert, wie er auf der Befehlszeile steht. #>
    param($Value)
    if ($Value -is [bool]) { return ('$' + $Value.ToString().ToLower()) }
    if ($Value -is [hashtable]) { return ('@{Add="' + ($Value['Add'] -join '","') + '"}') }
    if ([string]$Value -match '^[\w.:]+$') { return [string]$Value }
    return ('"' + $Value + '"')
}

function Read-Setting {
    <# Liest das Objekt, das ein Set-Cmdlet ändert, je Objekt nur einmal. Wirft, wenn es nicht genau eines gibt. #>
    param([string]$Cmdlet, [string]$Identity)
    $schluessel = $Cmdlet + '|' + $Identity
    if (-not $script:Ist.ContainsKey($schluessel)) {
        $lesen = $Cmdlet -replace '^Set-', 'Get-'
        $arg = @{ ErrorAction = 'Stop' }
        if ($Cmdlet -eq 'Set-QuarantinePolicy') { $arg['QuarantinePolicyType'] = 'GlobalQuarantinePolicy' }
        elseif ($Identity -and $Cmdlet -notin 'Set-TeamsProtectionPolicy', 'Set-AtpPolicyForO365') { $arg['Identity'] = $Identity }
        $objekte = @(& $lesen @arg | Where-Object { $null -ne $_ })
        if ($objekte.Count -ne 1) { throw ($lesen + (Get-ToolText ' liefert ' ' returns ') + $objekte.Count + (Get-ToolText ' Objekte statt einem.' ' objects instead of one.')) }
        $script:Ist[$schluessel] = $objekte[0]
    }
    return $script:Ist[$schluessel]
}

function Invoke-Setting {
    <#
        Vergleicht Ist und Soll und gibt nur die abweichenden Einstellungen an Invoke-Change weiter.
        Ein Soll der Form @{ Add = ... } ergänzt eine Liste. Ist ein Wert nicht lesbar, wird nichts
        geplant und der Fehler gezählt: Was sich nicht lesen lässt, lässt sich auch nicht sichern.
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Id,
        [Parameter(Mandatory=$true)][string]$Description,
        [Parameter(Mandatory=$true)][string]$Cmdlet,
        [string]$Identity,
        [Parameter(Mandatory=$true)][System.Collections.Specialized.OrderedDictionary]$Soll,
        [scriptblock]$Action = { & $Cmdlet @aufruf }
    )
    try {
        $objekt = Read-Setting -Cmdlet $Cmdlet -Identity $Identity
        if (Test-ManagedPolicy $objekt) {
            # Je Policy eine Meldung, auch wenn mehrere Einstellungen dazu gehören.
            $schluessel = $Cmdlet + '|' + $Identity
            if ($script:Verwaltet -notcontains $schluessel) {
                $script:Verwaltet += $schluessel
                $parameter = @{ 'Set-HostedContentFilterPolicy' = '-ContentFilterPolicy'; 'Set-HostedOutboundSpamFilterPolicy' = '-OutboundSpamPolicy' }[$Cmdlet]
                if (-not $parameter) { $parameter = $Cmdlet -replace '^Set-', '-' }
                Write-Log ((Get-ToolText '[AUSGELASSEN] "' '[SKIPPED] "') + $Identity + (Get-ToolText '" verwaltet Microsoft, ' '" is managed by Microsoft, ') + $Cmdlet + (Get-ToolText ' kann sie nicht ändern.' ' cannot change it.')) 'Yellow'
                Write-Log ((Get-ToolText '              Eine eigene Policy mit ' '              Specify a custom policy with ') + $parameter + (Get-ToolText ' angeben. Wer durch ein Preset geschützt ist, steht im Defender-Portal unter "Voreingestellte Sicherheitsrichtlinien".' '. Who is protected by a preset is shown in the Defender portal under "Preset security policies".')) 'Yellow'
            }
            return
        }
        $fehlt = @($Soll.Keys | Where-Object { $null -eq $objekt.PSObject.Properties[$_] })
        if ($fehlt.Count) { throw ((Get-ToolText 'nicht in der Antwort enthalten: ' 'not contained in the response: ') + ($fehlt -join ', ')) }
    }
    catch {
        Write-Log ((Get-ToolText '[FEHLER]   ' '[ERROR]    ') + $Id + '  ' + $Description + (Get-ToolText ' - Ist-Zustand nicht lesbar: ' ' - current state not readable: ') + $_.Exception.Message) 'Red'
        $script:Failed++
        return
    }

    $vorher = [ordered]@{}; $neu = [ordered]@{}; $unterschiede = @()
    foreach ($name in $Soll.Keys) {
        $alt = ConvertTo-SettingValue $objekt.$name
        $vorher[$name] = $alt
        $wert = $Soll[$name]
        if ($wert -is [hashtable]) {
            $dazu = [string[]]@($wert['Add'] | Where-Object { @($alt) -notcontains $_ })
            if ($dazu.Count -eq 0) { $script:Passend++; continue }
            $neu[$name] = @{ Add = $dazu }
            $unterschiede += ($name + ': ' + (ConvertTo-SettingText $alt) + ' -> zusätzlich ' + (ConvertTo-SettingText $dazu))
        }
        elseif ([string]$alt -eq [string]$wert) { $script:Passend++ }
        else {
            $neu[$name] = $wert
            $unterschiede += ($name + ': ' + (ConvertTo-SettingText $alt) + ' -> ' + (ConvertTo-SettingText $wert))
        }
    }
    if (-not $Execute) {
        [void]$script:Gelesen.Add([pscustomobject]@{ ID = $Id; Befehl = $Cmdlet; Identity = $Identity; Vorher = $vorher; Nachher = $neu })
    }
    if ($unterschiede.Count -eq 0) { return }
    $script:Anders += $unterschiede.Count

    $befehl = $Cmdlet
    if ($Cmdlet -eq 'Set-QuarantinePolicy') { $befehl = 'Get-QuarantinePolicy -QuarantinePolicyType GlobalQuarantinePolicy | ' + $Cmdlet }
    if ($Identity) { $befehl += ' -Identity "' + $Identity + '"' }
    $aufruf = @{}
    if ($Identity) { $aufruf['Identity'] = $Identity }
    foreach ($name in $neu.Keys) {
        $aufruf[$name] = $neu[$name]
        $befehl += ' -' + $name + ' ' + (ConvertTo-SettingArgument $neu[$name])
    }
    Invoke-Change -Id $Id -Description $Description -CommandText $befehl -Action $Action -Unterschiede $unterschiede
}

function Save-SettingBackup {
    <#
        Schreibt die Vorher-Werte aller Einstellungen, die dieser Lauf ändern kann, neben das Protokoll
        und gibt den Pfad zurück. Liest dafür neu. Wirft bei jedem Fehler und wenn sich seit der
        Vorschau ein Wert geändert hat; überschreibt nie eine vorhandene Datei.
    #>
    param([string]$Organisation, [string]$Tenant, [string]$Konto)
    $script:Ist = @{}
    foreach ($e in $script:Gelesen) {
        $objekt = Read-Setting -Cmdlet $e.Befehl -Identity $e.Identity
        foreach ($name in $e.Vorher.Keys) {
            if ((ConvertTo-SettingText (ConvertTo-SettingValue $objekt.$name)) -ne (ConvertTo-SettingText $e.Vorher[$name])) {
                throw ($e.Befehl + ': ' + $name + (Get-ToolText ' hat sich seit der Vorschau geändert. Bitte neu starten.' ' has changed since the preview. Please start again.'))
            }
        }
    }
    $jetzt = Get-Date
    $json = ConvertTo-Json -Depth 6 -InputObject ([ordered]@{
        Werkzeug = 'Invoke-EopHardening ' + $script:Version; Zeit = $jetzt.ToString('yyyy-MM-dd HH:mm:ss zzz')
        Organisation = $Organisation; TenantID = $Tenant; Konto = $Konto; Profil = $BaselineProfile
        Einstellungen = @($script:Gelesen)
    })
    $basis = 'EOP-Sicherung_' + ($Organisation -replace '[^\w.-]', '_') + '_' + $jetzt.ToString('yyyyMMdd-HHmmss')
    $ordner = Split-Path $LogFile -Parent
    $pfad = Join-Path $ordner ($basis + '.json')
    for ($i = 2; Test-Path -LiteralPath $pfad; $i++) { $pfad = Join-Path $ordner ($basis + '-' + $i + '.json') }
    $bytes = (New-Object System.Text.UTF8Encoding $true).GetPreamble() + [System.Text.Encoding]::UTF8.GetBytes($json)
    $datei = New-Object System.IO.FileStream($pfad, [System.IO.FileMode]::CreateNew)
    try { $datei.Write($bytes, 0, $bytes.Length) } finally { $datei.Dispose() }
    # Gegenlesen: Erst eine lesbare, vollständige Datei ist eine Sicherung.
    $gelesen = [System.IO.File]::ReadAllText($pfad) | ConvertFrom-Json
    if (@($gelesen.Einstellungen).Count -ne $script:Gelesen.Count) { throw ((Get-ToolText 'Die Sicherung ist unvollständig: ' 'The backup is incomplete: ') + $pfad) }
    return $pfad
}

function Get-ExoConnection {
    <#
        Liefert eine bestehende, nutzbare Verbindung zurück - oder $null.

        Grundlage ist Get-ConnectionInformation (Modul 3.0.0 oder neuer). Microsoft
        wörtlich: "This cmdlet is required because the Get-PSSession cmdlet in Windows
        PowerShell doesn't return information for REST API connections."

        IsEopSession unterscheidet: $false = Exchange Online, $true = Security & Compliance.
        Für State und TokenStatus dokumentiert Microsoft keine Werteliste, daher wird
        defensiv geprüft.
    #>
    param([switch]$Compliance)

    if ($null -eq (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
        return $null
    }
    $all = $null
    try { $all = @(Get-ConnectionInformation -ErrorAction Stop) } catch { return $null }
    if ($null -eq $all -or $all.Count -eq 0) { return $null }

    $result = $null
    foreach ($c in $all) {
        $isEop = Get-SafeProperty $c 'IsEopSession'
        if ($Compliance.IsPresent) {
            if ($isEop -ne $true) { continue }
        } else {
            if ($isEop -eq $true) { continue }
        }
        $state = [string](Get-SafeProperty $c 'State')
        if (-not [string]::IsNullOrWhiteSpace($state) -and $state -ne 'Connected') { continue }
        $tok = [string](Get-SafeProperty $c 'TokenStatus')
        if (-not [string]::IsNullOrWhiteSpace($tok) -and $tok -ne 'Active') { continue }
        $exp = Get-SafeProperty $c 'TokenExpiryTimeUTC'
        if ($null -ne $exp) {
            $expUtc = $null
            try { $expUtc = ([datetimeoffset]$exp).UtcDateTime } catch {
                try { $expUtc = ([datetime]$exp).ToUniversalTime() } catch { }
            }
            if ($null -ne $expUtc -and $expUtc -lt (Get-Date).ToUniversalTime()) { continue }
        }
        $result = $c
        break
    }
    return $result
}

function Get-OrganizationName {
    <#
        Name der verbundenen Organisation. Get-ConnectionInformation nennt ihn nur, wenn er beim
        Verbinden angegeben wurde, nicht bei der Anmeldung im Browser. Ersatz der Reihe nach:
        Get-OrganizationConfig (bevorzugt die onmicrosoft.com-Domäne), Domäne des Kontos, Tenant-ID.
    #>
    param($Connection)
    foreach ($feld in 'Organization', 'DelegatedOrganization') {
        $wert = [string](Get-SafeProperty $Connection $feld)
        if (-not [string]::IsNullOrWhiteSpace($wert)) { return $wert }
    }
    $namen = @()
    try {
        $config = Get-OrganizationConfig -ErrorAction Stop
        $namen = @(foreach ($feld in 'Name', 'Identity') { [string](Get-SafeProperty $config $feld) }) | Where-Object { -not [string]::IsNullOrWhiteSpace($_) }
    } catch { }
    foreach ($wert in $namen) { if ($wert -match '\.onmicrosoft\.') { return $wert } }
    if ($namen) { return @($namen)[0] }
    $upn = [string](Get-SafeProperty $Connection 'UserPrincipalName')
    if ($upn -match '@(.+)$') { return $Matches[1] }
    $tid = [string](Get-SafeProperty $Connection 'TenantID')
    if (-not [string]::IsNullOrWhiteSpace($tid)) { return ('Tenant ' + $tid) }
    return (Get-ToolText 'unbekannt' 'unknown')
}

function Write-ConnectionSummary {
    <# Zeigt an, in welchem Tenant gearbeitet wird - schützt vor Tenant-Verwechslung. #>
    param($Connection, [string]$Label)
    if ($null -eq $Connection) { return }
    $script:Organisation = Get-OrganizationName $Connection
    $upn = [string](Get-SafeProperty $Connection 'UserPrincipalName')
    $tid = [string](Get-SafeProperty $Connection 'TenantID')
    Write-Log ('   ' + $Label + ': ' + $script:Organisation) 'White'
    if (-not [string]::IsNullOrWhiteSpace($upn)) { Write-Log ((Get-ToolText '   Angemeldet als : ' '   Signed in as  : ') + $upn) 'Gray' }
    if (-not [string]::IsNullOrWhiteSpace($tid)) { Write-Log ((Get-ToolText '   Tenant-ID      : ' '   Tenant ID      : ') + $tid) 'Gray' }
}

function Test-ManagedPolicy {
    <#
        Von Microsoft verwaltete Policy? Sie lässt sich nicht mit Set-* ändern. Laut Microsoft Learn
        (preset-security-policies, try-microsoft-defender-for-office-365) erkennbar an IsBuiltInProtection
        bzw. RecommendedPolicyType, dazu an festen Namen.
    #>
    param($Policy)
    if ((Get-SafeProperty $Policy 'IsBuiltInProtection') -eq $true) { return $true }
    if ([string](Get-SafeProperty $Policy 'RecommendedPolicyType') -in 'Standard', 'Strict', 'Evaluation') { return $true }
    return ([string](Get-SafeProperty $Policy 'Name') -match '^((Standard|Strict) Preset Security Policy\d*|Built-In Protection Policy|Evaluation Policy)$')
}

function Get-PolicyName {
    <# Namen der eigenen Policies, ohne die von Microsoft verwalteten. Nicht lesbar: leer, mit Hinweis. #>
    param([string]$Cmdlet)
    try {
        @(& $Cmdlet -ErrorAction Stop | Where-Object { -not (Test-ManagedPolicy $_) } | ForEach-Object { [string](Get-SafeProperty $_ 'Name') } | Where-Object { $_ })
    } catch { Write-Log ('   ' + $Cmdlet + (Get-ToolText ' nicht möglich: ' ' not possible: ') + $_.Exception.Message) 'DarkYellow' }
}

function Test-ProtectedUser {
    <# Prüft "Name;Adresse", mehrere durch Komma getrennt. Gibt bei einem Fehler den Hinweis zurück. #>
    param([string]$Text)
    foreach ($u in ($Text -split ',')) {
        if ($u.Trim() -notmatch '^[^;]+;[^;@\s]+@[^;@\s]+\.[^;@\s]+$') { return ('"' + $u.Trim() + (Get-ToolText '" passt nicht. Format: Max Mustermann;max@contoso.com' '" is not valid. Format: Max Mustermann;max@contoso.com')) }
    }
}

function Get-NextCommand {
    <# Der fertige Aufruf zum Umsetzen mit den abgefragten Werten. #>
    $q = { param($v) "'" + ([string]$v).Replace("'", "''") + "'" }
    $c = '.\Invoke-EopHardening.ps1 -Execute -BaselineProfile ' + $BaselineProfile
    if ($AntiPhishPolicy -ne 'Office365 AntiPhish Default') { $c += ' -AntiPhishPolicy ' + (& $q $AntiPhishPolicy) }
    if ($SafeLinksPolicy)      { $c += ' -SafeLinksPolicy ' + (& $q $SafeLinksPolicy) }
    if ($SafeAttachmentPolicy) { $c += ' -SafeAttachmentPolicy ' + (& $q $SafeAttachmentPolicy) }
    if ($ProtectedUsers.Count) { $c += ' -ProtectedUsers ' + (@($ProtectedUsers | ForEach-Object { & $q $_ }) -join ',') }
    $c
}

function Test-CommandAvailable {
    param([string]$Name)
    $c = Get-Command -Name $Name -ErrorAction SilentlyContinue
    return ($null -ne $c)
}

# ===================================================================================
#  Start
# ===================================================================================

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'EOP/MDO-Härtung' 'EOP/MDO hardening') + "  -  $script:BlogUrl" } catch { }

Write-Host ''
Write-Host '=============================================================' -ForegroundColor White
Write-Host (Get-ToolText ' EOP / Microsoft Defender for Office 365 - Hardening' ' EOP / Microsoft Defender for Office 365 - hardening') -ForegroundColor White
Write-Host '=============================================================' -ForegroundColor White
Write-Log ((Get-ToolText ' Profil     : ' ' Profile    : ') + $BaselineProfile) 'White'
Write-Log ((Get-ToolText ' Modus      : ' ' Mode       : ') + $(if ($Execute) { Get-ToolText 'UMSETZUNG - es wird geändert' 'EXECUTE - changes will be made' } else { Get-ToolText 'VORSCHAU - es wird NICHTS geändert' 'PREVIEW - NOTHING will be changed' })) $(if ($Execute) { 'Red' } else { 'Yellow' })
Write-Log ((Get-ToolText ' Protokoll  : ' ' Log file   : ') + $LogFile) 'White'
Write-Log (' PowerShell : ' + $PSVersionTable.PSVersion.ToString()) 'White'

Write-Section 'Verbindung'

if ($ForceNewConnection -and -not $SkipConnect) {
    Write-Log (Get-ToolText '   ForceNewConnection: bestehende Verbindungen werden getrennt.' '   ForceNewConnection: existing connections are disconnected.') 'Yellow'
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
}

$existing = Get-ExoConnection

if ($null -ne $existing) {
    Write-Log (Get-ToolText '   Bestehende Verbindung gefunden - sie wird weiterverwendet.' '   Existing connection found - it is reused.') 'Gray'
    Write-ConnectionSummary -Connection $existing -Label (Get-ToolText 'Organisation  ' 'Organization  ')
    if ($script:Fragen -and -not (Read-ToolYesNo -Prompt (Get-ToolText '   Mit dieser Organisation arbeiten?' '   Work with this organization?') -DefaultYes)) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
        $existing = $null
    }
}

if ($null -ne $existing) {

    # Warnung bei abweichendem Konto: der teuerste Irrtum beim Arbeiten mit
    # mehreren Kundentenants im selben Fenster.
    if (-not [string]::IsNullOrWhiteSpace($UserPrincipalName)) {
        $upn = [string](Get-SafeProperty $existing 'UserPrincipalName')
        if (-not [string]::IsNullOrWhiteSpace($upn) -and $upn -ne $UserPrincipalName) {
            Write-Host ''
            Write-Warning ((Get-ToolText 'Die bestehende Verbindung läuft unter ' 'The existing connection runs under ') + $upn + (Get-ToolText ', angegeben war ' ', specified was ') + $UserPrincipalName + '.')
            Write-Warning (Get-ToolText 'Prüfe den Tenant. Mit -ForceNewConnection wird neu angemeldet.' 'Check the tenant. With -ForceNewConnection a new sign-in is made.')
            if ($Execute -and -not (Read-ToolYesNo -Prompt (Get-ToolText ' Trotzdem fortfahren?' ' Continue anyway?'))) {
                Write-Log (Get-ToolText ' Abgebrochen, es wurde nichts geändert.' ' Cancelled, nothing was changed.') 'Yellow'
                Wait-ToolWindow
                return
            }
        }
    }
}
elseif ($SkipConnect) {
    Write-Log (Get-ToolText '   Keine bestehende Verbindung, -SkipConnect verhindert den Aufbau.' '   No existing connection, -SkipConnect prevents establishing one.') 'Yellow'
}
else {
    try {
        $module = Install-ToolModule -Name ExchangeOnlineManagement -MinimumVersion $script:MinimumExoModuleVersion
        Write-Log ((Get-ToolText '   Modulversion   : ' '   Module version : ') + $module.Version.ToString() + (Get-ToolText ' (mindestens ' ' (at least ') + $script:MinimumExoModuleVersion + ')') 'Gray'
        try {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        } catch { }
        Import-Module ExchangeOnlineManagement -MinimumVersion $script:MinimumExoModuleVersion -ErrorAction Stop
        Write-Log (Get-ToolText '   Keine bestehende Verbindung - es wird eine neue aufgebaut.' '   No existing connection - a new one is established.') 'Gray'
        if ([string]::IsNullOrWhiteSpace($UserPrincipalName)) {
            Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        } else {
            Connect-ExchangeOnline -UserPrincipalName $UserPrincipalName -ShowBanner:$false -ErrorAction Stop
        }
    }
    catch {
        Write-Log ((Get-ToolText '   Abbruch, es wurde nichts geändert: ' '   Aborted, nothing was changed: ') + $_.Exception.Message) 'Red'
        Wait-ToolWindow
        throw
    }
    $existing = Get-ExoConnection
    Write-ConnectionSummary -Connection $existing -Label (Get-ToolText 'Verbunden mit ' 'Connected to   ')
}

if ($Execute -and $null -eq $existing) {
    Write-Log (Get-ToolText '   Keine Verbindung zu Exchange Online, es wurde nichts geändert.' '   No connection to Exchange Online, nothing was changed.') 'Red'
    Wait-ToolWindow
    throw (Get-ToolText 'Keine Verbindung zu Exchange Online, es wurde nichts geändert.' 'No connection to Exchange Online, nothing was changed.')
}

if ($script:Fragen) {
    # Nur fragen, wo es etwas auszuwählen gibt.
    $namen = @(Get-PolicyName 'Get-AntiPhishPolicy' | Where-Object { $_ -ne $AntiPhishPolicy })
    if ($namen.Count) {
        $wahl = Read-ToolChoice -Prompt (Get-ToolText 'Welche Anti-Phishing-Policy? (In der Default-Policy wirkt der Schutz vor Identitätswechsel nicht.)' 'Which anti-phishing policy? (In the default policy the impersonation protection has no effect.)') `
            -Options (@($AntiPhishPolicy) + $namen) -Default 1 -ParameterName '-AntiPhishPolicy'
        $AntiPhishPolicy = (@($AntiPhishPolicy) + $namen)[$wahl]
        if ($wahl -gt 0) {
            $eingabe = Read-ToolValue -Prompt (Get-ToolText 'Besonders zu schützende Personen als Name;Adresse, mehrere mit Komma' 'People to protect in particular as Name;Address, several with a comma') -Optional `
                -Check { param($v) Test-ProtectedUser $v } -ParameterName 'ProtectedUsers'
            if ($eingabe) { $ProtectedUsers = @($eingabe -split ',' | ForEach-Object { $_.Trim() }) }
        }
    }
    $namen = @(Get-PolicyName 'Get-SafeLinksPolicy')
    if ($namen.Count) {
        $wahl = Read-ToolChoice -Prompt (Get-ToolText 'Welche Safe-Links-Policy?' 'Which Safe Links policy?') -Options (@(Get-ToolText 'keine, Abschnitt auslassen' 'none, skip this section') + $namen) -ParameterName '-SafeLinksPolicy'
        if ($wahl -gt 0) { $SafeLinksPolicy = $namen[$wahl - 1] }
    }
    $namen = @(Get-PolicyName 'Get-SafeAttachmentPolicy')
    if ($namen.Count) {
        $wahl = Read-ToolChoice -Prompt (Get-ToolText 'Welche Safe-Attachments-Policy?' 'Which Safe Attachments policy?') -Options (@(Get-ToolText 'keine, Abschnitt auslassen' 'none, skip this section') + $namen) -ParameterName '-SafeAttachmentPolicy'
        if ($wahl -gt 0) { $SafeAttachmentPolicy = $namen[$wahl - 1] }
    }
}

# Alle Abschnitte in einem Block: Mit -Execute läuft er zweimal, erst als Vorschau,
# nach der Bestätigung mit Änderung.
$script:Abschnitte = {

# ===================================================================================
#  ASI  Anti-Spam eingehend
# ===================================================================================

if (-not (Test-SectionSkipped 'AntiSpam')) {
    Write-Section (Get-ToolText 'ASI  Anti-Spam eingehend' 'ASI  Anti-spam inbound')

    $p = $ContentFilterPolicy

    Invoke-Setting -Id 'ASI-01' -Description ((Get-ToolText 'Bulk-Schwellwert auf ' 'Bulk threshold to ') + $B['BulkThreshold']) `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            BulkThreshold      = $B['BulkThreshold']
            MarkAsSpamBulkMail = 'On'
        })

    Invoke-Setting -Id 'ASI-02..06' -Description (Get-ToolText 'Aktionen und Quarantäne-Policies je Verdict' 'Actions and quarantine policies per verdict') `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            SpamAction                       = $B['SpamAction']
            SpamQuarantineTag                = $B['SpamQuarantineTag']
            HighConfidenceSpamAction         = $B['HighConfidenceSpamAction']
            HighConfidenceSpamQuarantineTag  = $B['HighConfidenceSpamQuarantineTag']
            PhishSpamAction                  = $B['PhishSpamAction']
            PhishQuarantineTag               = $B['PhishQuarantineTag']
            HighConfidencePhishAction        = $B['HighConfidencePhishAction']
            HighConfidencePhishQuarantineTag = $B['HighConfidencePhishQuarantineTag']
            BulkSpamAction                   = $B['BulkSpamAction']
            BulkQuarantineTag                = $B['BulkQuarantineTag']
        })

    Invoke-Setting -Id 'ASI-07/08/09' -Description (Get-ToolText 'Safety Tips, ZAP und Quarantäne-Aufbewahrung' 'Safety tips, ZAP and quarantine retention') `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            InlineSafetyTipsEnabled   = $true
            SpamZapEnabled            = $true
            PhishZapEnabled           = $true
            QuarantineRetentionPeriod = $B['QuarantineRetentionPeriod']
        })

    Write-Log (Get-ToolText '   Hinweis ASI-10: Allow-Listen werden bewusst NICHT automatisch geleert.' '   Note ASI-10: allow lists are deliberately NOT cleared automatically.') 'DarkYellow'
    Write-Log (Get-ToolText '   Bestehende Einträge können produktiv benötigt werden. Manuell prüfen:' '   Existing entries may be needed in production. Check manually:') 'DarkYellow'
    Write-Log ('   Get-HostedContentFilterPolicy -Identity "' + $p + '" | Format-List AllowedSenders,AllowedSenderDomains') 'DarkGray'
}

# ===================================================================================
#  ASF
# ===================================================================================

if (-not (Test-SectionSkipped 'ASF')) {
    Write-Section (Get-ToolText 'ASF  Advanced Spam Filter abschalten' 'ASF  Disable Advanced Spam Filter')

    $p = $ContentFilterPolicy

    Invoke-Setting -Id 'ASF-01' -Description (Get-ToolText 'Score-Erhöher auf Off' 'Score increasers to Off') `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            IncreaseScoreWithImageLinks          = 'Off'
            IncreaseScoreWithNumericIps          = 'Off'
            IncreaseScoreWithRedirectToOtherPort = 'Off'
            IncreaseScoreWithBizOrInfoUrls       = 'Off'
        })

    Invoke-Setting -Id 'ASF-02' -Description (Get-ToolText 'Klassifizierungs-Features auf Off' 'Classification features to Off') `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            MarkAsSpamEmptyMessages     = 'Off'
            MarkAsSpamEmbedTagsInHtml   = 'Off'
            MarkAsSpamJavaScriptInHtml  = 'Off'
            MarkAsSpamFormTagsInHtml    = 'Off'
            MarkAsSpamFramesInHtml      = 'Off'
            MarkAsSpamWebBugsInHtml     = 'Off'
            MarkAsSpamObjectTagsInHtml  = 'Off'
            MarkAsSpamSensitiveWordList = 'Off'
        })

    Invoke-Setting -Id 'ASF-03/04/05' -Description (Get-ToolText 'SPF-Hardfail, Sender ID, Backscatter und Testmodus auf Off' 'SPF hard fail, Sender ID, backscatter and test mode to Off') `
        -Cmdlet 'Set-HostedContentFilterPolicy' -Identity $p -Soll ([ordered]@{
            MarkAsSpamSpfRecordHardFail   = 'Off'
            MarkAsSpamFromAddressAuthFail = 'Off'
            MarkAsSpamNdrBackscatter      = 'Off'
            TestModeAction                = 'None'
        })
}

# ===================================================================================
#  CF  Connection Filter
# ===================================================================================

if (-not (Test-SectionSkipped 'ConnectionFilter')) {
    Write-Section 'CF  Connection Filter'

    Write-Log (Get-ToolText '   Hinweis CF-03: EnableSafeList wird NICHT automatisch gesetzt.' '   Note CF-03: EnableSafeList is NOT set automatically.') 'DarkYellow'
    Write-Log (Get-ToolText '   Die Cmdlet-Referenz kennzeichnet den Parameter als "reserved for internal Microsoft use",' '   The cmdlet reference marks the parameter as "reserved for internal Microsoft use",') 'DarkYellow'
    Write-Log (Get-ToolText '   der Konfigurationsartikel beschreibt ihn als reguläres Feature. Ist-Zustand prüfen:' '   the configuration article describes it as a regular feature. Check the current state:') 'DarkYellow'
    Write-Log ('   Get-HostedConnectionFilterPolicy -Identity ' + $ConnectionFilterPolicy + ' | Format-List EnableSafeList') 'DarkGray'

    Write-Log (Get-ToolText '   Hinweis CF-01: Die IP Allow List wird NICHT automatisch geleert.' '   Note CF-01: the IP allow list is NOT cleared automatically.') 'DarkYellow'
    Write-Log (Get-ToolText '   Jeden Eintrag einzeln bewerten - ein Löschen kann den Mailfluss brechen.' '   Assess each entry individually - deleting one can break mail flow.') 'DarkYellow'
}

# ===================================================================================
#  ASO  Anti-Spam ausgehend
# ===================================================================================

if (-not (Test-SectionSkipped 'Outbound')) {
    Write-Section (Get-ToolText 'ASO  Anti-Spam ausgehend' 'ASO  Anti-spam outbound')

    $p = $OutboundSpamPolicy

    Invoke-Setting -Id 'ASO-02/03' -Description (Get-ToolText 'Empfänger-Limits und Aktion bei Überschreitung' 'Recipient limits and action when exceeded') `
        -Cmdlet 'Set-HostedOutboundSpamFilterPolicy' -Identity $p -Soll ([ordered]@{
            RecipientLimitExternalPerHour = $B['RecipientLimitExternalPerHour']
            RecipientLimitInternalPerHour = $B['RecipientLimitInternalPerHour']
            RecipientLimitPerDay          = $B['RecipientLimitPerDay']
            ActionWhenThresholdReached    = 'BlockUser'
        })

    Invoke-Setting -Id 'ASO-04' -Description (Get-ToolText 'Automatische externe Weiterleitungen unterbinden' 'Prevent automatic external forwarding') `
        -Cmdlet 'Set-HostedOutboundSpamFilterPolicy' -Identity $p -Soll ([ordered]@{
            AutoForwardingMode = 'Off'   # Automatic kann in älteren Organisationen On bedeuten
        })

    Write-Log (Get-ToolText '   Hinweis ASO-04: Off stoppt auch gewollte Weiterleitungen nach extern.' '   Note ASO-04: Off also stops wanted forwarding to external recipients.') 'DarkYellow'
    Write-Log (Get-ToolText '   Für begründete Ausnahmen eine eigene ausgehende Richtlinie nur für diese Postfächer anlegen.' '   For justified exceptions, create a dedicated outbound policy just for those mailboxes.') 'DarkYellow'

    Invoke-Setting -Id 'ASO-07' -Description (Get-ToolText 'Remote Domain: automatische Weiterleitung unterbinden' 'Remote domain: prevent automatic forwarding') `
        -Cmdlet 'Set-RemoteDomain' -Identity 'Default' -Soll ([ordered]@{
            AutoForwardEnabled = $false
        })

    Write-Log (Get-ToolText '   Hinweis ASO-07: Nur die DEFAULT-Remote-Domain umstellen.' '   Note ASO-07: change only the DEFAULT remote domain.') 'DarkYellow'
    Write-Log (Get-ToolText '   In Hybrid braucht die Remote Domain für *.mail.onmicrosoft.com weiterhin $true.' '   In hybrid the remote domain for *.mail.onmicrosoft.com still needs $true.') 'DarkYellow'
}

# ===================================================================================
#  TEAMS  Microsoft Teams Protection
# ===================================================================================

if (-not (Test-SectionSkipped 'Teams')) {
    Write-Section 'TEAMS  Microsoft Teams Protection'

    if (-not (Test-CommandAvailable 'Set-TeamsProtectionPolicy')) {
        Write-Log (Get-ToolText '   Übersprungen: Set-TeamsProtectionPolicy nicht verfügbar (Defender-Lizenz oder Rolle fehlt).' '   Skipped: Set-TeamsProtectionPolicy not available (Defender license or role missing).') 'DarkGray'
    }
    else {
        Invoke-Setting -Id 'TEAMS-01' -Description (Get-ToolText 'ZAP für Teams-Nachrichten und Admin-Quarantäne' 'ZAP for Teams messages and admin quarantine') `
            -Cmdlet 'Set-TeamsProtectionPolicy' -Identity 'Teams Protection Policy' -Soll ([ordered]@{
                ZapEnabled                       = $true
                HighConfidencePhishQuarantineTag = 'AdminOnlyAccessPolicy'
                MalwareQuarantineTag             = 'AdminOnlyAccessPolicy'
            })
    }
}

# ===================================================================================
#  APH  Anti-Phishing (EOP-Teil)
# ===================================================================================

if (-not (Test-SectionSkipped 'AntiPhish')) {
    Write-Section (Get-ToolText 'APH  Anti-Phishing (Spoof und DMARC)' 'APH  Anti-phishing (spoof and DMARC)')

    $p = $AntiPhishPolicy

    Invoke-Setting -Id 'APH-01/02' -Description (Get-ToolText 'Spoof Intelligence und Aktion bei Spoof-Erkennung' 'Spoof intelligence and action on spoof detection') `
        -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
            EnableSpoofIntelligence  = $true
            AuthenticationFailAction = $B['AuthenticationFailAction']
            SpoofQuarantineTag       = $B['SpoofQuarantineTag']
        })

    Invoke-Setting -Id 'APH-03/04/05' -Description (Get-ToolText 'DMARC-Policy des Absenders durchsetzen' 'Enforce the sender DMARC policy') `
        -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
            HonorDmarcPolicy      = $true
            DmarcQuarantineAction = 'Quarantine'
            DmarcRejectAction     = $B['DmarcRejectAction']
        })

    Invoke-Setting -Id 'APH-06/07' -Description (Get-ToolText 'Absender-Indikatoren und First Contact Safety Tip' 'Sender indicators and first contact safety tip') `
        -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
            EnableUnauthenticatedSender  = $true
            EnableViaTag                 = $true
            EnableFirstContactSafetyTips = $true
        })

    Write-Log (Get-ToolText '   Hinweis APH-03: Steht ein Gateway vor EOP, wirkt HonorDmarcPolicy nur mit' '   Note APH-03: with a gateway in front of EOP, HonorDmarcPolicy only works with') 'DarkYellow'
    Write-Log (Get-ToolText '   aktivem Enhanced Filtering am Inbound-Connector (EF-01).' '   enhanced filtering active on the inbound connector (EF-01).') 'DarkYellow'
}

# ===================================================================================
#  IMP  Impersonation (Defender)
# ===================================================================================

if (-not (Test-SectionSkipped 'Impersonation')) {
    Write-Section 'IMP  Impersonation (Defender P1+)'

    $p = $AntiPhishPolicy
    $policyObj = $null
    $readError = ''
    try { $policyObj = Get-AntiPhishPolicy -Identity $p -ErrorAction Stop } catch { $readError = $_.Exception.Message }

    $hasDefender = $false
    if ($null -ne $policyObj) {
        if ($null -ne $policyObj.PSObject.Properties['PhishThresholdLevel']) { $hasDefender = $true }
    }

    if ($readError) {
        Write-Log ((Get-ToolText '   FEHLER: Anti-Phishing-Policy "' '   ERROR: anti-phishing policy "') + $p + (Get-ToolText '" nicht lesbar: ' '" not readable: ') + $readError) 'Red'
        Write-Log (Get-ToolText '   Der Abschnitt wurde nicht bearbeitet. Name (-AntiPhishPolicy), Rolle und Verbindung prüfen.' '   The section was not processed. Check the name (-AntiPhishPolicy), role and connection.') 'Red'
        $script:Failed++
    }
    elseif (-not $hasDefender) {
        Write-Log (Get-ToolText '   Keine Defender-Eigenschaften in der Policy gefunden - Abschnitt übersprungen.' '   No Defender properties found in the policy - section skipped.') 'DarkGray'
        Write-Log (Get-ToolText '   Impersonation-Schutz und Phishing-Schwellwert erfordern Defender for Office 365 P1 oder P2.' '   Impersonation protection and the phishing threshold require Defender for Office 365 P1 or P2.') 'DarkGray'
    }
    else {
        if ($p -eq 'Office365 AntiPhish Default') {
            Write-Log (Get-ToolText '   WARNUNG: In der Default-Policy sind Impersonation-Einstellungen und der' '   WARNING: in the default policy the impersonation settings and the') 'DarkYellow'
            Write-Log (Get-ToolText '   Phishing-Schwellwert nicht wirksam. Für diesen Abschnitt eine Custom-Policy' '   phishing threshold have no effect. For this section create a custom policy') 'DarkYellow'
            Write-Log (Get-ToolText '   anlegen und über -AntiPhishPolicy angeben.' '   and specify it with -AntiPhishPolicy.') 'DarkYellow'
        }

        Invoke-Setting -Id 'APH-08' -Description ((Get-ToolText 'Phishing-Schwellwert auf ' 'Phishing threshold to ') + $B['PhishThresholdLevel']) `
            -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                PhishThresholdLevel = $B['PhishThresholdLevel']
            })

        Invoke-Setting -Id 'IMP-01' -Description (Get-ToolText 'Eigene Domänen gegen Impersonation schützen' 'Protect own domains against impersonation') `
            -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                EnableOrganizationDomainsProtection = $true
                TargetedDomainProtectionAction      = $B['ImpersonationAction']
                TargetedDomainQuarantineTag         = $B['SpamQuarantineTag']
            })

        if ($ProtectedDomains.Count -gt 0) {
            Invoke-Setting -Id 'IMP-02' -Description ((Get-ToolText 'Fremd-Domänen schützen (' 'Protect external domains (') + $ProtectedDomains.Count + ')') `
                -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                    EnableTargetedDomainsProtection = $true
                    TargetedDomainsToProtect        = @{ Add = $ProtectedDomains }
                })
        } else {
            Write-Log (Get-ToolText '   IMP-02 übersprungen: keine -ProtectedDomains angegeben.' '   IMP-02 skipped: no -ProtectedDomains specified.') 'DarkGray'
        }

        if ($ProtectedUsers.Count -gt 0) {
            Invoke-Setting -Id 'IMP-03' -Description ((Get-ToolText 'Benutzer schützen (' 'Protect users (') + $ProtectedUsers.Count + ')') `
                -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                    EnableTargetedUserProtection = $true
                    TargetedUsersToProtect       = @{ Add = $ProtectedUsers }
                    TargetedUserProtectionAction = $B['ImpersonationAction']
                    TargetedUserQuarantineTag    = $B['SpamQuarantineTag']
                })
        } else {
            Write-Log (Get-ToolText '   IMP-03 übersprungen: keine -ProtectedUsers angegeben.' '   IMP-03 skipped: no -ProtectedUsers specified.') 'DarkYellow'
            Write-Log '   Format: -ProtectedUsers @("Max Mustermann;max@contoso.com")' 'DarkGray'
        }

        Invoke-Setting -Id 'IMP-05' -Description (Get-ToolText 'Mailbox Intelligence inklusive eigener Aktion' 'Mailbox intelligence including its own action') `
            -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                EnableMailboxIntelligence           = $true
                EnableMailboxIntelligenceProtection = $true
                MailboxIntelligenceProtectionAction = $B['MailboxIntelligenceAction']
            })

        Invoke-Setting -Id 'IMP-06' -Description (Get-ToolText 'Impersonation Safety Tips' 'Impersonation safety tips') `
            -Cmdlet 'Set-AntiPhishPolicy' -Identity $p -Soll ([ordered]@{
                EnableSimilarUsersSafetyTips      = $true
                EnableSimilarDomainsSafetyTips    = $true
                EnableUnusualCharactersSafetyTips = $true
            })

        if (Test-CommandAvailable 'Set-EmailTenantSettings') {
            Invoke-Setting -Id 'IMP-08' -Description (Get-ToolText 'Priority Account Protection (Defender P2)' 'Priority account protection (Defender P2)') `
                -Cmdlet 'Set-EmailTenantSettings' -Soll ([ordered]@{
                    EnablePriorityAccountProtection = $true
                })
        }
    }
}

# ===================================================================================
#  AMW  Anti-Malware
# ===================================================================================

if (-not (Test-SectionSkipped 'AntiMalware')) {
    Write-Section 'AMW  Anti-Malware'

    $p = $MalwareFilterPolicy

    Invoke-Setting -Id 'AMW-01..04' -Description (Get-ToolText 'Dateityp-Filter, ZAP und Quarantäne-Policy' 'File type filter, ZAP and quarantine policy') `
        -Cmdlet 'Set-MalwareFilterPolicy' -Identity $p -Soll ([ordered]@{
            EnableFileFilter = $true
            FileTypeAction   = 'Reject'
            ZapEnabled       = $true
            QuarantineTag    = 'AdminOnlyAccessPolicy'
        })

    Write-Log (Get-ToolText '   Hinweis AMW-01: Die Dateityp-Liste wird NICHT verändert.' '   Note AMW-01: the file type list is NOT changed.') 'DarkYellow'
    Write-Log (Get-ToolText '   Microsoft dokumentiert keine empfohlene Erweiterung - jede Ergänzung ist eine' '   Microsoft documents no recommended extension - every addition is your own') 'DarkYellow'
    Write-Log (Get-ToolText '   eigene Entscheidung und sollte vorher im Threat Explorer gemessen werden.' '   decision and should be measured in the Threat Explorer first.') 'DarkYellow'
}

# ===================================================================================
#  SL  Safe Links
# ===================================================================================

if (-not (Test-SectionSkipped 'SafeLinks')) {
    Write-Section 'SL  Safe Links (Defender P1+)'

    if ([string]::IsNullOrWhiteSpace($SafeLinksPolicy)) {
        Write-Log (Get-ToolText '   Übersprungen: kein -SafeLinksPolicy angegeben.' '   Skipped: no -SafeLinksPolicy specified.') 'DarkGray'
        Write-Log (Get-ToolText '   Vorhandene Policies anzeigen: Get-SafeLinksPolicy | Format-Table Name' '   Show existing policies: Get-SafeLinksPolicy | Format-Table Name') 'DarkGray'
    }
    elseif (-not (Test-CommandAvailable 'Set-SafeLinksPolicy')) {
        Write-Log (Get-ToolText '   Übersprungen: Set-SafeLinksPolicy nicht verfügbar (Defender-Lizenz oder Rolle fehlt).' '   Skipped: Set-SafeLinksPolicy not available (Defender license or role missing).') 'DarkGray'
    }
    else {
        $p = $SafeLinksPolicy
        Invoke-Setting -Id 'SL-01..05' -Description (Get-ToolText 'Safe-Links-Kernschalter' 'Safe Links core switches') `
            -Cmdlet 'Set-SafeLinksPolicy' -Identity $p -Soll ([ordered]@{
                EnableSafeLinksForEmail  = $true
                EnableSafeLinksForTeams  = $true
                EnableSafeLinksForOffice = $true
                EnableForInternalSenders = $true
                ScanUrls                 = $true
                DeliverMessageAfterScan  = $true
                TrackClicks              = $true
                AllowClickThrough        = $false
                DisableUrlRewrite        = $false
            })

        Invoke-Setting -Id 'SL-07' -Description (Get-ToolText 'Organisationsbranding auf den Warnseiten' 'Organization branding on the warning pages') `
            -Cmdlet 'Set-SafeLinksPolicy' -Identity $p -Soll ([ordered]@{
                EnableOrganizationBranding = $true
            })
    }
}

# ===================================================================================
#  SA  Safe Attachments
# ===================================================================================

if (-not (Test-SectionSkipped 'SafeAttachments')) {
    Write-Section 'SA  Safe Attachments (Defender P1+)'

    if (-not (Test-CommandAvailable 'Set-SafeAttachmentPolicy')) {
        Write-Log (Get-ToolText '   Übersprungen: Set-SafeAttachmentPolicy nicht verfügbar (Defender-Lizenz oder Rolle fehlt).' '   Skipped: Set-SafeAttachmentPolicy not available (Defender license or role missing).') 'DarkGray'
    }
    else {
        if (-not [string]::IsNullOrWhiteSpace($SafeAttachmentPolicy)) {
            $p = $SafeAttachmentPolicy
            Invoke-Setting -Id 'SA-01' -Description (Get-ToolText 'Safe Attachments aktivieren, Aktion Block' 'Enable Safe Attachments, action Block') `
                -Cmdlet 'Set-SafeAttachmentPolicy' -Identity $p -Soll ([ordered]@{
                    Enable        = $true
                    Action        = 'Block'
                    QuarantineTag = 'AdminOnlyAccessPolicy'
                    Redirect      = $false
                })
        } else {
            Write-Log (Get-ToolText '   SA-01 übersprungen: kein -SafeAttachmentPolicy angegeben.' '   SA-01 skipped: no -SafeAttachmentPolicy specified.') 'DarkGray'
        }

        if (Test-CommandAvailable 'Set-AtpPolicyForO365') {
            Invoke-Setting -Id 'SA-03' -Description (Get-ToolText 'Safe Attachments für SharePoint, OneDrive und Teams' 'Safe Attachments for SharePoint, OneDrive and Teams') `
                -Cmdlet 'Set-AtpPolicyForO365' -Identity 'Default' -Soll ([ordered]@{
                    EnableATPForSPOTeamsODB = $true
                })

            Write-Log (Get-ToolText '   Hinweis SA-03: Zusätzlich nötig, damit erkannte Dateien nicht heruntergeladen' '   Note SA-03: additionally needed so that detected files cannot be') 'DarkYellow'
            Write-Log (Get-ToolText '   werden können (SharePoint Online Management Shell):' '   downloaded (SharePoint Online Management Shell):') 'DarkYellow'
            Write-Log '   Set-SPOTenant -DisallowInfectedFileDownload $true' 'DarkGray'
            Write-Log (Get-ToolText '   Hinweis SA-04: Safe Documents braucht M365 E5 bzw. E5 Security - hier nicht gesetzt.' '   Note SA-04: Safe Documents needs M365 E5 or E5 Security - not set here.') 'DarkYellow'
        }
    }
}

# ===================================================================================
#  QUA  Quarantäne
# ===================================================================================

if (-not (Test-SectionSkipped 'Quarantine')) {
    Write-Section (Get-ToolText 'QUA  Quarantäne-Benachrichtigungen' 'QUA  Quarantine notifications')

    Invoke-Setting -Id 'QUA-03' -Description ((Get-ToolText 'Benachrichtigungsfrequenz auf ' 'Notification frequency to ') + $B['NotificationFrequency']) `
        -Cmdlet 'Set-QuarantinePolicy' -Soll ([ordered]@{
            EndUserSpamNotificationFrequency = $B['NotificationFrequency']
        }) -Action {
            $global = @(Get-QuarantinePolicy -QuarantinePolicyType GlobalQuarantinePolicy)
            if ($global.Count -eq 0) { throw (Get-ToolText 'Globale Quarantäne-Policy nicht gefunden, nichts gesetzt.' 'Global quarantine policy not found, nothing was set.') }
            $global | Set-QuarantinePolicy -EndUserSpamNotificationFrequency $B['NotificationFrequency']
        }

    Write-Log (Get-ToolText '   Hinweis QUA-04: Branding und eigene Absenderadresse werden nicht automatisch gesetzt,' '   Note QUA-04: branding and a custom sender address are not set automatically,') 'DarkYellow'
    Write-Log (Get-ToolText '   weil sie ein konfiguriertes M365-Organisationsdesign und eine gültige interne' '   because they require a configured M365 organization theme and a valid internal') 'DarkYellow'
    Write-Log (Get-ToolText '   Absenderadresse voraussetzen. Manuell:' '   sender address. Manually:') 'DarkYellow'
    Write-Log '   Get-QuarantinePolicy -QuarantinePolicyType GlobalQuarantinePolicy | Set-QuarantinePolicy -OrganizationBrandingEnabled $true -EndUserSpamNotificationCustomFromAddress "quarantaene@contoso.com"' 'DarkGray'
}

# ===================================================================================
#  EXT  Externe Kennzeichnung
# ===================================================================================

if (-not (Test-SectionSkipped 'ExternalTag')) {
    Write-Section (Get-ToolText 'EXT  Kennzeichnung externer E-Mails' 'EXT  External email tagging')

    Invoke-Setting -Id 'EXT-01' -Description (Get-ToolText 'Natives External-Tag aktivieren' 'Enable the native external tag') `
        -Cmdlet 'Set-ExternalInOutlook' -Soll ([ordered]@{
            Enabled = $true
        })

    Write-Log (Get-ToolText '   Hinweis: Wirksam nach 24 bis 48 Stunden, nur für neu eingehende Nachrichten.' '   Note: effective after 24 to 48 hours, only for newly incoming messages.') 'DarkGray'
}

} # Ende $script:Abschnitte

$umsetzen = [bool]$Execute
$Execute = $false
. $script:Abschnitte

if ($umsetzen -and $script:Failed -gt 0) {
    Write-Log ((Get-ToolText ' Abbruch: ' ' Aborted: ') + $script:Failed + (Get-ToolText ' Fehler beim Lesen, siehe oben. Es wurde nichts geändert.' ' read errors, see above. Nothing was changed.')) 'Red'
    Write-Log (Get-ToolText ' Ursache beheben oder den Abschnitt mit -SkipSections auslassen.' ' Fix the cause or skip the section with -SkipSections.') 'Yellow'
    Wait-ToolWindow
    throw (Get-ToolText 'Der Ist-Zustand ist nicht vollständig lesbar, es wurde nichts geändert.' 'The current state is not fully readable, nothing was changed.')
}

$script:Sicherung = ''
if ($umsetzen -and $script:Planned.Count -gt 0) {
    $org = $script:Organisation
    $konto = [string](Get-SafeProperty $existing 'UserPrincipalName')
    Write-Host ''
    Write-Log ((Get-ToolText ' Zu ändern: ' ' To change: ') + $script:Anders + (Get-ToolText ' Einstellungen, siehe oben. Schon passend: ' ' settings, see above. Already fine: ') + $script:Passend + '.') 'White'
    Write-Host ((Get-ToolText ' Vor der ersten Änderung werden die jetzigen Werte gesichert in ' ' Before the first change the current values are backed up in ') + (Split-Path $LogFile -Parent)) -ForegroundColor White
    $frage = (Get-ToolText ' Jetzt ändern in ' ' Change now in ') + $org + (Get-ToolText ' (Konto ' ' (account ') + $konto + (Get-ToolText ', Profil ' ', profile ') + $BaselineProfile + ')?'
    if (-not (Read-ToolYesNo -Prompt $frage)) {
        Write-Log (Get-ToolText ' Abgebrochen, es wurde nichts geändert.' ' Cancelled, nothing was changed.') 'Yellow'
        Wait-ToolWindow
        return
    }
    Write-Log ((Get-ToolText ' Bestätigt für ' ' Confirmed for ') + $org) 'White'
    try { $script:Sicherung = Save-SettingBackup -Organisation $org -Tenant ([string](Get-SafeProperty $existing 'TenantID')) -Konto $konto }
    catch {
        Write-Log ((Get-ToolText ' Abbruch, die Sicherung ist gescheitert. Es wurde nichts geändert: ' ' Aborted, the backup failed. Nothing was changed: ') + $_.Exception.Message) 'Red'
        Write-Log (Get-ToolText ' Ein anderer Ordner geht mit -LogFile, die Sicherung liegt immer neben dem Protokoll.' ' A different folder works with -LogFile; the backup always sits next to the log.') 'Yellow'
        Wait-ToolWindow
        throw
    }
    Write-Log ((Get-ToolText ' Sicherung : ' ' Backup    : ') + $script:Sicherung) 'Green'
    $script:Planned.Clear(); $script:Applied = 0; $script:Failed = 0; $script:Skipped = 0; $script:Passend = 0; $script:Anders = 0
    $Execute = $true
    . $script:Abschnitte
}

# ===================================================================================
#  Abschluss
# ===================================================================================

Write-Host ''
Write-Host '-------------------------------------------------------------' -ForegroundColor White
if ($Execute) {
    Write-Log ((Get-ToolText ' Umgesetzt : ' ' Applied   : ') + $script:Applied) 'Green'
    Write-Log ((Get-ToolText ' Fehler    : ' ' Errors    : ') + $script:Failed)  $(if ($script:Failed -gt 0) { 'Red' } else { 'Green' })
    Write-Log ((Get-ToolText ' Schon passend: ' ' Already fine: ') + $script:Passend + (Get-ToolText ' Einstellungen' ' settings')) 'Gray'
    Write-Log ((Get-ToolText ' Sicherung : ' ' Backup    : ') + $script:Sicherung + (Get-ToolText '  (Rückweg: README, Abschnitt "Zurück zum alten Stand")' '  (how to revert: README, section "Zurück zum alten Stand")')) 'White'
} else {
    Write-Log ((Get-ToolText ' Geplante Änderungen: ' ' Planned changes    : ') + $script:Anders + (Get-ToolText ' Einstellungen in ' ' settings in ') + $script:Planned.Count + (Get-ToolText ' Schritten' ' steps')) 'Yellow'
    Write-Log ((Get-ToolText ' Schon passend      : ' ' Already fine       : ') + $script:Passend + (Get-ToolText ' Einstellungen' ' settings')) 'Gray'
    if ($script:Failed -gt 0) { Write-Log ((Get-ToolText ' Fehler beim Lesen   : ' ' Read errors         : ') + $script:Failed + (Get-ToolText ' - die Vorschau ist unvollständig' ' - the preview is incomplete')) 'Red' }
    if ($script:Planned.Count -eq 0 -and $script:Failed -eq 0 -and $script:Verwaltet.Count) { Write-Log (Get-ToolText ' An den übrigen Policies gibt es nichts zu ändern.' ' There is nothing to change on the remaining policies.') 'Yellow' }
    elseif ($script:Planned.Count -eq 0 -and $script:Failed -eq 0) { Write-Log (Get-ToolText ' Alles passt schon, es gibt nichts zu ändern.' ' Everything already fits, there is nothing to change.') 'Green' }
    else { Write-Log (Get-ToolText ' Es wurde NICHTS geändert. Zur Umsetzung mit -Execute erneut ausführen.' ' NOTHING was changed. Run again with -Execute to apply.') 'Yellow' }
}
if ($script:Verwaltet.Count) { Write-Log ((Get-ToolText ' Ausgelassen: ' ' Skipped: ') + $script:Verwaltet.Count + (Get-ToolText ' von Microsoft verwaltete Policies, siehe oben' ' Microsoft-managed policies, see above')) 'Yellow' }
Write-Log ((Get-ToolText ' Protokoll : ' ' Log file  : ') + $LogFile) 'White'
Write-Host '-------------------------------------------------------------' -ForegroundColor White

Write-Host ''
Write-Host (Get-ToolText ' Nicht automatisiert - bewusst manuell zu entscheiden:' ' Not automated - deliberately to be decided by hand:') -ForegroundColor White
Write-Host (Get-ToolText '   ASI-10  Allow-Listen der Anti-Spam-Policy leeren' '   ASI-10  Clear the allow lists of the anti-spam policy')          -ForegroundColor Gray
Write-Host (Get-ToolText '   CF-01   IP Allow List bereinigen' '   CF-01   Clean up the IP allow list')                          -ForegroundColor Gray
Write-Host (Get-ToolText '   TABL    Bestehende Allow- und Spoof-Einträge durchsehen' '   TABL    Review existing allow and spoof entries')  -ForegroundColor Gray
Write-Host (Get-ToolText '   ADV-03  Transportregeln mit Filter-Bypass abbauen' '   ADV-03  Remove transport rules with a filter bypass')         -ForegroundColor Gray
Write-Host (Get-ToolText '   EF-01   Enhanced Filtering, wenn ein Gateway vor EOP steht' '   EF-01   Enhanced filtering if a gateway sits in front of EOP') -ForegroundColor Gray
Write-Host (Get-ToolText '   AUTH    SPF, DKIM und DMARC im DNS' '   AUTH    SPF, DKIM and DMARC in DNS')                        -ForegroundColor Gray
Write-Host (Get-ToolText '   ASO-08  Versand aus der onmicrosoft.com-Domäne ablösen' '   ASO-08  Move sending away from the onmicrosoft.com domain')      -ForegroundColor Gray
Write-Host (Get-ToolText '   HYB-10  Accepted-Domain-Typ prüfen (DBEB)' '   HYB-10  Check the accepted domain type (DBEB)')                  -ForegroundColor Gray
Write-Host (Get-ToolText '   VER     Wirksamkeit nachweisen (EICAR, Spoof-Test, Header)' '   VER     Prove effectiveness (EICAR, spoof test, headers)')   -ForegroundColor Gray
Write-Host (Get-ToolText '   HYB     On-Premises- und Firewall-Themen' '   HYB     On-premises and firewall topics')                  -ForegroundColor Gray
Write-Host ''

if ($script:Fragen) {
    Write-Host (Get-ToolText ' Zum Umsetzen (fragt vor der ersten Änderung nach):' ' To apply (asks before the first change):') -ForegroundColor White
    Write-Host ('   ' + (Get-NextCommand)) -ForegroundColor Cyan
    Write-Host ''
}
if ($PassThru) { $script:Planned }
Wait-ToolWindow
