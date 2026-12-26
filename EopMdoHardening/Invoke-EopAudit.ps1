#Requires -Version 5.1

<#
.SYNOPSIS
    Liest den Ist-Zustand der EOP-/Microsoft-Defender-for-Office-365-Konfiguration aus
    und vergleicht ihn gegen die Baseline des Hardening-Standards.

.DESCRIPTION
    Das Skript ist ausschließlich lesend. Es führt keine schreibenden Cmdlets aus und
    verändert nichts am Tenant.

    Erzeugt werden:
      - eine CSV-Datei mit einer Zeile je Prüfpunkt (ID, Ist, Soll, Bewertung)
      - ein HTML-Report zur Übergabe an den Kunden
      - optional ein vollständiger JSON-Export aller Policy-Objekte als Rollback-Grundlage

    Policy-Inventar und Wirksamkeit
    Das Skript liest zu jeder Policy auch die zugehörige Regel und ermittelt daraus,
    ob die Policy überhaupt auf Empfänger angewendet wird. Der Abschnitt
    "Policy-Inventar" (IDs INV-*) listet je Typ alle gefundenen Policies mit
    Regelzuordnung, Priorität und Empfängerbereich auf.

    Vier Zustände werden unterschieden:
      aktiv - Prio n                        wird angewendet, wird bewertet
      Default-Policy                        wird angewendet, wird bewertet
      Regel deaktiviert                     wirkt auf niemanden, wird NICHT bemängelt
      ohne Regel                            im Portal unsichtbar, wird NICHT bemängelt
      Preset - nicht editierbar             von Microsoft verwaltet, wird NICHT bemängelt

    Befunde zu unwirksamen Policies erscheinen als "Info" mit Statusvermerk in der
    Spalte Objekt. Eine Policy, die auf niemanden angewendet wird, kann keinen
    Mangel darstellen.

    Die IDs entsprechen der Assessment-Checkliste (EOP-MDO_Assessment-Checkliste.xlsx)
    und dem Best Practice Guide.

.PARAMETER OutputFolder
    Zielordner für die Ausgabedateien. Standard: aktuelles Verzeichnis.

.PARAMETER CustomerName
    Name des Kunden. Erscheint im HTML-Report und in den Dateinamen. Ohne Angabe steht
    dort die Organisation der Verbindung.

.PARAMETER ExportJson
    Exportiert zusätzlich alle gelesenen Policy-Objekte als JSON. Dringend empfohlen
    vor der ersten Änderung - in EOP/MDO gibt es keine Rollback-Funktion.

.PARAMETER SkipConnect
    Baut unter keinen Umständen eine Verbindung auf, auch dann nicht, wenn keine
    besteht. Im Normalfall nicht nötig: das Skript erkennt eine bestehende Verbindung
    von selbst und verwendet sie weiter.

.PARAMETER ForceNewConnection
    Trennt eine bestehende Verbindung und meldet sich neu an. Sinnvoll beim Wechsel
    zwischen Kundentenants im selben PowerShell-Fenster.

.PARAMETER IncludeProtectionAlerts
    Prüft zusätzlich die Alert Policies. Erfordert eine zweite Verbindung
    (Connect-IPPSSession) und damit eine weitere Anmeldung.

.PARAMETER UserPrincipalName
    UPN für die Anmeldung an Exchange Online.

.PARAMETER PassThru
    Gibt die Befunde zusätzlich als Objekte zurück.

.EXAMPLE
    .\Invoke-EopAudit.ps1
    Fragt Name, Zielordner und Sicherung ab.

.EXAMPLE
    .\Invoke-EopAudit.ps1 -CustomerName "Kunde" -ExportJson

.EXAMPLE
    .\Invoke-EopAudit.ps1 -CustomerName "Kunde" -OutputFolder C:\Temp -IncludeProtectionAlerts

.NOTES
    Benötigte Rollen (nur lesend): Global Reader und Security Reader.
    Voraussetzung: Windows PowerShell 5.1 und das Modul ExchangeOnlineManagement ab 3.6.0.

    Alle verwendeten Cmdlets und Parameter sind gegen die Microsoft-Learn-Referenz
    (Stand August 2026) verifiziert.
#>

[CmdletBinding()]
param(
    [string]$OutputFolder = (Get-Location).Path,
    [string]$CustomerName,
    [switch]$ExportJson,
    [switch]$SkipConnect,
    [switch]$ForceNewConnection,
    [switch]$IncludeProtectionAlerts,
    [string]$UserPrincipalName,
    [switch]$PassThru
)

# Einzige Stelle für die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.1.2'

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

# ===================================================================================
#  Hilfsfunktionen
# ===================================================================================

$script:Findings = New-Object System.Collections.ArrayList
$script:RawData  = @{}

# Wirksamkeit der gerade geprüften Policy. Steht sie auf $false, werden alle
# Befunde dieser Policy auf 'Info' herabgestuft - eine Policy ohne wirksame Regel
# kann nicht mängelbehaftet sein, weil sie auf niemanden angewendet wird.
$script:CurrentPolicyActive = $true
$script:CurrentPolicyStatus = ''

function Write-Step {
    param([string]$Text)
    Write-Host ''
    Write-Host ('== ' + $Text) -ForegroundColor Cyan
}

function Write-Info {
    param([string]$Text)
    Write-Host ('   ' + $Text) -ForegroundColor Gray
}

function ConvertTo-DisplayValue {
    param($Value)
    if ($null -eq $Value) { return (Get-ToolText '<nicht gesetzt>' '<not set>') }
    if ($Value -is [System.Array]) {
        if ($Value.Count -eq 0) { return (Get-ToolText '<leer>' '<empty>') }
        return ($Value -join ', ')
    }
    if ($Value -is [System.Collections.IEnumerable] -and $Value -isnot [string]) {
        $items = @()
        foreach ($i in $Value) { $items += [string]$i }
        if ($items.Count -eq 0) { return (Get-ToolText '<leer>' '<empty>') }
        return ($items -join ', ')
    }
    $s = [string]$Value
    if ([string]::IsNullOrWhiteSpace($s)) { return (Get-ToolText '<leer>' '<empty>') }
    return $s
}

# ===================================================================================
#  Fundorte  (muss mit der Tabelle in der README übereinstimmen: _source\Test-Links.ps1)
#
#  Je Prüfpunkt: Klickpfad im Portal, Deep-Link und der Microsoft-Learn-Abschnitt,
#  der die Einstellung beschreibt. Alle Learn-Anker sind gegen die Quelldateien
#  von MicrosoftDocs verifiziert.
# ===================================================================================

$script:Links = @{
    'ADV-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Erweiterte Zustellung (Advanced delivery) > Reiter "SecOps-Postfach" (nur echte Postfächer, keine Verteilergruppen)'; Portal = 'https://security.microsoft.com/advanceddelivery'; Learn = 'https://learn.microsoft.com/defender-office-365/advanced-delivery-policy-configure#use-the-microsoft-defender-portal-to-configure-secops-mailboxes-in-the-advanced-delivery-policy' }
    'ADV-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Erweiterte Zustellung > Reiter "Phishingsimulation" (Domäne + Sende-IP; IPv6 nur per PowerShell)'; Portal = 'https://security.microsoft.com/advanceddelivery'; Learn = 'https://learn.microsoft.com/defender-office-365/advanced-delivery-policy-configure#use-the-microsoft-defender-portal-to-configure-non-microsoft-phishing-simulations-in-the-advanced-delivery-policy' }
    'ADV-03' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Regeln: jede Regel auf "Spamfilterung umgehen" (SCL -1) prüfen. Solche Bypässe gehören in die Erweiterte Zustellung oder die TABL'; Portal = 'https://admin.exchange.microsoft.com/#/transportrules'; Learn = 'https://learn.microsoft.com/defender-office-365/create-safe-sender-lists-in-office-365#use-mail-flow-rules' }
    'AMW-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antischadsoftware > <Richtlinie> > "Schutzeinstellungen" > "Aktivieren Sie den allgemeinen Anlagenfilter" > "Dateitypen auswählen"'; Portal = 'https://security.microsoft.com/antimalwarev2'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#common-attachments-filter-in-anti-malware-policies' }
    'AMW-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antischadsoftware > <Richtlinie> > "Schutzeinstellungen" > "Automatische Null-Stunden-Bereinigung für Schadsoftware aktivieren"'; Portal = 'https://security.microsoft.com/antimalwarev2'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#zero-hour-auto-purge-zap-in-anti-malware-policies' }
    'AMW-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antischadsoftware > <Richtlinie> > "Schutzeinstellungen" > "Wenn diese Dateitypen gefunden werden" (NDR ablehnen vs. Quarantäne)'; Portal = 'https://security.microsoft.com/antimalwarev2'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#common-attachments-filter-in-anti-malware-policies' }
    'AMW-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antischadsoftware > <Richtlinie> > "Schutzeinstellungen" > "Quarantänerichtlinie" (Default AdminOnlyAccessPolicy)'; Portal = 'https://security.microsoft.com/antimalwarev2'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#quarantine-policies-in-anti-malware-policies' }
    'AMW-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antischadsoftware > <Richtlinie> > "Schutzeinstellungen" > Benachrichtigungen > Administratorbenachrichtigungen'; Portal = 'https://security.microsoft.com/antimalwarev2'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#admin-notifications-in-anti-malware-policies' }
    'APH-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Abschnitt "Spoofing" > "Spoofintelligenz aktivieren"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#spoof-settings' }
    'APH-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > "Wenn die Nachricht durch Spoofintelligenz als Spoofing erkannt wird"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/recommended-settings-for-eop-and-office365#anti-phishing-policy-settings-for-all-cloud-mailboxes' }
    'APH-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > "DMARC-Eintragsrichtlinie berücksichtigen, wenn die Nachricht als Spoofing erkannt wird"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#spoof-protection-and-sender-dmarc-policies' }
    'APH-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > "... und die DMARC-Richtlinie p=quarantine lautet"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#spoof-protection-and-sender-dmarc-policies' }
    'APH-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > "... und die DMARC-Richtlinie p=reject lautet"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#spoof-protection-and-sender-dmarc-policies' }
    'APH-06' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > Sicherheitstipps & Indikatoren > "(?) für nicht authentifizierte Absender anzeigen" und "Tag via anzeigen"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#unauthenticated-sender-indicators' }
    'APH-07' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > Sicherheitstipps & Indikatoren > "Sicherheitstipp für ersten Kontakt anzeigen"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#first-contact-safety-tip' }
    'APH-08' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > "Schwellenwert für Phishing-E-Mails" (1-4, nur mit Defender-Lizenz sichtbar)'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#phishing-email-thresholds-in-anti-phishing-policies-in-microsoft-defender-for-office-365' }
    'ASF-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > Gruppe "Erhöhen der Spambewertung"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-asf-settings-about#increase-spam-score-settings' }
    'ASF-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > Gruppe "Als Spam markieren"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-asf-settings-about#mark-as-spam-settings' }
    'ASF-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > "SPF-Eintrag: Hard Fail"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-asf-settings-about#mark-as-spam-settings' }
    'ASF-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > "Absender-ID-Filterung: Hard Fail" und "Backscatter"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-asf-settings-about#mark-as-spam-settings' }
    'ASF-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > "Testmodus" (gilt global für alle auf Test gesetzten ASF-Optionen)'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-asf-settings-about#enable-disable-or-test-asf-settings' }
    'ASI-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Schieberegler "Massen-E-Mail-Schwellenwert"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#bulk-complaint-threshold-bcl-in-anti-spam-policies' }
    'ASI-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Nachrichtenaktionen > Zeile "Spam"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASI-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Nachrichtenaktionen > Zeile "Spam mit hoher Sicherheit"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASI-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Nachrichtenaktionen > Zeile "Phishing"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASI-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Nachrichtenaktionen > Zeile "Phishing mit hoher Sicherheit"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASI-06' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Nachrichtenaktionen > Zeile "Massenkonforme Ebene (BCL) erreicht oder überschritten"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASI-07' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Abschnitt "Sicherheitstipps" > Haken "Sicherheitstipps aktivieren"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/recommended-settings-for-eop-and-office365#anti-spam-policy-settings' }
    'ASI-08' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > "Automatische Bereinigung (ZAP) aktivieren" mit den zwei Unterhaken für Phishing und Spam'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/zero-hour-auto-purge#zero-hour-auto-purge-zap-for-spam' }
    'ASI-09' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > Feld "Spamnachrichten so viele Tage lang in Quarantäne aufbewahren" (1-30, Default 15)'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/quarantine-about#quarantine-retention' }
    'ASI-10' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Zulassen- und Sperrliste" > "Absender verwalten" / "Domänen zulassen" (im Portal max. 30 Einträge)'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#allow-and-block-lists-in-anti-spam-policies' }
    'ASI-11' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Massen-E-Mail-Schwellenwert & Spameigenschaften" > Spameigenschaften > "Enthält bestimmte Sprachen" / "Aus diesen Ländern" (gehört NICHT zum ASF)'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#spam-properties-in-anti-spam-policies' }
    'ASI-12' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <Richtlinie> > "Aktionen" > "Organisationsinterne Nachrichten, für die Maßnahmen ergriffen werden sollen"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-protection-about#actions-in-anti-spam-policies' }
    'ASO-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > Liste auf "Ausgehende Antispamrichtlinie (Standard)" und eigene Richtlinien prüfen; neu über "+ Richtlinie erstellen > Ausgehend"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/outbound-spam-policies-configure#use-the-microsoft-defender-portal-to-create-outbound-spam-policies' }
    'ASO-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <ausgehende Richtlinie> > "Schutzeinstellungen" > Nachrichtengrenzwerte (extern / intern / täglich)'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/outbound-spam-policies-configure#use-the-microsoft-defender-portal-to-create-outbound-spam-policies' }
    'ASO-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <ausgehende Richtlinie> > "Schutzeinstellungen" > "Einschränkung für Benutzer, die das Nachrichtenlimit erreichen"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/recommended-settings-for-eop-and-office365#outbound-spam-policy-settings' }
    'ASO-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > <ausgehende Richtlinie> > "Schutzeinstellungen" > Weiterleitungsregeln > "Automatische Weiterleitungsregeln"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/outbound-spam-policies-external-email-forwarding' }
    'ASO-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > "Ausgehende Antispamrichtlinie (Standard)" > "Schutzeinstellungen" > Benachrichtigungen (BCC-Kopie); gesperrte Absender unter Defender-Portal > Überprüfen > Eingeschränkte Benutzer'; Portal = 'https://security.microsoft.com/restrictedusers'; Learn = 'https://learn.microsoft.com/defender-office-365/outbound-spam-policies-configure#use-the-microsoft-defender-portal-to-create-outbound-spam-policies' }
    'ASO-06' = @{ Nav = 'Nicht konfigurierbar (mandantenweites Limit). Auswertung: Exchange Admin Center > Berichte > Nachrichtenfluss > "Tenant Outbound External Recipients"'; Portal = 'https://admin.exchange.microsoft.com/#/reports/mailflowreportsmain'; Learn = 'https://learn.microsoft.com/defender-office-365/outbound-spam-sending-limits-troubleshoot#tenant-external-recipient-rate-limit' }
    'ASO-07' = @{ Nav = 'NICHT im Defender-Portal: Exchange Admin Center > Nachrichtenfluss > Remotedomänen > "Default" > Abschnitt "Automatische Antworten" (dort sitzt die Weiterleitungsoption)'; Portal = 'https://admin.exchange.microsoft.com/#/remotedomains'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/remote-domains/remote-domains#reducing-or-increasing-information-flow-to-another-company' }
    'ASO-08' = @{ Nav = 'Keine Einstellung, mandantenweite Drosselung. Prüfung: Exchange Admin Center > Nachrichtenfluss > Akzeptierte Domänen sowie Absenderdomänen in Connectors und Anwendungen'; Portal = 'https://admin.exchange.microsoft.com/#/accepteddomains'; Learn = 'https://learn.microsoft.com/office365/servicedescriptions/exchange-online-service-description/exchange-online-limits#sending-limits' }
    'AUTH-01' = @{ Nav = 'Öffentliches DNS beim Domain-Hoster: TXT auf <domäne> mit v=spf1 include:spf.protection.outlook.com -all, je akzeptierter Domäne genau einer'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-spf-configure#spf-txt-records-for-custom-domains-in-microsoft-365' }
    'AUTH-02' = @{ Nav = 'Öffentliches DNS: TXT auf <domäne>, Endqualifier -all statt ~all'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-spf-configure#syntax-for-spf-txt-records' }
    'AUTH-03' = @{ Nav = 'Öffentliches DNS: für geparkte Domänen TXT v=spf1 -all auf <domäne> plus TXT v=DMARC1; p=reject; auf _dmarc.<domäne>. Gilt auch für die onmicrosoft.com-Domäne'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-spf-configure#scenario-parked-domains' }
    'AUTH-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > E-Mail-Authentifizierungseinstellungen > DKIM > Domäne wählen, Umschalter aktivieren. Vorher die beiden CNAMEs selector1/2._domainkey.<domäne> ins öffentliche DNS'; Portal = 'https://security.microsoft.com/authentication?viewid=DKIM'; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-dkim-configure#use-the-defender-portal-to-enable-dkim-signing-of-outbound-messages-using-a-custom-domain' }
    'AUTH-05' = @{ Nav = 'Die Bitlänge steuert nur PowerShell: Rotate-DkimSigningConfig -KeySize 2048. Im Portal rotiert man über E-Mail-Authentifizierungseinstellungen > DKIM > Domänenzeile ANKLICKEN > Flyout > "DKIM-Schlüssel rotieren"'; Portal = 'https://security.microsoft.com/authentication?viewid=DKIM'; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-dkim-configure#use-exchange-online-powershell-to-rotate-the-dkim-keys-for-a-domain-and-change-the-bit-depth' }
    'AUTH-06' = @{ Nav = 'Öffentliches DNS: TXT auf _dmarc.<domäne> mit v=DMARC1; p=...; rua=mailto:... Für die onmicrosoft.com-Domäne über Microsoft 365 Admin Center > Einstellungen > Domänen'; Portal = 'https://admin.microsoft.com/Adminportal/Home#/Domains'; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-dmarc-configure#set-up-dmarc-for-active-custom-domains-in-microsoft-365' }
    'AUTH-07' = @{ Nav = 'Öffentliches DNS: rua=mailto: im TXT auf _dmarc.<domäne>, Ziel ein dediziertes Shared Mailbox, kein Benutzerpostfach'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-dmarc-configure#best-practices-for-dmarc-reports' }
    'AUTH-08' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > E-Mail-Authentifizierungseinstellungen > ARC; alternativ Set-ArcConfig -ArcTrustedSealers'; Portal = 'https://security.microsoft.com/authentication'; Learn = 'https://learn.microsoft.com/defender-office-365/email-authentication-arc-configure#use-the-microsoft-defender-portal-to-add-trusted-arc-sealers' }
    'AUTH-09' = @{ Nav = 'Öffentliches DNS: TXT auf _mta-sts.<domäne> PLUS extern gehostete Policy-Datei unter https://mta-sts.<domäne>/.well-known/mta-sts.txt. Exchange Online hostet die Datei nicht. Ausgehend ist MTA-STS immer aktiv'; Portal = ''; Learn = 'https://learn.microsoft.com/exchange/security-and-compliance/enhance-mail-flow-using-strict-transport-security#adopt-mta-sts-for-your-domain' }
    'AUTH-10' = @{ Nav = 'Ausgehend standardmäßig an. Eingehend per Exchange Online PowerShell: Enable-DnssecForVerifiedDomain, dann Enable-SmtpDaneInbound, danach den ausgegebenen MX-Wert beim Hoster setzen und die Delegation DNSSEC-signieren'; Portal = ''; Learn = 'https://learn.microsoft.com/exchange/security-and-compliance/how-dane-secures-email#inbound-smtp-dane-with-dnssec' }
    'AUTH-11' = @{ Nav = 'Kein Portal: SPF, DKIM und DMARC ausgerichtet auf die 5322.From-Domäne plus auffindbarer Abmeldemechanismus. Greift ab 5.000 Nachrichten/Tag an Microsoft-Consumer-Dienste, sonst NDR 550 5.7.515'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/external-senders-policies-practices-guidelines' }
    'AUTH-12' = @{ Nav = 'Öffentliches DNS: TXT auf default._bimi.<domäne>. Voraussetzung ist DMARC p=quarantine oder p=reject. Exchange Online wertet BIMI derzeit nicht aus'; Portal = ''; Learn = 'https://learn.microsoft.com/dynamics365/customer-insights/journeys/bimi-support' }
    'CF-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > in der Liste die Zeile "Verbindungsfilterrichtlinie (Standard)" ANKLICKEN > Flyout > "Verbindungsfilterrichtlinie bearbeiten" > "Nachrichten aus den folgenden IP-Adressen immer zulassen"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/connection-filter-policies-configure#use-the-microsoft-defender-portal-to-modify-the-default-connection-filter-policy' }
    'CF-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > Zeile "Verbindungsfilterrichtlinie (Standard)" > "Verbindungsfilterrichtlinie bearbeiten" > "Nachrichten aus den folgenden IP-Adressen immer blockieren"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/connection-filter-policies-configure#use-the-microsoft-defender-portal-to-modify-the-default-connection-filter-policy' }
    'CF-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam > Zeile "Verbindungsfilterrichtlinie (Standard)" > "Verbindungsfilterrichtlinie bearbeiten" > Haken "Sichere Liste aktivieren"'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/connection-filter-policies-configure#use-the-microsoft-defender-portal-to-modify-the-default-connection-filter-policy' }
    'EF-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Erweiterte Filterung (Enhanced filtering) > Eintrag des Inbound-Connectors > zu überspringende IPs bzw. "Letzte IP überspringen"'; Portal = 'https://security.microsoft.com/skiplisting'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/enhanced-filtering-for-connectors#use-the-microsoft-defender-portal-to-configure-enhanced-filtering-for-connectors-on-an-inbound-connector' }
    'EF-02' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Regeln: SCL-(-1)-Regeln für Nachrichten über diesen Connector abschalten'; Portal = 'https://admin.exchange.microsoft.com/#/transportrules'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/enhanced-filtering-for-connectors#what-do-you-need-to-know-before-you-begin' }
    'EXT-01' = @{ Nav = 'Kein Portal, nur Exchange Online PowerShell: Set-ExternalInOutlook -Enabled $true, Ausnahmen über -AllowList (max. 200). Wirkung erst nach 24-48 Stunden'; Portal = ''; Learn = 'https://learn.microsoft.com/powershell/module/exchangepowershell/set-externalinoutlook' }
    'EXT-02' = @{ Nav = 'Entscheidung zwischen nativem Tag (PowerShell), First-Contact-Tipp (Antiphishing-Richtlinie) und Banner per Transportregel. Nicht mehrere gleichzeitig'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#first-contact-safety-tip' }
    'EXT-03' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Regeln: Regel mit "Absender außerhalb der Organisation" und Aktion "Haftungsausschluss voranstellen", Fallback-Aktion und Ausnahmen setzen'; Portal = 'https://admin.exchange.microsoft.com/#/transportrules'; Learn = 'https://learn.microsoft.com/exchange/security-and-compliance/mail-flow-rules/disclaimers-signatures-footers-or-headers#use-the-eac-to-add-a-disclaimer-or-other-email-header-or-footer' }
    'GOV-01' = @{ Nav = 'Kein Microsoft-Portalpunkt: organisatorisch - Datenschutz-Folgenabschätzung, Verfahrensverzeichnis und Mitbestimmung für Quarantäne-Einsicht und Explorer-Preview'; Portal = ''; Learn = 'https://learn.microsoft.com/compliance/regulatory/gdpr#data-protection-impact-assessment' }
    'HYB-01' = @{ Nav = 'Nur On-Premises: Exchange Management Shell (Get-ExchangeServer, ExSetup /Version) gegen die Supportability-Matrix. Exchange 2016 und 2019 sind seit 14.10.2025 out of support'; Portal = ''; Learn = 'https://learn.microsoft.com/exchange/plan-and-deploy/supportability-matrix#supported-versions-and-builds' }
    'HYB-02' = @{ Nav = 'On-Premises: Skript ConfigureExchangeHybridApplication.ps1 bzw. HCW. Kontrolle der Dienstprinzipal-Anmeldungen in Microsoft Entra ID > Überwachung > Anmeldeprotokolle'; Portal = 'https://entra.microsoft.com'; Learn = 'https://learn.microsoft.com/exchange/hybrid-deployment/deploy-dedicated-hybrid-app#configure-the-dedicated-exchange-hybrid-application' }
    'HYB-03' = @{ Nav = 'Nur On-Premises: "Default Frontend <Server>" nicht für anonymes Relay öffnen, stattdessen dedizierter Receive-Connector mit RemoteIpRanges'; Portal = ''; Learn = 'https://learn.microsoft.com/exchange/mail-flow/connectors/allow-anonymous-relay#step-1-create-a-dedicated-receive-connector-for-anonymous-relay' }
    'HYB-04' = @{ Nav = 'Perimeter- und Host-Firewall: ausgehend SMTP 25/587 nur von den Transport-Servern, POP3 110/995 und IMAP4 143/993 nach außen sperren'; Portal = ''; Learn = 'https://learn.microsoft.com/exchange/plan-and-deploy/deployment-ref/network-ports#network-ports-required-for-mail-flow' }
    'HYB-05' = @{ Nav = 'Exchange Admin Center > Einstellungen > E-Mail-Fluss > "SMTP AUTH-Protokoll für Ihre Organisation deaktivieren". Ausnahmen je Postfach über Set-CASMailbox'; Portal = 'https://admin.exchange.microsoft.com/#/settings'; Learn = 'https://learn.microsoft.com/exchange/clients-and-mobile-in-exchange-online/authenticated-client-smtp-submission#disable-smtp-auth-in-your-organization' }
    'HYB-06' = @{ Nav = 'Exchange Admin Center > Empfänger > Postfächer > <Postfach> > "E-Mail-App-Einstellungen verwalten"; organisationsweit über Set-CASMailbox bzw. Set-CASMailboxPlan für neue Postfächer'; Portal = 'https://admin.exchange.microsoft.com/#/mailboxes'; Learn = 'https://learn.microsoft.com/exchange/recipients-in-exchange-online/manage-user-mailboxes/managing-email-apps-for-user-mailboxes#use-exchange-online-powershell-to-enable-or-disable-email-apps' }
    'HYB-07' = @{ Nav = 'Exchange Admin Center > Empfänger > Postfächer > <Postfach> > "Nachrichtengrößenbeschränkung verwalten"; die Dienstgrenzwerte sind harte Limits'; Portal = 'https://admin.exchange.microsoft.com/#/mailboxes'; Learn = 'https://learn.microsoft.com/office365/servicedescriptions/exchange-online-service-description/exchange-online-limits#message-limits' }
    'HYB-08' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Connectors > ausgehender Connector: "Immer eine TLS-gesicherte Verbindung verwenden" plus Zertifikatsprüfung'; Portal = 'https://admin.exchange.microsoft.com/#/connectors'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/set-up-connectors-to-secure-mail-sent-to-partner-organization#for-new-eac' }
    'HYB-09' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Connectors: alle ein- und ausgehenden Connectors inventarisieren (HCW vs. manuell, IP-Bereiche, Zertifikate)'; Portal = 'https://admin.exchange.microsoft.com/#/connectors'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/use-connectors-to-configure-mail-flow#when-do-i-need-a-connector' }
    'HYB-10' = @{ Nav = 'Exchange Admin Center > Nachrichtenfluss > Akzeptierte Domänen: Typ "Autorisierend" schaltet DBEB ein, "Internes Relay" schaltet es ab'; Portal = 'https://admin.exchange.microsoft.com/#/accepteddomains'; Learn = 'https://learn.microsoft.com/exchange/mail-flow-best-practices/use-directory-based-edge-blocking#configure-dbeb' }
    'IMP-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Identitätswechsel > "Zu schützende Domänen aktivieren" > "Domänen einschließen, die ich besitze"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#domain-impersonation-protection' }
    'IMP-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Identitätswechsel > "Benutzerdefinierte Domänen einschließen" (max. 50)'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#domain-impersonation-protection' }
    'IMP-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Identitätswechsel > "Benutzern das Schützen ermöglichen" > "Geschützte Benutzer verwalten" (max. 350)'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#user-impersonation-protection' }
    'IMP-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > die drei Zeilen zu Benutzer-, Domänenidentitätswechsel und Postfachintelligenz (nicht "Keine Aktion anwenden")'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/recommended-settings-for-eop-and-office365#impersonation-settings-in-anti-phishing-policies-in-microsoft-defender-for-office-365' }
    'IMP-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Identitätswechsel > "Postfachintelligenz aktivieren" und "Intelligenz für Identitätswechselschutz aktivieren"'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#mailbox-intelligence-impersonation-protection' }
    'IMP-06' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Aktionen" > Sicherheitstipps & Indikatoren > die drei Identitätswechsel-Tipps'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#impersonation-safety-tips' }
    'IMP-07' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antiphishing > <Richtlinie> > "Phishingschwellenwert & Schutz" > Identitätswechsel > "Vertrauenswürdige Absender und Domänen hinzufügen" (max. 1024)'; Portal = 'https://security.microsoft.com/antiphishing'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-phishing-policies-about#trusted-senders-and-domains' }
    'IMP-08' = @{ Nav = 'Defender-Portal > Einstellungen > E-Mail & Zusammenarbeit > Schutz von Prioritätskonten (Priority account protection); die Konten selbst werden im Microsoft 365 Admin Center markiert'; Portal = 'https://security.microsoft.com/securitysettings/priorityAccountProtection'; Learn = 'https://learn.microsoft.com/defender-office-365/priority-accounts-turn-on-priority-account-protection#review-or-turn-on-priority-account-protection-in-the-microsoft-defender-portal' }
    'OPS-01' = @{ Nav = 'Defender-Portal > Berechtigungen: Rollengruppen "E-Mail & Zusammenarbeit" bzw. Defender XDR Unified RBAC; dazu die Entra-Rollen'; Portal = 'https://security.microsoft.com/emailandcollabpermissions'; Learn = 'https://learn.microsoft.com/defender-office-365/scc-permissions#role-groups-in-microsoft-defender-for-office-365-and-microsoft-purview' }
    'OPS-02' = @{ Nav = 'Kein Portal: Admin-Arbeitsplatz. Modul ExchangeOnlineManagement, Windows PowerShell 5.1 mit .NET 4.7.2+ oder PowerShell 7'; Portal = ''; Learn = 'https://learn.microsoft.com/powershell/exchange/exchange-online-powershell-v2' }
    'OPS-03' = @{ Nav = 'Baseline per PowerShell exportieren; ergänzend Konfigurationsanalyse > Reiter "Configuration drift analysis and history" (setzt Unified Auditing voraus)'; Portal = 'https://security.microsoft.com/configurationAnalyzer'; Learn = 'https://learn.microsoft.com/defender-office-365/configuration-analyzer-for-security-policies#configuration-drift-analysis-and-history-tab-in-the-configuration-analyzer' }
    'OPS-04' = @{ Nav = 'Nachweis über Microsoft Purview > Audit (Unified Audit Log); Nachkontrolle als wiederkehrenden Termin setzen'; Portal = 'https://purview.microsoft.com'; Learn = 'https://learn.microsoft.com/purview/audit-log-enable-disable' }
    'P2-01' = @{ Nav = 'Defender-Portal > Untersuchungen (AIR, nur MDO Plan 2; setzt aktiviertes Audit-Logging voraus)'; Portal = 'https://security.microsoft.com/airinvestigation'; Learn = 'https://learn.microsoft.com/defender-office-365/air-about#the-overall-flow-of-air' }
    'PRE-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Voreingestellte Sicherheitsrichtlinien (Preset security policies)'; Portal = 'https://security.microsoft.com/presetSecurityPolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/mdo-deployment-guide#determine-your-threat-policy-strategy' }
    'PRE-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Voreingestellte Sicherheitsrichtlinien > Integrierter Schutz (Built-in protection) > "Ausschlüsse verwalten"'; Portal = 'https://security.microsoft.com/presetSecurityPolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/preset-security-policies#use-the-microsoft-defender-portal-to-add-exclusions-to-the-built-in-protection-preset-security-policy' }
    'PRE-03' = @{ Nav = 'Kein eigener Portal-Screen. Präzedenz ablesen an der Spalte "Priorität" je Richtlinientyp (Antispam, Antiphishing, ...) plus der Preset-Seite'; Portal = 'https://security.microsoft.com/presetSecurityPolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/preset-security-policies#order-of-precedence-for-preset-security-policies-and-other-threat-policies' }
    'PRE-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Konfigurationsanalyse (Configuration analyzer) > Reiter "Standardempfehlungen" / "Strenge Empfehlungen"'; Portal = 'https://security.microsoft.com/configurationAnalyzer'; Learn = 'https://learn.microsoft.com/defender-office-365/configuration-analyzer-for-security-policies#standard-recommendations-and-strict-recommendations-tabs-in-the-configuration-analyzer' }
    'PRE-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Antispam (Spalten Status / Priorität / Typ), analog Antiphishing, Antischadsoftware, Sichere Links, Sichere Anlagen'; Portal = 'https://security.microsoft.com/antispam'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-spam-policies-configure#use-the-microsoft-defender-portal-to-enable-or-disable-anti-spam-policies' }
    'QUA-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Quarantänerichtlinie (definieren); zugewiesen wird sie je Verdict in Antispam > <Richtlinie> > "Aktionen", in Antiphishing > "Aktionen" sowie in Antischadsoftware und Sichere Anlagen'; Portal = 'https://security.microsoft.com/quarantinePolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/quarantine-policies#assign-quarantine-policies-in-supported-policies-in-the-microsoft-defender-portal' }
    'QUA-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Quarantänerichtlinie > "Benutzerdefinierte Richtlinie hinzufügen" > "Zugriff auf Empfängernachrichten" > "Spezifischen Zugriff festlegen (Erweitert)" > Quarantänebenachrichtigung aktivieren'; Portal = 'https://security.microsoft.com/quarantinePolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/quarantine-policies#step-1-create-quarantine-policies-in-the-microsoft-defender-portal' }
    'QUA-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Quarantänerichtlinie > Zahnrad "Globale Einstellungen" > "Spambenachrichtigung für Endbenutzer senden alle" (4 Stunden / täglich / wöchentlich)'; Portal = 'https://security.microsoft.com/quarantinePolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/quarantine-policies#customize-all-quarantine-notifications' }
    'QUA-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Quarantänerichtlinie > Zahnrad "Globale Einstellungen" > Absenderadresse, Anzeigename, Betreff, Haftungsausschluss und Firmenlogo'; Portal = 'https://security.microsoft.com/quarantinePolicies'; Learn = 'https://learn.microsoft.com/defender-office-365/quarantine-policies#customize-all-quarantine-notifications' }
    'REP-01' = @{ Nav = 'Defender-Portal > Berichte > E-Mail & Zusammenarbeit; Zeitplan je Bericht über "Create schedule"'; Portal = 'https://security.microsoft.com/emailandcollabreport'; Learn = 'https://learn.microsoft.com/defender-office-365/reports-email-security' }
    'REP-02' = @{ Nav = 'Defender-Portal > Richtlinien & Regeln > Warnungsrichtlinie; Empfänger je Richtlinie im Feld "Email recipients"'; Portal = 'https://security.microsoft.com/alertpolicies'; Learn = 'https://learn.microsoft.com/defender-xdr/alert-policies#alert-policy-settings' }
    'REP-03' = @{ Nav = 'Defender-Portal > Einstellungen > E-Mail & Zusammenarbeit > Benutzerdefinierte Meldungen (User reported settings); alternativ *-ReportSubmissionPolicy in PowerShell'; Portal = 'https://security.microsoft.com/securitysettings/userSubmission'; Learn = 'https://learn.microsoft.com/defender-office-365/submissions-user-reported-messages-custom-mailbox#use-the-microsoft-defender-portal-to-configure-user-reported-settings' }
    'REP-04' = @{ Nav = 'Kein Portalpunkt, sondern Skripte: auf Get-MessageTraceV2 / Get-MessageTraceDetailV2 umstellen. Interaktiv führt der Defender-Portal-Eintrag nur ins EAC'; Portal = 'https://admin.exchange.microsoft.com/#/messagetrace'; Learn = 'https://learn.microsoft.com/powershell/module/exchangepowershell/get-messagetracev2' }
    'SA-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Anlagen > <Richtlinie> > "Einstellungen" > "Safe Attachments-Antwort bei unbekannter Schadsoftware" = Blockieren'; Portal = 'https://security.microsoft.com/safeattachmentv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-attachments-about#safe-attachments-policy-settings' }
    'SA-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Anlagen > <Richtlinie> > "Einstellungen" > "Umleiten von Nachrichten mit erkannten Anlagen" (wirkt laut Doku nur bei Aktion "Überwachen")'; Portal = 'https://security.microsoft.com/safeattachmentv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-attachments-about#safe-attachments-policy-settings' }
    'SA-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Anlagen > Zahnrad "Globale Einstellungen" > "Defender for Office 365 für SharePoint, OneDrive und Microsoft Teams aktivieren". Download-Sperre zusätzlich nur per SharePoint-PowerShell'; Portal = 'https://security.microsoft.com/safeattachmentv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-attachments-for-spo-odfb-teams-configure#step-1-use-the-microsoft-defender-portal-to-turn-on-safe-attachments-for-sharepoint-onedrive-and-microsoft-teams' }
    'SA-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Anlagen > Zahnrad "Globale Einstellungen" > "Safe Documents für Office-Clients aktivieren" plus Durchklicken verbieten'; Portal = 'https://security.microsoft.com/safeattachmentv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-documents-in-e5-plus-security-about#use-the-microsoft-defender-portal-to-configure-safe-documents' }
    'SA-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Anlagen > <Richtlinie> > "Einstellungen" > "Safe Attachments-Antwort" = "Dynamische Übermittlung (Vorschau von Nachrichten)"'; Portal = 'https://security.microsoft.com/safeattachmentv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-attachments-about#dynamic-delivery-in-safe-attachments-policies' }
    'SL-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > Abschnitte "E-Mail", "Teams" und "Office 365-Apps" je auf Ein'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#safe-links-settings-for-email-messages' }
    'SL-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > E-Mail > "Sichere Links auf E-Mail-Nachrichten anwenden, die innerhalb der Organisation gesendet werden"'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#safe-links-settings-for-email-messages' }
    'SL-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > "URL-Überprüfung in Echtzeit ..." mit der Unteroption "Warten, bis die URL-Überprüfung abgeschlossen ist"'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#safe-links-settings-for-email-messages' }
    'SL-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > Klickschutzeinstellungen > "Benutzern das Durchklicken zur ursprünglichen URL erlauben" ausschalten'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#click-protection-settings-in-safe-links-policies' }
    'SL-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > E-Mail > "URLs nicht umschreiben, Überprüfungen nur über die SafeLinks-API" muss AUS sein'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#safe-links-settings-for-email-messages' }
    'SL-06' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > "Die folgenden URLs in E-Mails nicht umschreiben" > "Nicht umzuschreibende URLs verwalten" (pro Richtlinie, nicht global)'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#entry-syntax-for-the-do-not-rewrite-the-following-urls-list' }
    'SL-07' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Sichere Links > <Richtlinie> > "URL- & Klickschutzeinstellungen" > "Organisationsbranding anzeigen" (Logo aus dem M365-Organisationsdesign) sowie > "Benachrichtigung" > eigener Text (max. 200 Zeichen)'; Portal = 'https://security.microsoft.com/safelinksv2'; Learn = 'https://learn.microsoft.com/defender-office-365/safe-links-about#click-protection-settings-in-safe-links-policies' }
    'TABL-01' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten. Zulassungen entstehen bevorzugt über Übermittlungen (Submissions), nicht von Hand'; Portal = 'https://security.microsoft.com/tenantAllowBlockList'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-about#allow-entries-in-the-tenant-allowblock-list' }
    'TABL-02' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten > Reiter "Domänen und E-Mail-Adressen" > Spalten "Aktion" und "Läuft ab am"'; Portal = 'https://security.microsoft.com/tenantAllowBlockList'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-email-spoof-configure#domains-and-email-addresses-in-the-tenant-allowblock-list' }
    'TABL-03' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten > Reiter "Gefälschte Absender"; ergänzend die Spoofintelligenz-Erkenntnisse'; Portal = 'https://security.microsoft.com/tenantAllowBlockList?viewid=SpoofItem'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-email-spoof-configure#spoofed-senders-in-the-tenant-allowblock-list' }
    'TABL-04' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten > Reiter "URLs"'; Portal = 'https://security.microsoft.com/tenantAllowBlockList'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-urls-configure#url-syntax-for-the-tenant-allowblock-list' }
    'TABL-05' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten > Reiter "Dateien" (nur SHA256, Zulassungen nur über Übermittlungen)'; Portal = 'https://security.microsoft.com/tenantAllowBlockList'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-files-configure#create-block-entries-for-files' }
    'TABL-06' = @{ Nav = 'Defender-Portal > Bedrohungsrichtlinien > Mandanten-Zulassungs-/Sperrlisten > Reiter "IP-Adressen" (ausschließlich IPv6)'; Portal = 'https://security.microsoft.com/tenantAllowBlockList'; Learn = 'https://learn.microsoft.com/defender-office-365/tenant-allow-block-list-ip-addresses-configure#create-block-entries-for-ipv6-addresses' }
    'TEAMS-01' = @{ Nav = 'Defender-Portal > Einstellungen > E-Mail & Zusammenarbeit > Microsoft Teams-Schutz (NICHT mehr unter Bedrohungsrichtlinien) > ZAP für Teams, Quarantänerichtlinie, Ausnahmen'; Portal = 'https://security.microsoft.com/securitysettings/teamsProtectionPolicy'; Learn = 'https://learn.microsoft.com/defender-office-365/mdo-support-teams-about#configure-zap-for-teams-protection-in-defender-for-office-365' }
    'VER-01' = @{ Nav = 'Defender-Portal > Überprüfen > Quarantäne, Filter Richtlinientyp = Antischadsoftware-Richtlinie'; Portal = 'https://security.microsoft.com/quarantine'; Learn = 'https://learn.microsoft.com/defender-office-365/anti-malware-protection-about#common-attachments-filter-in-anti-malware-policies' }
    'VER-02' = @{ Nav = 'Kein Portal: Outlook > Datei > Eigenschaften > Internetkopfzeilen (neues Outlook/OWA: Nachricht > ... > Details anzeigen). Ausgewertet werden X-Forefront-Antispam-Report, X-Microsoft-Antispam und Authentication-Results'; Portal = ''; Learn = 'https://learn.microsoft.com/defender-office-365/message-headers-eop-mdo#x-forefront-antispam-report-message-header-fields' }
    'VER-03' = @{ Nav = 'Defender-Portal > E-Mail & Zusammenarbeit > Explorer (P2) bzw. Echtzeiterkennungen (P1), Ansichten Phish und URL-Klicks'; Portal = 'https://security.microsoft.com/threatexplorerv3'; Learn = 'https://learn.microsoft.com/defender-office-365/threat-explorer-real-time-detections-about' }
}

$script:LinkAliases = @{
    'AUTH-DNS'         = 'AUTH-01'
    'INV-AMW'          = 'AMW-01'
    'INV-APH'          = 'APH-01'
    'INV-ASI'          = 'PRE-05'
    'INV-ASO'          = 'ASO-01'
    'INV-SA'           = 'SA-01'
    'INV-SL'           = 'SL-01'
    'TABL-FileHash'    = 'TABL-05'
    'TABL-IP'          = 'TABL-06'
    'TABL-Sender'      = 'TABL-02'
    'TABL-Url'         = 'TABL-04'
}

# Punkte der Checkliste, zu denen das Skript keinen Befund liefert. Sie stehen am Ende des Berichts.
# tests\Test-Bericht.ps1 vergleicht die Liste mit den IDs, die das Skript vergibt.
$script:ManualChecks = @(
    'ASO-06', 'AUTH-03', 'AUTH-07', 'AUTH-09', 'AUTH-10', 'AUTH-11', 'AUTH-12', 'EF-02'
    'EXT-02', 'GOV-01', 'HYB-01', 'HYB-02', 'HYB-03', 'HYB-04', 'HYB-07', 'OPS-01'
    'OPS-02', 'OPS-03', 'OPS-04', 'P2-01', 'PRE-03', 'PRE-04', 'QUA-02', 'REP-01'
    'REP-04', 'SA-05', 'TABL-01', 'VER-01', 'VER-02', 'VER-03'
)

$script:Prefixes = @(
    @{ Key = 'PRE'; Area = (Get-ToolText 'Preset Security Policies und Governance' 'Preset security policies and governance'); Desc = (Get-ToolText 'Voreingestellte Sicherheitsrichtlinien, Präzedenz, Configuration Analyzer' 'Preset security policies, precedence, configuration analyzer') }
    @{ Key = 'ASI'; Area = (Get-ToolText 'Anti-Spam inbound' 'Anti-spam inbound'); Desc = (Get-ToolText 'Anti-Spam-Richtlinie, eingehend' 'Anti-spam policy, inbound') }
    @{ Key = 'ASF'; Area = 'Advanced Spam Filter'; Desc = (Get-ToolText 'Die ASF-Schalter innerhalb der Anti-Spam-Richtlinie' 'The ASF switches within the anti-spam policy') }
    @{ Key = 'CF'; Area = (Get-ToolText 'Connection Filter' 'Connection filter'); Desc = (Get-ToolText 'Verbindungsfilterrichtlinie - liegt als eigene Zeile in der Liste der Anti-Spam-Richtlinien' 'Connection filter policy - appears as its own row in the list of anti-spam policies') }
    @{ Key = 'ASO'; Area = (Get-ToolText 'Anti-Spam outbound' 'Anti-spam outbound'); Desc = (Get-ToolText 'Ausgehende Anti-Spam-Richtlinie plus Weiterleitungswege' 'Outbound anti-spam policy plus forwarding paths') }
    @{ Key = 'APH'; Area = (Get-ToolText 'Anti-Phishing (EOP-Teil)' 'Anti-phishing (EOP part)'); Desc = (Get-ToolText 'Spoof-Intelligence, DMARC-Behandlung, Sicherheitstipps - ohne Defender-Lizenz verfügbar' 'Spoof intelligence, DMARC handling, safety tips - available without a Defender license') }
    @{ Key = 'IMP'; Area = (Get-ToolText 'Impersonation (Defender-Teil)' 'Impersonation (Defender part)'); Desc = (Get-ToolText 'Identitätswechselschutz - sitzt in derselben Anti-Phishing-Richtlinie, ist aber lizenzpflichtig' 'Impersonation protection - sits in the same anti-phishing policy but requires a license') }
    @{ Key = 'TABL'; Area = 'Tenant Allow/Block List'; Desc = (Get-ToolText 'Mandanten-Zulassungs-/Sperrliste' 'Tenant allow/block list') }
    @{ Key = 'AMW'; Area = (Get-ToolText 'Anti-Malware' 'Anti-malware'); Desc = (Get-ToolText 'Anti-Malware-Richtlinie und Anlagenfilter' 'Anti-malware policy and attachment filter') }
    @{ Key = 'SA'; Area = 'Safe Attachments'; Desc = (Get-ToolText 'Sichere Anlagen (Defender)' 'Safe Attachments (Defender)') }
    @{ Key = 'SL'; Area = 'Safe Links'; Desc = (Get-ToolText 'Sichere Links (Defender)' 'Safe Links (Defender)') }
    @{ Key = 'QUA'; Area = (Get-ToolText 'Quarantäne-Richtlinien' 'Quarantine policies'); Desc = (Get-ToolText 'Zugriffsrechte und Benachrichtigungen für die Quarantäne' 'Access rights and notifications for quarantine') }
    @{ Key = 'ADV'; Area = 'Advanced Delivery'; Desc = (Get-ToolText 'Erweiterte Zustellung: SecOps-Postfach und Phishing-Simulation' 'Advanced delivery: SecOps mailbox and phishing simulation') }
    @{ Key = 'AUTH'; Area = (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication'); Desc = (Get-ToolText 'SPF, DKIM, DMARC, ARC, MTA-STS, DANE - überwiegend im öffentlichen DNS' 'SPF, DKIM, DMARC, ARC, MTA-STS, DANE - mostly in public DNS') }
    @{ Key = 'EF'; Area = (Get-ToolText 'Enhanced Filtering' 'Enhanced filtering'); Desc = (Get-ToolText 'Erweiterte Filterung am Inbound-Connector (Skip Listing)' 'Enhanced filtering on the inbound connector (skip listing)') }
    @{ Key = 'EXT'; Area = (Get-ToolText 'Externe Kennzeichnung' 'External tagging'); Desc = (Get-ToolText 'External-Tag, First-Contact-Tipp, Banner per Transportregel' 'External tag, first-contact tip, banner via transport rule') }
    @{ Key = 'REP'; Area = (Get-ToolText 'Reporting und Alerting' 'Reporting and alerting'); Desc = (Get-ToolText 'Berichte, Warnungsrichtlinien, Meldeweg für Nutzer' 'Reports, alert policies, reporting path for users') }
    @{ Key = 'HYB'; Area = (Get-ToolText 'Hybrid und On-Premises' 'Hybrid and on-premises'); Desc = (Get-ToolText 'Exchange Server, Connectors, akzeptierte Domänen, Legacy-Protokolle' 'Exchange Server, connectors, accepted domains, legacy protocols') }
    @{ Key = 'OPS'; Area = (Get-ToolText 'Betrieb und Voraussetzungen' 'Operation and prerequisites'); Desc = (Get-ToolText 'Rollen, PowerShell-Arbeitsplatz, Baseline, Nachkontrolle' 'Roles, PowerShell workstation, baseline, follow-up check') }
    @{ Key = 'TEAMS'; Area = 'Microsoft Teams Protection'; Desc = (Get-ToolText 'ZAP für Teams-Nachrichten' 'ZAP for Teams messages') }
    @{ Key = 'VER'; Area = (Get-ToolText 'Wirksamkeitsnachweis' 'Proof of effectiveness'); Desc = (Get-ToolText 'Belegen, dass der Schutz greift - Quarantäne, Header, Explorer' 'Proving the protection works - quarantine, headers, Explorer') }
    @{ Key = 'GOV'; Area = (Get-ToolText 'Governance und Datenschutz' 'Governance and data protection'); Desc = (Get-ToolText 'DSGVO und Mitbestimmung rund um Quarantäne-Einsicht' 'GDPR and co-determination around quarantine access') }
    @{ Key = 'P2'; Area = 'Defender Plan 2'; Desc = (Get-ToolText 'Nur mit MDO P2: automatisierte Untersuchung (AIR)' 'Only with MDO P2: automated investigation (AIR)') }
    @{ Key = 'QRY'; Area = (Get-ToolText 'Nicht geprüfte Punkte' 'Unchecked items'); Desc = (Get-ToolText 'Eine Abfrage ist gescheitert oder das Cmdlet fehlt; der Hinweis nennt die Prüfpunkte ohne Aussage' 'A lookup failed or the cmdlet is missing; the note lists the checks without a statement') }
)

# Deep-Links, die Microsoft nicht selbst dokumentiert (aus der Praxis übernommen).
$script:UndocumentedLinks = @('ASO-07', 'ASO-08', 'HYB-06', 'HYB-07', 'HYB-10')

function Get-LinkInfo {
    <# Fundort zu einer Prüfpunkt-ID. Auch für abgeleitete IDs wie "TEAMS-01b" oder "AUTH-DNS". #>
    param([string]$Id)
    if ([string]::IsNullOrWhiteSpace($Id)) { return $null }
    if ($script:Links.ContainsKey($Id)) { return $script:Links[$Id] }
    # Sammel- und Inventar-IDs auf ihren Prüfpunkt abbilden
    if ($script:LinkAliases.ContainsKey($Id)) {
        return $script:Links[$script:LinkAliases[$Id]]
    }
    # Suffixe wie 'b' abschneiden: TEAMS-01b -> TEAMS-01
    $m = [regex]::Match($Id, '^([A-Z0-9]+-[0-9]+)')
    if ($m.Success -and $script:Links.ContainsKey($m.Groups[1].Value)) {
        return $script:Links[$m.Groups[1].Value]
    }
    return $null
}

function ConvertTo-HtmlText {
    <# Ohne System.Web - die Assembly ist nicht garantiert geladen. #>
    param([string]$Text)
    if ($null -eq $Text) { return '' }
    $t = $Text -replace '&', '&amp;'
    $t = $t -replace '<', '&lt;'
    $t = $t -replace '>', '&gt;'
    $t = $t -replace '"', '&quot;'
    return $t
}


function Get-RatingText {
    <# Bewertung für Konsole und Bericht. In der CSV steht der stabile Code (z. B. 'Nicht pruefbar'), damit Filter darauf stabil bleiben. #>
    param([string]$Rating)
    switch ($Rating) {
        'OK'                     { return (Get-ToolText 'OK' 'OK') }
        'Verbesserung empfohlen' { return (Get-ToolText 'Verbesserung empfohlen' 'Improvement advised') }
        'Kritisch'               { return (Get-ToolText 'Kritisch' 'Critical') }
        'n.a.'                   { return (Get-ToolText 'n.a.' 'n/a') }
        'Info'                   { return (Get-ToolText 'Info' 'Info') }
        'Nicht pruefbar'         { return (Get-ToolText 'Nicht prüfbar' 'Not checkable') }
    }
    return $Rating
}

function Add-Finding {
    <#
        Bewertung:
          OK                     Ist entspricht Soll
          Verbesserung empfohlen Abweichung ohne akutes Risiko
          Kritisch               Schutzwirkung fehlt oder ist wirkungslos
          n.a.                   Feature nicht verfügbar / nicht lizenziert
          Nicht pruefbar         Abfrage gescheitert, keine Aussage möglich
          Info                   reine Bestandsaufnahme, keine Bewertung
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Id,
        [Parameter(Mandatory=$true)][string]$Category,
        [Parameter(Mandatory=$true)][string]$Check,
        [string]$Scope = '',
        $Actual,
        [string]$Expected = '',
        [ValidateSet('OK','Verbesserung empfohlen','Kritisch','n.a.','Info','Nicht pruefbar')]
        [string]$Rating = 'Info',
        [string]$Note = ''
    )

    # Policies ohne wirksame Regel werden nicht bemängelt, nur berichtet.
    if (-not $script:CurrentPolicyActive -and $Rating -notin 'n.a.', 'Nicht pruefbar') {
        $Rating = 'Info'
        if (-not [string]::IsNullOrWhiteSpace($script:CurrentPolicyStatus)) {
            $Note = '[' + $script:CurrentPolicyStatus + '] ' + $Note
        }
    }
    if (-not [string]::IsNullOrWhiteSpace($script:CurrentPolicyStatus)) {
        $Scope = $Scope + '  (' + $script:CurrentPolicyStatus + ')'
    }

    $obj = [pscustomobject]@{
        ID        = $Id
        Kategorie = $Category
        Pruefpunkt= $Check
        Objekt    = $Scope
        IstWert   = (ConvertTo-DisplayValue $Actual)
        SollWert  = $Expected
        Bewertung = $Rating
        Hinweis   = $Note
    }
    [void]$script:Findings.Add($obj)

    $color = 'Gray'
    switch ($Rating) {
        'OK'                     { $color = 'Green' }
        'Verbesserung empfohlen' { $color = 'Yellow' }
        'Kritisch'               { $color = 'Red' }
        'n.a.'                   { $color = 'DarkGray' }
        'Nicht pruefbar'         { $color = 'Magenta' }
    }
    $line = '{0,-9} {1,-24} {2}' -f $Id, (Get-RatingText $Rating), $Check
    Write-Host $line -ForegroundColor $color
}

function Test-Value {
    <#
        Vergleicht einen Ist-Wert gegen einen oder mehrere zulässige Soll-Werte
        und legt daraus die Bewertung fest.
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Id,
        [Parameter(Mandatory=$true)][string]$Category,
        [Parameter(Mandatory=$true)][string]$Check,
        [string]$Scope = '',
        $Actual,
        [Parameter(Mandatory=$true)][string[]]$Accept,
        [string]$ExpectedText = '',
        [ValidateSet('Verbesserung empfohlen','Kritisch')]
        [string]$FailRating = 'Verbesserung empfohlen',
        [string]$Note = ''
    )

    if ([string]::IsNullOrEmpty($ExpectedText)) { $ExpectedText = ($Accept -join (Get-ToolText ' oder ' ' or ')) }
    $actualText = ConvertTo-DisplayValue $Actual

    $match = $false
    foreach ($a in $Accept) {
        if ($actualText -eq $a) { $match = $true; break }
    }

    $rating = $FailRating
    if ($match) { $rating = 'OK' }

    Add-Finding -Id $Id -Category $Category -Check $Check -Scope $Scope `
                -Actual $actualText -Expected $ExpectedText -Rating $rating -Note $Note
}

function Get-SafeProperty {
    param($Object, [string]$Name)
    if ($null -eq $Object) { return $null }
    $p = $Object.PSObject.Properties[$Name]
    if ($null -eq $p) { return $null }
    return $p.Value
}

# Abfragen ohne Ergebnis, weil sie nicht liefen: Name -> 'Fehler' oder 'Fehlt'.
# Ein leeres Ergebnis steht hier nicht, das ist eine gültige Auskunft.
$script:QueryState = @{}

# Welche Prüfpunkte an einer Abfrage hängen. Ohne die Abfrage gibt es dazu keine Aussage.
$script:QueryChecks = @{
    'Get-AcceptedDomain'                   = 'INFO-01, HYB-10, AUTH-01, AUTH-06, EF-00'
    'Get-HostedContentFilterRule'          = 'INV-ASI und Wirksamkeit der Anti-Spam-Policies'
    'Get-AntiPhishRule'                    = 'INV-APH und Wirksamkeit der Anti-Phishing-Policies'
    'Get-MalwareFilterRule'                = 'INV-AMW und Wirksamkeit der Anti-Malware-Policies'
    'Get-SafeLinksRule'                    = 'INV-SL und Wirksamkeit der Safe-Links-Policies'
    'Get-SafeAttachmentRule'               = 'INV-SA und Wirksamkeit der Safe-Attachments-Policies'
    'Get-HostedOutboundSpamFilterRule'     = 'INV-ASO und Wirksamkeit der ausgehenden Policies'
    'Get-EOPProtectionPolicyRule'          = 'PRE-01'
    'Get-ATPProtectionPolicyRule'          = 'PRE-01b'
    'Get-ATPBuiltInProtectionRule'         = 'PRE-02'
    'Get-HostedContentFilterPolicy'        = 'alle ASI und ASF'
    'Get-HostedConnectionFilterPolicy'     = 'CF-01 bis CF-03'
    'Get-HostedOutboundSpamFilterPolicy'   = 'ASO-01 bis ASO-06'
    'Get-AntiPhishPolicy'                  = 'alle APH, IMP-01 bis IMP-07'
    'Get-EmailTenantSettings'              = 'IMP-08'
    'Get-TenantAllowBlockListSpoofItems'   = 'TABL-03'
    'Get-MalwareFilterPolicy'              = 'alle AMW'
    'Get-SafeAttachmentPolicy'             = 'SA-01, SA-02'
    'Get-AtpPolicyForO365'                 = 'SA-03, SA-04'
    'Get-SafeLinksPolicy'                  = 'alle SL'
    'Get-QuarantinePolicy'                 = 'QUA-01'
    'Get-QuarantinePolicy (Global)'        = 'QUA-03, QUA-04'
    'Get-SecOpsOverridePolicy'             = 'ADV-01'
    'Get-PhishSimOverridePolicy'           = 'ADV-02'
    'Get-TransportRule'                    = 'ADV-03, EXT-03'
    'Get-InboundConnector'                 = 'EF-01, HYB-09'
    'Get-OutboundConnector'                = 'HYB-08'
    'Get-DkimSigningConfig'                = 'AUTH-04, AUTH-05'
    'Get-ArcConfig'                        = 'AUTH-08'
    'Get-ExternalInOutlook'                = 'EXT-01'
    'Get-TransportConfig'                  = 'HYB-05'
    'Get-CASMailboxPlan'                   = 'HYB-06'
    'Get-ProtectionAlert'                  = 'REP-02'
    'Get-RemoteDomain'                     = 'ASO-07'
    'Get-Mailbox (onmicrosoft)'            = 'ASO-08'
    'Get-TeamsProtectionPolicy'            = 'TEAMS-01'
    'Get-ReportSubmissionPolicy'           = 'REP-03'
}

function Add-QueryFinding {
    <# Hält im Bericht fest, dass eine Abfrage nicht lief und was deshalb ungeprüft ist. #>
    param([string]$Name, [string]$Checks, [string]$Reason, [switch]$CommandMissing)
    $rating = 'Nicht pruefbar'
    $note   = (Get-ToolText 'Die Abfrage ist gescheitert. Ohne Aussage bleiben: ' 'The lookup failed. No statement possible for: ') + $Checks + (Get-ToolText '. Ursache beheben und das Audit wiederholen.' '. Fix the cause and repeat the audit.')
    if ($CommandMissing) {
        $rating = 'n.a.'
        $note   = (Get-ToolText 'In dieser Sitzung gibt es das Cmdlet nicht - Lizenz oder Rolle fehlt, oder es gehört zu einer anderen Verbindung. Ohne Aussage bleiben: ' 'The cmdlet is not present in this session - license or role missing, or it belongs to a different connection. No statement possible for: ') + $Checks + '.'
    }
    Add-Finding -Id 'QRY' -Category (Get-ToolText 'Nicht geprüfte Punkte' 'Unchecked items') -Check ((Get-ToolText 'Abfrage ' 'Lookup ') + $Name) `
        -Actual $Reason -Expected (Get-ToolText 'Abfrage läuft' 'lookup runs') -Rating $rating -Note $note
}

function Test-QueryFailed  { param([string]$Name) return ($script:QueryState[$Name] -eq 'Fehler') }
function Test-QueryMissing { param([string]$Name) return $script:QueryState.ContainsKey($Name) }

function Invoke-SafeCommand {
    <#
        Führt ein lesendes Cmdlet aus. Scheitert es, läuft das Audit weiter, und der Bericht
        nennt die ungeprüften Punkte. Fehler werden eingesammelt statt nur abgefangen: Die
        Cmdlets melden sie meist, ohne abzubrechen.
    #>
    param(
        [Parameter(Mandatory=$true)][string]$Name,
        [Parameter(Mandatory=$true)][scriptblock]$Script
    )
    $checks = $script:QueryChecks[$Name]
    if (-not $checks) { $checks = 'die Prüfpunkte zu ' + $Name }
    try {
        $all = @(& $Script 2>&1)
        $errors = @($all | Where-Object { $_ -is [System.Management.Automation.ErrorRecord] })
        if ($errors.Count -gt 0) { throw (($errors | ForEach-Object { $_.Exception.Message }) -join ' / ') }
        return $all
    }
    catch [System.Management.Automation.CommandNotFoundException] {
        $script:QueryState[$Name] = 'Fehlt'
        Add-QueryFinding -Name $Name -Checks $checks -Reason 'Cmdlet nicht vorhanden' -CommandMissing
    }
    catch {
        $script:QueryState[$Name] = 'Fehler'
        Add-QueryFinding -Name $Name -Checks $checks -Reason $_.Exception.Message
    }
    return $null
}

function Resolve-DnsRecord {
    <#
        Fragt einen DNS-Eintrag ab. Gibt es Name oder Eintrag nicht, ist das Ergebnis leer.
        Jede andere Störung (Zeitüberschreitung, Server lehnt ab) gilt als nicht geprüft.
    #>
    param([string]$Name, [string]$Type, [string]$Checks)
    try { return @(Resolve-DnsName -Name $Name -Type $Type -ErrorAction Stop) }
    catch {
        $code = Get-SafeProperty $_.Exception 'NativeErrorCode'
        if ($code -in 9003, 9501) { return $null }
        $script:QueryState['DNS ' + $Type + ' ' + $Name] = 'Fehler'
        Add-QueryFinding -Name ('DNS ' + $Type + ' ' + $Name) -Checks ($Checks + ' für diese Domäne') -Reason $_.Exception.Message
    }
    return $null
}

function Get-TxtRecord {
    <# TXT-Einträge eines Namens, die auf das Muster passen, je Eintrag zusammengesetzt. #>
    param([string]$Name, [string]$Pattern, [string]$Checks)
    foreach ($t in (Resolve-DnsRecord -Name $Name -Type TXT -Checks $Checks)) {
        $strings = Get-SafeProperty $t 'Strings'
        if ($null -ne $strings) {
            $joined = ($strings -join '')
            if ($joined -match $Pattern) { $joined }
        }
    }
}

function Format-RecordList {
    <# Mehrere DNS-Einträge in einer Zeile, nummeriert, damit sichtbar ist, wo einer endet: [1] ... [2] ... #>
    param([string[]]$Records)
    $n = 0
    return (@($Records | ForEach-Object { $n++; '[' + $n + '] ' + $_ }) -join '  ')
}

function Get-SpfEnding {
    <#
        Womit ein SPF-Eintrag endet (RFC 7208): '-all', '~all', '?all', '+all', 'redirect=<Domäne>'
        oder '' (kein Ende). Verglichen werden ganze Terme: include:spf-all.example ist kein all.
        Steht irgendwo ein all, zählt redirect nicht. Ohne Vorzeichen bedeutet all dasselbe wie +all.
    #>
    param([string]$Record)
    $terme = @($Record -split '\s+' | Select-Object -Skip 1)
    foreach ($t in $terme) {
        if ($t -match '^([+?~-]?)all$') { if ($Matches[1]) { return ($Matches[1] + 'all') } else { return '+all' } }
    }
    $weiter = @($terme | Where-Object { $_ -match '^redirect=.' })
    if ($weiter.Count -gt 1) { return 'mehrere redirect' }
    if ($weiter.Count -eq 1) { return $weiter[0].ToLower() }
    return ''
}

function Get-SpfVerdict {
    <# Bewertet die SPF-Einträge einer Domäne und folgt redirect=. $null = Ziel nicht abfragbar, ist dann schon gemeldet. #>
    param([string[]]$Records, [int]$Tiefe = 0)
    $v = { param($Rate, $Actual, $Note) [pscustomobject]@{ Rating = $Rate; Actual = $Actual; Note = $Note } }
    if ($Records.Count -eq 0) { return (& $v 'Kritisch' (Get-ToolText 'kein SPF-Record gefunden' 'no SPF record found') '') }
    if ($Records.Count -gt 1) {
        return (& $v 'Kritisch' ($Records.Count.ToString() + ' SPF-Records: ' + (Format-RecordList $Records)) `
            (Get-ToolText 'Erlaubt ist genau einer. Bei mehreren liefert SPF einen Fehler (permerror) statt eines Ergebnisses. Zu einem Eintrag zusammenfassen.' 'Exactly one is allowed. With several, SPF returns an error (permerror) instead of a result. Consolidate into one record.'))
    }
    $spf = $Records[0]
    $ende = Get-SpfEnding $spf
    switch -Regex ($ende) {
        '^-all$'  { return (& $v 'OK' $spf (Get-ToolText 'Endet auf -all.' 'Ends with -all.')) }
        '^~all$'  { return (& $v 'Verbesserung empfohlen' $spf (Get-ToolText 'Endet auf ~all (Softfail). Vor der Umstellung auf -all prüfen, ob alle legitimen Versandquellen enthalten sind.' 'Ends with ~all (softfail). Before switching to -all, check that all legitimate sending sources are included.')) }
        '^\?all$' { return (& $v 'Verbesserung empfohlen' $spf (Get-ToolText 'Endet auf ?all: Zu fremden Absendern macht der Eintrag keine Aussage. Nur zum Testen gedacht.' 'Ends with ?all: the record makes no statement about foreign senders. Intended only for testing.')) }
        '^\+all$' { return (& $v 'Kritisch' $spf (Get-ToolText 'Endet auf +all (all ohne Vorzeichen bedeutet dasselbe): Jeder Server der Welt gilt als erlaubter Absender.' 'Ends with +all (all without a qualifier means the same): every server in the world counts as an allowed sender.')) }
        '^$'      { return (& $v 'Verbesserung empfohlen' $spf (Get-ToolText 'Am Ende fehlt all oder redirect=. Das wirkt wie ?all: keine Aussage zu fremden Absendern.' 'all or redirect= is missing at the end. This acts like ?all: no statement about foreign senders.')) }
        '^mehrere' { return (& $v 'Kritisch' $spf (Get-ToolText 'redirect= steht mehrfach im Eintrag, SPF liefert dann einen Fehler (permerror).' 'redirect= appears multiple times in the record, SPF then returns an error (permerror).')) }
    }
    $ziel = $ende.Substring(9)
    if ($ziel.Contains('%')) { return (& $v 'Info' $spf (Get-ToolText 'redirect= enthält ein Makro, das Ziel hängt von der Mail ab. Von Hand prüfen.' 'redirect= contains a macro, the target depends on the mail. Check by hand.')) }
    if ($Tiefe -ge 10) { return (& $v 'Kritisch' $spf (Get-ToolText 'Zu viele Weiterverweise mit redirect=, SPF liefert dann einen Fehler (permerror).' 'Too many redirects with redirect=, SPF then returns an error (permerror).')) }
    $dort = @(Get-TxtRecord -Name $ziel -Pattern '^v=spf1( |$)' -Checks 'AUTH-01')
    if (Test-QueryFailed ('DNS TXT ' + $ziel)) { return $null }
    $u = Get-SpfVerdict -Records $dort -Tiefe ($Tiefe + 1)
    if ($null -eq $u) { return $null }
    return (& $v $u.Rating ($spf + ' => ' + $ziel + ': ' + $u.Actual) ((Get-ToolText 'Es gilt der Eintrag von ' 'The record from ') + $ziel + (Get-ToolText ' (redirect=). ' ' applies (redirect=). ') + $u.Note))
}

function Get-DmarcTag {
    <# Wert eines Tags aus einem DMARC-Eintrag in Kleinbuchstaben, '' wenn es fehlt. #>
    param([string]$Record, [string]$Tag)
    foreach ($teil in ($Record -split ';')) {
        if ($teil -match ('^\s*' + $Tag + '\s*=\s*(.*?)\s*$')) { return $Matches[1].ToLower() }
    }
    return ''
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

function Get-RuleForPolicy {
    <#
        Sucht die Regel, die einer Policy zugeordnet ist. Der Name des
        zuständigen Policy-Feldes unterscheidet sich je Policy-Typ.
    #>
    param($Rules, [string]$PolicyName, [string[]]$PolicyProperties)
    if ($null -eq $Rules -or [string]::IsNullOrWhiteSpace($PolicyName)) { return $null }
    foreach ($r in @($Rules)) {
        foreach ($prop in $PolicyProperties) {
            $v = Get-SafeProperty $r $prop
            if ($null -ne $v -and ([string]$v) -eq $PolicyName) { return $r }
        }
    }
    return $null
}

function Set-PolicyContext {
    <#
        Ermittelt, ob eine Policy tatsächlich auf Empfänger angewendet wird,
        und setzt den Kontext für die nachfolgenden Prüfungen.

        Rückgabe: Statustext. Nebenwirkung: setzt $script:CurrentPolicyActive
        und $script:CurrentPolicyStatus.
    #>
    param(
        $Policy,
        $Rules,
        [string[]]$PolicyProperties,
        [switch]$IsDefaultPolicy
    )

    $name = [string](Get-SafeProperty $Policy 'Name')
    if ([string]::IsNullOrWhiteSpace($name)) { $name = [string](Get-SafeProperty $Policy 'Identity') }

    # Von Microsoft verwaltete Preset-Policies: nicht editierbar, per Definition konform
    if (Test-ManagedPolicy $Policy) {
        $script:CurrentPolicyActive = $false
        $script:CurrentPolicyStatus = 'Preset - nicht editierbar'
        return $script:CurrentPolicyStatus
    }

    # Default-Policy: immer wirksam, hat keine Regel
    $isDefault = $IsDefaultPolicy.IsPresent
    if (-not $isDefault) {
        $d = Get-SafeProperty $Policy 'IsDefault'
        if ($d -eq $true) { $isDefault = $true }
        if ($name -eq 'Default' -or $name -match '\(Default\)$') { $isDefault = $true }
    }
    if ($isDefault) {
        $script:CurrentPolicyActive = $true
        $script:CurrentPolicyStatus = 'Default-Policy'
        return $script:CurrentPolicyStatus
    }

    $rule = Get-RuleForPolicy -Rules $Rules -PolicyName $name -PolicyProperties $PolicyProperties

    # Regelabfrage gescheitert: Ob die Policy wirkt, ist offen. Dann zählen die Befunde.
    if (Test-QueryMissing ('Get-' + ($PolicyProperties[0] -replace 'Policy$', 'Rule'))) {
        $script:CurrentPolicyActive = $true
        $script:CurrentPolicyStatus = 'Wirksamkeit nicht prüfbar'
        return $script:CurrentPolicyStatus
    }

    if ($null -eq $rule) {
        $script:CurrentPolicyActive = $false
        $script:CurrentPolicyStatus = 'ohne Regel - wirkt auf niemanden'
        return $script:CurrentPolicyStatus
    }

    # Regelzustand: je nach Cmdlet heißt das Feld State oder Enabled
    $state   = [string](Get-SafeProperty $rule 'State')
    $enabled = Get-SafeProperty $rule 'Enabled'
    $isOff = $false
    if ($state -eq 'Disabled') { $isOff = $true }
    if ($enabled -eq $false)   { $isOff = $true }

    if ($isOff) {
        $script:CurrentPolicyActive = $false
        $script:CurrentPolicyStatus = 'Regel deaktiviert - wirkt auf niemanden'
        return $script:CurrentPolicyStatus
    }

    $prio = Get-SafeProperty $rule 'Priority'
    $script:CurrentPolicyActive = $true
    $script:CurrentPolicyStatus = 'aktiv - Prio ' + $prio
    return $script:CurrentPolicyStatus
}

function Reset-PolicyContext {
    $script:CurrentPolicyActive = $true
    $script:CurrentPolicyStatus = ''
}

function Get-RuleScopeText {
    <# Fasst den Empfängerbereich einer Regel lesbar zusammen. #>
    param($Rule)
    if ($null -eq $Rule) { return (Get-ToolText 'keine Regel' 'no rule') }
    $parts = @()
    foreach ($f in @('SentTo','SentToMemberOf','RecipientDomainIs')) {
        $v = @(Get-SafeProperty $Rule $f | Where-Object { $null -ne $_ -and ([string]$_).Trim() -ne '' })
        if ($v.Count -gt 0) { $parts += ($f + '=' + $v.Count) }
    }
    foreach ($f in @('ExceptIfSentTo','ExceptIfSentToMemberOf','ExceptIfRecipientDomainIs')) {
        $v = @(Get-SafeProperty $Rule $f | Where-Object { $null -ne $_ -and ([string]$_).Trim() -ne '' })
        if ($v.Count -gt 0) { $parts += ((Get-ToolText 'Ausnahme ' 'Exception ') + $f.Replace('ExceptIf','') + '=' + $v.Count) }
    }
    if ($parts.Count -eq 0) { return (Get-ToolText 'alle Empfänger' 'all recipients') }
    return ($parts -join ' + ')
}

function Get-ExoConnection {
    <#
        Liefert eine bestehende, nutzbare Verbindung zurück - oder $null.

        Grundlage ist Get-ConnectionInformation (Modul 3.0.0 oder neuer). Microsoft
        wörtlich: "This cmdlet is required because the Get-PSSession cmdlet in Windows
        PowerShell doesn't return information for REST API connections." Get-PSSession
        ist für REST-Verbindungen also wertlos und wird hier nicht verwendet.

        Unterschieden wird über IsEopSession: $false = Exchange Online,
        $true = Security & Compliance.

        Für State und TokenStatus dokumentiert Microsoft keine Werteliste (nur
        "For example, Connected." bzw. "For example, Active."). Deshalb wird defensiv
        geprüft: ein Objekt gilt als nutzbar, solange es sich nicht nachweislich als
        unbrauchbar zu erkennen gibt.
    #>
    param([switch]$Compliance)

    if ($null -eq (Get-Command Get-ConnectionInformation -ErrorAction SilentlyContinue)) {
        return $null   # Modul älter als 3.0.0 - Erkennung nicht möglich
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

        # Abgelaufenes Token aussortieren, falls der Zeitstempel lesbar ist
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
    $upn  = [string](Get-SafeProperty $Connection 'UserPrincipalName')
    $tid  = [string](Get-SafeProperty $Connection 'TenantID')
    Write-Info ($Label + ': ' + $script:Organisation)
    if (-not [string]::IsNullOrWhiteSpace($upn)) { Write-Info ((Get-ToolText '  Angemeldet als : ' '  Signed in as   : ') + $upn) }
    if (-not [string]::IsNullOrWhiteSpace($tid)) { Write-Info ('  Tenant-ID      : ' + $tid) }
}

function Confirm-ExpectedAccount {
    <#
        Warnt, wenn eine bestehende Verbindung unter einem anderen Konto läuft als
        über -UserPrincipalName angegeben. Beim Arbeiten mit mehreren Kundentenants
        ist das der häufigste und teuerste Irrtum.
    #>
    param($Connection, [string]$Expected)
    if ($null -eq $Connection -or [string]::IsNullOrWhiteSpace($Expected)) { return $true }
    $upn = [string](Get-SafeProperty $Connection 'UserPrincipalName')
    if ([string]::IsNullOrWhiteSpace($upn)) { return $true }
    if ($upn -eq $Expected) { return $true }
    Write-Host ''
    Write-Warning ((Get-ToolText 'Die bestehende Verbindung läuft unter ' 'The existing connection runs as ') + $upn + (Get-ToolText ', angegeben war ' ', but ') + $Expected + (Get-ToolText '.' ' was specified.'))
    Write-Warning (Get-ToolText 'Prüfe, ob du im richtigen Tenant arbeitest. Mit -ForceNewConnection wird neu angemeldet.' 'Check that you are working in the right tenant. -ForceNewConnection signs in again.')
    Write-Host ''
    return $false
}

$script:MinimumExoModuleVersion = '3.6.0'

function Initialize-ExoModule {
    <# Modulprüfung samt Mindestversion, TLS 1.2 für PowerShell 5.1 und Import. #>
    $module = Install-ToolModule -Name ExchangeOnlineManagement -MinimumVersion $script:MinimumExoModuleVersion
    Write-Info ((Get-ToolText 'Modulversion   : ' 'Module version : ') + $module.Version.ToString() + (Get-ToolText ' (mindestens ' ' (minimum ') + $script:MinimumExoModuleVersion + ')')
    try {
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    } catch { }
    Import-Module ExchangeOnlineManagement -MinimumVersion $script:MinimumExoModuleVersion -ErrorAction Stop
    return $module
}

function Test-OutputFolder {
    <# Legt den Zielordner an und schreibt zur Probe. Gibt bei einem Fehler den Hinweis zurück, sonst nichts. #>
    param([string]$Path)
    try {
        $voll = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
        $null = [IO.Directory]::CreateDirectory($voll)
        $probe = Join-Path $voll ('probe-' + [guid]::NewGuid().ToString('N') + '.tmp')
        [IO.File]::WriteAllText($probe, 'x'); [IO.File]::Delete($probe)
    } catch { return ((Get-ToolText 'In diesen Ordner lässt sich nicht schreiben: ' 'This folder cannot be written to: ') + $Path + ' (' + $_.Exception.GetBaseException().Message + ')') }
}

# ===================================================================================
#  Verbindung
# ===================================================================================

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'EOP/MDO-Prüfung' 'EOP/MDO audit') + "  -  $script:BlogUrl" } catch { }

Write-Host ''
Write-Host '=============================================================' -ForegroundColor White
Write-Host (Get-ToolText ' EOP / Microsoft Defender for Office 365 - Audit (nur lesend)' ' EOP / Microsoft Defender for Office 365 - audit (read-only)') -ForegroundColor White
Write-Host '=============================================================' -ForegroundColor White
if ($CustomerName) { Write-Host ((Get-ToolText ' Kunde  : ' ' Customer: ') + $CustomerName) }
Write-Host ((Get-ToolText ' Datum  : ' ' Date   : ') + (Get-Date -Format 'dd.MM.yyyy HH:mm'))
Write-Host (' PS     : ' + $PSVersionTable.PSVersion.ToString())

# Ohne Parameter fragt das Skript nach dem Verbinden Name, Zielordner und Sicherung ab.
$script:Fragen = $PSBoundParameters.Count -eq 0 -and (Test-ToolInteractive)
if (-not $script:Fragen) {
    # Vor den Abfragen prüfen: Sonst wäre bei gesperrtem Ordner der ganze Lauf umsonst.
    $problem = Test-OutputFolder $OutputFolder
    if ($problem) { throw $problem }
}

Write-Step (Get-ToolText 'Verbindung zu Exchange Online' 'Connecting to Exchange Online')

$script:ConnectionWasReused = $false

if ($ForceNewConnection -and -not $SkipConnect) {
    Write-Info (Get-ToolText 'ForceNewConnection: bestehende Verbindungen werden getrennt.' 'ForceNewConnection: existing connections are disconnected.')
    try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
}

$existing = Get-ExoConnection

if ($null -ne $existing) {
    Write-Info (Get-ToolText 'Bestehende Verbindung gefunden - sie wird weiterverwendet.' 'Existing connection found - it is reused.')
    Write-ConnectionSummary -Connection $existing -Label (Get-ToolText 'Organisation  ' 'Organization  ')
    $null = Confirm-ExpectedAccount -Connection $existing -Expected $UserPrincipalName
    $script:ConnectionWasReused = $true
    if ($script:Fragen -and -not (Read-ToolYesNo -Prompt (Get-ToolText '   Diese Organisation prüfen?' '   Audit this organization?') -DefaultYes)) {
        try { Disconnect-ExchangeOnline -Confirm:$false -ErrorAction SilentlyContinue } catch { }
        $existing = $null
        $script:ConnectionWasReused = $false
    }
}

if ($null -ne $existing) { }
elseif ($SkipConnect) {
    Write-Warning (Get-ToolText 'Keine bestehende Verbindung gefunden, und -SkipConnect verhindert den Verbindungsaufbau.' 'No existing connection found, and -SkipConnect prevents establishing one.')
    Write-Warning (Get-ToolText 'Die Prüfungen werden weitgehend leer ausfallen. Skript ohne -SkipConnect erneut ausführen.' 'The checks will come out largely empty. Run the script again without -SkipConnect.')
}
else {
    try {
        $null = Initialize-ExoModule
        Write-Info (Get-ToolText 'Keine bestehende Verbindung - es wird eine neue aufgebaut.' 'No existing connection - a new one is established.')
        if ([string]::IsNullOrWhiteSpace($UserPrincipalName)) {
            Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
        } else {
            Connect-ExchangeOnline -UserPrincipalName $UserPrincipalName -ShowBanner:$false -ErrorAction Stop
        }
    }
    catch {
        Write-Host ((Get-ToolText '   Abbruch: ' '   Aborted: ') + $_.Exception.Message) -ForegroundColor Red
        Wait-ToolWindow
        throw
    }
    $existing = Get-ExoConnection
    Write-ConnectionSummary -Connection $existing -Label (Get-ToolText 'Verbunden mit ' 'Connected to   ')
}

if ([string]::IsNullOrWhiteSpace($CustomerName)) {
    $CustomerName = if ($null -ne $existing) { $script:Organisation } else { Get-ToolText 'unbekannt' 'unknown' }
}
if ($script:Fragen) {
    Write-Host ''
    $CustomerName = Read-ToolValue -Prompt (Get-ToolText 'Name im Bericht' 'Name in the report') -Default $CustomerName -ParameterName 'CustomerName'
    $OutputFolder = Read-ToolValue -Prompt (Get-ToolText 'Zielordner' 'Output folder') -Default (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'EOP-Audit') `
        -Check { param($v) Test-OutputFolder $v } -ParameterName 'OutputFolder'
    $ExportJson = Read-ToolYesNo -Prompt (Get-ToolText 'Einstellungen zusätzlich als JSON sichern (Grundlage zum Zurücksetzen)?' 'Also back up the settings as JSON (basis for rolling back)?') -DefaultYes
}
# Relative Angaben gelten ab dem PowerShell-Ort, nicht ab dem Arbeitsverzeichnis von .NET.
$OutputFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)

if ($IncludeProtectionAlerts) {
    $existingIpps = Get-ExoConnection -Compliance
    if ($null -ne $existingIpps) {
        Write-Info (Get-ToolText 'Bestehende Security-&-Compliance-Verbindung gefunden - sie wird weiterverwendet.' 'Existing Security & Compliance connection found - it is reused.')
    }
    elseif ($SkipConnect) {
        Write-Warning (Get-ToolText 'Keine Security-&-Compliance-Verbindung vorhanden - Alert Policies werden übersprungen.' 'No Security & Compliance connection present - alert policies are skipped.')
        $IncludeProtectionAlerts = $false
    }
    else {
        Write-Info (Get-ToolText 'Zweite Verbindung für Alert Policies (Security & Compliance) ...' 'Second connection for alert policies (Security & Compliance) ...')
        try {
            if ([string]::IsNullOrWhiteSpace($UserPrincipalName)) {
                Connect-IPPSSession -ErrorAction Stop
            } else {
                Connect-IPPSSession -UserPrincipalName $UserPrincipalName -ErrorAction Stop
            }
        }
        catch {
            Write-Warning ((Get-ToolText 'Connect-IPPSSession fehlgeschlagen: ' 'Connect-IPPSSession failed: ') + $_.Exception.Message)
            $IncludeProtectionAlerts = $false
        }
    }
}

# ===================================================================================
#  Tenant-Basisdaten
# ===================================================================================

Write-Step (Get-ToolText 'Tenant-Basisdaten' 'Tenant base data')

$acceptedDomains = Invoke-SafeCommand 'Get-AcceptedDomain' { Get-AcceptedDomain }
if ($null -ne $acceptedDomains) {
    $script:RawData['AcceptedDomains'] = $acceptedDomains
    $domList = @()
    foreach ($d in $acceptedDomains) { $domList += $d.DomainName }
    Write-Info ((Get-ToolText 'Akzeptierte Domänen: ' 'Accepted domains: ') + ($domList -join ', '))
    Add-Finding -Id 'INFO-01' -Category 'Tenant' -Check (Get-ToolText 'Akzeptierte Domänen' 'Accepted domains') `
        -Actual $domList -Rating 'Info'
}

# ===================================================================================
#  Policy-Inventar: welche Policies existieren, welche Regel gehört dazu,
#  und wirkt die Policy überhaupt auf jemanden?
# ===================================================================================

Write-Step (Get-ToolText 'Policy-Inventar' 'Policy inventory')

$script:Rules = @{}
$script:Rules['HostedContentFilter']     = Invoke-SafeCommand 'Get-HostedContentFilterRule'     { Get-HostedContentFilterRule }
$script:Rules['AntiPhish']               = Invoke-SafeCommand 'Get-AntiPhishRule'               { Get-AntiPhishRule }
$script:Rules['MalwareFilter']           = Invoke-SafeCommand 'Get-MalwareFilterRule'           { Get-MalwareFilterRule }
$script:Rules['SafeLinks']               = Invoke-SafeCommand 'Get-SafeLinksRule'               { Get-SafeLinksRule }
$script:Rules['SafeAttachment']          = Invoke-SafeCommand 'Get-SafeAttachmentRule'          { Get-SafeAttachmentRule }
$script:Rules['HostedOutboundSpamFilter']= Invoke-SafeCommand 'Get-HostedOutboundSpamFilterRule'{ Get-HostedOutboundSpamFilterRule }
foreach ($k in @($script:Rules.Keys)) { $script:RawData[$k + 'Rule'] = $script:Rules[$k] }

# Policy-Eigenschaft, über die eine Regel auf ihre Policy zeigt (je Cmdlet anders benannt)
$script:RuleProps = @{
    'HostedContentFilter'      = @('HostedContentFilterPolicy')
    'AntiPhish'                = @('AntiPhishPolicy')
    'MalwareFilter'            = @('MalwareFilterPolicy')
    'SafeLinks'                = @('SafeLinksPolicy')
    'SafeAttachment'           = @('SafeAttachmentPolicy')
    'HostedOutboundSpamFilter' = @('HostedOutboundSpamFilterPolicy')
}

function Write-PolicyInventory {
    <# Listet alle Policies eines Typs mit Regelzuordnung und Wirksamkeit auf. #>
    param(
        [string]$Id,
        [string]$Label,
        $Policies,
        [string]$RuleKey,
        [switch]$DefaultByName
    )

    if (Test-QueryFailed ('Get-' + $RuleKey + 'Policy')) { return }
    if ($null -eq $Policies) {
        Add-Finding -Id $Id -Category (Get-ToolText 'Policy-Inventar' 'Policy inventory') -Check ($Label + (Get-ToolText ': vorhandene Policies' ': existing policies')) `
            -Actual (Get-ToolText 'nicht verfügbar' 'not available') -Expected (Get-ToolText 'mindestens die Default-Policy' 'at least the default policy') -Rating 'n.a.'
        return
    }

    $rules = $null
    if ($script:Rules.ContainsKey($RuleKey)) { $rules = $script:Rules[$RuleKey] }
    $props = @('Policy')
    if ($script:RuleProps.ContainsKey($RuleKey)) { $props = $script:RuleProps[$RuleKey] }

    $lines = @()
    $aktiv = 0; $inaktiv = 0; $preset = 0; $offen = 0
    foreach ($p in @($Policies)) {
        $name = [string](Get-SafeProperty $p 'Name')
        if ([string]::IsNullOrWhiteSpace($name)) { $name = [string](Get-SafeProperty $p 'Identity') }

        $isDef = $false
        if ($DefaultByName.IsPresent -and $name -eq 'Default') { $isDef = $true }

        $status = Set-PolicyContext -Policy $p -Rules $rules -PolicyProperties $props -IsDefaultPolicy:$isDef
        $rule   = Get-RuleForPolicy -Rules $rules -PolicyName $name -PolicyProperties $props
        $scope  = Get-RuleScopeText $rule

        if     ($status -like 'Preset*')   { $preset++ }
        elseif ($status -eq 'Wirksamkeit nicht prüfbar') { $offen++; $scope = Get-ToolText 'unbekannt' 'unknown' }
        elseif ($script:CurrentPolicyActive) { $aktiv++ }
        else                                 { $inaktiv++ }

        $lines += ('{0}  [{1}]  Scope: {2}' -f $name, $status, $scope)
    }
    Reset-PolicyContext

    $summary = ((Get-ToolText '{0} Policies: {1} wirksam, {2} ohne Wirkung, {3} Preset' '{0} policies: {1} effective, {2} without effect, {3} preset') -f @($Policies).Count, $aktiv, $inaktiv, $preset)
    if ($offen -gt 0) { $summary += ((Get-ToolText ', {0} nicht prüfbar' ', {0} not checkable') -f $offen) }
    Write-Info ($Label + ': ' + $summary)

    $rate = 'Info'
    if ($inaktiv -gt 0) { $rate = 'Verbesserung empfohlen' }

    Add-Finding -Id $Id -Category (Get-ToolText 'Policy-Inventar' 'Policy inventory') -Check ($Label + (Get-ToolText ': vorhandene Policies' ': existing policies')) `
        -Actual $lines -Expected (Get-ToolText 'jede Policy hat eine aktive Regel oder ist bewusst stillgelegt' 'every policy has an active rule or is deliberately disabled') -Rating $rate `
        -Note ($summary + (Get-ToolText '. Policies ohne Regel sind im Defender-Portal unsichtbar und wirken auf niemanden - sie werden im Audit nur berichtet, nicht bemängelt.' '. Policies without a rule are invisible in the Defender portal and affect no one - the audit only reports them, it doesn''t flag them.'))
}

# ===================================================================================
#  PRE  Preset Security Policies
# ===================================================================================

Write-Step 'PRE  Preset Security Policies'

$eopRules = Invoke-SafeCommand 'Get-EOPProtectionPolicyRule' { Get-EOPProtectionPolicyRule }
$atpRules = Invoke-SafeCommand 'Get-ATPProtectionPolicyRule' { Get-ATPProtectionPolicyRule }
$script:RawData['EOPProtectionPolicyRule'] = $eopRules
$script:RawData['ATPProtectionPolicyRule'] = $atpRules

$eopStates = @()
if ($null -ne $eopRules) {
    foreach ($r in $eopRules) { $eopStates += ('{0} = {1}' -f $r.Name, $r.State) }
}
if ($eopStates.Count -eq 0) { $eopStates = @(Get-ToolText 'keine Preset-Regeln vorhanden' 'no preset rules present') }

$atpStates = @()
if ($null -ne $atpRules) {
    foreach ($r in $atpRules) { $atpStates += ('{0} = {1}' -f $r.Name, $r.State) }
}
if ($atpStates.Count -eq 0) { $atpStates = @(Get-ToolText 'keine Preset-Regeln vorhanden (oder kein Defender)' 'no preset rules present (or no Defender)') }

if (-not (Test-QueryMissing 'Get-EOPProtectionPolicyRule')) {
Add-Finding -Id 'PRE-01' -Category 'Preset Security Policies' `
    -Check (Get-ToolText 'Preset-Status EOP-Teil (Standard / Strict)' 'Preset status EOP part (Standard / Strict)') -Actual $eopStates `
    -Expected (Get-ToolText 'Bewusste Entscheidung: Preset ODER Custom-Policies' 'deliberate decision: preset OR custom policies') -Rating 'Info' `
    -Note (Get-ToolText 'EOP-Teil und MDO-Teil werden getrennt aktiviert. Ein Preset kann halb aktiv sein.' 'The EOP part and the MDO part are enabled separately. A preset can be half active.')
}

if (-not (Test-QueryMissing 'Get-ATPProtectionPolicyRule')) {
Add-Finding -Id 'PRE-01b' -Category 'Preset Security Policies' `
    -Check (Get-ToolText 'Preset-Status MDO-Teil (Standard / Strict)' 'Preset status MDO part (Standard / Strict)') -Actual $atpStates `
    -Expected (Get-ToolText 'Bewusste Entscheidung' 'deliberate decision') -Rating 'Info'
}

$builtIn = Invoke-SafeCommand 'Get-ATPBuiltInProtectionRule' { Get-ATPBuiltInProtectionRule }
$script:RawData['ATPBuiltInProtectionRule'] = $builtIn
if ($null -ne $builtIn) {
    $ex = @()
    $exDom  = Get-SafeProperty $builtIn 'ExceptIfRecipientDomainIs'
    $exTo   = Get-SafeProperty $builtIn 'ExceptIfSentTo'
    $exGrp  = Get-SafeProperty $builtIn 'ExceptIfSentToMemberOf'
    if ($null -ne $exDom -and @($exDom).Count -gt 0) { $ex += ((Get-ToolText 'Domänen: ' 'Domains: ') + (@($exDom) -join ', ')) }
    if ($null -ne $exTo  -and @($exTo).Count  -gt 0) { $ex += ((Get-ToolText 'Empfänger: ' 'Recipients: ') + @($exTo).Count) }
    if ($null -ne $exGrp -and @($exGrp).Count -gt 0) { $ex += ((Get-ToolText 'Gruppen: ' 'Groups: ') + @($exGrp).Count) }

    if ($ex.Count -eq 0) {
        Add-Finding -Id 'PRE-02' -Category 'Preset Security Policies' `
            -Check (Get-ToolText 'Built-in protection ohne Ausnahmen' 'Built-in protection without exceptions') -Actual (Get-ToolText 'keine Ausnahmen' 'no exceptions') `
            -Expected (Get-ToolText 'keine Ausnahmen' 'no exceptions') -Rating 'OK'
    } else {
        $rate = 'Verbesserung empfohlen'
        if ($null -ne $acceptedDomains -and $null -ne $exDom) {
            if (@($exDom).Count -ge @($acceptedDomains).Count) { $rate = 'Kritisch' }
        }
        Add-Finding -Id 'PRE-02' -Category 'Preset Security Policies' `
            -Check (Get-ToolText 'Built-in protection ohne Ausnahmen' 'Built-in protection without exceptions') -Actual $ex `
            -Expected (Get-ToolText 'keine Ausnahmen' 'no exceptions') -Rating $rate `
            -Note (Get-ToolText 'Sind alle Accepted Domains ausgenommen, ist Safe Links / Safe Attachments per Built-in abgeschaltet.' 'If all accepted domains are excluded, Safe Links / Safe Attachments is switched off at the built-in level.')
    }
}

# ===================================================================================
#  ASI / ASF  Anti-Spam inbound
# ===================================================================================

Write-Step (Get-ToolText 'ASI / ASF  Anti-Spam eingehend' 'ASI / ASF  Anti-spam inbound')

$contentPolicies = Invoke-SafeCommand 'Get-HostedContentFilterPolicy' { Get-HostedContentFilterPolicy }
$script:RawData['HostedContentFilterPolicy'] = $contentPolicies

Write-PolicyInventory -Id 'INV-ASI' -Label 'Anti-Spam inbound' -Policies $contentPolicies -RuleKey 'HostedContentFilter' -DefaultByName

if ($null -ne $contentPolicies) {
    foreach ($p in $contentPolicies) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['HostedContentFilter'] `
                    -PolicyProperties $script:RuleProps['HostedContentFilter'] -IsDefaultPolicy:($n -eq 'Default')

        Test-Value -Id 'ASI-01' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Bulk-Schwellwert (BulkThreshold)' 'Bulk threshold (BulkThreshold)') `
            -Scope $n -Actual (Get-SafeProperty $p 'BulkThreshold') -Accept @('6','5') `
            -ExpectedText (Get-ToolText '6 (MS Standard) oder 5 (MS Strict)' '6 (MS Standard) or 5 (MS Strict)') `
            -Note (Get-ToolText 'Default ist 7, das Preset Standard von Microsoft setzt 6.' 'Default is 7, the Standard preset from Microsoft sets 6.')

        Test-Value -Id 'ASI-02' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Aktion bei Spam' 'Action on spam') `
            -Scope $n -Actual (Get-SafeProperty $p 'SpamAction') -Accept @('MoveToJmf','Quarantine') `
            -ExpectedText (Get-ToolText 'MoveToJmf oder Quarantine' 'MoveToJmf or Quarantine')

        Test-Value -Id 'ASI-03' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Aktion bei High Confidence Spam' 'Action on high confidence spam') `
            -Scope $n -Actual (Get-SafeProperty $p 'HighConfidenceSpamAction') -Accept @('Quarantine') `
            -ExpectedText 'Quarantine' -FailRating 'Verbesserung empfohlen' `
            -Note (Get-ToolText 'Default ist MoveToJmf. Beide Presets setzen Quarantine.' 'Default is MoveToJmf. Both presets set Quarantine.')

        Test-Value -Id 'ASI-04' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Aktion bei Phishing' 'Action on phishing') `
            -Scope $n -Actual (Get-SafeProperty $p 'PhishSpamAction') -Accept @('Quarantine') `
            -ExpectedText 'Quarantine' -FailRating 'Kritisch' `
            -Note (Get-ToolText 'Steht dies auf MoveToJmf, landet erkanntes Phishing im Junk-Ordner des Nutzers und ist dort anklickbar.' 'If this is set to MoveToJmf, detected phishing lands in the user''s Junk folder and is clickable there.')

        Test-Value -Id 'ASI-05' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Aktion bei High Confidence Phishing' 'Action on high confidence phishing') `
            -Scope $n -Actual (Get-SafeProperty $p 'HighConfidencePhishAction') -Accept @('Quarantine') `
            -ExpectedText 'Quarantine' -FailRating 'Kritisch'

        Test-Value -Id 'ASI-05b' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Quarantäne-Policy für High Confidence Phishing' 'Quarantine policy for high confidence phishing') `
            -Scope $n -Actual (Get-SafeProperty $p 'HighConfidencePhishQuarantineTag') -Accept @('AdminOnlyAccessPolicy') `
            -ExpectedText 'AdminOnlyAccessPolicy' -FailRating 'Kritisch'

        Test-Value -Id 'ASI-06' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Aktion bei Bulk' 'Action on bulk') `
            -Scope $n -Actual (Get-SafeProperty $p 'BulkSpamAction') -Accept @('MoveToJmf','Quarantine') `
            -ExpectedText (Get-ToolText 'MoveToJmf oder Quarantine' 'MoveToJmf or Quarantine')

        Test-Value -Id 'ASI-06b' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Bulk-Filterung aktiv (MarkAsSpamBulkMail)' 'Bulk filtering active (MarkAsSpamBulkMail)') `
            -Scope $n -Actual (Get-SafeProperty $p 'MarkAsSpamBulkMail') -Accept @('On') `
            -ExpectedText 'On' -FailRating 'Kritisch' `
            -Note (Get-ToolText 'Steht dies auf Off, ist die BCL-Schwelle wirkungslos.' 'If this is Off, the BCL threshold has no effect.')

        Test-Value -Id 'ASI-07' -Category 'Anti-Spam inbound' -Check 'Spam Safety Tips' `
            -Scope $n -Actual (Get-SafeProperty $p 'InlineSafetyTipsEnabled') -Accept @('True') `
            -ExpectedText 'True'

        Test-Value -Id 'ASI-08a' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'ZAP für Spam' 'ZAP for spam') `
            -Scope $n -Actual (Get-SafeProperty $p 'SpamZapEnabled') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch'

        Test-Value -Id 'ASI-08b' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'ZAP für Phishing' 'ZAP for phishing') `
            -Scope $n -Actual (Get-SafeProperty $p 'PhishZapEnabled') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch'

        Test-Value -Id 'ASI-09' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Quarantäne-Aufbewahrung (Tage)' 'Quarantine retention (days)') `
            -Scope $n -Actual (Get-SafeProperty $p 'QuarantineRetentionPeriod') -Accept @('30') `
            -ExpectedText (Get-ToolText '30 (Maximum)' '30 (maximum)') `
            -Note (Get-ToolText 'Default ist 15. Bei 15 Tagen findet ein Nutzer nach dem Urlaub nichts mehr vor.' 'Default is 15. With 15 days a user returning from vacation finds nothing left.')

        # Allow-Listen
        $allowSenders = @(Get-SafeProperty $p 'AllowedSenders')
        $allowDomains = @(Get-SafeProperty $p 'AllowedSenderDomains')
        $cntA = 0
        if ($null -ne $allowSenders) { $cntA += $allowSenders.Count }
        $cntD = 0
        if ($null -ne $allowDomains) { $cntD += $allowDomains.Count }

        $rate = 'OK'
        if ($cntD -gt 0) { $rate = 'Kritisch' }
        elseif ($cntA -gt 0) { $rate = 'Verbesserung empfohlen' }

        Add-Finding -Id 'ASI-10' -Category 'Anti-Spam inbound' `
            -Check (Get-ToolText 'Allow-Listen in der Anti-Spam-Policy' 'Allow lists in the anti-spam policy') -Scope $n `
            -Actual ((Get-ToolText 'Absender: ' 'Senders: ') + $cntA + (Get-ToolText ', Domänen: ' ', domains: ') + $cntD) -Expected (Get-ToolText 'beide leer' 'both empty') -Rating $rate `
            -Note (Get-ToolText 'AllowedSenderDomains setzt SCL -1 und überspringt die komplette Spam- und Phishing-Filterung. Ausnahmen gehören in die Tenant Allow/Block List.' 'AllowedSenderDomains sets SCL -1 and skips the entire spam and phishing filtering. Exceptions belong in the Tenant Allow/Block List.')

        Test-Value -Id 'ASI-11a' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Sprachfilter' 'Language filter') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableLanguageBlockList') -Accept @('False') `
            -ExpectedText (Get-ToolText 'False (kein Preset aktiviert ihn)' 'False (no preset enables it)')

        Test-Value -Id 'ASI-11b' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Länderfilter' 'Country filter') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableRegionBlockList') -Accept @('False') `
            -ExpectedText (Get-ToolText 'False (kein Preset aktiviert ihn)' 'False (no preset enables it)')

        Add-Finding -Id 'ASI-12' -Category 'Anti-Spam inbound' -Check (Get-ToolText 'Filterung interner Nachrichten' 'Filtering of internal messages') `
            -Scope $n -Actual (Get-SafeProperty $p 'IntraOrgFilterState') `
            -Expected 'Default (= High Confidence Phishing)' -Rating 'Info'

        # ---- ASF -------------------------------------------------------------
        $asfIncrease = @(
            'IncreaseScoreWithImageLinks','IncreaseScoreWithNumericIps',
            'IncreaseScoreWithRedirectToOtherPort','IncreaseScoreWithBizOrInfoUrls'
        )
        $asfMark = @(
            'MarkAsSpamEmptyMessages','MarkAsSpamEmbedTagsInHtml','MarkAsSpamJavaScriptInHtml',
            'MarkAsSpamFormTagsInHtml','MarkAsSpamFramesInHtml','MarkAsSpamWebBugsInHtml',
            'MarkAsSpamObjectTagsInHtml','MarkAsSpamSensitiveWordList'
        )

        $onIncrease = @()
        foreach ($a in $asfIncrease) {
            $v = Get-SafeProperty $p $a
            if ($null -ne $v -and [string]$v -ne 'Off') { $onIncrease += ($a + ' = ' + $v) }
        }
        $rate = 'OK'
        if ($onIncrease.Count -gt 0) { $rate = 'Verbesserung empfohlen' }
        $val = Get-ToolText 'alle Off' 'all Off'
        if ($onIncrease.Count -gt 0) { $val = $onIncrease }
        Add-Finding -Id 'ASF-01' -Category 'Advanced Spam Filter (ASF)' `
            -Check (Get-ToolText 'ASF Score-Erhöher' 'ASF score raisers') -Scope $n -Actual $val -Expected (Get-ToolText 'alle Off' 'all Off') -Rating $rate `
            -Note (Get-ToolText 'ASF-Treffer können nicht als False Positive an Microsoft gemeldet werden.' 'ASF hits cannot be reported to Microsoft as false positives.')

        $onMark = @()
        foreach ($a in $asfMark) {
            $v = Get-SafeProperty $p $a
            if ($null -ne $v -and [string]$v -ne 'Off') { $onMark += ($a + ' = ' + $v) }
        }
        $rate = 'OK'
        if ($onMark.Count -gt 0) { $rate = 'Verbesserung empfohlen' }
        $val = Get-ToolText 'alle Off' 'all Off'
        if ($onMark.Count -gt 0) { $val = $onMark }
        Add-Finding -Id 'ASF-02' -Category 'Advanced Spam Filter (ASF)' `
            -Check (Get-ToolText 'ASF Klassifizierung als Spam' 'ASF classification as spam') -Scope $n -Actual $val -Expected (Get-ToolText 'alle Off' 'all Off') -Rating $rate `
            -Note (Get-ToolText 'Diese Treffer setzen SCL 9. Newsletter mit Tracking-Pixel oder Formular sind damit High Confidence Spam.' 'These hits set SCL 9. Newsletters with a tracking pixel or form thus become high confidence spam.')

        Test-Value -Id 'ASF-03' -Category 'Advanced Spam Filter (ASF)' -Check (Get-ToolText 'SPF Hard Fail als Spam-Kriterium' 'SPF Hard Fail as a spam criterion') `
            -Scope $n -Actual (Get-SafeProperty $p 'MarkAsSpamSpfRecordHardFail') -Accept @('Off') `
            -ExpectedText 'Off' `
            -Note 'Microsoft: "No. This ASF setting is no longer required."'

        Test-Value -Id 'ASF-04a' -Category 'Advanced Spam Filter (ASF)' -Check 'Sender ID Hard Fail' `
            -Scope $n -Actual (Get-SafeProperty $p 'MarkAsSpamFromAddressAuthFail') -Accept @('Off') `
            -ExpectedText 'Off'

        Test-Value -Id 'ASF-04b' -Category 'Advanced Spam Filter (ASF)' -Check 'NDR Backscatter' `
            -Scope $n -Actual (Get-SafeProperty $p 'MarkAsSpamNdrBackscatter') -Accept @('Off') `
            -ExpectedText 'Off'

        Test-Value -Id 'ASF-05' -Category 'Advanced Spam Filter (ASF)' -Check (Get-ToolText 'ASF Test-Modus' 'ASF test mode') `
            -Scope $n -Actual (Get-SafeProperty $p 'TestModeAction') -Accept @('None') `
            -ExpectedText 'None'
    }
    Reset-PolicyContext
}

# ===================================================================================
#  CF  Connection Filter
# ===================================================================================

Write-Step 'CF  Connection Filter'

$connFilter = Invoke-SafeCommand 'Get-HostedConnectionFilterPolicy' { Get-HostedConnectionFilterPolicy -Identity Default }
$script:RawData['HostedConnectionFilterPolicy'] = $connFilter

if ($null -ne $connFilter) {
    $ipAllow = @(Get-SafeProperty $connFilter 'IPAllowList')
    $ipBlock = @(Get-SafeProperty $connFilter 'IPBlockList')

    $cnt = 0
    if ($null -ne $ipAllow) { $cnt = $ipAllow.Count }
    $rate = 'OK'
    if ($cnt -gt 0) { $rate = 'Verbesserung empfohlen' }
    $val = Get-ToolText '<leer>' '<empty>'
    if ($cnt -gt 0) { $val = $ipAllow }
    Add-Finding -Id 'CF-01' -Category 'Connection Filter' -Check 'IP Allow List' `
        -Scope 'Default' -Actual $val -Expected (Get-ToolText 'leer' 'empty') -Rating $rate `
        -Note (Get-ToolText 'Setzt SCL -1: Spam-, Phishing-, Bulk- und Spoof-Prüfung werden übersprungen. Jeden Eintrag einzeln begründen.' 'Sets SCL -1: spam, phishing, bulk and spoof checks are skipped. Justify every entry individually.')

    $cntB = 0
    if ($null -ne $ipBlock) { $cntB = $ipBlock.Count }
    Add-Finding -Id 'CF-02' -Category 'Connection Filter' -Check 'IP Block List' `
        -Scope 'Default' -Actual ($cntB.ToString() + (Get-ToolText ' Einträge' ' entries')) -Expected (Get-ToolText 'nach Bedarf' 'as needed') -Rating 'Info' `
        -Note (Get-ToolText 'Blockierte Nachrichten erscheinen NICHT im Message Trace.' 'Blocked messages do NOT appear in the message trace.')

    Test-Value -Id 'CF-03' -Category 'Connection Filter' -Check 'Safe List' `
        -Scope 'Default' -Actual (Get-SafeProperty $connFilter 'EnableSafeList') -Accept @('False') `
        -ExpectedText 'False'
}

# ===================================================================================
#  ASO  Anti-Spam outbound
# ===================================================================================

Write-Step (Get-ToolText 'ASO  Anti-Spam ausgehend' 'ASO  Anti-spam outbound')

$outPolicies = Invoke-SafeCommand 'Get-HostedOutboundSpamFilterPolicy' { Get-HostedOutboundSpamFilterPolicy }
$script:RawData['HostedOutboundSpamFilterPolicy'] = $outPolicies

Write-PolicyInventory -Id 'INV-ASO' -Label 'Anti-Spam outbound' -Policies $outPolicies -RuleKey 'HostedOutboundSpamFilter' -DefaultByName

if ($null -ne $outPolicies) {
    foreach ($p in $outPolicies) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['HostedOutboundSpamFilter'] `
                    -PolicyProperties $script:RuleProps['HostedOutboundSpamFilter'] -IsDefaultPolicy:($n -eq 'Default')

        Add-Finding -Id 'ASO-02' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Empfänger-Limits' 'Recipient limits') -Scope $n `
            -Actual ((Get-ToolText 'extern/h: ' 'external/h: ') + (Get-SafeProperty $p 'RecipientLimitExternalPerHour') +
                     (Get-ToolText ', intern/h: ' ', internal/h: ') + (Get-SafeProperty $p 'RecipientLimitInternalPerHour') +
                     (Get-ToolText ', pro Tag: ' ', per day: ')  + (Get-SafeProperty $p 'RecipientLimitPerDay')) `
            -Expected '500 / 1000 / 1000 (MS Standard)' -Rating 'Info' `
            -Note (Get-ToolText '0 bedeutet: Service-Defaults. Vor dem Absenken das tatsächliche Spitzenvolumen messen.' '0 means: service defaults. Measure the actual peak volume before lowering it.')

        Test-Value -Id 'ASO-03' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Aktion bei Limitüberschreitung' 'Action on limit exceeded') `
            -Scope $n -Actual (Get-SafeProperty $p 'ActionWhenThresholdReached') -Accept @('BlockUser') `
            -ExpectedText 'BlockUser' `
            -Note (Get-ToolText 'Beide Presets setzen BlockUser. Alert allein stoppt ein kompromittiertes Konto nicht.' 'Both presets set BlockUser. An alert alone doesn''t stop a compromised account.')

        $forwarding = Get-SafeProperty $p 'AutoForwardingMode'
        $forwardingRating = 'Kritisch'
        if ("$forwarding" -eq 'Automatic') { $forwardingRating = 'Verbesserung empfohlen' }
        Test-Value -Id 'ASO-04' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Automatische externe Weiterleitungen' 'Automatic external forwarding') `
            -Scope $n -Actual $forwarding -Accept @('Off') `
            -ExpectedText 'Off' -FailRating $forwardingRating `
            -Note (Get-ToolText 'Automatic kann in älteren Organisationen On bedeuten, deshalb Off ausdrücklich setzen. Vorher gewollte Weiterleitungen erfassen: Off stoppt auch sie, Ausnahmen gehören in eine eigene Richtlinie nur für diese Postfächer. Steht dies auf On, ist der häufigste Exfiltrationsweg nach einer Kontokompromittierung offen.' 'Automatic can mean On in older organizations, so set Off explicitly. Record intended forwarding beforehand: Off stops it too, exceptions belong in a dedicated policy only for those mailboxes. If this is On, the most common exfiltration path after an account compromise is open.')

        Add-Finding -Id 'ASO-05' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Benachrichtigung / BCC bei verdächtigem Ausgangsverkehr' 'Notification / BCC on suspicious outbound traffic') `
            -Scope $n -Actual ('NotifyOutboundSpam: ' + (Get-SafeProperty $p 'NotifyOutboundSpam') +
                               ', Bcc: ' + (Get-SafeProperty $p 'BccSuspiciousOutboundMail')) `
            -Expected (Get-ToolText 'bewusste Entscheidung (Preset: beide False, Secure Score verlangt True)' 'deliberate decision (preset: both False, Secure Score requires True)') -Rating 'Info' `
            -Note (Get-ToolText 'NotifyOutboundSpam ist laut Microsoft in Abkündigung. Stattdessen Alert Policies nutzen.' 'NotifyOutboundSpam is being deprecated per Microsoft. Use alert policies instead.')
    }
    Reset-PolicyContext
}

# ===================================================================================
#  APH / IMP  Anti-Phishing
# ===================================================================================

Write-Step (Get-ToolText 'APH / IMP  Anti-Phishing und Impersonation' 'APH / IMP  Anti-phishing and impersonation')

$phishPolicies = Invoke-SafeCommand 'Get-AntiPhishPolicy' { Get-AntiPhishPolicy }
$script:RawData['AntiPhishPolicy'] = $phishPolicies

Write-PolicyInventory -Id 'INV-APH' -Label 'Anti-Phishing' -Policies $phishPolicies -RuleKey 'AntiPhish'

if ($null -ne $phishPolicies) {
    foreach ($p in $phishPolicies) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['AntiPhish'] `
                    -PolicyProperties $script:RuleProps['AntiPhish'] `
                    -IsDefaultPolicy:($n -eq 'Office365 AntiPhish Default')

        Test-Value -Id 'APH-01' -Category 'Anti-Phishing / Spoof' -Check 'Spoof Intelligence' `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableSpoofIntelligence') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch'

        Test-Value -Id 'APH-02' -Category 'Anti-Phishing / Spoof' -Check (Get-ToolText 'Aktion bei Spoof-Erkennung' 'Action on spoof detection') `
            -Scope $n -Actual (Get-SafeProperty $p 'AuthenticationFailAction') -Accept @('Quarantine') `
            -ExpectedText 'Quarantine (MS Strict)' `
            -Note (Get-ToolText 'Default und MS Standard setzen MoveToJmf, MS Strict setzt Quarantine.' 'Default and MS Standard set MoveToJmf, MS Strict sets Quarantine.')

        Test-Value -Id 'APH-03' -Category 'Anti-Phishing / Spoof' -Check (Get-ToolText 'DMARC-Policy des Absenders berücksichtigen' 'Honor the sender''s DMARC policy') `
            -Scope $n -Actual (Get-SafeProperty $p 'HonorDmarcPolicy') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch' `
            -Note (Get-ToolText 'Wirkt nur, wenn der MX direkt auf EXO zeigt ODER Enhanced Filtering am Inbound-Connector aktiv ist.' 'Only effective if the MX points directly at EXO OR enhanced filtering is active on the inbound connector.')

        Test-Value -Id 'APH-04' -Category 'Anti-Phishing / Spoof' -Check (Get-ToolText 'Aktion bei DMARC p=quarantine' 'Action on DMARC p=quarantine') `
            -Scope $n -Actual (Get-SafeProperty $p 'DmarcQuarantineAction') -Accept @('Quarantine') `
            -ExpectedText 'Quarantine'

        Test-Value -Id 'APH-05' -Category 'Anti-Phishing / Spoof' -Check (Get-ToolText 'Aktion bei DMARC p=reject' 'Action on DMARC p=reject') `
            -Scope $n -Actual (Get-SafeProperty $p 'DmarcRejectAction') -Accept @('Reject','Quarantine') `
            -ExpectedText (Get-ToolText 'Reject (Zielzustand) oder Quarantine (Einführungsphase)' 'Reject (target state) or Quarantine (rollout phase)')

        Test-Value -Id 'APH-06a' -Category 'Anti-Phishing / Spoof' -Check (Get-ToolText 'Unauthentifizierter Absender (Fragezeichen)' 'Unauthenticated sender (? marker)') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableUnauthenticatedSender') -Accept @('True') `
            -ExpectedText 'True'

        Test-Value -Id 'APH-06b' -Category 'Anti-Phishing / Spoof' -Check 'via-Tag' `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableViaTag') -Accept @('True') `
            -ExpectedText 'True'

        Test-Value -Id 'APH-07' -Category 'Anti-Phishing / Spoof' -Check 'First Contact Safety Tip' `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableFirstContactSafetyTips') -Accept @('True') `
            -ExpectedText 'True' `
            -Note (Get-ToolText 'Default der Default-Policy ist False. Beide Presets setzen True, Microsoft empfiehlt es ausdrücklich.' 'The default policy default is False. Both presets set True, Microsoft explicitly recommends it.')

        # --- Defender-Teil: nur bewerten, wenn die Eigenschaften vorhanden sind
        $thr = Get-SafeProperty $p 'PhishThresholdLevel'
        if ($null -ne $thr) {
            Test-Value -Id 'APH-08' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Phishing-Schwellwert' 'Phishing threshold') `
                -Scope $n -Actual $thr -Accept @('3','4') `
                -ExpectedText (Get-ToolText '3 (MS Standard) oder 4 (MS Strict)' '3 (MS Standard) or 4 (MS Strict)') `
                -Note (Get-ToolText 'Werte unter 3 liegen unter dem Preset Standard von Microsoft (Default-Policy 1, Standard 3, Strict 4). Der Schwellwert wirkt in jeder Anti-Phishing-Policy, auch in der Default-Policy.' 'Values below 3 are below Microsoft''s Standard preset (default policy 1, Standard 3, Strict 4). The threshold applies in every anti-phishing policy, including the default policy.')
        }

        $orgDom = Get-SafeProperty $p 'EnableOrganizationDomainsProtection'
        if ($null -ne $orgDom) {
            Test-Value -Id 'IMP-01' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Eigene Domänen geschützt' 'Own domains protected') `
                -Scope $n -Actual $orgDom -Accept @('True') -ExpectedText 'True'

            $targetUsers = @(Get-SafeProperty $p 'TargetedUsersToProtect')
            $cntU = 0
            if ($null -ne $targetUsers) { $cntU = $targetUsers.Count }
            $rate = 'Verbesserung empfohlen'
            if ((Get-SafeProperty $p 'EnableTargetedUserProtection') -eq $true -and $cntU -gt 0) { $rate = 'OK' }
            Add-Finding -Id 'IMP-03' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Geschützte Benutzer' 'Protected users') -Scope $n `
                -Actual ((Get-ToolText 'aktiv: ' 'active: ') + (Get-SafeProperty $p 'EnableTargetedUserProtection') + (Get-ToolText ', Anzahl: ' ', count: ') + $cntU) `
                -Expected (Get-ToolText 'aktiv, mit Geschäftsführung / Buchhaltung / Einkauf' 'active, with management / accounting / purchasing') -Rating $rate `
                -Note (Get-ToolText 'Verteidigung gegen CEO-Fraud. Format: "Anzeigename;E-Mail-Adresse". Max. 350 je Policy.' 'Defense against CEO fraud. Format: "display name;email address". Max. 350 per policy.')

            $targetDoms = @(Get-SafeProperty $p 'TargetedDomainsToProtect')
            $cntD2 = 0
            if ($null -ne $targetDoms) { $cntD2 = $targetDoms.Count }
            Add-Finding -Id 'IMP-02' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Geschützte Fremd-Domänen' 'Protected external domains') -Scope $n `
                -Actual ((Get-ToolText 'aktiv: ' 'active: ') + (Get-SafeProperty $p 'EnableTargetedDomainsProtection') + (Get-ToolText ', Anzahl: ' ', count: ') + $cntD2) `
                -Expected (Get-ToolText 'Hausbank, Steuerberater, Hauptlieferanten' 'house bank, tax advisor, main suppliers') -Rating 'Info' -Note (Get-ToolText 'Max. 50 je Policy.' 'Max. 50 per policy.')

            $actU = [string](Get-SafeProperty $p 'TargetedUserProtectionAction')
            $actD = [string](Get-SafeProperty $p 'TargetedDomainProtectionAction')
            $actM = [string](Get-SafeProperty $p 'MailboxIntelligenceProtectionAction')
            $noAction = @()
            if ($actU -eq 'NoAction') { $noAction += 'User' }
            if ($actD -eq 'NoAction') { $noAction += 'Domain' }
            if ($actM -eq 'NoAction') { $noAction += 'MailboxIntelligence' }
            $rate = 'OK'
            if ($noAction.Count -gt 0) { $rate = 'Kritisch' }
            Add-Finding -Id 'IMP-04' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Impersonation-Aktionen gesetzt' 'Impersonation actions set') -Scope $n `
                -Actual ('User: ' + $actU + ', Domain: ' + $actD + ', MbxInt: ' + $actM) `
                -Expected 'Quarantine / Quarantine / MoveToJmf' -Rating $rate `
                -Note (Get-ToolText 'NoAction bedeutet: Erkennung läuft, aber es passiert nichts. Häufigster Befund.' 'NoAction means: detection runs, but nothing happens. The most common finding.')

            Test-Value -Id 'IMP-05a' -Category 'Impersonation (MDO)' -Check 'Mailbox Intelligence' `
                -Scope $n -Actual (Get-SafeProperty $p 'EnableMailboxIntelligence') -Accept @('True') -ExpectedText 'True'

            Test-Value -Id 'IMP-05b' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Mailbox Intelligence Schutz (eigene Aktion)' 'Mailbox Intelligence protection (own action)') `
                -Scope $n -Actual (Get-SafeProperty $p 'EnableMailboxIntelligenceProtection') -Accept @('True') `
                -ExpectedText 'True' -Note (Get-ToolText 'Zweiter Schalter, ab Werk aus.' 'Second switch, off by default.')

            $tips = @()
            foreach ($t in @('EnableSimilarUsersSafetyTips','EnableSimilarDomainsSafetyTips','EnableUnusualCharactersSafetyTips')) {
                $tips += ($t + '=' + (Get-SafeProperty $p $t))
            }
            $allOn = ((Get-SafeProperty $p 'EnableSimilarUsersSafetyTips') -eq $true -and
                      (Get-SafeProperty $p 'EnableSimilarDomainsSafetyTips') -eq $true -and
                      (Get-SafeProperty $p 'EnableUnusualCharactersSafetyTips') -eq $true)
            $rate = 'Verbesserung empfohlen'
            if ($allOn) { $rate = 'OK' }
            Add-Finding -Id 'IMP-06' -Category 'Impersonation (MDO)' -Check 'Impersonation Safety Tips' -Scope $n `
                -Actual $tips -Expected (Get-ToolText 'alle True' 'all True') -Rating $rate

            $exS = @(Get-SafeProperty $p 'ExcludedSenders')
            $exD = @(Get-SafeProperty $p 'ExcludedDomains')
            $cS = 0
            if ($null -ne $exS) { $cS = $exS.Count }
            $cD = 0
            if ($null -ne $exD) { $cD = $exD.Count }
            Add-Finding -Id 'IMP-07' -Category 'Impersonation (MDO)' -Check (Get-ToolText 'Impersonation-Ausnahmen' 'Impersonation exceptions') -Scope $n `
                -Actual ((Get-ToolText 'Absender: ' 'Senders: ') + $cS + (Get-ToolText ', Domänen: ' ', domains: ') + $cD) -Expected (Get-ToolText 'minimal und begründet' 'minimal and justified') -Rating 'Info' `
                -Note (Get-ToolText 'Wächst im Betrieb automatisch durch False-Positive-Meldungen. Regelmäßig durchsehen.' 'Grows automatically in operation from false-positive reports. Review it regularly.')
        }
        else {
            Add-Finding -Id 'IMP-00' -Category 'Impersonation (MDO)' `
                -Check (Get-ToolText 'Impersonation-Einstellungen vorhanden' 'Impersonation settings present') -Scope $n `
                -Actual (Get-ToolText 'nicht vorhanden' 'not present') -Expected (Get-ToolText 'Defender P1 oder P2' 'Defender P1 or P2') -Rating 'n.a.' `
                -Note (Get-ToolText 'Impersonation-Schutz und Phishing-Schwellwert erfordern Defender for Office 365.' 'Impersonation protection and the phishing threshold require Defender for Office 365.')
        }
    }
    Reset-PolicyContext
}

$emailTenant = Invoke-SafeCommand 'Get-EmailTenantSettings' { Get-EmailTenantSettings }
if ($null -ne $emailTenant) {
    $script:RawData['EmailTenantSettings'] = $emailTenant
    Test-Value -Id 'IMP-08' -Category 'Impersonation (MDO)' -Check 'Priority Account Protection' `
        -Actual (Get-SafeProperty $emailTenant 'EnablePriorityAccountProtection') -Accept @('True') `
        -ExpectedText 'True (Defender P2)' `
        -Note (Get-ToolText 'VIPs zusätzlich im M365 Admin Center als Priority Account taggen - das ersetzt TargetedUsersToProtect nicht.' 'Also tag VIPs as a priority account in the M365 Admin Center - that doesn''t replace TargetedUsersToProtect.')
}

# ===================================================================================
#  TABL
# ===================================================================================

Write-Step 'TABL  Tenant Allow/Block List'

foreach ($lt in @('Sender','Url','FileHash','IP')) {
    $allow = Invoke-SafeCommand ('Get-TenantAllowBlockListItems ' + $lt + ' Allow') { Get-TenantAllowBlockListItems -ListType $lt -Allow }
    $block = Invoke-SafeCommand ('Get-TenantAllowBlockListItems ' + $lt + ' Block') { Get-TenantAllowBlockListItems -ListType $lt -Block }
    $script:RawData['TABL_' + $lt + '_Allow'] = $allow
    $script:RawData['TABL_' + $lt + '_Block'] = $block

    if ((Test-QueryMissing ('Get-TenantAllowBlockListItems ' + $lt + ' Allow')) -or
        (Test-QueryMissing ('Get-TenantAllowBlockListItems ' + $lt + ' Block'))) { continue }

    $ca = 0
    if ($null -ne $allow) { $ca = @($allow).Count }
    $cb = 0
    if ($null -ne $block) { $cb = @($block).Count }

    Add-Finding -Id ('TABL-' + $lt) -Category 'Tenant Allow/Block List' `
        -Check ((Get-ToolText 'Einträge vom Typ ' 'Entries of type ') + $lt) -Actual ('Allow: ' + $ca + ', Block: ' + $cb) `
        -Expected (Get-ToolText 'jeder Allow-Eintrag mit Begründung und Ablaufdatum' 'every allow entry with justification and expiry date') -Rating 'Info'
}

$spoofItems = Invoke-SafeCommand 'Get-TenantAllowBlockListSpoofItems' { Get-TenantAllowBlockListSpoofItems }
$script:RawData['TABL_SpoofItems'] = $spoofItems
if (-not (Test-QueryMissing 'Get-TenantAllowBlockListSpoofItems')) {
    $spoofAllow = @($spoofItems | Where-Object { $_.Action -eq 'Allow' })
    $cnt = 0
    if ($null -ne $spoofAllow) { $cnt = $spoofAllow.Count }
    $rate = 'Info'
    if ($cnt -gt 0) { $rate = 'Verbesserung empfohlen' }
    Add-Finding -Id 'TABL-03' -Category 'Tenant Allow/Block List' -Check (Get-ToolText 'Freigegebene Spoof-Absender' 'Allowed spoof senders') `
        -Actual ($cnt.ToString() + (Get-ToolText ' Allow-Einträge' ' allow entries')) -Expected (Get-ToolText 'nur wenn nicht anders lösbar' 'only if not solvable otherwise') -Rating $rate `
        -Note (Get-ToolText 'Spoof-Allow-Einträge laufen NIE ab. Vorrang hat die Korrektur von SPF/DKIM beim Absender.' 'Spoof allow entries NEVER expire. Fixing SPF/DKIM at the sender takes priority.')
}

# ===================================================================================
#  AMW  Anti-Malware
# ===================================================================================

Write-Step 'AMW  Anti-Malware'

$malwarePolicies = Invoke-SafeCommand 'Get-MalwareFilterPolicy' { Get-MalwareFilterPolicy }
$script:RawData['MalwareFilterPolicy'] = $malwarePolicies

Write-PolicyInventory -Id 'INV-AMW' -Label 'Anti-Malware' -Policies $malwarePolicies -RuleKey 'MalwareFilter' -DefaultByName

if ($null -ne $malwarePolicies) {
    foreach ($p in $malwarePolicies) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['MalwareFilter'] `
                    -PolicyProperties $script:RuleProps['MalwareFilter'] -IsDefaultPolicy:($n -eq 'Default')

        Test-Value -Id 'AMW-01' -Category 'Anti-Malware' -Check 'Common Attachment Filter' `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableFileFilter') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch'

        $ft = @(Get-SafeProperty $p 'FileTypes')
        $cnt = 0
        if ($null -ne $ft) { $cnt = $ft.Count }
        Add-Finding -Id 'AMW-01b' -Category 'Anti-Malware' -Check (Get-ToolText 'Anzahl gefilterter Dateitypen' 'Number of filtered file types') `
            -Scope $n -Actual ($cnt.ToString() + (Get-ToolText ' Typen' ' types')) -Expected (Get-ToolText 'mindestens die 54 Default-Typen' 'at least the 54 default types') -Rating 'Info'

        Test-Value -Id 'AMW-02' -Category 'Anti-Malware' -Check (Get-ToolText 'ZAP für Malware' 'ZAP for malware') `
            -Scope $n -Actual (Get-SafeProperty $p 'ZapEnabled') -Accept @('True') `
            -ExpectedText 'True' -FailRating 'Kritisch'

        Test-Value -Id 'AMW-03' -Category 'Anti-Malware' -Check (Get-ToolText 'Aktion des Dateityp-Filters' 'Action of the file-type filter') `
            -Scope $n -Actual (Get-SafeProperty $p 'FileTypeAction') -Accept @('Reject','Quarantine') `
            -ExpectedText (Get-ToolText 'Reject (MS-Preset) oder Quarantine' 'Reject (MS preset) or Quarantine')

        Test-Value -Id 'AMW-04' -Category 'Anti-Malware' -Check (Get-ToolText 'Quarantäne-Policy für Malware' 'Quarantine policy for malware') `
            -Scope $n -Actual (Get-SafeProperty $p 'QuarantineTag') -Accept @('AdminOnlyAccessPolicy') `
            -ExpectedText 'AdminOnlyAccessPolicy'

        Add-Finding -Id 'AMW-05' -Category 'Anti-Malware' -Check (Get-ToolText 'Admin-Benachrichtigungen' 'Admin notifications') -Scope $n `
            -Actual ((Get-ToolText 'intern: ' 'internal: ') + (Get-SafeProperty $p 'EnableInternalSenderAdminNotifications') +
                     (Get-ToolText ', extern: ' ', external: ') + (Get-SafeProperty $p 'EnableExternalSenderAdminNotifications')) `
            -Expected (Get-ToolText 'optional - MS-Presets nutzen stattdessen Alert Policies' 'optional - MS presets use alert policies instead') -Rating 'Info'
    }
    Reset-PolicyContext
}

# ===================================================================================
#  SA / SL  Safe Attachments und Safe Links
# ===================================================================================

Write-Step (Get-ToolText 'SA / SL  Safe Attachments und Safe Links (Defender)' 'SA / SL  Safe Attachments and Safe Links (Defender)')

$safeAtt = Invoke-SafeCommand 'Get-SafeAttachmentPolicy' { Get-SafeAttachmentPolicy }
$script:RawData['SafeAttachmentPolicy'] = $safeAtt

if (Test-QueryFailed 'Get-SafeAttachmentPolicy') { }
elseif ($null -eq $safeAtt) {
    Add-Finding -Id 'SA-00' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Safe Attachments verfügbar' 'Safe Attachments available') `
        -Actual (Get-ToolText 'nicht verfügbar' 'not available') -Expected (Get-ToolText 'Defender P1 oder P2' 'Defender P1 or P2') -Rating 'n.a.'
}
else {
    Write-PolicyInventory -Id 'INV-SA' -Label 'Safe Attachments' -Policies $safeAtt -RuleKey 'SafeAttachment'
    foreach ($p in $safeAtt) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['SafeAttachment'] `
                    -PolicyProperties $script:RuleProps['SafeAttachment']
        Test-Value -Id 'SA-01a' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Policy aktiv' 'Policy active') `
            -Scope $n -Actual (Get-SafeProperty $p 'Enable') -Accept @('True') -ExpectedText 'True' -FailRating 'Kritisch'

        Test-Value -Id 'SA-01b' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Aktion' 'Action') `
            -Scope $n -Actual (Get-SafeProperty $p 'Action') -Accept @('Block') `
            -ExpectedText 'Block' -Note (Get-ToolText '"Replace" existiert nicht mehr. Gültig sind Allow, Block, DynamicDelivery.' '"Replace" no longer exists. Valid are Allow, Block, DynamicDelivery.')

        Test-Value -Id 'SA-01c' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Quarantäne-Policy' 'Quarantine policy') `
            -Scope $n -Actual (Get-SafeProperty $p 'QuarantineTag') -Accept @('AdminOnlyAccessPolicy') `
            -ExpectedText 'AdminOnlyAccessPolicy'

        $act = [string](Get-SafeProperty $p 'Action')
        $red = (Get-SafeProperty $p 'Redirect')
        if ($red -eq $true -and $act -ne 'Allow') {
            Add-Finding -Id 'SA-02' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Redirect konsistent zur Aktion' 'Redirect consistent with the action') `
                -Scope $n -Actual ('Redirect=True ' + (Get-ToolText 'bei' 'with') + ' Action=' + $act) -Expected (Get-ToolText 'Redirect nur bei Action=Allow' 'Redirect only with Action=Allow') `
                -Rating 'Verbesserung empfohlen' -Note (Get-ToolText 'Redirect ist bei Action=Block wirkungslos, wird aber ohne Fehler akzeptiert.' 'Redirect has no effect with Action=Block, but is accepted without error.')
        } else {
            Add-Finding -Id 'SA-02' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Redirect konsistent zur Aktion' 'Redirect consistent with the action') `
                -Scope $n -Actual ('Redirect=' + $red) -Expected (Get-ToolText 'konsistent' 'consistent') -Rating 'OK'
        }
    }
    Reset-PolicyContext
}

$atpO365 = Invoke-SafeCommand 'Get-AtpPolicyForO365' { Get-AtpPolicyForO365 }
$script:RawData['AtpPolicyForO365'] = $atpO365
if ($null -ne $atpO365) {
    Test-Value -Id 'SA-03' -Category 'Safe Attachments (MDO)' -Check (Get-ToolText 'Safe Attachments für SPO / OneDrive / Teams' 'Safe Attachments for SPO / OneDrive / Teams') `
        -Actual (Get-SafeProperty $atpO365 'EnableATPForSPOTeamsODB') -Accept @('True') -ExpectedText 'True' `
        -Note (Get-ToolText 'Zusätzlich nötig: Set-SPOTenant -DisallowInfectedFileDownload $true (SharePoint Online Management Shell).' 'Also required: Set-SPOTenant -DisallowInfectedFileDownload $true (SharePoint Online Management Shell).')

    Add-Finding -Id 'SA-04' -Category 'Safe Attachments (MDO)' -Check 'Safe Documents' `
        -Actual ('EnableSafeDocs: ' + (Get-SafeProperty $atpO365 'EnableSafeDocs') +
                 ', AllowSafeDocsOpen: ' + (Get-SafeProperty $atpO365 'AllowSafeDocsOpen')) `
        -Expected (Get-ToolText 'True / False - nur mit M365 E5 bzw. E5 Security' 'True / False - only with M365 E5 or E5 Security') -Rating 'Info' `
        -Note (Get-ToolText 'Safe Documents ist NICHT in MDO P1 oder P2 standalone enthalten.' 'Safe Documents is NOT included in MDO P1 or P2 standalone.')
}

$safeLinks = Invoke-SafeCommand 'Get-SafeLinksPolicy' { Get-SafeLinksPolicy }
$script:RawData['SafeLinksPolicy'] = $safeLinks

if (Test-QueryFailed 'Get-SafeLinksPolicy') { }
elseif ($null -eq $safeLinks) {
    Add-Finding -Id 'SL-00' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Safe Links verfügbar' 'Safe Links available') `
        -Actual (Get-ToolText 'nicht verfügbar' 'not available') -Expected (Get-ToolText 'Defender P1 oder P2' 'Defender P1 or P2') -Rating 'n.a.'
}
else {
    Write-PolicyInventory -Id 'INV-SL' -Label 'Safe Links' -Policies $safeLinks -RuleKey 'SafeLinks'
    foreach ($p in $safeLinks) {
        $n = $p.Name
        $null = Set-PolicyContext -Policy $p -Rules $script:Rules['SafeLinks'] `
                    -PolicyProperties $script:RuleProps['SafeLinks']
        Test-Value -Id 'SL-01a' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Safe Links für E-Mail' 'Safe Links for email') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableSafeLinksForEmail') -Accept @('True') -ExpectedText 'True' -FailRating 'Kritisch'
        Test-Value -Id 'SL-01b' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Safe Links für Teams' 'Safe Links for Teams') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableSafeLinksForTeams') -Accept @('True') -ExpectedText 'True'
        Test-Value -Id 'SL-01c' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Safe Links für Office-Apps' 'Safe Links for Office apps') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableSafeLinksForOffice') -Accept @('True') -ExpectedText 'True'
        Test-Value -Id 'SL-02' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Interne Absender einbeziehen' 'Include internal senders') `
            -Scope $n -Actual (Get-SafeProperty $p 'EnableForInternalSenders') -Accept @('True') -ExpectedText 'True' `
            -Note (Get-ToolText 'Wichtig gegen laterale Ausbreitung. Built-in protection setzt hier False.' 'Important against lateral spread. Built-in protection sets this to False.')
        Test-Value -Id 'SL-03a' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Echtzeit-URL-Prüfung' 'Real-time URL check') `
            -Scope $n -Actual (Get-SafeProperty $p 'ScanUrls') -Accept @('True') -ExpectedText 'True'
        Test-Value -Id 'SL-03b' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Auf Scan-Abschluss warten' 'Wait for scan completion') `
            -Scope $n -Actual (Get-SafeProperty $p 'DeliverMessageAfterScan') -Accept @('True') -ExpectedText 'True'
        Test-Value -Id 'SL-04a' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Klicks protokollieren' 'Log clicks') `
            -Scope $n -Actual (Get-SafeProperty $p 'TrackClicks') -Accept @('True') -ExpectedText 'True'
        Test-Value -Id 'SL-04b' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Durchklicken zur Original-URL' 'Click through to the original URL') `
            -Scope $n -Actual (Get-SafeProperty $p 'AllowClickThrough') -Accept @('False') -ExpectedText 'False' -FailRating 'Kritisch'
        Test-Value -Id 'SL-05' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'URL-Rewriting aktiv (nicht API-only)' 'URL rewriting active (not API-only)') `
            -Scope $n -Actual (Get-SafeProperty $p 'DisableUrlRewrite') -Accept @('False') -ExpectedText 'False'

        $dnr = @(Get-SafeProperty $p 'DoNotRewriteUrls')
        $cnt = 0
        if ($null -ne $dnr) { $cnt = $dnr.Count }
        $rate = 'OK'
        if ($cnt -gt 0) { $rate = 'Info' }
        Add-Finding -Id 'SL-06' -Category 'Safe Links (MDO)' -Check '"Do not rewrite"-Liste' -Scope $n `
            -Actual ($cnt.ToString() + (Get-ToolText ' Einträge' ' entries')) -Expected (Get-ToolText 'leer oder minimal' 'empty or minimal') -Rating $rate `
            -Note (Get-ToolText 'Diese Einträge verhindern nur das Wrapping, NICHT die Einstufung als schädlich. Dafür TABL-URL-Allow.' 'These entries only prevent wrapping, NOT the classification as malicious. Use a TABL URL allow for that.')

        Add-Finding -Id 'SL-07' -Category 'Safe Links (MDO)' -Check (Get-ToolText 'Warnseiten-Text und Branding' 'Warning-page text and branding') -Scope $n `
            -Actual ('Branding: ' + (Get-SafeProperty $p 'EnableOrganizationBranding') +
                     ', Text: ' + (ConvertTo-DisplayValue (Get-SafeProperty $p 'CustomNotificationText'))) `
            -Expected (Get-ToolText 'produktiver Text, Branding aktiv' 'production text, branding active') -Rating 'Info' `
            -Note (Get-ToolText 'Prüfen, ob dort ein Testeintrag steht.' 'Check whether a test entry is there.')
    }
    Reset-PolicyContext
}

# ===================================================================================
#  QUA  Quarantäne
# ===================================================================================

Write-Step (Get-ToolText 'QUA  Quarantäne-Policies' 'QUA  Quarantine policies')

$quarPolicies = Invoke-SafeCommand 'Get-QuarantinePolicy' { Get-QuarantinePolicy }
$script:RawData['QuarantinePolicy'] = $quarPolicies
if ($null -ne $quarPolicies) {
    $names = @()
    foreach ($q in $quarPolicies) { $names += $q.Name }
    Add-Finding -Id 'QUA-01' -Category (Get-ToolText 'Quarantäne-Policies' 'Quarantine policies') -Check (Get-ToolText 'Vorhandene Quarantäne-Policies' 'Existing quarantine policies') `
        -Actual $names -Expected 'AdminOnlyAccessPolicy, DefaultFullAccessPolicy, DefaultFullAccessWithNotificationPolicy' `
        -Rating 'Info' -Note (Get-ToolText 'Eine vorgefertigte "AdminOnlyAccessWithNotifyPolicy" existiert bei Microsoft nicht.' 'A built-in "AdminOnlyAccessWithNotifyPolicy" doesn''t exist at Microsoft.')
}

$globalQuar = Invoke-SafeCommand 'Get-QuarantinePolicy (Global)' { Get-QuarantinePolicy -QuarantinePolicyType GlobalQuarantinePolicy }
$script:RawData['GlobalQuarantinePolicy'] = $globalQuar
if ($null -ne $globalQuar) {
    $freq = Get-SafeProperty $globalQuar 'EndUserSpamNotificationFrequency'
    Test-Value -Id 'QUA-03' -Category (Get-ToolText 'Quarantäne-Policies' 'Quarantine policies') -Check (Get-ToolText 'Benachrichtigungsfrequenz' 'Notification frequency') `
        -Actual $freq -Accept @('04:00:00') -ExpectedText (Get-ToolText '04:00:00 (alle 4 Stunden)' '04:00:00 (every 4 hours)') `
        -Note (Get-ToolText 'Gültig sind nur 04:00:00, 1.00:00:00 und 7.00:00:00.' 'Only 04:00:00, 1.00:00:00 and 7.00:00:00 are valid.')

    Add-Finding -Id 'QUA-04' -Category (Get-ToolText 'Quarantäne-Policies' 'Quarantine policies') -Check (Get-ToolText 'Branding und Absenderadresse' 'Branding and sender address') `
        -Actual ('Branding: ' + (Get-SafeProperty $globalQuar 'OrganizationBrandingEnabled') +
                 (Get-ToolText ', Absender: ' ', sender: ') + (ConvertTo-DisplayValue (Get-SafeProperty $globalQuar 'EndUserSpamNotificationCustomFromAddress'))) `
        -Expected (Get-ToolText 'Branding aktiv, eigene Absenderadresse' 'branding active, own sender address') -Rating 'Info' `
        -Note (Get-ToolText 'Gefälschte Quarantäne-Benachrichtigungen sind eine der verbreitetsten Phishing-Kampagnen.' 'Fake quarantine notifications are one of the most widespread phishing campaigns.')
}

# ===================================================================================
#  ADV  Advanced Delivery
# ===================================================================================

Write-Step 'ADV  Advanced Delivery'

$secOps = Invoke-SafeCommand 'Get-SecOpsOverridePolicy' { Get-SecOpsOverridePolicy }
$script:RawData['SecOpsOverridePolicy'] = $secOps
if (Test-QueryMissing 'Get-SecOpsOverridePolicy') { }
elseif ($null -eq $secOps) {
    Add-Finding -Id 'ADV-01' -Category 'Advanced Delivery' -Check (Get-ToolText 'SecOps-Postfach' 'SecOps mailbox') `
        -Actual (Get-ToolText 'nicht konfiguriert' 'not configured') -Expected (Get-ToolText 'nur mit dediziertem, isoliertem Postfach' 'only with a dedicated, isolated mailbox') -Rating 'OK'
} else {
    Add-Finding -Id 'ADV-01' -Category 'Advanced Delivery' -Check (Get-ToolText 'SecOps-Postfach' 'SecOps mailbox') `
        -Actual (Get-SafeProperty $secOps 'SentTo') -Expected (Get-ToolText 'dediziertes Security-Postfach' 'dedicated security mailbox') -Rating 'Info' `
        -Note (Get-ToolText 'ACHTUNG: SecOps-Postfächer erhalten auch Malware ungefiltert - Malware-Filter und Malware-ZAP werden übersprungen.' 'CAUTION: SecOps mailboxes also receive malware unfiltered - the malware filter and malware ZAP are skipped.')
}

$phishSim = Invoke-SafeCommand 'Get-PhishSimOverridePolicy' { Get-PhishSimOverridePolicy }
$script:RawData['PhishSimOverridePolicy'] = $phishSim
if (Test-QueryMissing 'Get-PhishSimOverridePolicy') { }
elseif ($null -eq $phishSim) {
    Add-Finding -Id 'ADV-02' -Category 'Advanced Delivery' -Check (Get-ToolText 'Phishing-Simulation (Drittanbieter)' 'Phishing simulation (third party)') `
        -Actual (Get-ToolText 'nicht konfiguriert' 'not configured') -Expected (Get-ToolText 'nur bei laufenden Simulationen' 'only during active simulations') -Rating 'Info' `
        -Note (Get-ToolText 'Verfügbar ab Defender P1 - KEIN E5-Feature.' 'Available from Defender P1 - NOT an E5 feature.')
} else {
    Add-Finding -Id 'ADV-02' -Category 'Advanced Delivery' -Check (Get-ToolText 'Phishing-Simulation (Drittanbieter)' 'Phishing simulation (third party)') `
        -Actual ((Get-ToolText 'konfiguriert, aktiv: ' 'configured, active: ') + (Get-SafeProperty $phishSim 'Enabled')) -Expected (Get-ToolText 'über Advanced Delivery' 'via Advanced Delivery') -Rating 'OK'
}

# ===================================================================================
#  ADV-03 / EF  Transportregeln und Connectors
# ===================================================================================

Write-Step (Get-ToolText 'ADV-03 / EF  Transportregeln und Connectors' 'ADV-03 / EF  Transport rules and connectors')

$rules = Invoke-SafeCommand 'Get-TransportRule' { Get-TransportRule }
$script:RawData['TransportRule'] = $rules

# Ein Tenant ohne Transportregeln liefert $null und hat auch keinen Bypass.
if (-not (Test-QueryMissing 'Get-TransportRule')) {
    $bypass = @($rules | Where-Object { $null -ne $_ -and [string]$_.SetSCL -eq '-1' })
    $cnt = 0
    if ($null -ne $bypass) { $cnt = $bypass.Count }
    $rate = 'OK'
    if ($cnt -gt 0) { $rate = 'Kritisch' }
    $val = Get-ToolText 'keine' 'none'
    if ($cnt -gt 0) {
        $names = @()
        foreach ($r in $bypass) { $names += ($r.Name + ' [' + $r.State + ']') }
        $val = $names
    }
    Add-Finding -Id 'ADV-03' -Category 'Advanced Delivery' -Check (Get-ToolText 'Transportregeln mit Filter-Bypass (SCL -1)' 'Transport rules with a filter bypass (SCL -1)') `
        -Actual $val -Expected (Get-ToolText 'keine, bzw. dokumentiert und befristet' 'none, or documented and time-limited') -Rating $rate `
        -Note (Get-ToolText 'Häufigster Grund, warum ein gehärteter Tenant trotzdem Phishing durchlässt.' 'The most common reason a hardened tenant still lets phishing through.')

    $banner = @($rules | Where-Object { $null -ne $_.ApplyHtmlDisclaimerText -and $_.ApplyHtmlDisclaimerText -ne '' })
    foreach ($r in $banner) {
        $fb = [string]$r.ApplyHtmlDisclaimerFallbackAction
        $rate = 'OK'
        if ($fb -eq 'Wrap') { $rate = 'Kritisch' }
        Add-Finding -Id 'EXT-03' -Category (Get-ToolText 'Kennzeichnung externer E-Mails' 'External email tagging') `
            -Check (Get-ToolText 'Banner-Transportregel: Fallback-Aktion' 'Banner transport rule: fallback action') -Scope $r.Name `
            -Actual ('FallbackAction=' + $fb + ', Mode=' + $r.Mode + ', State=' + $r.State) `
            -Expected (Get-ToolText 'Ignore (niemals Wrap)' 'Ignore (never Wrap)') -Rating $rate `
            -Note (Get-ToolText 'Microsoft: "Wrap" stört die Safe-Attachments-Prüfung bei Nachrichten externer Absender. Wrap ist der Default.' 'Microsoft: "Wrap" interferes with the Safe Attachments check for messages from external senders. Wrap is the default.')
    }
}

$inbound = Invoke-SafeCommand 'Get-InboundConnector' { Get-InboundConnector }
$outbound = Invoke-SafeCommand 'Get-OutboundConnector' { Get-OutboundConnector }
$script:RawData['InboundConnector']  = $inbound
$script:RawData['OutboundConnector'] = $outbound

if ($null -ne $inbound) {
    foreach ($c in $inbound) {
        $ef = Get-SafeProperty $c 'EFSkipLastIP'
        $efIps = @(Get-SafeProperty $c 'EFSkipIPs')
        $efCnt = 0
        if ($null -ne $efIps) { $efCnt = $efIps.Count }
        $efActive = ($ef -eq $true -or $efCnt -gt 0)
        Add-Finding -Id 'EF-01' -Category 'Enhanced Filtering' -Check (Get-ToolText 'Enhanced Filtering am Inbound-Connector' 'Enhanced filtering on the inbound connector') `
            -Scope $c.Name -Actual ('EFSkipLastIP=' + $ef + ', EFSkipIPs=' + $efCnt + (Get-ToolText ', aktiv=' ', active=') + $efActive) `
            -Expected (Get-ToolText 'aktiv, WENN ein MTA vor EOP steht - sonst aus' 'active IF an MTA sits in front of EOP - otherwise off') -Rating 'Info' `
            -Note (Get-ToolText 'Prüfkriterium: Zeigt der MX-Record direkt auf Exchange Online? Wenn nein, ist Enhanced Filtering zwingend.' 'Check criterion: is the MX record pointing directly at Exchange Online? If not, enhanced filtering is mandatory.')

        $tmi = Get-SafeProperty $c 'TreatMessagesAsInternal'
        if ($tmi -eq $true) {
            Add-Finding -Id 'HYB-09' -Category 'Hybrid & On-Premises' -Check 'TreatMessagesAsInternal' `
                -Scope $c.Name -Actual 'True' -Expected (Get-ToolText 'False, sofern nicht begründet' 'False, unless justified') -Rating 'Kritisch' `
                -Note (Get-ToolText 'Hebt die Unterscheidung intern/extern auf. External-Tag, First Contact Safety Tip und TABL-Blocks greifen dann nicht.' 'Removes the internal/external distinction. External tag, First Contact Safety Tip and TABL blocks then no longer apply.')
        }
    }
}

if ($null -ne $outbound) {
    foreach ($c in $outbound) {
        Add-Finding -Id 'HYB-08' -Category 'Hybrid & On-Premises' -Check (Get-ToolText 'Outbound-Connector TLS' 'Outbound connector TLS') `
            -Scope $c.Name -Actual ('TlsSettings=' + (ConvertTo-DisplayValue (Get-SafeProperty $c 'TlsSettings')) +
                                    ', TlsDomain=' + (ConvertTo-DisplayValue (Get-SafeProperty $c 'TlsDomain')) +
                                    ', SmtpDaneMode=' + (ConvertTo-DisplayValue (Get-SafeProperty $c 'SmtpDaneMode'))) `
            -Expected (Get-ToolText 'DomainValidation für definierte Partner' 'DomainValidation for defined partners') -Rating 'Info'
    }
}

# ===================================================================================
#  AUTH  E-Mail-Authentifizierung
# ===================================================================================

Write-Step (Get-ToolText 'AUTH  E-Mail-Authentifizierung' 'AUTH  Email authentication')

$dkim = Invoke-SafeCommand 'Get-DkimSigningConfig' { Get-DkimSigningConfig }
$script:RawData['DkimSigningConfig'] = $dkim

if ($null -ne $dkim) {
    foreach ($d in $dkim) {
        $enabled = Get-SafeProperty $d 'Enabled'
        $status  = Get-SafeProperty $d 'Status'
        $isOnMs  = ([string]$d.Domain -like '*.onmicrosoft.com')

        # Eingeschaltet allein genügt nicht: Ohne die CNAMEs im DNS kann kein Empfänger prüfen.
        $rate = 'Kritisch'
        $onText = Get-ToolText 'nein' 'no'
        if ($enabled -eq $true) {
            $onText = Get-ToolText 'ja' 'yes'
            $rate = 'Verbesserung empfohlen'
            if ([string]$status -eq 'Valid') { $rate = 'OK' }
            if ([string]$status -in @('CnameMissing', 'NoDKIMKeys')) { $rate = 'Kritisch' }
        }
        if ($isOnMs) { $rate = 'Info' }
        $statusText = [string]$status
        if (-not $statusText) { $statusText = Get-ToolText 'unbekannt' 'unknown' }

        Add-Finding -Id 'AUTH-04' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check (Get-ToolText 'DKIM aktiv' 'DKIM active') `
            -Scope ([string]$d.Domain) -Actual ((Get-ToolText 'Aktiviert: ' 'Enabled: ') + $onText + ', Status: ' + $statusText) `
            -Expected (Get-ToolText 'Aktiviert: ja, Status: Valid' 'Enabled: yes, Status: Valid') -Rating $rate `
            -Note (Get-ToolText 'Ohne Custom-Domain-DKIM hängt DMARC allein an SPF - und SPF bricht bei jeder Weiterleitung.' 'Without custom-domain DKIM, DMARC relies on SPF alone - and SPF breaks on every forward.')

        $k1 = Get-SafeProperty $d 'Selector1KeySize'
        $k2 = Get-SafeProperty $d 'Selector2KeySize'
        if ($null -ne $k1) {
            $rate = 'Verbesserung empfohlen'
            if ([string]$k1 -eq '2048' -and [string]$k2 -eq '2048') { $rate = 'OK' }
            Add-Finding -Id 'AUTH-05' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check (Get-ToolText 'DKIM-Schlüssellänge' 'DKIM key length') `
                -Scope ([string]$d.Domain) -Actual ('Selector1: ' + $k1 + ', Selector2: ' + $k2) `
                -Expected (Get-ToolText '2048 (beide Selektoren)' '2048 (both selectors)') -Rating $rate `
                -Note (Get-ToolText 'Eigene Empfehlung, kein MS-Zitat. Set-DkimSigningConfig hat KEIN -KeySize; Umstellung nur über Rotate-DkimSigningConfig, und zwar zweimal.' 'Own recommendation, not an MS quote. Set-DkimSigningConfig has NO -KeySize; change it only via Rotate-DkimSigningConfig, and twice.')
        }
    }
}
# Domänen ohne DKIM-Eintrag liefert Get-DkimSigningConfig gar nicht.
if ($null -ne $acceptedDomains -and -not (Test-QueryMissing 'Get-DkimSigningConfig')) {
    $dkimDomains = @($dkim | Where-Object { $null -ne $_ } | ForEach-Object { [string]$_.Domain })
    foreach ($d in $acceptedDomains) {
        $dn = [string]$d.DomainName
        if ($dn -like '*.onmicrosoft.com' -or $dkimDomains -contains $dn) { continue }
        Add-Finding -Id 'AUTH-04' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check (Get-ToolText 'DKIM aktiv' 'DKIM active') `
            -Scope $dn -Actual (Get-ToolText 'Aktiviert: nein, kein DKIM-Eintrag vorhanden' 'Enabled: no, no DKIM entry present') `
            -Expected (Get-ToolText 'Aktiviert: ja, Status: Valid' 'Enabled: yes, Status: Valid') -Rating 'Kritisch' `
            -Note (Get-ToolText 'Exchange Online signiert dann nicht mit dieser Domäne. Eintrag anlegen: New-DkimSigningConfig. Versendet die Domäne keine Mails, ist DKIM nicht nötig.' 'Exchange Online then won''t sign with this domain. Create an entry: New-DkimSigningConfig. If the domain sends no mail, DKIM is not needed.')
    }
}

$arc = Invoke-SafeCommand 'Get-ArcConfig' { Get-ArcConfig }
$script:RawData['ArcConfig'] = $arc
$arcSealers = @()
if ($null -ne $arc) { $arcSealers = @(Get-SafeProperty $arc 'ArcTrustedSealers') }
$cnt = 0
if ($null -ne $arcSealers) { $cnt = $arcSealers.Count }
$val = Get-ToolText 'keine' 'none'
if ($cnt -gt 0) { $val = $arcSealers }
if (-not (Test-QueryMissing 'Get-ArcConfig')) {
Add-Finding -Id 'AUTH-08' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check 'ARC Trusted Sealers' `
    -Actual $val -Expected (Get-ToolText 'nur tatsächlich genutzte Dienste' 'only services actually in use') -Rating 'Info' `
    -Note (Get-ToolText 'Jeder Trusted Sealer darf beliebige Authentifizierungsergebnisse bezeugen. Set-ArcConfig ersetzt die komplette Liste.' 'Every trusted sealer may attest arbitrary authentication results. Set-ArcConfig replaces the entire list.')
}

# DNS-Prüfungen, sofern Resolve-DnsName verfügbar ist (Windows)
$hasResolve = $null -ne (Get-Command Resolve-DnsName -ErrorAction SilentlyContinue)
if ($hasResolve -and $null -ne $acceptedDomains) {
    foreach ($d in $acceptedDomains) {
        $dn = [string]$d.DomainName
        if ($dn -like '*.onmicrosoft.com') { continue }

        # SPF
        $spf = @(Get-TxtRecord -Name $dn -Pattern '^v=spf1( |$)' -Checks 'AUTH-01')
        if (-not (Test-QueryFailed ('DNS TXT ' + $dn))) {
            $urteil = Get-SpfVerdict -Records $spf
            if ($null -ne $urteil) {
                Add-Finding -Id 'AUTH-01' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check 'SPF-Record' -Scope $dn `
                    -Actual $urteil.Actual -Expected (Get-ToolText 'genau ein Eintrag v=spf1 ... -all' 'exactly one record v=spf1 ... -all') -Rating $urteil.Rating -Note $urteil.Note
            }
        }

        # DMARC
        $dmarc = @(Get-TxtRecord -Name ('_dmarc.' + $dn) -Pattern '^v\s*=\s*DMARC1\s*(;|$)' -Checks 'AUTH-06')
        if (Test-QueryFailed ('DNS TXT _dmarc.' + $dn)) { }
        elseif ($dmarc.Count -eq 0) {
            Add-Finding -Id 'AUTH-06' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check 'DMARC-Record' -Scope $dn `
                -Actual (Get-ToolText 'kein DMARC-Record gefunden' 'no DMARC record found') -Expected (Get-ToolText 'mindestens p=none, Zielzustand p=reject' 'at least p=none, target state p=reject') -Rating 'Kritisch' `
                -Note (Get-ToolText 'Seit Mai 2025 verlangt Microsoft DMARC von Absendern mit mehr als 5.000 Nachrichten/Tag an Consumer-Adressen.' 'Since May 2025 Microsoft requires DMARC from senders with more than 5,000 messages/day to consumer addresses.')
        } elseif ($dmarc.Count -gt 1) {
            Add-Finding -Id 'AUTH-06' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check 'DMARC-Record' -Scope $dn `
                -Actual ($dmarc.Count.ToString() + ' DMARC-Records: ' + (Format-RecordList $dmarc)) -Expected (Get-ToolText 'genau ein Eintrag, Zielzustand p=reject' 'exactly one record, target state p=reject') -Rating 'Kritisch' `
                -Note (Get-ToolText 'Bei mehreren Einträgen wenden Empfänger DMARC gar nicht an (RFC 7489, Abschnitt 6.6.3).' 'With multiple records, recipients do not apply DMARC at all (RFC 7489, section 6.6.3).')
        } else {
            # p gilt für die Domäne, sp für ihre Subdomänen. Fehlt sp, gilt dort p.
            $pTag  = Get-DmarcTag $dmarc[0] 'p'
            $spTag = Get-DmarcTag $dmarc[0] 'sp'
            $rate = 'Verbesserung empfohlen'
            $note = ''
            if ($pTag -eq 'reject') { $rate = 'OK' }
            # Unterhalb einer anderen Domäne ist sp wirkungslos: Empfänger lesen es nur an der Hauptdomäne.
            $istSub = @($acceptedDomains | Where-Object { $dn -like ('*.' + [string]$_.DomainName) }).Count -gt 0
            if ($spTag -and -not $istSub) {
                if ($spTag -notin 'none', 'quarantine', 'reject') {
                    $rate = 'Kritisch'
                    $note = 'sp=' + $spTag + (Get-ToolText ' ist ungültig. Empfänger behandeln den ganzen Eintrag dann höchstens wie p=none (RFC 7489, Abschnitt 6.6.3).' ' is invalid. Recipients then treat the whole record at most like p=none (RFC 7489, section 6.6.3).')
                } elseif ($spTag -ne 'reject' -and $pTag -eq 'reject') {
                    $rate = 'Verbesserung empfohlen'
                    $note = (Get-ToolText 'Lücke bei Subdomänen: p=reject schützt nur ' 'Subdomain gap: p=reject only protects ') + $dn + (Get-ToolText ' selbst. Für alle Subdomänen ohne eigenen DMARC-Eintrag gilt sp=' ' itself. For all subdomains without their own DMARC record, sp=') + $spTag +
                            (Get-ToolText ', auch für erfundene. sp entfernen (dann gilt p) oder auf reject setzen.' ', including invented ones. Remove sp (then p applies) or set it to reject.')
                } elseif ($spTag -eq 'none' -and $pTag -eq 'quarantine') {
                    $note = Get-ToolText 'Lücke bei Subdomänen: Für Subdomänen ohne eigenen DMARC-Eintrag gilt sp=none.' 'Subdomain gap: for subdomains without their own DMARC record, sp=none applies.'
                }
            }
            Add-Finding -Id 'AUTH-06' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check 'DMARC-Record' -Scope $dn `
                -Actual $dmarc[0] -Expected (Get-ToolText 'Zielzustand p=reject, auch für Subdomänen' 'target state p=reject, also for subdomains') -Rating $rate -Note $note
        }

        # MX
        $mx = @(Resolve-DnsRecord -Name $dn -Type MX -Checks 'EF-00' |
                Where-Object { $_.QueryType -eq 'MX' } | Sort-Object Preference)
        if ($mx.Count -gt 0) {
            $mxNames = @()
            foreach ($m in $mx) { $mxNames += ([string]$m.NameExchange) }
            $direct = $false
            foreach ($m in $mxNames) {
                if ($m -like '*.mail.protection.outlook.com' -or $m -like '*.mx.microsoft') { $direct = $true }
            }
            Add-Finding -Id 'EF-00' -Category 'Enhanced Filtering' -Check (Get-ToolText 'MX-Ziel' 'MX target') -Scope $dn `
                -Actual ($mxNames -join ', ') `
                -Expected (Get-ToolText 'direkt auf Exchange Online, sonst Enhanced Filtering zwingend' 'directly at Exchange Online, otherwise enhanced filtering is mandatory') -Rating 'Info' `
                -Note ((Get-ToolText 'Direkt auf EXO: ' 'Directly at EXO: ') + $direct + (Get-ToolText '. Wenn False, muss Enhanced Filtering am Inbound-Connector aktiv sein, sonst sind SPF/DMARC/Spoof-Ergebnisse wertlos.' '. If False, enhanced filtering must be active on the inbound connector, otherwise SPF/DMARC/spoof results are worthless.'))
        }
    }
}
elseif (-not $hasResolve) {
    Add-Finding -Id 'AUTH-DNS' -Category (Get-ToolText 'E-Mail-Authentifizierung' 'Email authentication') -Check (Get-ToolText 'DNS-Prüfung' 'DNS check') `
        -Actual (Get-ToolText 'Resolve-DnsName nicht verfügbar' 'Resolve-DnsName not available') -Expected (Get-ToolText 'SPF/DMARC/MX manuell prüfen' 'check SPF/DMARC/MX manually') -Rating 'Info'
}

# ===================================================================================
#  EXT / HYB / OPS
# ===================================================================================

Write-Step (Get-ToolText 'EXT / HYB  Kennzeichnung und Legacy-Protokolle' 'EXT / HYB  Tagging and legacy protocols')

$extOutlook = Invoke-SafeCommand 'Get-ExternalInOutlook' { Get-ExternalInOutlook }
$script:RawData['ExternalInOutlook'] = $extOutlook
if ($null -ne $extOutlook) {
    Test-Value -Id 'EXT-01' -Category (Get-ToolText 'Kennzeichnung externer E-Mails' 'External email tagging') -Check (Get-ToolText 'Natives External-Tag' 'Native external tag') `
        -Actual (Get-SafeProperty $extOutlook 'Enabled') -Accept @('True') -ExpectedText 'True' `
        -Note (Get-ToolText 'Eigenes Feature, nicht identisch mit dem First Contact Safety Tip. Wirksam nach 24-48 Stunden.' 'Separate feature, not identical to the First Contact Safety Tip. Effective after 24-48 hours.')
}

$transportConfig = Invoke-SafeCommand 'Get-TransportConfig' { Get-TransportConfig }
$script:RawData['TransportConfig'] = $transportConfig
if ($null -ne $transportConfig) {
    $smtpDisabled = Get-SafeProperty $transportConfig 'SmtpClientAuthenticationDisabled'
    Test-Value -Id 'HYB-05' -Category 'Hybrid & On-Premises' -Check (Get-ToolText 'SMTP AUTH tenantweit deaktiviert' 'SMTP AUTH disabled tenant-wide') `
        -Actual $smtpDisabled -Accept @('True') -ExpectedText 'True' `
        -Note (Get-ToolText 'Ausnahmen einzeln per Set-CASMailbox, nicht tenantweit. Besser: interner Relay-Connector.' 'Exceptions individually via Set-CASMailbox, not tenant-wide. Better: an internal relay connector.')
}

$casPlans = Invoke-SafeCommand 'Get-CASMailboxPlan' { Get-CASMailboxPlan }
$script:RawData['CASMailboxPlan'] = $casPlans
if ($null -ne $casPlans) {
    $popOn = @($casPlans | Where-Object { $_.PopEnabled -eq $true })
    $imapOn = @($casPlans | Where-Object { $_.ImapEnabled -eq $true })
    $cp = 0
    if ($null -ne $popOn) { $cp = $popOn.Count }
    $ci = 0
    if ($null -ne $imapOn) { $ci = $imapOn.Count }
    $rate = 'OK'
    if ($cp -gt 0 -or $ci -gt 0) { $rate = 'Verbesserung empfohlen' }
    Add-Finding -Id 'HYB-06' -Category 'Hybrid & On-Premises' -Check (Get-ToolText 'POP3 / IMAP4 in den Mailbox-Plänen' 'POP3 / IMAP4 in the mailbox plans') `
        -Actual ((Get-ToolText 'Pläne mit POP: ' 'Plans with POP: ') + $cp + (Get-ToolText ', mit IMAP: ' ', with IMAP: ') + $ci) -Expected (Get-ToolText 'beide deaktiviert' 'both disabled') -Rating $rate `
        -Note (Get-ToolText 'Der Mailbox-Plan wirkt nur auf NEUE Postfächer. Bestandspostfächer separat prüfen.' 'The mailbox plan only affects NEW mailboxes. Check existing mailboxes separately.')
}

if ($IncludeProtectionAlerts) {
    Write-Step (Get-ToolText 'REP  Alert Policies' 'REP  Alert policies')
    $alerts = Invoke-SafeCommand 'Get-ProtectionAlert' { Get-ProtectionAlert }
    $script:RawData['ProtectionAlert'] = $alerts
    if ($null -ne $alerts) {
        $relevant = @('User restricted from sending email','Suspicious email sending patterns detected','Suspicious connector activity')
        foreach ($name in $relevant) {
            $a = $alerts | Where-Object { $_.Name -eq $name } | Select-Object -First 1
            if ($null -eq $a) {
                Add-Finding -Id 'REP-02' -Category 'Reporting & Alerting' -Check ('Alert Policy: ' + $name) `
                    -Actual (Get-ToolText 'nicht gefunden' 'not found') -Expected (Get-ToolText 'vorhanden und aktiv' 'present and active') -Rating 'Info'
            } else {
                $disabled = Get-SafeProperty $a 'Disabled'
                $rate = 'OK'
                if ($disabled -eq $true) { $rate = 'Kritisch' }
                Add-Finding -Id 'REP-02' -Category 'Reporting & Alerting' -Check ('Alert Policy: ' + $name) `
                    -Actual ('Disabled=' + $disabled + (Get-ToolText ', Empfänger: ' ', recipients: ') + (ConvertTo-DisplayValue (Get-SafeProperty $a 'NotifyUser'))) `
                    -Expected (Get-ToolText 'aktiv, Empfänger auf dem Security-Verteiler' 'active, recipients on the security distribution list') -Rating $rate
            }
        }
    }
}

# --- Remote Domain (zweiter Weg für automatische Weiterleitungen) ---
$remoteDomains = Invoke-SafeCommand 'Get-RemoteDomain' { Get-RemoteDomain }
$script:RawData['RemoteDomain'] = $remoteDomains
if ($null -ne $remoteDomains) {
    $def = $remoteDomains | Where-Object { $_.Name -eq 'Default' } | Select-Object -First 1
    if ($null -ne $def) {
        Test-Value -Id 'ASO-07' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Remote Domain: automatische Weiterleitung' 'Remote domain: automatic forwarding') `
            -Scope 'Default' -Actual (Get-SafeProperty $def 'AutoForwardEnabled') -Accept @('False') `
            -ExpectedText 'False' -FailRating 'Kritisch' `
            -Note (Get-ToolText 'Zweiter, unabhängiger Weg neben AutoForwardingMode (ASO-04). Default in Exchange Online ist True. In Hybrid die Remote Domain für *.mail.onmicrosoft.com nicht umstellen.' 'A second, independent path besides AutoForwardingMode (ASO-04). The default in Exchange Online is True. In hybrid, do not change the remote domain for *.mail.onmicrosoft.com.')
    }
}

# --- Accepted-Domain-Typ / DBEB ---
if ($null -ne $acceptedDomains) {
    foreach ($d in $acceptedDomains) {
        $dt = [string](Get-SafeProperty $d 'DomainType')
        $rate = 'OK'
        if ($dt -eq 'InternalRelay') { $rate = 'Verbesserung empfohlen' }
        Add-Finding -Id 'HYB-10' -Category 'Hybrid & On-Premises' -Check (Get-ToolText 'Accepted-Domain-Typ (DBEB)' 'Accepted domain type (DBEB)') `
            -Scope ([string]$d.DomainName) -Actual $dt -Expected (Get-ToolText 'Authoritative, sofern alle Empfänger in EXO liegen' 'Authoritative, provided all recipients are in EXO') `
            -Rating $rate `
            -Note (Get-ToolText 'InternalRelay nimmt Post an unbekannte Empfänger an und verschenkt damit Directory Based Edge Blocking.' 'InternalRelay accepts mail to unknown recipients and thereby gives up Directory Based Edge Blocking.')
    }
}

# --- onmicrosoft.com als Primäradresse ---
$onmsMailboxes = Invoke-SafeCommand 'Get-Mailbox (onmicrosoft)' {
    Get-Mailbox -ResultSize Unlimited | Where-Object { [string]$_.PrimarySmtpAddress -like '*.onmicrosoft.com' }
}
# Eine leere Trefferliste kommt als $null an und ist hier das gute Ergebnis.
if (-not (Test-QueryMissing 'Get-Mailbox (onmicrosoft)')) {
    $cnt = @($onmsMailboxes | Where-Object { $null -ne $_ }).Count
    $rate = 'OK'
    if ($cnt -gt 0) { $rate = 'Verbesserung empfohlen' }
    Add-Finding -Id 'ASO-08' -Category 'Anti-Spam outbound' -Check (Get-ToolText 'Postfächer mit onmicrosoft.com als Primäradresse' 'Mailboxes with onmicrosoft.com as primary address') `
        -Actual ($cnt.ToString() + (Get-ToolText ' Postfächer' ' mailboxes')) -Expected (Get-ToolText '0 - alle auf eine Custom-Domäne umstellen' '0 - move all to a custom domain') -Rating $rate `
        -Note (Get-ToolText 'Microsoft drosselt den Versand aus der Default-onmicrosoft.com-Domäne. Symptom: NDR 550 5.7.236.' 'Microsoft throttles sending from the default onmicrosoft.com domain. Symptom: NDR 550 5.7.236.')
}

# --- Teams Protection ---
$teamsPolicy = Invoke-SafeCommand 'Get-TeamsProtectionPolicy' { Get-TeamsProtectionPolicy }
$script:RawData['TeamsProtectionPolicy'] = $teamsPolicy
if (Test-QueryFailed 'Get-TeamsProtectionPolicy') { }
elseif ($null -eq $teamsPolicy) {
    Add-Finding -Id 'TEAMS-01' -Category 'Microsoft Teams Protection' -Check (Get-ToolText 'Teams Protection verfügbar' 'Teams Protection available') `
        -Actual (Get-ToolText 'nicht verfügbar' 'not available') -Expected 'Defender for Office 365' -Rating 'n.a.'
} else {
    Test-Value -Id 'TEAMS-01' -Category 'Microsoft Teams Protection' -Check (Get-ToolText 'ZAP für Teams-Nachrichten' 'ZAP for Teams messages') `
        -Scope ([string]$teamsPolicy.Identity) -Actual (Get-SafeProperty $teamsPolicy 'ZapEnabled') -Accept @('True') `
        -ExpectedText 'True' `
        -Note (Get-ToolText 'Default laut Cmdlet-Referenz ist False. Nicht zu verwechseln mit Safe Links für Teams (SL-01).' 'Default per the cmdlet reference is False. Not to be confused with Safe Links for Teams (SL-01).')

    Add-Finding -Id 'TEAMS-01b' -Category 'Microsoft Teams Protection' -Check (Get-ToolText 'Quarantäne-Policies für Teams' 'Quarantine policies for Teams') `
        -Scope ([string]$teamsPolicy.Identity) `
        -Actual ('HC-Phish: ' + (Get-SafeProperty $teamsPolicy 'HighConfidencePhishQuarantineTag') +
                 ', Malware: ' + (Get-SafeProperty $teamsPolicy 'MalwareQuarantineTag')) `
        -Expected (Get-ToolText 'beide AdminOnlyAccessPolicy' 'both AdminOnlyAccessPolicy') -Rating 'Info'
}

$reportSub = Invoke-SafeCommand 'Get-ReportSubmissionPolicy' { Get-ReportSubmissionPolicy }
$script:RawData['ReportSubmissionPolicy'] = $reportSub
if ($null -ne $reportSub) {
    Add-Finding -Id 'REP-03' -Category 'Reporting & Alerting' -Check (Get-ToolText 'Meldeweg für Nutzer' 'Reporting path for users') `
        -Actual ((Get-ToolText 'An Microsoft: ' 'To Microsoft: ') + (Get-SafeProperty $reportSub 'EnableReportToMicrosoft') +
                 (Get-ToolText ', eigene Adresse: ' ', own address: ') + (Get-SafeProperty $reportSub 'ReportJunkToCustomizedAddress')) `
        -Expected (Get-ToolText 'mindestens einer der beiden Wege aktiv' 'at least one of the two paths active') -Rating 'Info'
}

# ===================================================================================
#  Ausgabe
# ===================================================================================

Write-Step (Get-ToolText 'Ausgabe' 'Output')

if (-not (Test-Path -LiteralPath $OutputFolder)) {
    New-Item -Path $OutputFolder -ItemType Directory -Force | Out-Null
}

$safeCustomer = ($CustomerName -replace '[^\w\-]', '_')
$stamp = Get-Date -Format 'yyyyMMdd-HHmm'
$baseName = 'EOP-Audit_' + $safeCustomer + '_' + $stamp

$csvPath  = Join-Path $OutputFolder ($baseName + '.csv')
$htmlPath = Join-Path $OutputFolder ($baseName + '.html')
$jsonPath = Join-Path $OutputFolder ($baseName + '_RawConfig.json')

$csvRows = foreach ($f in $script:Findings) {
    $li = Get-LinkInfo $f.ID
    $f | Select-Object ID, Kategorie, Pruefpunkt, Objekt, IstWert, SollWert, Bewertung, Hinweis,
        @{ n = 'Fundort';    e = { if ($li) { $li.Nav }    else { '' } } },
        @{ n = 'PortalLink'; e = { if ($li) { $li.Portal } else { '' } } },
        @{ n = 'LearnLink';  e = { if ($li) { $li.Learn }  else { '' } } }
}
$csvRows | Export-Csv -Path $csvPath -NoTypeInformation -Encoding UTF8 -Delimiter ';'
Write-Info ('CSV : ' + $csvPath)

# Kennzahlen
$total    = $script:Findings.Count
$critical = @($script:Findings | Where-Object { $_.Bewertung -eq 'Kritisch' }).Count
$improve  = @($script:Findings | Where-Object { $_.Bewertung -eq 'Verbesserung empfohlen' }).Count
$ok       = @($script:Findings | Where-Object { $_.Bewertung -eq 'OK' }).Count
$na       = @($script:Findings | Where-Object { $_.Bewertung -eq 'n.a.' }).Count
$info     = @($script:Findings | Where-Object { $_.Bewertung -eq 'Info' }).Count
$openRows = @($script:Findings | Where-Object { $_.Bewertung -eq 'Nicht pruefbar' })

$style = @'
<style>
 body   { font-family: Arial, Helvetica, sans-serif; font-size: 13px; color:#222; margin:24px; }
 h1     { color:#1F3864; font-size:22px; margin-bottom:2px; }
 h2     { color:#1F3864; font-size:16px; margin-top:26px; border-bottom:1px solid #D0D0D0; padding-bottom:4px; }
 .sub   { color:#666; font-size:12px; margin-bottom:18px; }
 table  { border-collapse: collapse; width:100%; margin-top:8px; }
 table  { table-layout: auto; }
 th     { background:#1F3864; color:#fff; text-align:left; padding:6px 8px; font-size:12px; }
 td     { border-bottom:1px solid #E0E0E0; padding:5px 8px; vertical-align:top; font-size:12px; }
 tr:nth-child(even) td { background:#FAFAFA; }
 .kpi   { display:inline-block; padding:10px 16px; margin:4px 8px 4px 0; border-radius:4px; color:#fff; font-weight:bold; }
 .k-crit{ background:#C00000; } .k-imp { background:#BF8F00; } .k-ok { background:#548235; }
 .k-open{ background:#7030A0; } .k-na  { background:#808080; } .k-inf { background:#2E5496; }
 .b-Kritisch { color:#C00000; font-weight:bold; }
 .b-Verbesserungempfohlen { color:#BF8F00; font-weight:bold; }
 .b-OK { color:#548235; }
 .b-na { color:#808080; }
 .b-Nichtpruefbar { color:#7030A0; font-weight:bold; }
 .b-Info { color:#2E5496; }
 .note  { color:#555; font-size:11px; }
 .find  { color:#444; font-size:11px; margin-top:5px; padding:4px 6px; background:#F1F4F9;
          border-left:3px solid #2E5496; }
 .find b { color:#1F3864; }
 .find a { color:#0563C1; text-decoration:none; font-weight:bold; white-space:nowrap; }
 .find a:hover { text-decoration:underline; }
 .legend td { font-size:11px; }
 .legend th { font-size:11px; }
 code   { font-family: Consolas, monospace; font-size:11px; }
 .foot  { margin-top:30px; color:#777; font-size:11px; border-top:1px solid #DDD; padding-top:10px; }
</style>
'@

$sb = New-Object System.Text.StringBuilder
[void]$sb.AppendLine('<!DOCTYPE html><html lang="' + (Get-ToolText 'de' 'en') + '"><head><meta charset="utf-8">')
[void]$sb.AppendLine('<title>EOP/MDO Audit - ' + (ConvertTo-HtmlText $CustomerName) + '</title>')
[void]$sb.AppendLine($style)
[void]$sb.AppendLine('</head><body>')
[void]$sb.AppendLine('<h1>EOP / Microsoft Defender for Office 365 &ndash; ' + (Get-ToolText 'Bestandsaufnahme' 'inventory') + '</h1>')
[void]$sb.AppendLine('<div class="sub">' + (Get-ToolText 'Kunde: ' 'Customer: ') + '<b>' + (ConvertTo-HtmlText $CustomerName) + '</b> &middot; ' + (Get-ToolText 'erstellt am ' 'created on ') +
                     (Get-Date -Format 'dd.MM.yyyy HH:mm') + ' &middot; ' + $total + (Get-ToolText ' Befunde' ' findings') + '</div>')

[void]$sb.AppendLine('<div>')
[void]$sb.AppendLine('<span class="kpi k-crit">' + (Get-ToolText 'Kritisch: ' 'Critical: ') + $critical + '</span>')
[void]$sb.AppendLine('<span class="kpi k-imp">' + (Get-ToolText 'Verbesserung: ' 'Improvement: ') + $improve + '</span>')
[void]$sb.AppendLine('<span class="kpi k-ok">OK: ' + $ok + '</span>')
if ($openRows.Count -gt 0) { [void]$sb.AppendLine('<span class="kpi k-open">' + (Get-ToolText 'Nicht pr&uuml;fbar: ' 'Not checkable: ') + $openRows.Count + '</span>') }
[void]$sb.AppendLine('<span class="kpi k-na">n.a.: ' + $na + '</span>')
[void]$sb.AppendLine('<span class="kpi k-inf">Info: ' + $info + '</span>')
[void]$sb.AppendLine('</div>')

function Get-LocationHtml {
    <# Fundort eines Prüfpunkts: Klickpfad und Direktlinks. #>
    param([string]$Id)
    $li = Get-LinkInfo $Id
    if ($null -eq $li) { return '' }
    $find = '<div class="find"><b>' + (Get-ToolText 'Fundort:' 'Location:') + '</b> ' + (ConvertTo-HtmlText $li.Nav)
    if (-not [string]::IsNullOrWhiteSpace($li.Portal)) {
        $find += ' &nbsp;<a href="' + $li.Portal + '" target="_blank">Portal &#8599;</a>'
    }
    if (-not [string]::IsNullOrWhiteSpace($li.Learn)) {
        $find += ' &nbsp;<a href="' + $li.Learn + '" target="_blank">Learn &#8599;</a>'
    }
    return ($find + '</div>')
}

function Add-HtmlTable {
    param($Builder, $Rows, [string]$Heading)
    if ($null -eq $Rows -or @($Rows).Count -eq 0) { return }
    [void]$Builder.AppendLine('<h2>' + $Heading + '</h2>')
    [void]$Builder.AppendLine('<table><tr><th style="width:85px">ID</th><th style="width:340px">' + (Get-ToolText 'Pr&uuml;fpunkt und Fundort' 'Check and location') + '</th>' +
                              '<th style="width:130px">' + (Get-ToolText 'Objekt' 'Object') + '</th><th>' + (Get-ToolText 'Ist-Wert' 'Actual') + '</th><th style="width:170px">' + (Get-ToolText 'Soll' 'Target') + '</th>' +
                              '<th style="width:110px">' + (Get-ToolText 'Bewertung' 'Rating') + '</th></tr>')
    foreach ($r in $Rows) {
        $cls = 'b-' + ($r.Bewertung -replace '[^A-Za-z]','')
        $note = ''
        if (-not [string]::IsNullOrWhiteSpace($r.Hinweis)) {
            $note = '<div class="note">' + (ConvertTo-HtmlText $r.Hinweis) + '</div>'
        }

        $find = Get-LocationHtml $r.ID

        [void]$Builder.AppendLine('<tr><td style="white-space:nowrap"><b>' + (ConvertTo-HtmlText $r.ID) + '</b></td>' +
            '<td>' + (ConvertTo-HtmlText $r.Pruefpunkt) + $note + $find + '</td>' +
            '<td><code>' + (ConvertTo-HtmlText $r.Objekt) + '</code></td>' +
            '<td><code>' + (ConvertTo-HtmlText $r.IstWert) + '</code></td>' +
            '<td>' + (ConvertTo-HtmlText $r.SollWert) + '</td>' +
            '<td class="' + $cls + '">' + (Get-RatingText $r.Bewertung) + '</td></tr>')
    }
    [void]$Builder.AppendLine('</table>')
}

Add-HtmlTable -Builder $sb -Rows $openRows -Heading ((Get-ToolText 'Nicht pr&uuml;fbar &ndash; Abfrage gescheitert (' 'Not checkable &ndash; lookup failed (') + $openRows.Count + ')')

$critRows = @($script:Findings | Where-Object { $_.Bewertung -eq 'Kritisch' })
Add-HtmlTable -Builder $sb -Rows $critRows -Heading ((Get-ToolText 'Sofortma&szlig;nahmen (' 'Immediate actions (') + $critical + ')')

$impRows = @($script:Findings | Where-Object { $_.Bewertung -eq 'Verbesserung empfohlen' })
Add-HtmlTable -Builder $sb -Rows $impRows -Heading ((Get-ToolText 'Verbesserung empfohlen (' 'Improvement advised (') + $improve + ')')

foreach ($cat in ($script:Findings | Select-Object -ExpandProperty Kategorie -Unique)) {
    # Gescheiterte Abfragen stehen schon oben in einer eigenen Tabelle.
    $rows = @($script:Findings | Where-Object { $_.Kategorie -eq $cat -and $_.Bewertung -ne 'Nicht pruefbar' })
    Add-HtmlTable -Builder $sb -Rows $rows -Heading ((Get-ToolText 'Vollst&auml;ndig: ' 'Complete: ') + $cat)
}

$manual = @($script:ManualChecks)
if (-not $IncludeProtectionAlerts) { $manual += 'REP-02' }
[void]$sb.AppendLine('<h2>' + (Get-ToolText 'Von Hand zu pr&uuml;fen (' 'To check by hand (') + $manual.Count + ')</h2>')
[void]$sb.AppendLine('<p style="font-size:12px;color:#444;margin:4px 0 0 0">' + (Get-ToolText 'Zu diesen Punkten der Checkliste liefert das Skript keinen Befund. Die Begr&uuml;ndung steht im Guide unter derselben ID.' 'For these checklist items the script produces no finding. The reasoning is in the guide under the same ID.') + '</p>')
[void]$sb.AppendLine('<table><tr><th style="width:85px">ID</th><th>' + (Get-ToolText 'Fundort' 'Location') + '</th></tr>')
foreach ($id in ($manual | Sort-Object)) {
    [void]$sb.AppendLine('<tr><td style="white-space:nowrap"><b>' + $id + '</b></td><td>' + (Get-LocationHtml $id) + '</td></tr>')
}
[void]$sb.AppendLine('</table>')

[void]$sb.AppendLine('<h2>' + (Get-ToolText 'Was die K&uuml;rzel bedeuten' 'What the codes mean') + '</h2>')
[void]$sb.AppendLine('<p style="font-size:12px;color:#444;margin:4px 0 0 0">' + (Get-ToolText 'Das Pr&auml;fix sagt, in welchem Bereich ein Pr&uuml;fpunkt sitzt &ndash; nicht zwingend, in welcher Portal-Richtlinie. APH und IMP stehen zum Beispiel beide in der Anti-Phishing-Richtlinie, sind aber lizenzrechtlich getrennt.' 'The prefix tells you which area a check belongs to &ndash; not necessarily which portal policy. APH and IMP, for example, both sit in the anti-phishing policy but are separate in terms of licensing.') + '</p>')
[void]$sb.AppendLine('<table class="legend"><tr><th style="width:70px">' + (Get-ToolText 'K&uuml;rzel' 'Code') + '</th>' +
    '<th style="width:260px">' + (Get-ToolText 'Bereich' 'Area') + '</th><th>' + (Get-ToolText 'Was dahintersteckt' 'What it covers') + '</th></tr>')
foreach ($p in $script:Prefixes) {
    [void]$sb.AppendLine('<tr><td><b>' + $p.Key + '</b></td><td>' + (ConvertTo-HtmlText $p.Area) + '</td>' +
        '<td>' + (ConvertTo-HtmlText $p.Desc) + '</td></tr>')
}
[void]$sb.AppendLine('</table>')
[void]$sb.AppendLine('<p style="font-size:11px;color:#666;margin-top:10px">' + (Get-ToolText ('Der Pfad &bdquo;Bedrohungsrichtlinien&ldquo; liegt im Defender-Portal unter <i>E-Mail &amp; Zusammenarbeit &gt; Richtlinien &amp; Regeln</i>. S&auml;mtliche Defender-Deep-Links stammen aus der Microsoft-Dokumentation. Nicht von Microsoft dokumentiert und aus der Praxis &uuml;bernommen sind die Exchange-Admin-Center-Links von ' + ($script:UndocumentedLinks -join ', ') + ' &ndash; f&uuml;hrt einer ins Leere, hilft der Klickpfad daneben.') ('The path &bdquo;Threat policies&ldquo; is in the Defender portal under <i>Email &amp; collaboration &gt; Policies &amp; rules</i>. All Defender deep links come from the Microsoft documentation. Not documented by Microsoft and taken from practice are the Exchange admin center links for ' + ($script:UndocumentedLinks -join ', ') + ' &ndash; if one leads nowhere, the click path next to it helps.')) + '</p>')

[void]$sb.AppendLine('<div class="foot">' + (Get-ToolText 'Erzeugt von Invoke-EopAudit.ps1. Rein lesende Bestandsaufnahme &ndash; am Tenant wurde nichts ver&auml;ndert. Die IDs entsprechen der Assessment-Checkliste und dem Best Practice Guide. Alle Soll-Werte sind gegen die Microsoft-Learn-Referenz (Stand August 2026) verifiziert.' 'Generated by Invoke-EopAudit.ps1. Read-only inventory &ndash; nothing was changed on the tenant. The IDs match the assessment checklist and the Best Practice Guide. All target values are verified against the Microsoft Learn reference (as of August 2026).') + '</div>')
[void]$sb.AppendLine('</body></html>')

Set-Content -Path $htmlPath -Value $sb.ToString() -Encoding UTF8
Write-Info ('HTML: ' + $htmlPath)

if ($ExportJson) {
    try {
        $script:RawData | ConvertTo-Json -Depth 6 -Compress:$false | Set-Content -Path $jsonPath -Encoding UTF8
        Write-Info ('JSON: ' + $jsonPath)
    }
    catch {
        Write-Warning ((Get-ToolText 'JSON-Export fehlgeschlagen: ' 'JSON export failed: ') + $_.Exception.Message)
    }
}

Write-Host ''
Write-Host '-------------------------------------------------------------' -ForegroundColor White
Write-Host ((Get-ToolText ' Kritisch               : ' ' Critical               : ') + $critical) -ForegroundColor Red
Write-Host ((Get-ToolText ' Verbesserung empfohlen : ' ' Improvement advised    : ') + $improve)  -ForegroundColor Yellow
Write-Host (' OK                     : ' + $ok)       -ForegroundColor Green
if ($openRows.Count -gt 0) {
    Write-Host ((Get-ToolText ' Nicht prüfbar         : ' ' Not checkable          : ') + $openRows.Count + (Get-ToolText '  (Abfrage gescheitert, siehe Bericht)' '  (lookup failed, see report)')) -ForegroundColor Magenta
}
Write-Host (' n.a. / Info            : ' + ($na + $info)) -ForegroundColor Gray
Write-Host ((Get-ToolText ' Von Hand zu prüfen     : ' ' To check by hand       : ') + $manual.Count + (Get-ToolText '  (Liste am Ende des Berichts)' '  (list at the end of the report)')) -ForegroundColor Gray
Write-Host '-------------------------------------------------------------' -ForegroundColor White
Write-Host ((Get-ToolText ' Bericht: ' ' Report : ') + $htmlPath) -ForegroundColor Green
Write-Host (' CSV    : ' + $csvPath) -ForegroundColor Green
if ($ExportJson -and (Test-Path -LiteralPath $jsonPath)) { Write-Host (' JSON   : ' + $jsonPath) -ForegroundColor Green }
Write-Host ''
Write-Host (Get-ToolText ' Nächster Schritt: CSV in die Assessment-Checkliste übernehmen,' ' Next step: import the CSV into the assessment checklist,') -ForegroundColor White
Write-Host (Get-ToolText ' danach Invoke-EopHardening.ps1 OHNE -Execute zur Vorschau ausführen.' ' then run Invoke-EopHardening.ps1 WITHOUT -Execute for a preview.') -ForegroundColor White
Write-Host ''

if ($script:Fragen) {
    $q = { param($v) "'" + ([string]$v).Replace("'", "''") + "'" }
    Write-Host (Get-ToolText ' Beim nächsten Mal direkt:' ' Next time directly:') -ForegroundColor White
    Write-Host ('   .\Invoke-EopAudit.ps1 -CustomerName ' + (& $q $CustomerName) + ' -OutputFolder ' + (& $q $OutputFolder) +
                $(if ($ExportJson) { ' -ExportJson' })) -ForegroundColor Cyan
    Write-Host ''
    Open-ToolResult $htmlPath
}

if ($PassThru) { $script:Findings }
Wait-ToolWindow
