<#
.SYNOPSIS
    Füllt ein Postfach mit Testnachrichten über einen Zeitraum - für Exchange Server
    über EWS, für Exchange Online über Microsoft Graph.

.DESCRIPTION
    Legt die Nachrichten direkt im Zielordner ab und setzt Zustell- und Sendezeitpunkt
    rückdatiert. Damit lassen sich datumsabhängige Dinge prüfen: Retention Policies,
    OST-Zwischenspeicherung, Postfachgröße gegen ein Kontingent.

    Nach Joe Palarchio, neu geschrieben: on-prem ohne hartcodierte DLL-Pfade und ohne
    Impersonation-Zwang, Exchange Online über Graph statt EWS, Füllmaterial aus
    Zufallsdaten und kein Geheimnis im Code.

    Ohne Parameter fragt das Skript alles Nötige ab, zeigt den Plan und füllt oder löscht erst
    nach Bestätigung. Fehlende Bausteine (Graph-Modul, EWS Managed API) holt es selbst.

.PARAMETER TargetMailbox
    SMTP-Adresse des Postfachs, das gefüllt werden soll. Mit -Delegated entbehrlich: dort gilt
    das Postfach der angemeldeten Person.

.PARAMETER Online
    Schaltet auf Exchange Online um (Graph). Ohne diesen Schalter läuft alles über EWS
    gegen Exchange Server.

.EXAMPLE
    .\Populate-TestMailbox.ps1
    Fragt Postfach und Menge ab.

.EXAMPLE
    .\Populate-TestMailbox.ps1 -TargetMailbox test.user@contoso.com
    Exchange Server, Autodiscover, aktuelle Windows-Anmeldung, 120 Tage x 5 Nachrichten.

.EXAMPLE
    .\Populate-TestMailbox.ps1 -TargetMailbox test@contoso.com -NumDaysBack 30 -MsgsPerDay 20 -MsgSize 5MB
    Rund 3 GB in 30 Tagen - genug, um ein 2-GB-Kontingent zu überschreiten.

.EXAMPLE
    .\Populate-TestMailbox.ps1 -TargetMailbox test@contoso.com -Online -TenantId <GUID> -ClientId <GUID>
    Exchange Online. Das Secret wird abgefragt, nicht im Skript hinterlegt.
#>
[CmdletBinding(DefaultParameterSetName = 'OnPrem')]
param(
    [string]$TargetMailbox,

    [int]$NumDaysBack = 120,
    [int]$MsgsPerDay  = 5,

    # Als Text, nicht als Int64: beim Start über -File wertet PowerShell "5MB" nicht aus,
    # sondern übergibt es wörtlich - ein [int64] scheitert dann an der Parameterbindung.
    # So funktionieren beide Wege, "5MB" und "5242880".
    [string]$MsgSize = '1000KB',

    [ValidateSet('Inbox', 'SentItems', 'DeletedItems', 'JunkEmail', 'Drafts')]
    [string]$Folder = 'Inbox',

    # Standard ist "gelesen" wie im Original. Beide Fassungen löschen MSGFLAG_UNSENT -
    # ohne das zeigt Outlook die Nachricht als unversandten Entwurf ohne Zeitstempel.
    [switch]$Unread,

    # Löscht die vom Skript erzeugten Nachrichten wieder, erkannt am Betreff. Füllen und
    # Aufräumen laufen über denselben Pfad, damit kein Testpostfach übrig bleibt.
    [switch]$Remove,

    [Parameter(ParameterSetName = 'OnPrem')]
    [string]$EwsUrl,

    [Parameter(ParameterSetName = 'OnPrem')]
    [pscredential]$Credential,

    # Nur nötig, wenn das Konto keinen Vollzugriff auf das Postfach hat. Braucht die
    # RBAC-Rolle ApplicationImpersonation.
    [Parameter(ParameterSetName = 'OnPrem')]
    [switch]$Impersonate,

    [Parameter(ParameterSetName = 'OnPrem')]
    [switch]$SkipCertificateCheck,

    # Delegierter Zugriff auf das EIGENE Postfach der angemeldeten Person - ohne eigene
    # App-Registrierung und ohne Geheimnis. Nutzt die Erstanbieter-App des Microsoft-Graph-
    # PowerShell-SDK; noetig ist allein die DELEGIERTE Berechtigung Mail.ReadWrite, der die
    # Person fuer sich selbst zustimmt. Kein Vollzugriff auf fremde Postfaecher, keine
    # Anwendungsberechtigung, keine Admin-Rolle.
    #
    # Anmeldung einmalig in einer INTERAKTIVEN Sitzung, danach liegt das Token im Zwischen-
    # speicher des SDK und dieses Skript findet es:
    #   Connect-MgGraph -Scopes Mail.ReadWrite -UseDeviceAuthentication
    [Parameter(Mandatory, ParameterSetName = 'Delegated')]
    [switch]$Delegated,

    [Parameter(Mandatory, ParameterSetName = 'Online')]
    [switch]$Online,

    [Parameter(ParameterSetName = 'Online')]
    [string]$TenantId,

    [Parameter(ParameterSetName = 'Online')]
    [string]$ClientId,

    [Parameter(ParameterSetName = 'Online')]
    [securestring]$ClientSecret
)

$script:Version = '1.2.0'

# Rückfragen und Modulinstallation: Block aus build/Prolog.Start.ps1, gepflegt von build/Sync-Prolog.ps1.
# Sprache automatisch aus der Windows-Anzeigesprache: Deutsch auf deutschem Windows, sonst Englisch.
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

$ErrorActionPreference = 'Stop'

# Titelzeile des Konsolenfensters: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Testpostfach füllen' 'Populate test mailbox') + "  -  $script:BlogUrl" } catch { }

function Wait-RunEnd {
    # Hält das Fenster nach "Mit PowerShell ausführen" offen. PowerShell selbst zeigt einen Fehler erst nach
    # dem Warten, wenn sich das Fenster schließt, deshalb steht er schon davor da.
    param([string]$ErrorText)
    if ($toolPrompted -or $script:gewartet) { return }   # das aufrufende Skript wartet
    $script:gewartet = $true
    if ($ErrorText -and [Environment]::CommandLine -match '\.ps1' -and [Environment]::CommandLine -notmatch '-noe') { Write-Host "`n$ErrorText" -ForegroundColor Red }
    Wait-ToolWindow
}
trap { Wait-RunEnd $_.Exception.Message; break }

function Install-EwsManagedApi {
    # Lädt Microsoft.Exchange.WebServices.dll nach Rückfrage aus dem offiziellen NuGet-Paket in $Folder.
    # Dorthin kommt sie nur mit gültiger Signatur von Microsoft. Gibt den Pfad zurück, nichts bei "Nein".
    param([Parameter(Mandatory)][string]$Folder)
    if (-not (Test-ToolInteractive)) { return }
    if (-not (Read-ToolYesNo -DefaultYes -Prompt (Get-ToolText `
        "Die EWS Managed API (Microsoft.Exchange.WebServices.dll) fehlt. Jetzt das offizielle Paket von nuget.org laden und in '$Folder' ablegen?" `
        "The EWS Managed API (Microsoft.Exchange.WebServices.dll) is missing. Download the official package from nuget.org to '$Folder' now?"))) { return }
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('ews-' + [guid]::NewGuid().ToString('N'))
    try {
        $null = New-Item -ItemType Directory -Path $temp -ErrorAction Stop
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $package = Join-Path $temp 'ews.zip'
        Invoke-WebRequest -UseBasicParsing -OutFile $package -ErrorAction Stop `
            -Uri 'https://api.nuget.org/v3-flatcontainer/microsoft.exchange.webservices/2.2.0/microsoft.exchange.webservices.2.2.0.nupkg'
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $file = Join-Path $temp 'Microsoft.Exchange.WebServices.dll'
        $zip = [IO.Compression.ZipFile]::OpenRead($package)
        try {
            $entry = $zip.Entries | Where-Object { $_.Name -eq 'Microsoft.Exchange.WebServices.dll' } | Select-Object -First 1
            if (-not $entry) { throw (Get-ToolText 'Das Paket enthält die DLL nicht.' 'The package does not contain the DLL.') }
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $file)
        } finally { $zip.Dispose() }
        $signature = Get-AuthenticodeSignature -LiteralPath $file
        if ("$($signature.Status)" -ne 'Valid' -or "$($signature.SignerCertificate.Subject)" -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') {
            throw (Get-ToolText "Die DLL trägt keine gültige Signatur von Microsoft ($($signature.Status)) und wird nicht benutzt." `
                                "The DLL has no valid Microsoft signature ($($signature.Status)) and is not used.")
        }
        $null = New-Item -ItemType Directory -Path $Folder -Force -ErrorAction Stop
        Copy-Item -LiteralPath $file -Destination $Folder -Force -ErrorAction Stop
        return (Join-Path $Folder 'Microsoft.Exchange.WebServices.dll')
    } catch {
        throw (Get-ToolText "Die EWS Managed API ließ sich nicht laden: $($_.Exception.Message)" "The EWS Managed API could not be downloaded: $($_.Exception.Message)")
    } finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Format-ToolCommand {
    # Der fertige Befehl zu einem Satz Parameter, zum Kopieren.
    param([string]$Script, [System.Collections.IDictionary]$Arguments)
    $quote = { "'" + ("$args" -replace "'", "''") + "'" }
    $parts = foreach ($name in $Arguments.Keys) {
        $value = $Arguments[$name]
        if ($value -is [switch] -or $value -is [bool]) { if ($value) { "-$name" } }
        elseif ($value -is [array]) { "-$name " + (@($value | ForEach-Object { & $quote $_ }) -join ',') }
        elseif ($value -is [ValueType]) { "-$name $value" }
        else { "-$name " + (& $quote $value) }
    }
    return (@(".\$Script") + @($parts)) -join ' '
}

$pruefAdresse = { param($v) if ($v -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { Get-ToolText 'Bitte eine Mailadresse wie test.user@contoso.com.' 'Please enter a mail address such as test.user@contoso.com.' } }
$pruefGuid    = { param($v) $g = [guid]::Empty; if (-not [guid]::TryParse($v, [ref]$g)) { Get-ToolText 'Bitte eine GUID wie 00000000-0000-0000-0000-000000000000.' 'Please enter a GUID such as 00000000-0000-0000-0000-000000000000.' } }
$pruefZahl    = { param($v) if ($v -notmatch '^[1-9]\d{0,4}$') { Get-ToolText 'Bitte eine ganze Zahl ab 1.' 'Please enter a whole number of 1 or more.' } }

function Read-FillerCall {
    # Fragt ab, was gebraucht wird, und gibt die Parameter für den eigentlichen Aufruf zurück.
    $call = [ordered]@{}
    $weg = (Read-ToolChoice -Prompt (Get-ToolText 'Was soll geschehen?' 'What should happen?') -Options `
        (Get-ToolText 'Postfach mit Testnachrichten füllen' 'Fill the mailbox with test messages'),
        (Get-ToolText 'Testnachrichten dieses Skripts wieder löschen' 'Delete this script''s test messages again')) -eq 1
    $wo = Read-ToolChoice -Prompt (Get-ToolText 'Wo liegt das Postfach?' 'Where is the mailbox?') -Options @(
        (Get-ToolText 'Exchange Server' 'Exchange Server')
        (Get-ToolText 'Exchange Online, mein eigenes Postfach (Anmeldung im Browser)' 'Exchange Online, my own mailbox (sign in via browser)')
        (Get-ToolText 'Exchange Online, anderes Postfach (eigene App-Registrierung mit Mail.ReadWrite)' 'Exchange Online, another mailbox (your own app registration with Mail.ReadWrite)'))
    if ($wo -ne 1) { $call['TargetMailbox'] = Read-ToolValue -Prompt (Get-ToolText 'Adresse des Postfachs' 'Mailbox address') -Check $pruefAdresse }
    if ($wo -eq 1) { $call['Delegated'] = $true }
    if ($wo -eq 2) {
        $call['Online']   = $true
        $call['TenantId'] = Read-ToolValue -Prompt (Get-ToolText 'Tenant-ID (Verzeichnis-ID)' 'Tenant ID (directory ID)') -Check $pruefGuid
        $call['ClientId'] = Read-ToolValue -Prompt (Get-ToolText 'Client-ID (Anwendungs-ID)' 'Client ID (application ID)') -Check $pruefGuid
    }
    if (-not $weg) {
        $tage = 7; $jeTag = 3; $groesseText = '100KB'
        switch (Read-ToolChoice -Prompt (Get-ToolText 'Wie viel?' 'How much?') -Options @(
                (Get-ToolText 'Klein, zum Ausprobieren: 7 Tage mit je 3 Nachrichten zu 100 KB (2 MB)' 'Small, to try it out: 7 days with 3 messages of 100 KB each (2 MB)')
                (Get-ToolText 'Aufbewahrungsrichtlinien: 400 Tage mit je 1 Nachricht zu 50 KB (20 MB)' 'Retention policies: 400 days with 1 message of 50 KB each (20 MB)')
                (Get-ToolText 'Kontingent: 30 Tage, Gesamtmenge wählbar' 'Quota: 30 days, total amount selectable')
                (Get-ToolText 'Eigene Werte' 'Custom values'))) {
            1 { $tage = 400; $jeTag = 1; $groesseText = '50KB' }
            2 {
                $gb = [int](Read-ToolValue -Prompt (Get-ToolText 'Gesamtmenge in GB' 'Total amount in GB') -Default '2' -Check $pruefZahl)
                $mb = if ($wo) { 2.5 } else { 5 }   # Graph nimmt höchstens 3 MB je Anlage
                $tage = 30; $jeTag = [int][Math]::Ceiling($gb * 1024 / $mb / 30); $groesseText = '{0}KB' -f [int]($mb * 1024)
            }
            3 {
                $tage  = [int](Read-ToolValue -Prompt (Get-ToolText 'Tage zurück' 'Days back') -Default '120' -Check $pruefZahl)
                $jeTag = [int](Read-ToolValue -Prompt (Get-ToolText 'Nachrichten je Tag' 'Messages per day') -Default '5' -Check $pruefZahl)
                $groesseText = Read-ToolValue -Prompt (Get-ToolText 'Größe je Nachricht' 'Size per message') -Default '100KB' -Check { param($v)
                    if ($v -notmatch '^\s*([\d.,]*[1-9][\d.,]*)\s*(KB|MB)\s*$') { Get-ToolText 'Bitte eine Größe wie 100KB oder 2MB.' 'Please enter a size such as 100KB or 2MB.' }
                    elseif ($wo -and [double]($Matches[1] -replace ',', '.') * $(if ($Matches[2] -eq 'MB') { 1MB } else { 1KB }) -gt 3MB) { Get-ToolText 'In Exchange Online gehen höchstens 3MB je Nachricht.' 'Exchange Online allows at most 3MB per message.' }
                }
            }
        }
        $call['NumDaysBack'] = $tage; $call['MsgsPerDay'] = $jeTag; $call['MsgSize'] = $groesseText
    }
    $ordnerNamen = 'Inbox', 'SentItems', 'DeletedItems', 'JunkEmail', 'Drafts'
    $call['Folder'] = $ordnerNamen[(Read-ToolChoice -Prompt (Get-ToolText 'Welcher Ordner?' 'Which folder?') -Options `
        (Get-ToolText 'Posteingang' 'Inbox'),
        (Get-ToolText 'Gesendete Elemente' 'Sent Items'),
        (Get-ToolText 'Gelöschte Elemente' 'Deleted Items'),
        (Get-ToolText 'Junk-E-Mail' 'Junk Email'),
        (Get-ToolText 'Entwürfe' 'Drafts'))]
    if ($weg) { $call['Remove'] = $true }
    return $call
}

# Ohne Parameter: abfragen, dann derselbe Aufruf wie mit Parametern. Er fragt vor dem Füllen oder
# Löschen noch einmal nach, sobald Postfach und Menge feststehen.
if (-not $PSBoundParameters.Count -and (Test-ToolInteractive)) {
    $call = Read-FillerCall
    Write-Host ((Get-ToolText "`nBeim nächsten Mal direkt:`n  {0}`n" "`nNext time directly:`n  {0}`n") -f (Format-ToolCommand -Script (Split-Path $PSCommandPath -Leaf) -Arguments $call)) -ForegroundColor Cyan
    $gefragt = $true
    $global:LASTEXITCODE = 0
    try { $toolPrompted = $true; & $PSCommandPath @call } finally { $toolPrompted = $false }
    Wait-RunEnd
    exit $LASTEXITCODE
}
if (-not $TargetMailbox -and -not $Delegated) { $TargetMailbox = Read-ToolValue -Prompt (Get-ToolText 'Adresse des Postfachs' 'Mailbox address') -ParameterName 'TargetMailbox' -Check $pruefAdresse }
if ($Online) {
    if (-not $TenantId) { $TenantId = Read-ToolValue -Prompt (Get-ToolText 'Tenant-ID (Verzeichnis-ID)' 'Tenant ID (directory ID)') -ParameterName 'TenantId' -Check $pruefGuid }
    if (-not $ClientId) { $ClientId = Read-ToolValue -Prompt (Get-ToolText 'Client-ID (Anwendungs-ID)' 'Client ID (application ID)') -ParameterName 'ClientId' -Check $pruefGuid }
    if (-not $ClientSecret) {
        if (-not (Test-ToolInteractive)) { throw (Get-ToolText 'Es fehlt eine Angabe: Client Secret. Ohne Rückfrage bitte als Parameter -ClientSecret (SecureString) übergeben.' 'A value is missing: Client Secret. Without a prompt, pass it as parameter -ClientSecret (SecureString).') }
        $ClientSecret = Read-Host (Get-ToolText 'Client Secret' 'Client secret') -AsSecureString
    }
}

if ($MsgSize -notmatch '^\s*([\d.,]+)\s*(B|KB|MB|GB)?\s*$') {
    throw (Get-ToolText "MsgSize '$MsgSize' nicht verstanden. Erlaubt sind z. B. 100KB, 5MB oder 5242880." "MsgSize '$MsgSize' not understood. Allowed are e.g. 100KB, 5MB or 5242880.")
}
$faktor = switch ($Matches[2]) { 'KB' { 1KB } 'MB' { 1MB } 'GB' { 1GB } default { 1 } }
[int64]$groesse = [double]($Matches[1] -replace ',', '.') * $faktor
if ($groesse -lt 1) { throw (Get-ToolText "MsgSize '$MsgSize' ergibt $groesse Bytes." "MsgSize '$MsgSize' yields $groesse bytes.") }

# Daran erkennt -Remove die eigenen Nachrichten wieder.
$betreffPraefix = 'Date / Time Test Day #'

# Derselbe Praefix, fertig fuer einen OData-$filter in einer URL. Beide Graph-Zweige
# benutzen DIESE eine Fassung, damit die Maskierung nur an einer Stelle steht.
# Das abschliessende '#' muss prozentkodiert sein, sonst liest Graph es als Beginn des
# URL-Fragments, wirft den Rest weg und meldet einen unterminierten String im Filter.
# Reihenfolge zaehlt: erst die OData-Maskierung (' verdoppeln), dann prozentkodieren.
$filterPraefix = [uri]::EscapeDataString($betreffPraefix.Replace("'", "''"))

function Test-OwnSubject {
    # Nur der vollständige Betreff zählt, so wie der Hauptlauf ihn schreibt: "...Day #12 / 3".
    # Antworten ("RE: ...") und Nachrichten, die nur so ähnlich heißen, gehören uns nicht.
    param([string]$Subject)
    return $Subject -cmatch ('^' + [regex]::Escape($script:betreffPraefix) + '\d+ / \d+$')
}

if (-not $Remove) {
    # Zufallsdaten, keine Nullen: eine Datei voller Nullen schrumpft bei der Übertragung
    # und in der Datenbank zusammen. Für Größentests käme sonst eine falsche Zahl heraus.
    Write-Verbose (Get-ToolText "Erzeuge $groesse Bytes Füllmaterial" "Creating $groesse bytes of filler")
    $fuell = New-Object byte[] $groesse
    [System.Security.Cryptography.RandomNumberGenerator]::Create().GetBytes($fuell)
}
$flags = if ($Unread) { 0 } else { 1 }   # PR_MESSAGE_FLAGS: 1 = gelesen, 0 = ungelesen

# Alles ab hier in try/finally: ein gesetzter Zertifikats-Rueckruf gilt fuer den ganzen
# Prozess und darf eine Sitzung nicht ueberdauern - auch nicht nach Fehler oder -Remove.
$script:zertGesetzt = $false
try {
    # ------------------------------------------------- Exchange Online / Graph, DELEGIERT
    # Schreibt ausschliesslich nach /me - also in das Postfach der angemeldeten Person. Damit
    # ist es technisch unmoeglich, versehentlich ein fremdes Postfach zu fuellen.
    if ($Delegated) {

        if (-not $Remove -and $groesse -gt 3MB) {
            throw (Get-ToolText "MsgSize $MsgSize ($groesse Bytes) ist zu groß für Graph (Grenze 3 MB je Anlage)." "MsgSize $MsgSize ($groesse bytes) is too large for Graph (limit 3 MB per attachment).")
        }

        $null = Install-ToolModule -Name Microsoft.Graph.Authentication
        Import-Module Microsoft.Graph.Authentication -ErrorAction Stop

        # Eine bereits bestehende Anmeldung wird wiederverwendet - egal woher sie stammt
        # (interaktiv, Gerätecode, -AccessToken aus einem eigenen Token-Lauf). Ein
        # unbedingtes Connect-MgGraph -Scopes wuerde hier eine ZWEITE, interaktive Anmeldung
        # anstossen und einen unbeaufsichtigten Lauf zum Stehen bringen.
        $kontext = Get-MgContext
        if (-not $kontext -or $kontext.Scopes -notcontains 'Mail.ReadWrite') {
            # Ohne -NoWelcome schreibt das SDK einen Begrüßungsblock, der in Protokollen stört.
            try { $null = Connect-MgGraph -Scopes 'Mail.ReadWrite' -NoWelcome -ErrorAction Stop }
            catch {
                throw (Get-ToolText `
                      ("Anmeldung an Microsoft Graph fehlgeschlagen: $($_.Exception.Message)`n" +
                       "Einmalig in einer INTERAKTIVEN Sitzung anmelden, danach findet dieses Skript das Token:`n" +
                       "  Connect-MgGraph -Scopes Mail.ReadWrite -UseDeviceAuthentication") `
                      ("Sign-in to Microsoft Graph failed: $($_.Exception.Message)`n" +
                       "Sign in once in an INTERACTIVE session, then this script finds the token:`n" +
                       "  Connect-MgGraph -Scopes Mail.ReadWrite -UseDeviceAuthentication"))
            }
            $kontext = Get-MgContext
        }
        if (-not $kontext -or -not $kontext.Account) { throw (Get-ToolText 'Keine Graph-Anmeldung vorhanden.' 'No Graph sign-in available.') }

        # Schutz gegen Verwechslung: Wer -TargetMailbox angibt, muss auch der angemeldete
        # Benutzer sein - sonst fuellt man im Glauben an das eine das andere Postfach.
        if ($TargetMailbox -and $kontext.Account -ne $TargetMailbox) {
            throw (Get-ToolText `
                  ("Angemeldet ist '$($kontext.Account)', angegeben wurde '$TargetMailbox'.`n" +
                   "Im delegierten Modus wird immer das Postfach der angemeldeten Person gefüllt. " +
                   "Entweder -TargetMailbox '$($kontext.Account)' setzen oder sich als '$TargetMailbox' anmelden.") `
                  ("Signed in is '$($kontext.Account)', but '$TargetMailbox' was specified.`n" +
                   "In delegated mode the mailbox of the signed-in person is always filled. " +
                   "Either set -TargetMailbox '$($kontext.Account)' or sign in as '$TargetMailbox'."))
        }
        $TargetMailbox = $kontext.Account
        Write-Verbose (Get-ToolText "Angemeldet als $($kontext.Account), Berechtigungen: $($kontext.Scopes -join ', ')" "Signed in as $($kontext.Account), permissions: $($kontext.Scopes -join ', ')")

        $ziel = "/v1.0/me/mailFolders/$($Folder.ToLower())/messages"
        if (-not $Remove) { $b64 = [Convert]::ToBase64String($fuell) }

        function Find-TestMessages {
            $uri = "{0}?`$filter=startswith(subject,'{1}')&`$select=id,subject&`$top=100" -f $script:ziel, $script:filterPraefix
            while ($uri) {
                $seite = Invoke-MgGraphRequest -Method GET -Uri $uri -ErrorAction Stop
                foreach ($m in $seite.value) { [pscustomobject]@{ Id = $m.id; Subject = $m.subject } }
                $uri = $seite.'@odata.nextLink'
            }
        }

        function Remove-MessageBlock {
            param([object[]]$Ids)
            foreach ($id in $Ids) { $null = Invoke-MgGraphRequest -Method DELETE -Uri "$script:ziel/$id" -ErrorAction Stop }
            return $Ids.Count
        }

        function New-TestMessage {
            param([datetime]$Zeitpunkt, [string]$Betreff)

            $stempel = $Zeitpunkt.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
            $rumpf = @{
                subject      = $Betreff
                body         = @{ contentType = 'Text'; content = 'Testnachricht zur Prüfung datumsabhängiger Funktionen.' }
                toRecipients = @(@{ emailAddress = @{ address = $script:kontext.Account } })
                isRead       = (-not $script:Unread)
                singleValueExtendedProperties = @(
                    @{ id = 'SystemTime 0x0E06'; value = $stempel }   # PR_MESSAGE_DELIVERY_TIME
                    @{ id = 'SystemTime 0x0039'; value = $stempel }   # PR_CLIENT_SUBMIT_TIME
                    @{ id = 'Integer 0x0E07';    value = "$script:flags" }
                )
                attachments  = @(@{
                    '@odata.type' = '#microsoft.graph.fileAttachment'
                    name          = 'fuelldaten.bin'
                    contentBytes  = $script:b64
                })
            }

            for ($versuch = 1; $versuch -le 5; $versuch++) {
                try { $null = Invoke-MgGraphRequest -Method POST -Uri $script:ziel -Body $rumpf -ErrorAction Stop; return }
                catch {
                    $code = $_.Exception.Response.StatusCode.value__
                    if ($code -ne 429 -and $code -ne 503) { throw }
                    Write-Warning (Get-ToolText "Graph bremst (HTTP $code), warte 10 s" "Graph is throttling (HTTP $code), waiting 10 s")
                    Start-Sleep -Seconds 10
                }
            }
            throw (Get-ToolText 'Graph bremst dauerhaft - Lauf abgebrochen.' 'Graph keeps throttling - run aborted.')
        }
    }
    # ----------------------------------------------------------------- Exchange Online / Graph
    elseif ($Online) {

        # Graph nimmt Anlagen beim Erstellen nur bis 3 MB in einem Rutsch; darüber braucht es
        # eine Upload-Session. Lieber hier abbrechen als nach 400 Nachrichten.
        if (-not $Remove -and $groesse -gt 3MB) {
            throw (Get-ToolText "MsgSize $MsgSize ($groesse Bytes) ist zu groß für Graph (Grenze 3 MB je Anlage). Kleinere Anlage und mehr Nachrichten verwenden." "MsgSize $MsgSize ($groesse bytes) is too large for Graph (limit 3 MB per attachment). Use a smaller attachment and more messages.")
        }

        # Über NetworkCredential statt Marshal: dort gibt .NET den nicht verwalteten
        # Zwischenspeicher selbst frei; ein eigener BSTR bliebe bis Prozessende im Speicher.
        $geheim = (New-Object System.Management.Automation.PSCredential('client', $ClientSecret)).GetNetworkCredential().Password

        $token = (Invoke-RestMethod -Method Post -Uri "https://login.microsoftonline.com/$TenantId/oauth2/v2.0/token" -Body @{
            client_id     = $ClientId
            client_secret = $geheim
            scope         = 'https://graph.microsoft.com/.default'
            grant_type    = 'client_credentials'
        }).access_token
        $geheim = $null
        Write-Verbose (Get-ToolText 'Graph-Token erhalten' 'Graph token received')

        $kopf  = @{ Authorization = "Bearer $token"; 'Content-Type' = 'application/json' }
        $ziel  = "https://graph.microsoft.com/v1.0/users/$TargetMailbox/mailFolders/$($Folder.ToLower())/messages"
        if (-not $Remove) { $b64 = [Convert]::ToBase64String($fuell) }

        function Find-TestMessages {
            $uri = "{0}?`$filter=startswith(subject,'{1}')&`$select=id,subject&`$top=100" -f $script:ziel, $script:filterPraefix
            while ($uri) {
                $seite = Invoke-RestMethod -Method Get -Headers $script:kopf -Uri $uri -ErrorAction Stop
                foreach ($m in $seite.value) { [pscustomobject]@{ Id = $m.id; Subject = $m.subject } }
                $uri = $seite.'@odata.nextLink'
            }
        }

        function Remove-MessageBlock {
            param([object[]]$Ids)
            foreach ($id in $Ids) { $null = Invoke-RestMethod -Method Delete -Headers $script:kopf -Uri "$script:ziel/$id" -ErrorAction Stop }
            return $Ids.Count
        }

        function New-TestMessage {
            param([datetime]$Zeitpunkt, [string]$Betreff)

            $stempel = $Zeitpunkt.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
            $rumpf = @{
                subject      = $Betreff
                body         = @{ contentType = 'Text'; content = 'Testnachricht zur Prüfung datumsabhängiger Funktionen.' }
                from         = @{ emailAddress = @{ address = $TargetMailbox } }
                toRecipients = @(@{ emailAddress = @{ address = $TargetMailbox } })
                isRead       = (-not $script:Unread)
                singleValueExtendedProperties = @(
                    @{ id = 'SystemTime 0x0E06'; value = $stempel }   # PR_MESSAGE_DELIVERY_TIME
                    @{ id = 'SystemTime 0x0039'; value = $stempel }   # PR_CLIENT_SUBMIT_TIME
                    @{ id = 'Integer 0x0E07';    value = "$script:flags" }
                )
                attachments  = @(@{
                    '@odata.type' = '#microsoft.graph.fileAttachment'
                    name          = 'fuelldaten.bin'
                    contentBytes  = $script:b64
                })
            } | ConvertTo-Json -Depth 6 -Compress

            # Graph wirft bei Last 429 mit Retry-After. Ohne Behandlung bricht ein langer
            # Lauf mitten im Zeitraum ab und hinterlässt ein halb gefülltes Postfach.
            for ($versuch = 1; $versuch -le 5; $versuch++) {
                try {
                    Invoke-RestMethod -Method Post -Uri $script:ziel -Headers $script:kopf -Body $rumpf | Out-Null
                    return
                }
                catch {
                    $code = $_.Exception.Response.StatusCode.value__
                    if ($code -ne 429 -and $code -ne 503) { throw }
                    $warte = 10
                    try { $warte = [int]$_.Exception.Response.Headers['Retry-After'] } catch { }
                    Write-Warning (Get-ToolText "Graph bremst (HTTP $code), warte $warte s" "Graph is throttling (HTTP $code), waiting $warte s")
                    Start-Sleep -Seconds $warte
                }
            }
            throw (Get-ToolText 'Graph bremst dauerhaft - Lauf abgebrochen.' 'Graph keeps throttling - run aborted.')
        }
    }
    # ------------------------------------------------------------------ Exchange Server / EWS
    else {

        # Die DLL liegt auf jedem Exchange-Server im Bin-Verzeichnis. Erst dort suchen, dann
        # an den Orten, wo das Managed-API-Paket oder NuGet sie ablegt, und neben dem Skript.
        $dll = @(
            "$env:ExchangeInstallPath\Bin\Microsoft.Exchange.WebServices.dll"
            'C:\Program Files\Microsoft\Exchange\Web Services\2.2\Microsoft.Exchange.WebServices.dll'
            'C:\Program Files\PackageManagement\NuGet\Packages\Microsoft.Exchange.WebServices.2.2\lib\40\Microsoft.Exchange.WebServices.dll'
            "$PSScriptRoot\lib\Microsoft.Exchange.WebServices.dll"
        ) | Where-Object { $_ -and (Test-Path $_) } | Select-Object -First 1

        if (-not $dll) { $dll = Install-EwsManagedApi -Folder "$PSScriptRoot\lib" }
        if (-not $dll) {
            throw (Get-ToolText "Microsoft.Exchange.WebServices.dll nicht gefunden. Auf einem Exchange-Server liegt sie unter <ExchangeInstallPath>\Bin. Sonst aus dem NuGet-Paket Microsoft.Exchange.WebServices nach '$PSScriptRoot\lib' kopieren oder das Skript von Hand starten, dann bietet es den Abruf an." "Microsoft.Exchange.WebServices.dll not found. On an Exchange server it is under <ExchangeInstallPath>\Bin. Otherwise copy it from the NuGet package Microsoft.Exchange.WebServices to '$PSScriptRoot\lib', or start the script by hand, then it offers the download.")
        }
        Write-Verbose "EWS Managed API: $dll"
        Add-Type -Path $dll

        if ($SkipCertificateCheck) {
            # Nur fuer den Exchange-Host: die EWS Managed API kennt keinen Rueckruf je Anfrage,
            # also der prozessweite, eingeschraenkt auf die Hostnamen und am Ende zurueckgesetzt.
            # Andere Ziele (etwa Anmeldedienste) werden weiter geprueft.
            $script:zertHosts = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
            if ($EwsUrl) { [void]$script:zertHosts.Add(([Uri]$EwsUrl).Host) }
            else {
                $domain = ($TargetMailbox -split '@')[-1]
                [void]$script:zertHosts.Add("autodiscover.$domain"); [void]$script:zertHosts.Add($domain)
            }
            $zertErlaubt = $script:zertHosts
            $script:zertVorher = [System.Net.ServicePointManager]::ServerCertificateValidationCallback
            $script:zertGesetzt = $true
            [System.Net.ServicePointManager]::ServerCertificateValidationCallback = {
                param($sender, $certificate, $chain, $sslPolicyErrors)
                if ($sslPolicyErrors -eq [System.Net.Security.SslPolicyErrors]::None) { return $true }
                $request = $sender -as [System.Net.HttpWebRequest]
                return ($null -ne $request -and $zertErlaubt.Contains($request.RequestUri.Host))
            }.GetNewClosure()
        }

        $svc = New-Object Microsoft.Exchange.WebServices.Data.ExchangeService(
                   [Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2013_SP1)

        if ($Credential) { $svc.Credentials = $Credential.GetNetworkCredential() }
        else             { $svc.UseDefaultCredentials = $true }

        if ($EwsUrl) { $svc.Url = [Uri]$EwsUrl }
        else {
            Write-Verbose (Get-ToolText "Autodiscover für $TargetMailbox" "Autodiscover for $TargetMailbox")
            try { $svc.AutodiscoverUrl($TargetMailbox, { $true }) }
            catch {
                $m = Get-ToolText "Autodiscover findet zu $TargetMailbox keinen EWS-Endpunkt: $($_.Exception.Message)" "Autodiscover finds no EWS endpoint for $TargetMailbox`: $($_.Exception.Message)"
                if (-not $gefragt) { throw ($m + (Get-ToolText "`nMit -EwsUrl https://<Exchange-Server>/EWS/Exchange.asmx geht es ohne Autodiscover." "`nWith -EwsUrl https://<Exchange-Server>/EWS/Exchange.asmx it works without Autodiscover.")) }
                Write-Host $m -ForegroundColor Yellow
                $svc.Url = [Uri](Read-ToolValue -Prompt (Get-ToolText 'EWS-Adresse, etwa https://<Exchange-Server>/EWS/Exchange.asmx (beim nächsten Mal als -EwsUrl)' 'EWS address, e.g. https://<Exchange-Server>/EWS/Exchange.asmx (next time as -EwsUrl)') `
                    -Check { param($v) if ($v -notmatch '^https://[^/<>]+/\S+$') { Get-ToolText 'Bitte eine Adresse mit https://.' 'Please enter an address with https://.' } })
            }
        }
        Write-Verbose (Get-ToolText "EWS-Endpunkt: $($svc.Url)" "EWS endpoint: $($svc.Url)")
        # Autodiscover kann auf einen vorher unbekannten Host zeigen.
        if ($SkipCertificateCheck) { [void]$script:zertHosts.Add($svc.Url.Host) }

        if ($Impersonate) {
            $svc.ImpersonatedUserId = New-Object Microsoft.Exchange.WebServices.Data.ImpersonatedUserId(
                [Microsoft.Exchange.WebServices.Data.ConnectingIdType]::SmtpAddress, $TargetMailbox)
        }

        # Ordner über die Adresse des Postfachs binden - so funktioniert es mit Vollzugriff
        # genauso wie mit Impersonation.
        # [Typ]::$Variable trägt bei Enums nicht zuverlässig - Enum::Parse ist der sichere Weg.
        $wkf = [Enum]::Parse([Microsoft.Exchange.WebServices.Data.WellKnownFolderName], $Folder)
        $ordnerId = New-Object Microsoft.Exchange.WebServices.Data.FolderId($wkf, $TargetMailbox)

        # EWS meldet fehlenden Zugriff als "Connection did not succeed. Try again later." -
        # das liest sich wie ein Netzwerkproblem und schickt einen auf die falsche Spur.
        # Darum hier die tatsächlich wahrscheinliche Ursache nennen.
        try {
            $script:ordner = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($svc, $ordnerId)
        }
        catch {
            $m = $_.Exception.Message
            if ($m -match 'Cannot open mailbox|Connection did not succeed|ErrorAccessDenied') {
                throw (Get-ToolText `
                      ("Zugriff auf $TargetMailbox nicht möglich. EWS meldet: $m`n" +
                       "Wahrscheinlich fehlt die Berechtigung. Entweder Vollzugriff vergeben:`n" +
                       "  Add-MailboxPermission -Identity '$TargetMailbox' -User '$env:USERDOMAIN\$env:USERNAME' -AccessRights FullAccess`n" +
                       "oder mit -Impersonate arbeiten (braucht die RBAC-Rolle ApplicationImpersonation).") `
                      ("Cannot access $TargetMailbox. EWS reports: $m`n" +
                       "The permission is probably missing. Either grant full access:`n" +
                       "  Add-MailboxPermission -Identity '$TargetMailbox' -User '$env:USERDOMAIN\$env:USERNAME' -AccessRights FullAccess`n" +
                       "or use -Impersonate (needs the RBAC role ApplicationImpersonation)."))
            }
            if ($m -match 'trust relationship|Vertrauensstellung') {
                throw (Get-ToolText `
                      ("Dem Zertifikat von $($svc.Url.Host) wird hier nicht vertraut. EWS meldet: $m`n" +
                       "Mit -EwsUrl einen Namen angeben, der im Zertifikat steht, oder in einer Testumgebung -SkipCertificateCheck setzen.") `
                      ("The certificate of $($svc.Url.Host) is not trusted here. EWS reports: $m`n" +
                       "Specify a name with -EwsUrl that appears in the certificate, or set -SkipCertificateCheck in a test environment."))
            }
            if ($m -match '401|Unauthorized') {
                throw (Get-ToolText `
                      ("Anmeldung an $($svc.Url) abgewiesen (401). EWS meldet: $m`n" +
                       "Läuft das Skript auf dem Exchange-Server selbst, sperrt Windows den Zugriff über einen " +
                       "anderen Namen als den Computernamen (NTLM-Loopback). Dann -EwsUrl mit dem Servernamen " +
                       "angeben, nicht mit dem Namen des Lastausgleichs.") `
                      ("Sign-in to $($svc.Url) rejected (401). EWS reports: $m`n" +
                       "If the script runs on the Exchange server itself, Windows blocks access via a " +
                       "name other than the computer name (NTLM loopback). Then specify -EwsUrl with the server name, " +
                       "not with the load balancer name."))
            }
            throw
        }

        $script:propLieferung = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x0E06, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)
        $script:propVersand   = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x0039, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::SystemTime)
        $script:propFlags     = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(0x0E07, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::Integer)
        $script:svc = $svc

        function Find-TestMessages {
            $filter = New-Object 'Microsoft.Exchange.WebServices.Data.SearchFilter+ContainsSubstring'(
                [Microsoft.Exchange.WebServices.Data.ItemSchema]::Subject, $script:betreffPraefix,
                [Microsoft.Exchange.WebServices.Data.ContainmentMode]::Prefixed,
                [Microsoft.Exchange.WebServices.Data.ComparisonMode]::Exact)
            $sicht = New-Object Microsoft.Exchange.WebServices.Data.ItemView(500)
            do {
                $seite = $script:ordner.FindItems($filter, $sicht)
                foreach ($it in $seite.Items) { [pscustomobject]@{ Id = $it.Id; Subject = $it.Subject } }
                if ($seite.MoreAvailable) { $sicht.Offset = $seite.NextPageOffset }
            } while ($seite.MoreAvailable)
        }

        function Remove-MessageBlock {
            param([object[]]$Ids)
            # Typisierte Liste: ein PowerShell-Array aus object[] bindet nicht an
            # IEnumerable<ItemId>, DeleteItems scheitert dann an der Signatur.
            $liste = New-Object 'System.Collections.Generic.List[Microsoft.Exchange.WebServices.Data.ItemId]'
            foreach ($id in $Ids) { $liste.Add($id) }
            # HardDelete, damit der Platz wirklich frei wird. Bei Litigation Hold oder
            # Single Item Recovery bleiben die Elemente dennoch in Recoverable Items.
            $antworten = $script:svc.DeleteItems($liste, [Microsoft.Exchange.WebServices.Data.DeleteMode]::HardDelete, $null, $null)
            $weg = 0
            foreach ($a in $antworten) {
                if ("$($a.Result)" -eq 'Error') { Write-Warning (Get-ToolText "Nicht gelöscht: $($a.ErrorMessage)" "Not deleted: $($a.ErrorMessage)") } else { $weg++ }
            }
            return $weg
        }

        function New-TestMessage {
            param([datetime]$Zeitpunkt, [string]$Betreff)

            $m = New-Object Microsoft.Exchange.WebServices.Data.EmailMessage($script:svc)
            $m.Subject = $Betreff
            $m.Body    = 'Testnachricht zur Prüfung datumsabhängiger Funktionen.'
            $m.From    = $TargetMailbox
            $m.ToRecipients.Add($TargetMailbox) | Out-Null
            $m.SetExtendedProperty($script:propLieferung, $Zeitpunkt)
            $m.SetExtendedProperty($script:propVersand,   $Zeitpunkt)
            $m.SetExtendedProperty($script:propFlags,     $script:flags)
            # Bytes statt Dateiname: keine Temp-Datei, die liegen bleibt.
            $m.Attachments.AddFileAttachment('fuelldaten.bin', $script:fuell) | Out-Null
            $m.Save($script:ordner.Id)
        }
    }

    # ------------------------------------------------------------------------------ Hauptlauf
    if ($Remove) {
        Write-Host ((Get-ToolText "Lösche Testnachrichten aus {0} / {1}" "Deleting test messages from {0} / {1}") -f $TargetMailbox, $Folder)
        # Erst vollständig suchen, dann löschen: Was die Suche liefert und nicht uns gehört oder
        # sich nicht löschen lässt, würde eine Schleife "suchen, bis nichts mehr kommt" nie beenden.
        $eigene = @(Find-TestMessages | Where-Object { Test-OwnSubject $_.Subject })
        if (-not $eigene.Count) { Write-Host (Get-ToolText "Keine Testnachrichten in $Folder. Beim Füllen einen anderen Ordner gewählt? Dann -Folder angeben." "No test messages in $Folder. Chose a different folder when filling? Then specify -Folder.") -ForegroundColor Yellow }
        elseif ($gefragt -and -not (Read-ToolYesNo -Prompt (Get-ToolText "$($eigene.Count) Testnachrichten aus $TargetMailbox endgültig löschen?" "Permanently delete $($eigene.Count) test messages from $TargetMailbox`?"))) {
            Write-Host (Get-ToolText 'Abgebrochen, nichts gelöscht.' 'Cancelled, nothing deleted.')
            return
        }
        $weg = 0
        for ($i = 0; $i -lt $eigene.Count; $i += 100) {
            $block = @($eigene[$i..([Math]::Min($i + 99, $eigene.Count - 1))] | ForEach-Object { $_.Id })
            $weg += Remove-MessageBlock -Ids $block
            Write-Progress -Activity (Get-ToolText 'Lösche Testnachrichten' 'Deleting test messages') -Status (Get-ToolText "$weg von $($eigene.Count) gelöscht" "$weg of $($eigene.Count) deleted")
        }
        Write-Progress -Activity (Get-ToolText 'Lösche Testnachrichten' 'Deleting test messages') -Completed
        Write-Host (Get-ToolText "Fertig: $weg Nachrichten gelöscht" "Done: $weg messages deleted")
        if ($weg -lt $eigene.Count) { throw (Get-ToolText "$($eigene.Count - $weg) von $($eigene.Count) Testnachrichten ließen sich nicht löschen." "$($eigene.Count - $weg) of $($eigene.Count) test messages could not be deleted.") }
        return
    }

    $heute   = Get-Date
    $gesamt  = $NumDaysBack * $MsgsPerDay
    $fehler  = 0
    $erzeugt = 0
    $abstand = [int](600 / [Math]::Max($MsgsPerDay, 1))   # Nachrichten über den Arbeitstag verteilen

    # Der Modustext haengt am Parametersatz, nicht an einzelnen Schaltern: eine Abfrage auf
    # $Online allein wuerde den delegierten Lauf als "EWS" ausgeben. Ein kuenftiger vierter
    # Modus faellt hier auf, statt still einen falschen Namen zu erben.
    $modus = switch ($PSCmdlet.ParameterSetName) {
        'OnPrem'    { 'EWS' }
        'Delegated' { Get-ToolText 'Graph, delegiert (eigenes Postfach)' 'Graph, delegated (own mailbox)' }
        'Online'    { Get-ToolText 'Graph, App-Berechtigung' 'Graph, application permission' }
        default     { Get-ToolText "unbenannt: $($PSCmdlet.ParameterSetName)" "unnamed: $($PSCmdlet.ParameterSetName)" }
    }
    Write-Host ((Get-ToolText "Ziel: {0} / {1}   Modus: {2}" "Target: {0} / {1}   Mode: {2}") -f $TargetMailbox, $Folder, $modus)
    # Kleine Laeufe als "0,00 GB" auszugeben hilft niemandem - Einheit nach Groesse waehlen.
    function Format-Menge {
        param([double]$Bytes)
        if ($Bytes -ge 1GB) { '{0:N2} GB' -f ($Bytes / 1GB) }
        elseif ($Bytes -ge 1MB) { '{0:N1} MB' -f ($Bytes / 1MB) }
        else { '{0:N0} KB' -f ($Bytes / 1KB) }
    }

    Write-Host ((Get-ToolText "Plan: {0} Nachrichten à {1:N0} KB = {2} über {3} Tage" "Plan: {0} messages of {1:N0} KB each = {2} over {3} days") -f `
        $gesamt, ($groesse / 1KB), (Format-Menge ($gesamt * $groesse)), $NumDaysBack)
    # Nur im Abfrageweg: ein Aufruf mit Parametern läuft ohne Rückfrage.
    if ($gefragt -and -not (Read-ToolYesNo -Prompt (Get-ToolText "Jetzt $gesamt Nachrichten in $TargetMailbox anlegen?" "Create $gesamt messages in $TargetMailbox now?"))) {
        Write-Host (Get-ToolText 'Abgebrochen, nichts angelegt.' 'Cancelled, nothing created.')
        return
    }

    for ($i = 0; $i -lt $NumDaysBack; $i++) {
        $tag = $heute.AddDays(-$i).Date.AddHours(8)

        for ($j = 0; $j -lt $MsgsPerDay; $j++) {
            try {
                New-TestMessage -Zeitpunkt $tag.AddMinutes($j * $abstand) `
                                -Betreff ("{0}{1} / {2}" -f $betreffPraefix, ($i + 1), ($j + 1))
                $erzeugt++
            }
            catch {
                $fehler++
                Write-Warning ((Get-ToolText "Tag {0}, Nachricht {1}: {2}" "Day {0}, message {1}: {2}") -f ($i + 1), ($j + 1), $_.Exception.Message)
                if ($fehler -ge 5 -and $erzeugt -eq 0) { throw (Get-ToolText 'Fünf Fehler ohne eine einzige erfolgreiche Nachricht - Abbruch.' 'Five errors without a single successful message - aborting.') }
            }
        }

        Write-Progress -Activity (Get-ToolText 'Erzeuge Nachrichten' 'Creating messages') `
                       -Status (Get-ToolText "Tag $($i + 1) von $NumDaysBack - $erzeugt erzeugt, $fehler Fehler" "Day $($i + 1) of $NumDaysBack - $erzeugt created, $fehler errors") `
                       -PercentComplete (($i / $NumDaysBack) * 100)
    }
    Write-Progress -Activity (Get-ToolText 'Erzeuge Nachrichten' 'Creating messages') -Completed

    Write-Host ((Get-ToolText "Fertig: {0} Nachrichten erzeugt, {1} Fehler, rund {2} geschrieben" "Done: {0} messages created, {1} errors, about {2} written") -f `
        $erzeugt, $fehler, (Format-Menge ($erzeugt * $groesse)))
    $zurueck = [ordered]@{ TargetMailbox = $TargetMailbox; Folder = $Folder }
    foreach ($n in 'Delegated', 'Online', 'TenantId', 'ClientId', 'EwsUrl', 'Impersonate', 'SkipCertificateCheck') {
        $wert = (Get-Variable -Name $n -ErrorAction SilentlyContinue).Value
        if ($wert) { $zurueck[$n] = $wert }
    }
    $zurueck['Remove'] = $true
    Write-Host ((Get-ToolText "Wieder löschen mit:`n  {0}" "Delete again with:`n  {0}") -f (Format-ToolCommand -Script (Split-Path $PSCommandPath -Leaf) -Arguments $zurueck)) -ForegroundColor Cyan
}
catch { $abbruch = $_.Exception.Message; throw }
finally {
    if ($script:zertGesetzt) {
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $script:zertVorher
    }
    Wait-RunEnd $abbruch
}
if ($fehler -gt 0) { exit 1 }
