<#
.SYNOPSIS
    GUI front-end for Invoke-AcmeExchangeCert.ps1 - edit configuration and run the
    setup / renewal / task actions with a few clicks. No console needed for config;
    long-running actions (Azure setup, issuance) open a console so you can watch progress
    and complete the Azure device-code sign-in.

    Layout: a menu bar (File / Language / Help) over grouped sections
    (Certificate, DNS provider, Exchange, Notifications, "Run now", Scheduled task),
    and a log pane that grows when the window is resized taller. The scheduled task is
    presented as the recommended steady-state; the two "Run now" buttons are the
    one-time / manual path. UI language (de/en) switches at runtime and is stored in config.

.NOTES
    Run elevated. Part of the AcmeExchange bundle; keep it next to
    Invoke-AcmeExchangeCert.ps1 and the lib\ folder. License: MIT.
#>
[CmdletBinding()]
param(
    [string]$ConfigPath = 'C:\Tools\AcmeExchange\config.json',
    [string]$EnginePath,
    [switch]$SelfTest    # build the form and exit (no window) - for validation
)

$ErrorActionPreference = 'Stop'

# Single place for the version number; build and release tag read it from here.
$script:Version = '1.1.1'

# --- locate bundle + engine (works as .ps1 and when wrapped into an .exe by PS2EXE) ---
$BundleRoot =
    if ($PSScriptRoot) { $PSScriptRoot }
    elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
    else { Split-Path ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) -Parent }
if (-not $EnginePath) { $EnginePath = Join-Path $BundleRoot 'Invoke-AcmeExchangeCert.ps1' }
$InstallDir = Join-Path $env:ProgramFiles 'AcmeExchange'   # same place as in the engine
if (-not (Test-Path $EnginePath)) { throw "Engine script not found: $EnginePath" }

# Setup.exe asks for administrative rights by itself; started as a script, restart with them.
# Without them every button would fail in the engine.
if ($PSCommandPath -and -not $SelfTest) {
    $me = New-Object Security.Principal.WindowsPrincipal ([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $me.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        Start-Process -FilePath powershell.exe -Verb RunAs -ArgumentList @('-NoProfile', '-ExecutionPolicy', 'Bypass',
            '-File', "`"$PSCommandPath`"", '-ConfigPath', "`"$ConfigPath`"", '-EnginePath', "`"$EnginePath`"")
        return
    }
}

# --- load the engine's pure helpers (config skeleton + DNS provider table) ---
$engineAst = [System.Management.Automation.Language.Parser]::ParseFile($EnginePath, [ref]$null, [ref]$null)
$script:BootstrapClientId = '1950a258-227b-4e31-a9cf-717495945fc2'
foreach ($fn in 'Get-DefaultConfig', 'Get-DnsProviders') {
    $def = $engineAst.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq $fn }, $false)
    # Funktion aus dem Syntaxbaum übernehmen. Kein Dot-Sourcing einer eigenen Datei: das scheitert
    # in Setup.exe an der Ausführungsrichtlinie, wenn das ZIP aus dem Internet stammt.
    # Gilt nur für Funktionen ohne Parameter in Klammern hinter dem Namen - die gingen dabei verloren.
    if ($def -and $def[0].Parameters) { throw "$fn has parameters and cannot be taken over this way." }
    if ($def) { Set-Item -Path "function:script:$fn" -Value $def[0].Body.GetScriptBlock() }
}

function New-Config { if (Get-Command Get-DefaultConfig -ErrorAction SilentlyContinue) { return Get-DefaultConfig } else { return [ordered]@{} } }
$script:Providers = if (Get-Command Get-DnsProviders -ErrorAction SilentlyContinue) { Get-DnsProviders } else { [ordered]@{ 'Azure' = @{ Plugin = 'Azure'; Bootstrap = $true; Fields = @() } } }

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:BlogUrl = 'https://blog.zarenko.net'

# grey placeholder text for empty text boxes - shown as fill-in help on a fresh start, never
# stored. A label inside the text box; it stays visible on focus
# (set off to the right, so the caret remains visible) and disappears as soon as there is text.
function Set-Cue($ctrl, [string]$text) {
    if (-not $ctrl) { return }
    $cue = $ctrl.Controls['cue']
    if (-not $cue) {
        $cue = New-Object System.Windows.Forms.Label
        $cue.Name = 'cue'; $cue.AutoEllipsis = $true
        $cue.Location = New-Object System.Drawing.Point(3, 1)
        $cue.Size = New-Object System.Drawing.Size(($ctrl.ClientSize.Width - 4), ($ctrl.ClientSize.Height - 1))
        $cue.Anchor = 'Top, Bottom, Left, Right'
        $cue.ForeColor = [System.Drawing.SystemColors]::GrayText
        $cue.Cursor = [System.Windows.Forms.Cursors]::IBeam
        $cue.Add_MouseDown({ [void]$this.Parent.Focus() })
        $ctrl.Controls.Add($cue)
        $ctrl.Add_TextChanged({ $this.Controls['cue'].Visible = -not $this.Text })
    }
    $cue.Text = $text
    $cue.Visible = -not $ctrl.Text
}

# --------------------------------------------------------------- localization
$script:Lang = 'de'
$script:Strings = @{
    de = @{
        title      = 'Exchange ACME Zertifikat Setup - https://blog.zarenko.net'
        mFile='Datei'; mLoad='Konfiguration laden'; mSave='Konfiguration speichern'; mExit='Beenden'
        mLang='Sprache'; mDe='Deutsch'; mEn='English'
        mHelp='Hilfe'; mStatus='Status anzeigen'; mLogDir='Log-Verzeichnis öffnen'; mAbout='Über ...'
        gCert='Zertifikat (ACME)'; gDns='DNS-Anbieter'; gExch='Exchange'; gNotify='Benachrichtigungen'
        gRun='Jetzt ausführen (manuell)'; gTaskRec='Geplante Aufgabe (empfohlen)'; gLog='Protokoll'
        lDomains='Domains (Komma):'; lContact='Kontakt-E-Mail:'
        lProvider='DNS-Anbieter:'; lSub='Azure Subscription-ID:'; lApp='App-Anzeigename:'; subHint='(leer = automatisch aus der Zone)'
        lServers='Server (Komma):'; lServices='Dienste:'; lHome='Arbeitsverzeichnis:'
        lSmtp='SMTP-Server:Port:'; lFrom='Absender:'; lTo='Empfänger:'; lWarn='Warnung (Tage):'
        lTaskName='Aufgabenname:'; lTaskTime='Startzeit (HH:mm):'
        gMode='Woher kommt das Zertifikat?'; rAcme="Let's Encrypt (ACME) holen und erneuern"; rPfx='Vorhandenes PFX importieren'
        gPfx='PFX importieren'; lPfxFile='PFX-Datei:'; lDrop='Ablageordner:'; lPfxPw='PFX-Kennwort:'; bBrowse='Durchsuchen ...'
        cuePfxFile='leer = neueste PFX-Datei im Ablageordner'; pfxFilter='PFX-Datei (*.pfx)|*.pfx|Alle Dateien (*.*)|*.*'
        pwStored='Kennwort ist gespeichert'; pwMissing='Noch kein Kennwort gespeichert'
        hintPfx='Der geplante Task installiert jede neue PFX-Datei aus dem Ablageordner von selbst. Das Kennwort liegt verschlüsselt auf diesem Computer und muss zu jeder Datei passen.'
        cKeep='Standard-SMTP-Zertifikat unverändert lassen'
        tipKeep="Mit diesem Zertifikat verschlüsseln Exchange-Server die Mails untereinander. Dafür genügt das selbstsignierte.`nOhne Haken übernimmt jedes neue Zertifikat auch diese Aufgabe."
        cStaging='Staging (Test-Zertifikat, keine Installation)'; cSuccess='Erfolgsmail senden'
        bDiscover='Ermitteln'; bSetupAzure='1. Azure einrichten (einmalig)'; bSetupPrep='1. Vorbereiten (einmalig)'
        bRenew='2. Zertifikat holen + installieren'
        bPfxPw='1. Kennwort speichern (einmalig)'; bPfxRun='2. PFX prüfen + installieren ...'
        hintRunPfx='Mit "1" das Kennwort einmal verschlüsselt speichern. "2" prüft die Datei und zeigt, was sich ändert. Installiert wird erst nach deiner Bestätigung.'
        hintTaskPfx='Empfohlen: Einmal "Task anlegen" - der Task schaut täglich in den Ablageordner und installiert eine neue PFX-Datei ohne Rückfrage.'
        vDrop='Ablageordner als vollständiger Pfad, zum Beispiel C:\Tools\AcmeExchange\pfx'; vPfxPw='PFX-Kennwort'; vPfxPwStep='PFX-Kennwort speichern (Schritt 1)'; vPfxFile='PFX-Datei: {0} gibt es nicht'
        logPwStore='PFX-Kennwort wird verschlüsselt gespeichert ...'; logPwDone='PFX-Kennwort gespeichert. Weiter mit "2" oder den Task anlegen.'
        logPlan='PFX wird geprüft, noch ändert sich nichts ...'; logPfxStarted='PFX-Import gestartet.'; logPfxNo='Nicht installiert, es wurde nichts geändert.'
        logPfxDeployed='Dieses Zertifikat zeigen schon alle Server, es gibt nichts zu tun.'; logNoPlan='Die Prüfung hat keinen Plan geliefert.'
        logModeTask='Die Betriebsart hat sich geändert. Gibt es schon einen Task, lege ihn neu an, sonst arbeitet er in der alten Betriebsart weiter.'
        mbPfxTitle='PFX installieren?'; mbPfxAsk='Jetzt installieren?'
        pFile='Datei: {0}'; pSubject='Zertifikat: {0}, gültig bis {1}'; pServers='Server: {0} (je Server ein kurzer iisreset)'; pServices='Dienste: {0}'
        pSmtpKept='Standard-SMTP-Zertifikat: bleibt unverändert'; pSmtpReplaced='Standard-SMTP-Zertifikat: wird durch das neue ersetzt'
        pConnectors='Connectoren mit diesem Namen werden auf das neue Zertifikat umgestellt.'
        pOldKept='Alte Zertifikate bleiben.'; pOldNone='Alte Zertifikate mit diesem Namen: keine'; pOld='Danach entfernt:'; pOldError='Alte Zertifikate mit diesem Namen werden entfernt, die Liste war nicht lesbar: {0}'
        bTestMail='Test-Mail senden'; bTaskAdd='Task anlegen'; bTaskDel='Task entfernen'
        hintRun='Für die Ersteinrichtung "1" einmal ausführen; "2" holt und installiert das Zertifikat sofort. Für den Dauerbetrieb stattdessen unten den Task anlegen.'
        hintTask='Empfohlen: Einmal "Task anlegen" - der Task verlängert und installiert das Zertifikat danach automatisch (täglich geprüft). Manuelle Läufe sind dann nicht mehr nötig.'
        logSaved='Konfiguration gespeichert: {0}'; logLoaded='Konfiguration geladen: {0}'
        logNoConfig='Keine Konfig unter {0} - Standardwerte.'; logBundle='Bundle: {0}'; logConfig='Konfig: {0}'
        logDiscover='Ermittle Exchange-Mailbox-Server ...'; logFound='Gefunden: {0}'
        logSetupStarted='Azure-Einrichtung gestartet. Der Code für die Anmeldung erscheint gleich hier. Danach einmalig "2. Zertifikat holen + installieren" oder gleich den Task anlegen.'
        logRenewStarted='Zertifikatslauf gestartet (Modus: {0}).'
        logStatus='Status wird abgerufen ...'; logTaskDel='Task-Entfernung ausgeführt.'
        logFailed='FEHLGESCHLAGEN (Exitcode {0}). Der Grund steht in den Zeilen darüber.'
        cfgUnreadable='Die vorhandene Konfiguration {0} ist nicht lesbar und wird nicht überschrieben: {1}'
        vTitle='Es fehlen Angaben'; vIntro='Bitte erst ergänzen:'; vDomains='Domains'; vContact='Kontakt-E-Mail'; vServers='Exchange-Server'
        vServices='Dienste (IIS und/oder SMTP)'; vTime='Startzeit im Format HH:mm, zum Beispiel 03:00'; vCred='Zugangsdaten: {0}'
        logTestMail='Sende Test-Mail an: {0} über {1}:{2} ...'; logSecrets='DNS-Zugangsdaten werden einmalig an die Engine übergeben (danach verschlüsselt in Posh-ACME).'
        logLangSet='Sprache: Deutsch'; err='FEHLER: {0}'; logBusy='Ein Vorgang läuft noch - bitte warten.'; logNoLogDir='Log-Verzeichnis noch nicht vorhanden: {0}'; logCfgReloaded='Konfiguration aktualisiert - Subscription/App aus dem Setup übernommen.'
        modeStaging='STAGING (nur holen)'; modeProd='PRODUKTIV (holen + installieren)'
        mbPrepTitle='Schritt 1: Vorbereiten'
        mbPrepBody="Schritt 1 - Vorbereiten:`n`nPrüft die Angaben und legt Arbeitsverzeichnis und Konfiguration an. Eine Anmeldung ist bei {0} nicht nötig.`n`nEs wird noch KEIN Zertifikat ausgestellt und nichts auf den Servern geändert.`nDanach mit Schritt 2 das erste Zertifikat holen, erst dann den Task anlegen."
        logPrepStarted='Vorbereitung gestartet. Danach mit "2" das erste Zertifikat holen, dann den Task anlegen.'
        vTaskCred='Zugangsdaten für {0}: erst mit Schritt 2 ein Zertifikat holen, dabei werden sie verschlüsselt gespeichert'
        vFrom='Absender der Benachrichtigungen'
        mbSrvTitle='Weitere Exchange-Server gefunden'; mbSrvBody="Diese Postfachserver stehen nicht in der Liste:`n`n{0}`n`nSoll das Zertifikat auch dort installiert werden?`n`nJa: aufnehmen und weitermachen`nNein: nur {1}`nAbbrechen: nichts tun"
        logSrvCheck='Prüfe, ob alle Exchange-Server eingetragen sind ...'; logSrvAdded='Aufgenommen: {0}'; logSrvSkipped='Bleibt ohne neues Zertifikat: {0}'; logSrvFail='Die Server waren nicht prüfbar, es gilt die Liste im Fenster: {0}'
        mbNoMailTitle='Keine Warnmails'; mbNoMailBody="Es ist kein Empfänger eingetragen. Scheitert eine Erneuerung, bekommst du keine Mail, und das Zertifikat läuft unbemerkt ab.`n`nTrotzdem ohne Warnmails weitermachen?"
        doneSetup='Vorbereitung abgeschlossen.'; doneRenew='Zertifikatslauf ohne Fehler beendet. Was geschehen ist, steht in den Zeilen darüber.'; donePfx='PFX-Import ohne Fehler beendet.'
        mbRunFailed='Fehlgeschlagen. Der Grund steht im Protokoll unten im Fenster.'
        logTaskFixed='Task-Anlage ausgeführt. Der Task startet aus {0} und braucht den entpackten Ordner nicht mehr.'
        logTaskOld='Achtung: Der Task startet noch aus {0}. Lege ihn einmal neu an, sonst endet die Erneuerung, sobald dieser Ordner fehlt.'
        logTaskVer='Der Task arbeitet noch mit Version {0}. Lege ihn neu an, damit er Version {1} nutzt.'
        mbCloseTitle='Vorgang läuft noch'; mbCloseBody='Der Vorgang läuft auch ohne dieses Fenster weiter, das Ergebnis steht dann nur in der Log-Datei. Fenster schließen?'
        mbSetupTitle='Schritt 1: Azure einrichten'
        mbSetupBody="Schritt 1 - Azure einrichten (einmalige Vorbereitung):`n`nAnmeldung, App-Registrierung, Zertifikat-Credential, DNS-Rolle und Konfiguration.`n`nEs wird noch KEIN Zertifikat ausgestellt und nichts auf den Servern geändert.`nDu brauchst jetzt ein Konto, das Globaler Administrator und Besitzer (Owner) des Abonnements mit der DNS-Zone ist.`nDie Anmeldeseite öffnet sich im Browser. Der Code dafür steht unten im Protokoll und in der Zwischenablage."
        mbRenewTitle='Schritt 2: Zertifikat holen + installieren'
        mbRenewStaging="STAGING (Test-CA): Es wird nur ein TEST-Zertifikat geholt, um Azure/DNS zu prüfen.`nDie Server ({0}) werden NICHT verändert."
        mbRenewProd="PRODUKTIV: Es wird ein echtes Zertifikat geholt und auf den Servern ({0}) installiert.`nDas ersetzt das bisherige Zertifikat gleichen Namens, passt die Connector-Zuordnung an`nund macht je Server einen kurzen iisreset. (Setzt voraus, dass Schritt 1 gelaufen ist.)`n`nHinweis: Für den Dauerbetrieb ist der geplante Task der bequemere Weg - er macht das automatisch."
        mbConsoleTail="`n`nDen Fortschritt zeigt das Protokoll unten im Fenster. Der Lauf dauert einige Minuten.`n`nFortfahren?"
        mbSetupTail="`n`nFortfahren?"
        aboutTitle='Über'; aboutBody="Exchange ACME Zertifikat - Setup`n`nGUI für Invoke-AcmeExchangeCert.ps1`nBundle: {0}`nKonfig: {1}"
    }
    en = @{
        title      = 'Exchange ACME Certificate Setup - https://blog.zarenko.net'
        mFile='File'; mLoad='Load configuration'; mSave='Save configuration'; mExit='Exit'
        mLang='Language'; mDe='Deutsch'; mEn='English'
        mHelp='Help'; mStatus='Show status'; mLogDir='Open log directory'; mAbout='About ...'
        gCert='Certificate (ACME)'; gDns='DNS provider'; gExch='Exchange'; gNotify='Notifications'
        gRun='Run now (manual)'; gTaskRec='Scheduled task (recommended)'; gLog='Log'
        lDomains='Domains (comma):'; lContact='Contact e-mail:'
        lProvider='DNS provider:'; lSub='Azure Subscription ID:'; lApp='App display name:'; subHint='(empty = auto-detect from zone)'
        lServers='Servers (comma):'; lServices='Services:'; lHome='Working directory:'
        lSmtp='SMTP server:port:'; lFrom='Sender:'; lTo='Recipient:'; lWarn='Warn (days):'
        lTaskName='Task name:'; lTaskTime='Start time (HH:mm):'
        gMode='Where does the certificate come from?'; rAcme="Get and renew from Let's Encrypt (ACME)"; rPfx='Import an existing PFX'
        gPfx='Import a PFX'; lPfxFile='PFX file:'; lDrop='Drop folder:'; lPfxPw='PFX password:'; bBrowse='Browse ...'
        cuePfxFile='empty = newest PFX file in the drop folder'; pfxFilter='PFX file (*.pfx)|*.pfx|All files (*.*)|*.*'
        pwStored='Password is stored'; pwMissing='No password stored yet'
        hintPfx='The scheduled task installs every new PFX file from the drop folder by itself. The password is stored encrypted on this computer and has to fit every file.'
        cKeep='Leave the default SMTP certificate unchanged'
        tipKeep="Exchange servers encrypt mail between each other with this certificate. The self-signed one is enough for that.`nWithout the tick every new certificate takes over this role as well."
        cStaging='Staging (test certificate, no installation)'; cSuccess='Send success mail'
        bDiscover='Discover'; bSetupAzure='1. Set up Azure (once)'; bSetupPrep='1. Prepare (once)'
        bRenew='2. Get + install certificate'
        bPfxPw='1. Store password (once)'; bPfxRun='2. Check + install PFX ...'
        hintRunPfx='"1" stores the password once, encrypted. "2" checks the file and shows what will change. Nothing is installed before you confirm.'
        hintTaskPfx='Recommended: click "Create task" once - the task looks into the drop folder every day and installs a new PFX file without asking.'
        vDrop='Drop folder as a full path, for example C:\Tools\AcmeExchange\pfx'; vPfxPw='PFX password'; vPfxPwStep='Store the PFX password (step 1)'; vPfxFile='PFX file: {0} does not exist'
        logPwStore='Storing the PFX password encrypted ...'; logPwDone='PFX password stored. Continue with "2" or create the task.'
        logPlan='Checking the PFX, nothing changes yet ...'; logPfxStarted='PFX import started.'; logPfxNo='Not installed, nothing was changed.'
        logPfxDeployed='All servers already present this certificate, there is nothing to do.'; logNoPlan='The check returned no plan.'
        logModeTask='The mode has changed. If there is a task already, create it again, otherwise it keeps working in the old mode.'
        mbPfxTitle='Install PFX?'; mbPfxAsk='Install now?'
        pFile='File: {0}'; pSubject='Certificate: {0}, valid until {1}'; pServers='Servers: {0} (a short iisreset on each)'; pServices='Services: {0}'
        pSmtpKept='Default SMTP certificate: stays unchanged'; pSmtpReplaced='Default SMTP certificate: is replaced by the new one'
        pConnectors='Connectors that name this certificate are moved to the new one.'
        pOldKept='Old certificates are kept.'; pOldNone='Old certificates with this name: none'; pOld='Removed afterwards:'; pOldError='Old certificates with this name are removed, the list could not be read: {0}'
        bTestMail='Send test mail'; bTaskAdd='Create task'; bTaskDel='Remove task'
        hintRun='For first-time setup run "1" once; "2" issues and installs the certificate immediately. For continuous operation create the task below instead.'
        hintTask='Recommended: click "Create task" once - it then renews and installs the certificate automatically (checked daily). Manual runs are no longer needed.'
        logSaved='Configuration saved: {0}'; logLoaded='Configuration loaded: {0}'
        logNoConfig='No config at {0} - using defaults.'; logBundle='Bundle: {0}'; logConfig='Config: {0}'
        logDiscover='Discovering Exchange mailbox servers ...'; logFound='Found: {0}'
        logSetupStarted='Azure setup started. The code for the sign-in appears here in a moment. Then run "2. Get + install certificate" once, or just create the task.'
        logRenewStarted='Certificate run started (mode: {0}).'
        logStatus='Retrieving status ...'; logTaskDel='Task removal executed.'
        logFailed='FAILED (exit code {0}). The reason is in the lines above.'
        cfgUnreadable='The existing configuration {0} cannot be read and is not overwritten: {1}'
        vTitle='Something is missing'; vIntro='Please fill in first:'; vDomains='Domains'; vContact='Contact e-mail'; vServers='Exchange servers'
        vServices='Services (IIS and/or SMTP)'; vTime='Start time as HH:mm, for example 03:00'; vCred='Credentials: {0}'
        logTestMail='Sending test mail to: {0} via {1}:{2} ...'; logSecrets='DNS credentials are handed to the engine once (kept encrypted by Posh-ACME afterwards).'
        logLangSet='Language: English'; err='ERROR: {0}'; logBusy='A task is still running - please wait.'; logNoLogDir='Log directory does not exist yet: {0}'; logCfgReloaded='Configuration refreshed - subscription/app from setup applied.'
        modeStaging='STAGING (issue only)'; modeProd='PRODUCTION (issue + install)'
        mbPrepTitle='Step 1: Prepare'
        mbPrepBody="Step 1 - Prepare:`n`nChecks the input and creates working directory and configuration. {0} needs no sign-in.`n`nNo certificate is issued yet and nothing on the servers is changed.`nThen get the first certificate with step 2, and only after that create the task."
        logPrepStarted='Preparation started. Then get the first certificate with "2" and create the task.'
        vTaskCred='Credentials for {0}: get a certificate with step 2 first, it stores them encrypted'
        vFrom='Sender of the notifications'
        mbSrvTitle='More Exchange servers found'; mbSrvBody="These mailbox servers are not in the list:`n`n{0}`n`nInstall the certificate there as well?`n`nYes: add them and continue`nNo: only {1}`nCancel: do nothing"
        logSrvCheck='Checking whether all Exchange servers are listed ...'; logSrvAdded='Added: {0}'; logSrvSkipped='Stays without the new certificate: {0}'; logSrvFail='The servers could not be checked, the list in the window applies: {0}'
        mbNoMailTitle='No warning mails'; mbNoMailBody="There is no recipient. If a renewal fails, you get no mail and the certificate expires unnoticed.`n`nContinue without warning mails?"
        doneSetup='Preparation finished.'; doneRenew='Certificate run finished without errors. The lines above say what was done.'; donePfx='PFX import finished without errors.'
        mbRunFailed='Failed. The reason is in the log at the bottom of the window.'
        logTaskFixed='Task creation executed. The task runs from {0} and no longer needs the extracted folder.'
        logTaskOld='Attention: The task still runs from {0}. Create it again once, otherwise renewal ends as soon as that folder is gone.'
        logTaskVer='The task still works with version {0}. Create it again so that it uses version {1}.'
        mbCloseTitle='Still running'; mbCloseBody='The operation continues without this window, the result is then only in the log file. Close the window?'
        mbSetupTitle='Step 1: Set up Azure'
        mbSetupBody="Step 1 - Set up Azure (one-time preparation):`n`nSign-in, app registration, certificate credential, DNS role and configuration.`n`nNo certificate is issued yet and nothing on the servers is changed.`nYou now need an account that is Global Administrator and Owner of the subscription with the DNS zone.`nThe sign-in page opens in the browser. Its code is in the log below and in the clipboard."
        mbRenewTitle='Step 2: Get + install certificate'
        mbRenewStaging="STAGING (test CA): Only a TEST certificate is issued to verify Azure/DNS.`nThe servers ({0}) are NOT changed."
        mbRenewProd="PRODUCTION: A real certificate is issued and installed on the servers ({0}).`nThis replaces the previous certificate of the same name, adjusts the connector binding`nand does a short iisreset per server. (Requires that step 1 has run.)`n`nNote: for continuous operation the scheduled task is the easier path - it does this automatically."
        mbConsoleTail="`n`nThe log at the bottom of the window shows the progress. The run takes a few minutes.`n`nContinue?"
        mbSetupTail="`n`nContinue?"
        aboutTitle='About'; aboutBody="Exchange ACME Certificate - Setup`n`nGUI for Invoke-AcmeExchangeCert.ps1`nBundle: {0}`nConfig: {1}"
    }
}
function T([string]$key) { $t = $script:Strings[$script:Lang][$key]; if ($null -eq $t) { $key } else { $t } }

# --------------------------------------------------------------- control helpers
function New-Label($text, $x, $y, $w = 125) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.Location = New-Object System.Drawing.Point($x, ($y + 3)); $l.Size = New-Object System.Drawing.Size($w, 20)
    return $l
}
function New-Hint($text, $x, $y, $w, $h = 30) {
    $l = New-Object System.Windows.Forms.Label
    $l.Text = $text; $l.AutoSize = $false
    $l.Location = New-Object System.Drawing.Point($x, $y); $l.Size = New-Object System.Drawing.Size($w, $h)
    $l.ForeColor = [System.Drawing.Color]::DimGray
    $l.Font = New-Object System.Drawing.Font('Segoe UI', 8)
    return $l
}
function New-Text($x, $y, $w) {
    $t = New-Object System.Windows.Forms.TextBox
    $t.Location = New-Object System.Drawing.Point($x, $y); $t.Size = New-Object System.Drawing.Size($w, 22)
    return $t
}
function New-Group($title, $x, $y, $w, $h) {
    $g = New-Object System.Windows.Forms.GroupBox
    $g.Text = $title; $g.Location = New-Object System.Drawing.Point($x, $y); $g.Size = New-Object System.Drawing.Size($w, $h)
    return $g
}
function New-Btn($text, $x, $y, $w = 150, $h = 28) {
    $b = New-Object System.Windows.Forms.Button; $b.Text = $text
    $b.Location = New-Object System.Drawing.Point($x, $y); $b.Size = New-Object System.Drawing.Size($w, $h)
    return $b
}

# --------------------------------------------------------------- form + menu
$FormW = 720; $InnerW = $FormW - 24; $Gx = 12
$boldFont = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
$form = New-Object System.Windows.Forms.Form
$form.Text = T 'title'
$form.StartPosition = 'CenterScreen'
$form.FormBorderStyle = 'Sizable'      # height only, see the size limits below
$form.MaximizeBox = $false
$form.MinimizeBox = $true
$iconPath = Join-Path $BundleRoot 'icon.ico'
if (Test-Path $iconPath) { try { $form.Icon = New-Object System.Drawing.Icon($iconPath) } catch { } }

$menu = New-Object System.Windows.Forms.MenuStrip
$miFile   = New-Object System.Windows.Forms.ToolStripMenuItem
$miLoad   = New-Object System.Windows.Forms.ToolStripMenuItem
$miSave   = New-Object System.Windows.Forms.ToolStripMenuItem
$miExit   = New-Object System.Windows.Forms.ToolStripMenuItem
[void]$miFile.DropDownItems.Add($miLoad); [void]$miFile.DropDownItems.Add($miSave)
[void]$miFile.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator)); [void]$miFile.DropDownItems.Add($miExit)
$miLang   = New-Object System.Windows.Forms.ToolStripMenuItem
$miDe     = New-Object System.Windows.Forms.ToolStripMenuItem
$miEn     = New-Object System.Windows.Forms.ToolStripMenuItem
[void]$miLang.DropDownItems.Add($miDe); [void]$miLang.DropDownItems.Add($miEn)
$miHelp   = New-Object System.Windows.Forms.ToolStripMenuItem
$miStatusM= New-Object System.Windows.Forms.ToolStripMenuItem
$miLogDir = New-Object System.Windows.Forms.ToolStripMenuItem
$miAbout  = New-Object System.Windows.Forms.ToolStripMenuItem
[void]$miHelp.DropDownItems.Add($miStatusM); [void]$miHelp.DropDownItems.Add($miLogDir)
[void]$miHelp.DropDownItems.Add((New-Object System.Windows.Forms.ToolStripSeparator)); [void]$miHelp.DropDownItems.Add($miAbout)
[void]$menu.Items.Add($miFile); [void]$menu.Items.Add($miLang); [void]$menu.Items.Add($miHelp)
$form.MainMenuStrip = $menu
$form.Controls.Add($menu)

# Everything above the log scrolls when the screen is too low; the log stays in view at the bottom.
$body = New-Object System.Windows.Forms.Panel
$body.Dock = 'Fill'; $body.AutoScroll = $true
$form.Controls.Add($body)

# --------------------------------------------------------------- section: where the certificate comes from
$grpMode = New-Group (T 'gMode') $Gx 4 $InnerW 48
$rbAcme = New-Object System.Windows.Forms.RadioButton
$rbAcme.Location = New-Object System.Drawing.Point(14, 19); $rbAcme.Size = New-Object System.Drawing.Size(320, 22); $rbAcme.Checked = $true
$rbPfx = New-Object System.Windows.Forms.RadioButton
$rbPfx.Location = New-Object System.Drawing.Point(350, 19); $rbPfx.Size = New-Object System.Drawing.Size(320, 22)
$grpMode.Controls.Add($rbAcme); $grpMode.Controls.Add($rbPfx)
$body.Controls.Add($grpMode)

$topY = 60   # below the mode

# --------------------------------------------------------------- section: PFX (in place of certificate + DNS)
$grpPfx = New-Group (T 'gPfx') $Gx $topY $InnerW 214
$lblPfxFile = New-Label (T 'lPfxFile') 12 24 120; $grpPfx.Controls.Add($lblPfxFile)
$txtPfxFile = New-Text 140 24 400;                $grpPfx.Controls.Add($txtPfxFile)
$btnPfxFile = New-Btn (T 'bBrowse') 550 23 130 24; $grpPfx.Controls.Add($btnPfxFile)
$lblDrop = New-Label (T 'lDrop') 12 58 120;       $grpPfx.Controls.Add($lblDrop)
$txtDrop = New-Text 140 58 400;                   $grpPfx.Controls.Add($txtDrop)
$btnDrop = New-Btn (T 'bBrowse') 550 57 130 24;   $grpPfx.Controls.Add($btnDrop)
$lblPfxPw = New-Label (T 'lPfxPw') 12 92 120;     $grpPfx.Controls.Add($lblPfxPw)
$txtPfxPw = New-Text 140 92 250; $txtPfxPw.UseSystemPasswordChar = $true; $grpPfx.Controls.Add($txtPfxPw)
$lblPwState = New-Label '' 402 92 280;            $grpPfx.Controls.Add($lblPwState)
$lblHintPfx = New-Hint (T 'hintPfx') 12 130 ($InnerW - 24) 44; $grpPfx.Controls.Add($lblHintPfx)
$grpPfx.Visible = $false
$body.Controls.Add($grpPfx)

# --------------------------------------------------------------- section: Certificate
$grpCert = New-Group (T 'gCert') $Gx $topY $InnerW 88
$lblDomains = New-Label (T 'lDomains') 12 24 120; $grpCert.Controls.Add($lblDomains)
$txtDomains = New-Text 140 24 540;                $grpCert.Controls.Add($txtDomains)
$lblContact = New-Label (T 'lContact') 12 54 120; $grpCert.Controls.Add($lblContact)
$txtContact = New-Text 140 54 250;                $grpCert.Controls.Add($txtContact)
$chkStaging = New-Object System.Windows.Forms.CheckBox
$chkStaging.Text = T 'cStaging'; $chkStaging.Location = New-Object System.Drawing.Point(410, 55); $chkStaging.Size = New-Object System.Drawing.Size(280, 22)
$grpCert.Controls.Add($chkStaging)
$body.Controls.Add($grpCert)

# --------------------------------------------------------------- section: DNS provider
$grpDns = New-Group (T 'gDns') $Gx ($topY + 96) $InnerW 118
$lblProvider = New-Label (T 'lProvider') 12 24 150; $grpDns.Controls.Add($lblProvider)
$cboProvider = New-Object System.Windows.Forms.ComboBox
$cboProvider.DropDownStyle = 'DropDownList'
$cboProvider.Location = New-Object System.Drawing.Point(170, 24); $cboProvider.Size = New-Object System.Drawing.Size(200, 24)
foreach ($k in $script:Providers.Keys) { [void]$cboProvider.Items.Add($k) }
$grpDns.Controls.Add($cboProvider)
# Row 2: Azure Subscription-ID (+ hint)  OR  provider credential field 1
$lblSub     = New-Label (T 'lSub') 12 54 150;                 $grpDns.Controls.Add($lblSub)
$txtSub     = New-Text 170 54 280;                            $grpDns.Controls.Add($txtSub)
$lblSubHint = New-Label (T 'subHint') 460 57 230;             $grpDns.Controls.Add($lblSubHint)
$lblCred1   = New-Label '' 12 54 160;                  $grpDns.Controls.Add($lblCred1)
$txtCred1   = New-Text 180 54 480;                            $grpDns.Controls.Add($txtCred1)
# Row 3: Azure App-Anzeigename  OR  provider credential field 2
$lblApp   = New-Label (T 'lApp') 12 84 150;                   $grpDns.Controls.Add($lblApp)
$txtApp   = New-Text 170 84 280;                              $grpDns.Controls.Add($txtApp)
$lblCred2 = New-Label '' 12 84 160;                    $grpDns.Controls.Add($lblCred2)
$txtCred2 = New-Text 180 84 480;                              $grpDns.Controls.Add($txtCred2)
$body.Controls.Add($grpDns)

# --------------------------------------------------------------- section: Exchange
$grpExch = New-Group (T 'gExch') $Gx ($topY + 224) $InnerW 118
$lblServers = New-Label (T 'lServers') 12 24 120; $grpExch.Controls.Add($lblServers)
$txtServers = New-Text 140 24 400;                $grpExch.Controls.Add($txtServers)
$btnDiscover = New-Btn (T 'bDiscover') 550 23 130 24; $grpExch.Controls.Add($btnDiscover)
$lblServices = New-Label (T 'lServices') 12 54 120; $grpExch.Controls.Add($lblServices)
$chkIIS  = New-Object System.Windows.Forms.CheckBox; $chkIIS.Text='IIS';  $chkIIS.Location=New-Object System.Drawing.Point(140,54); $chkIIS.Size=New-Object System.Drawing.Size(60,22);  $chkIIS.Checked=$true
$chkSMTP = New-Object System.Windows.Forms.CheckBox; $chkSMTP.Text='SMTP';$chkSMTP.Location=New-Object System.Drawing.Point(210,54); $chkSMTP.Size=New-Object System.Drawing.Size(70,22); $chkSMTP.Checked=$true
$grpExch.Controls.Add($chkIIS); $grpExch.Controls.Add($chkSMTP)
$chkKeep = New-Object System.Windows.Forms.CheckBox; $chkKeep.Text = T 'cKeep'; $chkKeep.Location = New-Object System.Drawing.Point(300, 54); $chkKeep.Size = New-Object System.Drawing.Size(380, 22)
$grpExch.Controls.Add($chkKeep)
$tips = New-Object System.Windows.Forms.ToolTip; $tips.AutoPopDelay = 20000
$chkSMTP.Add_CheckedChanged({ $chkKeep.Enabled = $chkSMTP.Checked })   # without SMTP there is nothing to leave alone
$lblHome = New-Label (T 'lHome') 12 84 120; $grpExch.Controls.Add($lblHome)
$txtHome = New-Text 140 84 520;             $grpExch.Controls.Add($txtHome)
$body.Controls.Add($grpExch)

# --------------------------------------------------------------- section: Notifications (+ test mail)
$grpNotify = New-Group (T 'gNotify') $Gx ($topY + 352) $InnerW 118
$lblSmtp = New-Label (T 'lSmtp') 12 24 120; $grpNotify.Controls.Add($lblSmtp)
$txtSmtp = New-Text 140 24 300;             $grpNotify.Controls.Add($txtSmtp)
$txtPort = New-Text 450 24 70;              $grpNotify.Controls.Add($txtPort)
$lblFrom = New-Label (T 'lFrom') 12 54 120; $grpNotify.Controls.Add($lblFrom)
$txtFrom = New-Text 140 54 190;             $grpNotify.Controls.Add($txtFrom)
$lblTo   = New-Label (T 'lTo') 345 54 80;   $grpNotify.Controls.Add($lblTo)
$txtTo   = New-Text 430 54 250;             $grpNotify.Controls.Add($txtTo)
$lblWarn = New-Label (T 'lWarn') 12 84 115; $grpNotify.Controls.Add($lblWarn)
$txtWarn = New-Text 140 84 55;              $grpNotify.Controls.Add($txtWarn)
$chkSuccess = New-Object System.Windows.Forms.CheckBox; $chkSuccess.Text = T 'cSuccess'; $chkSuccess.Location=New-Object System.Drawing.Point(210,84); $chkSuccess.Size=New-Object System.Drawing.Size(180,22); $chkSuccess.Checked=$true
$grpNotify.Controls.Add($chkSuccess)
$btnTestMail = New-Btn (T 'bTestMail') 510 82 170 26; $grpNotify.Controls.Add($btnTestMail)
$body.Controls.Add($grpNotify)

# --------------------------------------------------------------- section: Run now (manual, one-time path)
$grpRun = New-Group (T 'gRun') $Gx ($topY + 480) $InnerW 90
$lblHintRun = New-Hint (T 'hintRun') 12 18 ($InnerW - 24) 28; $grpRun.Controls.Add($lblHintRun)
$w2 = [int](($InnerW - 24 - 8) / 2)
$btnSetup = New-Btn (T 'bSetupAzure') 12 50 $w2 32; $btnSetup.Font = $boldFont; $grpRun.Controls.Add($btnSetup)
$btnRenew = New-Btn (T 'bRenew') (12 + $w2 + 8) 50 $w2 32; $btnRenew.Font = $boldFont; $grpRun.Controls.Add($btnRenew)
$body.Controls.Add($grpRun)

# --------------------------------------------------------------- section: Scheduled task (recommended)
$grpTask = New-Group (T 'gTaskRec') $Gx ($topY + 578) $InnerW 122
$lblHintTask = New-Hint (T 'hintTask') 12 18 ($InnerW - 24) 28
$lblHintTask.ForeColor = [System.Drawing.Color]::FromArgb(0, 110, 0)
$lblHintTask.Font = New-Object System.Drawing.Font('Segoe UI', 8, [System.Drawing.FontStyle]::Bold)
$grpTask.Controls.Add($lblHintTask)
$lblTaskName = New-Label (T 'lTaskName') 12 52 120; $grpTask.Controls.Add($lblTaskName)
$txtTaskName = New-Text 140 52 300;                 $grpTask.Controls.Add($txtTaskName)
$lblTaskTime = New-Label (T 'lTaskTime') 460 52 110;$grpTask.Controls.Add($lblTaskTime)
$txtTaskTime = New-Text 575 52 90;                  $grpTask.Controls.Add($txtTaskTime)
$wTask = [int](($InnerW - 24 - 8) / 2)
$btnTaskAdd = New-Btn (T 'bTaskAdd') 12 84 $wTask 30; $btnTaskAdd.Font = $boldFont; $grpTask.Controls.Add($btnTaskAdd)
$btnTaskDel = New-Btn (T 'bTaskDel') (12 + $wTask + 8) 84 $wTask 30; $grpTask.Controls.Add($btnTaskDel)
$body.Controls.Add($grpTask)

# --------------------------------------------------------------- log (grows with the window)
$logH = 150
$bodyH = $topY + 706
$grpLog = New-Group (T 'gLog') $Gx 4 $InnerW $logH   # no anchor: keep its gray margin on all sides
# RichTextBox, word wrap OFF: long lines stay on one line and a horizontal scrollbar
# lets you scroll to their end. Scrollbars auto-hide (unlike a TextBox), so a short
# log stays clean - the horizontal bar shows only when a line is too long, the vertical
# only when there are many lines.
$log = New-Object System.Windows.Forms.RichTextBox
$log.ReadOnly = $true
$log.WordWrap = $false
$log.ScrollBars = 'Both'
$log.BorderStyle = 'FixedSingle'
$log.BackColor = [System.Drawing.Color]::White
$log.Font = New-Object System.Drawing.Font('Consolas', 8)
$log.Location = New-Object System.Drawing.Point(12, 20)
$log.Size = New-Object System.Drawing.Size(($InnerW - 24), ($logH - 32))
$grpLog.Controls.Add($log)
$logPanel = New-Object System.Windows.Forms.Panel
$logPanel.Dock = 'Bottom'; $logPanel.Height = $logH + 16
$logPanel.Controls.Add($grpLog)
$form.Controls.Add($logPanel)
$body.BringToFront()   # docked last, so it gets the space between menu and log

function Get-WindowHeight([int]$Needed, [int]$Available) { [math]::Max(420, [math]::Min($Needed, $Available)) }

# The width leaves room for the scroll bar, so no horizontal one appears next to it.
$bar = [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth
# Windows caps the window at the screen height, so the full height is calculated, not read back.
$frame = $form.Height - $form.ClientSize.Height
$needed = $menu.Height + $bodyH + $logPanel.Height
$form.ClientSize = New-Object System.Drawing.Size(($FormW + $bar), $needed)
$fullHeight = $needed + $frame
$form.MinimumSize = New-Object System.Drawing.Size($form.Width, 420)
$form.MaximumSize = New-Object System.Drawing.Size($form.Width, $fullHeight)
$form.Height = Get-WindowHeight $fullHeight ([System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea.Height)

[void]$log.Handle   # force native handle so text appended before the form is shown is retained

function Write-GuiLog($msg) {
    $ts = (Get-Date).ToString('HH:mm:ss')
    $log.AppendText("$ts  $msg`r`n")
    if ($log.IsHandleCreated) {
        # scroll vertically to the newest line but keep the horizontal position at the
        # line START (AppendText would otherwise jump to the right end of a long line).
        $idx = $log.Text.TrimEnd("`r", "`n").LastIndexOf("`n") + 1
        if ($idx -lt 0) { $idx = 0 }
        $log.SelectionStart = $idx; $log.SelectionLength = 0; $log.ScrollToCaret()
    }
}

# Background-capture plumbing: quick actions run minimized and their output is tailed from
# temp files by this timer (on the UI thread) so the window never freezes.
$script:Cap = @{ Proc = $null; Out = $null; Err = $null; OutPos = 0; ErrPos = 0; DoneMsg = $null; Title = $null }
$logTimer = New-Object System.Windows.Forms.Timer
$logTimer.Interval = 150
$logTimer.Add_Tick({ Drain-Capture })

# After "1. Set up Azure" the engine writes the discovered subscription/app into config.json in its own
# console; watch the file and reload the form so those values actually show up (and are not lost).
$script:ExpectReload = $false
$script:CfgWatchMtime = $null
$cfgWatchTimer = New-Object System.Windows.Forms.Timer
$cfgWatchTimer.Interval = 1000
$cfgWatchTimer.Add_Tick({
    if (-not $script:ExpectReload) { return }
    if (Test-Path $ConfigPath) {
        $m = (Get-Item $ConfigPath).LastWriteTime
        if (($null -eq $script:CfgWatchMtime) -or ($m -gt $script:CfgWatchMtime)) {
            try { Load-GuiConfig; $script:ExpectReload = $false; Write-GuiLog (T 'logCfgReloaded') } catch { }  # may be mid-write; retry next tick
        }
    }
})
$cfgWatchTimer.Start()

# --------------------------------------------------------------- provider view toggle
$script:CurFields = @()
function Set-ProviderView([string]$provider) {
    if (-not $provider) { $provider = 'Azure' }
    $azure = ($provider -eq 'Azure')
    $lblSub.Visible = $azure; $txtSub.Visible = $azure; $lblSubHint.Visible = $azure
    $lblApp.Visible = $azure; $txtApp.Visible = $azure
    $def = $script:Providers[$provider]
    $script:CurFields = @()
    if ($def -and $def.Fields) { $script:CurFields = @($def.Fields) }   # plain-if: the $x=if(){}else{} form mis-collects here
    $f1 = $null; if ($script:CurFields.Count -ge 1) { $f1 = $script:CurFields[0] }
    $f2 = $null; if ($script:CurFields.Count -ge 2) { $f2 = $script:CurFields[1] }
    $c1 = [bool](-not $azure -and $f1); $lblCred1.Visible = $c1; $txtCred1.Visible = $c1
    $c2 = [bool](-not $azure -and $f2); $lblCred2.Visible = $c2; $txtCred2.Visible = $c2
    if ($f1) { $lblCred1.Text = "$($f1.Label):"; $txtCred1.UseSystemPasswordChar = [bool]$f1.Secure }
    if ($f2) { $lblCred2.Text = "$($f2.Label):"; $txtCred2.UseSystemPasswordChar = [bool]$f2.Secure }
    if (-not $rbPfx.Checked) { $btnSetup.Text = if ($azure) { T 'bSetupAzure' } else { T 'bSetupPrep' } }
}
$cboProvider.Add_SelectedIndexChanged({ Set-ProviderView $cboProvider.SelectedItem })

# --------------------------------------------------------------- mode: ACME or PFX
function Get-PfxPasswordPath {
    # The same place the engine uses: Pfx.PasswordFile, else pfxpass.dat in the working directory.
    $own = try { [string](Get-Content $ConfigPath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json).Pfx.PasswordFile } catch { '' }
    if ($own) { return $own }
    return (Join-Path $(if ($txtHome.Text.Trim()) { $txtHome.Text.Trim() } else { 'C:\Tools\AcmeExchange' }) 'pfxpass.dat')
}
function Test-PfxPasswordStored { return [bool](Test-Path -LiteralPath (Get-PfxPasswordPath)) }
function Update-PasswordState {
    $stored = Test-PfxPasswordStored
    $lblPwState.Text = if ($stored) { T 'pwStored' } else { T 'pwMissing' }
    $lblPwState.ForeColor = if ($stored) { [System.Drawing.Color]::FromArgb(0, 110, 0) } else { [System.Drawing.Color]::Firebrick }
}
function Set-ModeView {
    $pfx = $rbPfx.Checked
    $grpPfx.Visible = $pfx; $grpCert.Visible = -not $pfx; $grpDns.Visible = -not $pfx
    $lblHintRun.Text  = if ($pfx) { T 'hintRunPfx' }  else { T 'hintRun' }
    $lblHintTask.Text = if ($pfx) { T 'hintTaskPfx' } else { T 'hintTask' }
    $btnRenew.Text    = if ($pfx) { T 'bPfxRun' }     else { T 'bRenew' }
    if ($pfx) { $btnSetup.Text = T 'bPfxPw'; Update-PasswordState } else { Set-ProviderView $cboProvider.SelectedItem }
}
$rbPfx.Add_CheckedChanged({ Set-ModeView })
$txtHome.Add_Leave({ if ($rbPfx.Checked) { Update-PasswordState } })

# --------------------------------------------------------------- apply language
function Set-Language([string]$lang) {
    if ($lang -ne 'en') { $lang = 'de' }
    $script:Lang = $lang
    $miDe.Checked = ($lang -eq 'de'); $miEn.Checked = ($lang -eq 'en')
    $form.Text = T 'title'
    $miFile.Text=T 'mFile'; $miLoad.Text=T 'mLoad'; $miSave.Text=T 'mSave'; $miExit.Text=T 'mExit'
    $miLang.Text=T 'mLang'; $miDe.Text=T 'mDe'; $miEn.Text=T 'mEn'
    $miHelp.Text=T 'mHelp'; $miStatusM.Text=T 'mStatus'; $miLogDir.Text=T 'mLogDir'; $miAbout.Text=T 'mAbout'
    $grpCert.Text=T 'gCert'; $grpDns.Text=T 'gDns'; $grpExch.Text=T 'gExch'; $grpNotify.Text=T 'gNotify'
    $grpRun.Text=T 'gRun'; $grpTask.Text=T 'gTaskRec'; $grpLog.Text=T 'gLog'
    $lblDomains.Text=T 'lDomains'; $lblContact.Text=T 'lContact'; $chkStaging.Text=T 'cStaging'
    $lblProvider.Text=T 'lProvider'; $lblSub.Text=T 'lSub'; $lblApp.Text=T 'lApp'; $lblSubHint.Text=T 'subHint'
    $lblServers.Text=T 'lServers'; $lblServices.Text=T 'lServices'; $lblHome.Text=T 'lHome'; $btnDiscover.Text=T 'bDiscover'
    $lblSmtp.Text=T 'lSmtp'; $lblFrom.Text=T 'lFrom'; $lblTo.Text=T 'lTo'; $lblWarn.Text=T 'lWarn'; $chkSuccess.Text=T 'cSuccess'; $btnTestMail.Text=T 'bTestMail'
    $grpMode.Text=T 'gMode'; $rbAcme.Text=T 'rAcme'; $rbPfx.Text=T 'rPfx'
    $grpPfx.Text=T 'gPfx'; $lblPfxFile.Text=T 'lPfxFile'; $lblDrop.Text=T 'lDrop'; $lblPfxPw.Text=T 'lPfxPw'; $lblHintPfx.Text=T 'hintPfx'
    $btnPfxFile.Text=T 'bBrowse'; $btnDrop.Text=T 'bBrowse'
    $chkKeep.Text=T 'cKeep'; $tips.SetToolTip($chkKeep, (T 'tipKeep'))
    $lblTaskName.Text=T 'lTaskName'; $lblTaskTime.Text=T 'lTaskTime'; $btnTaskAdd.Text=T 'bTaskAdd'; $btnTaskDel.Text=T 'bTaskDel'
    Set-ProviderView $cboProvider.SelectedItem   # refreshes the credential labels
    Set-ModeView                                 # texts of the run and task sections
    Set-PfxCues
}

# --------------------------------------------------------------- config <-> form
function Set-FormFromConfig($cfg) {
    $txtDomains.Text  = (@($cfg.Acme.Domains) -join ', ')
    $txtContact.Text  = [string]$cfg.Acme.Contact
    $chkStaging.Checked = ([string]$cfg.Acme.Server -eq 'LE_STAGE')
    $txtServers.Text  = (@($cfg.Exchange.Servers) -join ', ')
    $svc = [string]$cfg.Exchange.Services
    $chkIIS.Checked   = $svc -match 'IIS'
    $chkSMTP.Checked  = $svc -match 'SMTP'
    $chkKeep.Checked  = [bool]$cfg.Exchange.KeepDefaultSmtpCertificate   # missing in an older file: not ticked
    $chkKeep.Enabled  = $chkSMTP.Checked
    $txtHome.Text     = [string]$cfg.Paths.Home
    $txtSmtp.Text     = [string]$cfg.Notify.SmtpServer
    $txtPort.Text     = [string]$cfg.Notify.Port
    $txtFrom.Text     = [string]$cfg.Notify.From
    $txtTo.Text       = (@($cfg.Notify.To) -join ', ')
    $txtWarn.Text     = [string]$cfg.Notify.WarnDaysBeforeExpiry
    $chkSuccess.Checked = [bool]$cfg.Notify.SendSuccessMail
    $txtTaskName.Text = [string]$cfg.Task.Name
    $txtTaskTime.Text = [string]$cfg.Task.Time
    $txtSub.Text      = [string]$cfg.Azure.SubscriptionId
    $txtApp.Text      = [string]$cfg.Azure.AppDisplayName

    $txtDrop.Text     = [string]$cfg.Pfx.DropFolder
    $rbPfx.Checked    = [bool]$cfg.Pfx.Enabled
    $rbAcme.Checked   = -not $rbPfx.Checked

    # DNS provider + its view
    $prov = if ($cfg.Acme.PSObject.Properties['DnsProvider'] -and $cfg.Acme.DnsProvider) { [string]$cfg.Acme.DnsProvider } else { 'Azure' }
    if ($cboProvider.Items -contains $prov) { $cboProvider.SelectedItem = $prov } else { $cboProvider.SelectedItem = 'Azure' }
    Set-ProviderView $cboProvider.SelectedItem
    Set-ModeView
    Set-PfxCues
    # fill the non-secret credential fields from DnsPluginArgs (secrets are never stored here)
    if (-not ($cboProvider.SelectedItem -eq 'Azure') -and $cfg.Acme.PSObject.Properties['DnsPluginArgs'] -and $cfg.Acme.DnsPluginArgs) {
        $pa = $cfg.Acme.DnsPluginArgs
        if ($script:CurFields.Count -ge 1 -and -not $script:CurFields[0].Secure -and $pa.PSObject.Properties[$script:CurFields[0].Key]) { $txtCred1.Text = [string]$pa.$($script:CurFields[0].Key) }
        if ($script:CurFields.Count -ge 2 -and -not $script:CurFields[1].Secure -and $pa.PSObject.Properties[$script:CurFields[1].Key]) { $txtCred2.Text = [string]$pa.$($script:CurFields[1].Key) }
    }
}

function Split-Csv($s) { @($s -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }

function Get-ConfigFromForm {
    $cfg = New-Config
    # Start from the stored file and change only what the form shows. Everything else - switches such
    # as RemoveOldCertificate, the PFX settings, the Azure identity - keeps its value.
    $otherServices = @()
    if (Test-Path $ConfigPath) {
        try { $old = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json; if (-not $old) { throw 'empty file' } }
        catch { throw ((T 'cfgUnreadable') -f $ConfigPath, $_.Exception.Message) }
        foreach ($sec in $old.PSObject.Properties) {
            if ($cfg.Contains($sec.Name) -and $cfg[$sec.Name] -is [Collections.IDictionary]) {
                if ($sec.Value) { foreach ($p in $sec.Value.PSObject.Properties) { $cfg[$sec.Name][$p.Name] = $p.Value } }
            } else { $cfg[$sec.Name] = $sec.Value }
        }
        $cfg.Azure.DnsZoneIds = @($cfg.Azure.DnsZoneIds)
        $otherServices = @(Split-Csv ([string]$cfg.Exchange.Services) | Where-Object { $_ -notin 'IIS', 'SMTP' })
    }
    # A staging server in the config would make the task work with test certificates.
    if ($cfg.Acme.Server -eq 'LE_STAGE' -and -not $chkStaging.Checked) { $cfg.Acme.Server = 'LE_PROD' }
    $cfg.Acme.Domains  = @(Split-Csv $txtDomains.Text)
    $cfg.Acme.Contact  = $txtContact.Text.Trim()
    $svc = @(); if ($chkIIS.Checked) { $svc += 'IIS' }; if ($chkSMTP.Checked) { $svc += 'SMTP' }; $svc += $otherServices
    $cfg.Exchange.Servers  = @(Split-Csv $txtServers.Text)
    $cfg.Exchange.Services = ($svc -join ',')
    $cfg.Exchange.KeepDefaultSmtpCertificate = [bool]$chkKeep.Checked
    $cfg.Pfx.Enabled    = [bool]$rbPfx.Checked
    $cfg.Pfx.DropFolder = $txtDrop.Text.Trim()
    if ($txtHome.Text.Trim()) { $cfg.Paths.Home = $txtHome.Text.Trim() }
    $cfg.Notify.SmtpServer = $txtSmtp.Text.Trim()
    $p = 25; [void][int]::TryParse($txtPort.Text.Trim(), [ref]$p); $cfg.Notify.Port = $p
    $cfg.Notify.From = $txtFrom.Text.Trim()
    $cfg.Notify.To   = @(Split-Csv $txtTo.Text)
    $w = 14; [void][int]::TryParse($txtWarn.Text.Trim(), [ref]$w); $cfg.Notify.WarnDaysBeforeExpiry = $w
    $cfg.Notify.SendSuccessMail = [bool]$chkSuccess.Checked
    if ($txtTaskName.Text.Trim()) { $cfg.Task.Name = $txtTaskName.Text.Trim() }
    if ($txtTaskTime.Text.Trim()) { $cfg.Task.Time = $txtTaskTime.Text.Trim() }

    # DNS provider
    $prov = if ($cboProvider.SelectedItem) { [string]$cboProvider.SelectedItem } else { 'Azure' }
    $cfg.Acme.DnsProvider = $prov
    if ($prov -eq 'Azure') {
        # only overwrite the (possibly auto-detected) stored subscription when the user actually typed one;
        # an empty field must NOT wipe the value discovered during -Setup
        if ($txtSub.Text.Trim()) { $cfg.Azure.SubscriptionId = $txtSub.Text.Trim() }
        if ($txtApp.Text.Trim()) { $cfg.Azure.AppDisplayName = $txtApp.Text.Trim() }
    } else {
        # store only NON-secret plugin args in config; secrets go to Posh-ACME at issue time
        $pa = @{}
        if ($script:CurFields.Count -ge 1 -and -not $script:CurFields[0].Secure -and $txtCred1.Text.Trim()) { $pa[$script:CurFields[0].Key] = $txtCred1.Text.Trim() }
        if ($script:CurFields.Count -ge 2 -and -not $script:CurFields[1].Secure -and $txtCred2.Text.Trim()) { $pa[$script:CurFields[1].Key] = $txtCred2.Text.Trim() }
        $cfg.Acme.DnsPluginArgs = $pa
    }
    # remember the chosen UI language (ignored by the engine)
    $cfg.Ui = [ordered]@{ Language = $script:Lang }
    return $cfg
}

function Get-ProviderSecrets {
    # secret credential values currently entered (non-Azure) - for transient hand-off to the engine
    $s = @{}
    if ($cboProvider.SelectedItem -and $cboProvider.SelectedItem -ne 'Azure') {
        if ($script:CurFields.Count -ge 1 -and $script:CurFields[0].Secure -and $txtCred1.Text.Length) { $s[$script:CurFields[0].Key] = $txtCred1.Text }
        if ($script:CurFields.Count -ge 2 -and $script:CurFields[1].Secure -and $txtCred2.Text.Length) { $s[$script:CurFields[1].Key] = $txtCred2.Text }
    }
    return $s
}

function Save-GuiConfig {
    $cfg = Get-ConfigFromForm
    $modeChanged = (Test-Path $ConfigPath) -and (Test-PfxConfig) -ne $rbPfx.Checked
    $dir = Split-Path $ConfigPath -Parent
    if ($dir -and -not (Test-Path $dir)) { New-Item -ItemType Directory -Force $dir | Out-Null }
    ($cfg | ConvertTo-Json -Depth 6) | Set-Content -Path $ConfigPath -Encoding UTF8
    Write-GuiLog ((T 'logSaved') -f $ConfigPath)
    if ($modeChanged) { Write-GuiLog (T 'logModeTask') }
}

function Load-GuiConfig {
    if (-not (Test-Path $ConfigPath)) { Write-GuiLog ((T 'logNoConfig') -f $ConfigPath); Set-FormFromConfig (New-Config); $txtServers.Text = $env:COMPUTERNAME.ToUpper(); return }
    $cfg = Get-Content $ConfigPath -Raw -Encoding UTF8 | ConvertFrom-Json
    Set-FormFromConfig $cfg
    if ($cfg.PSObject.Properties['Ui'] -and $cfg.Ui.PSObject.Properties['Language'] -and $cfg.Ui.Language) { Set-Language ([string]$cfg.Ui.Language) }
    Write-GuiLog ((T 'logLoaded') -f $ConfigPath)
}

function Get-MissingInput {
    <# Names of required fields that are empty or wrong. $For: 'Setup', 'Renew' or 'Task'. In PFX mode
       'Setup' stores the password and 'Renew' installs the file. #>
    param([string]$For, [bool]$PfxMode, [bool]$HasStoredOrder, [bool]$HasStoredPassword)
    if ($PfxMode) {
        if ($txtDrop.Text.Trim() -and $txtDrop.Text.Trim() -notmatch '^([A-Za-z]:\\|\\\\[^\\]+\\)') { T 'vDrop' }
        if ($For -eq 'Setup') { if (-not $txtPfxPw.Text.Length) { T 'vPfxPw' } }
        elseif (-not $HasStoredPassword -or $txtPfxPw.Text.Length) { T 'vPfxPwStep' }
        if ($For -eq 'Renew' -and $txtPfxFile.Text.Trim() -and -not (Test-Path -LiteralPath $txtPfxFile.Text.Trim() -PathType Leaf)) { (T 'vPfxFile') -f $txtPfxFile.Text.Trim() }
    } else {
        if (-not @(Split-Csv $txtDomains.Text).Count) { T 'vDomains' }
        if ($txtContact.Text.Trim() -notmatch '^[^@\s]+@[^@\s]+$') { T 'vContact' }
    }
    if (-not @(Split-Csv $txtServers.Text).Count) { T 'vServers' }
    if (-not $chkIIS.Checked -and -not $chkSMTP.Checked) { T 'vServices' }
    if ($For -ne 'Setup' -and @(Split-Csv $txtTo.Text).Count -and -not $txtFrom.Text.Trim()) { T 'vFrom' }
    if ($For -eq 'Task' -and $txtTaskTime.Text.Trim() -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') { T 'vTime' }
    # The credentials are needed once; after the first certificate Posh-ACME keeps them.
    if (-not $PfxMode -and $For -eq 'Renew' -and -not $HasStoredOrder) {
        $boxes = @($txtCred1, $txtCred2)
        for ($i = 0; $i -lt @($script:CurFields).Count; $i++) {
            if (-not $boxes[$i].Text.Trim()) { (T 'vCred') -f $script:CurFields[$i].Label }
        }
    }
    # The task has no way to ask for them.
    if (-not $PfxMode -and $For -eq 'Task' -and -not $HasStoredOrder -and @($script:CurFields).Count) { (T 'vTaskCred') -f $cboProvider.SelectedItem }
}

function Get-MailboxServer {
    if (-not (Get-Command Get-ExchangeServer -ErrorAction SilentlyContinue)) {
        Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop
    }
    @(Get-ExchangeServer -ErrorAction Stop | Where-Object { $_.ServerRole -match 'Mailbox' } | ForEach-Object { $_.Name.ToUpper() })
}

function Confirm-ServerList {
    <# Names mailbox servers the list lacks: they would keep the old certificate until it expires.
       $false only for Cancel. #>
    Write-GuiLog (T 'logSrvCheck'); [System.Windows.Forms.Application]::DoEvents()
    try { $all = @(Get-MailboxServer) } catch { Write-GuiLog ((T 'logSrvFail') -f $_.Exception.Message); return $true }
    $own = @(Split-Csv $txtServers.Text | ForEach-Object { ($_ -split '\.')[0] })
    $rest = @($all | Where-Object { $_ -notin $own })
    if (-not $rest.Count) { return $true }
    $answer = Show-Question ((T 'mbSrvBody') -f ($rest -join ', '), $txtServers.Text.Trim()) (T 'mbSrvTitle') 'YesNoCancel' 'Button1'
    if ($answer -eq 'Yes') { $txtServers.Text = (@(Split-Csv $txtServers.Text) + $rest) -join ', '; Write-GuiLog ((T 'logSrvAdded') -f ($rest -join ', ')); return $true }
    if ($answer -eq 'No') { Write-GuiLog ((T 'logSrvSkipped') -f ($rest -join ', ')); return $true }
    return $false
}

function Confirm-NoMail {
    # Without a recipient a failed renewal would stay unnoticed.
    if (@(Split-Csv $txtTo.Text).Count) { return $true }
    return (Show-Question (T 'mbNoMailBody') (T 'mbNoMailTitle') 'YesNo' 'Button2') -eq 'Yes'
}

function Show-Question([string]$Text, [string]$Title, [string]$Buttons, [string]$Default) {
    [System.Windows.Forms.MessageBox]::Show($Text, $Title, $Buttons, 'Warning', $Default)
}

function Test-Busy {
    if ($script:Cap.Proc -and -not $script:Cap.Proc.HasExited) { Write-GuiLog (T 'logBusy'); return $true }
    return $false
}

function Write-TaskHint {
    # A task from an earlier version still runs from the folder of the download, or with an older engine.
    $task = Get-ScheduledTask -TaskName $txtTaskName.Text.Trim() -ErrorAction SilentlyContinue
    if (-not $task -or "$(@($task.Actions)[0].Arguments)" -notmatch '-File "([^"]+)"') { return }
    $file = $Matches[1]
    if ($file -ine (Join-Path $InstallDir 'Invoke-AcmeExchangeCert.ps1')) { Write-GuiLog ((T 'logTaskOld') -f $file); return }
    $v = foreach ($f in $file, $EnginePath) {
        if ((Test-Path -LiteralPath $f) -and [IO.File]::ReadAllText($f) -match "ScriptVersion\s*=\s*'([\d.]+)'") { $Matches[1] } else { '?' }
    }
    if ($v[0] -ne $v[1]) { Write-GuiLog ((T 'logTaskVer') -f $v[0], $v[1]) }
}

function Test-StoredOrder {
    # Posh-ACME keeps one folder per server; an order below it holds the credentials. An order from a
    # rehearsal does not help the production server.
    $store = Join-Path $(if ($txtHome.Text.Trim()) { $txtHome.Text.Trim() } else { 'C:\Tools\AcmeExchange' }) `
                       "Posh-ACME\$(if ($chkStaging.Checked) { 'LE_STAGE' } else { 'LE_PROD' })"
    return [bool]@(Get-ChildItem $store -Filter order.json -Recurse -ErrorAction SilentlyContinue).Count
}

function Test-PfxConfig {
    try { return [bool](Get-Content $ConfigPath -Raw -Encoding UTF8 -ErrorAction Stop | ConvertFrom-Json).Pfx.Enabled } catch { return $false }
}

function Confirm-Input([string]$For) {
    $missing = @(Get-MissingInput -For $For -PfxMode $rbPfx.Checked -HasStoredOrder (Test-StoredOrder) -HasStoredPassword (Test-PfxPasswordStored))
    if (-not $missing.Count) { return $true }
    $text = (T 'vIntro') + "`n`n- " + ($missing -join "`n- ")
    [void][System.Windows.Forms.MessageBox]::Show($text, (T 'vTitle'), 'OK', 'Warning')
    return $false
}

# --------------------------------------------------------------- run engine
# Long actions (setup, renew, PFX import): their lines appear in the log, and a message at the end says
# how they went. $Title names the action in that message.
function Start-Engine([string[]]$engineArgs, [string]$DoneMsg, [string]$Title) {
    Start-EngineCapture ($engineArgs + '-NonInteractive') $DoneMsg
    $script:Cap.Title = $Title
}
function Show-RunResult([string]$Title, [bool]$Ok, [string]$Text) {
    [void][System.Windows.Forms.MessageBox]::Show($form, $Text, $Title, 'OK', $(if ($Ok) { 'Information' } else { 'Error' }))
}

# Every engine call runs minimized and streams its output into the
# log WITHOUT blocking the UI: the child writes to temp files, and the WinForms timer
# above tails them on the UI thread, so the window stays responsive and lines appear
# as they arrive (instead of the window freezing and dumping everything at the end).
function Get-ConsoleEncoding { [System.Text.Encoding]::GetEncoding([cultureinfo]::InstalledUICulture.TextInfo.OEMCodePage) }
function Read-CaptureStream([string]$PathKey, [string]$PosKey) {
    $path = $script:Cap[$PathKey]
    if (-not $path -or -not (Test-Path $path)) { return }
    try {
        $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Open, [System.IO.FileAccess]::Read, [System.IO.FileShare]::ReadWrite)
        [void]$fs.Seek([long]$script:Cap[$PosKey], [System.IO.SeekOrigin]::Begin)
        $sr = New-Object System.IO.StreamReader($fs, (Get-ConsoleEncoding))
        $text = $sr.ReadToEnd()
        $script:Cap[$PosKey] = $fs.Position
        $sr.Dispose(); $fs.Dispose()
        if (-not $text) { return }
        $script:Cap.Text += $text
        # The plan is data for the confirmation, not for reading.
        ($text -split "`r?`n") | Where-Object { $_.Trim() -and $_ -notlike 'PLAN:*' } | ForEach-Object { Write-GuiLog $_ }
    } catch { }
}
function Drain-Capture {
    if (-not $script:Cap.Proc) { return }
    Read-CaptureStream 'Out' 'OutPos'
    Read-CaptureStream 'Err' 'ErrPos'
    if ($script:Cap.Proc.HasExited) {
        Read-CaptureStream 'Out' 'OutPos'   # final drain for anything flushed at exit
        Read-CaptureStream 'Err' 'ErrPos'
        $logTimer.Stop()
        $code = $script:Cap.Proc.ExitCode
        if ($code -ne 0) { Write-GuiLog ((T 'logFailed') -f $code) }
        elseif ($script:Cap.DoneMsg) { Write-GuiLog $script:Cap.DoneMsg }
        foreach ($k in 'Out', 'Err') { $p = $script:Cap[$k]; if ($p -and (Test-Path $p)) { Remove-Item $p -Force -ErrorAction SilentlyContinue } }
        $script:Cap.Proc = $null
        $next = $script:Cap.OnDone; $script:Cap.OnDone = $null
        $title = $script:Cap.Title; $script:Cap.Title = $null
        if ($title) { Show-RunResult $title ($code -eq 0) $(if ($code -eq 0) { $script:Cap.DoneMsg } else { T 'mbRunFailed' }) }
        if ($code -eq 0 -and $next) { try { & $next $script:Cap.Text } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } }
    }
}
function Start-EngineCapture([string[]]$engineArgs, [string]$DoneMsg, [scriptblock]$OnDone) {
    if ($script:Cap.Proc -and -not $script:Cap.Proc.HasExited) { Write-GuiLog (T 'logBusy'); return }
    $psArgs = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$EnginePath`"") + $engineArgs + @('-ConfigPath', "`"$ConfigPath`"")
    $out = Join-Path $env:TEMP ("acme-out-{0}.log" -f [guid]::NewGuid())
    $err = Join-Path $env:TEMP ("acme-err-{0}.log" -f [guid]::NewGuid())
    $script:Cap.Out = $out; $script:Cap.Err = $err; $script:Cap.OutPos = 0; $script:Cap.ErrPos = 0; $script:Cap.DoneMsg = $DoneMsg
    $script:Cap.Text = ''; $script:Cap.OnDone = $OnDone
    $script:Cap.Proc = Start-Process powershell.exe -ArgumentList ($psArgs -join ' ') -WindowStyle Minimized -PassThru -RedirectStandardOutput $out -RedirectStandardError $err
    # Reading the handle keeps it open; without that Windows PowerShell 5.1 returns no ExitCode later.
    $null = $script:Cap.Proc.Handle
    $logTimer.Start()
}

# --------------------------------------------------------------- PFX: store the password, show the plan, install
function Save-PfxPassword {
    <# The engine stores the password. It gets it in an environment variable, encrypted for this user:
       neither the command line nor a file nor the log ever holds the text. #>
    if ($script:Cap.Proc -and -not $script:Cap.Proc.HasExited) { Write-GuiLog (T 'logBusy'); return }
    Write-GuiLog (T 'logPwStore')
    $secure = New-Object System.Security.SecureString
    foreach ($c in $txtPfxPw.Text.ToCharArray()) { $secure.AppendChar($c) }
    try {
        $env:ACME_PFX_PASSWORD = ConvertFrom-SecureString $secure
        Start-EngineCapture @('-SetPfxPassword', '-NonInteractive') (T 'logPwDone') { $txtPfxPw.Clear(); Update-PasswordState }
    } finally { $env:ACME_PFX_PASSWORD = $null; $secure.Dispose() }
}

function Get-PlanFromOutput([string]$Text) {
    $line = @($Text -split "`r?`n" | Where-Object { $_ -like 'PLAN:*' })
    if (-not $line.Count) { throw (T 'logNoPlan') }
    return ($line[-1].Substring(5) | ConvertFrom-Json)
}

function Format-PfxPlan($Plan) {
    (T 'pFile') -f $Plan.File
    (T 'pSubject') -f $Plan.Subject, $Plan.NotAfter
    (T 'pServers') -f (@($Plan.Servers) -join ', ')
    (T 'pServices') -f $Plan.Services
    if ($Plan.DefaultSmtp -eq 'kept') { T 'pSmtpKept' } elseif ($Plan.DefaultSmtp -eq 'replaced') { T 'pSmtpReplaced' }
    if ($Plan.UpdateConnectors) { T 'pConnectors' }
    $old = @($Plan.Old | Where-Object { $_ })
    if (-not $Plan.RemoveOld) { T 'pOldKept' }
    elseif ($Plan.OldError) { (T 'pOldError') -f $Plan.OldError }
    elseif ($old.Count) { T 'pOld'; $old | ForEach-Object { "   $_" } }
    else { T 'pOldNone' }
}

function Confirm-PfxPlan([string]$Text) {
    # No is the default: an accidental Enter installs nothing.
    [System.Windows.Forms.MessageBox]::Show($Text, (T 'mbPfxTitle'), 'YesNo', 'Warning', 'Button2') -eq 'Yes'
}

function Complete-PfxPlan([string]$Output) {
    $plan = Get-PlanFromOutput $Output
    if ($plan.Deployed) { Write-GuiLog (T 'logPfxDeployed'); return }
    if (-not (Confirm-PfxPlan (((Format-PfxPlan $plan) -join "`n") + "`n`n" + (T 'mbPfxAsk')))) { Write-GuiLog (T 'logPfxNo'); return }
    # Exactly the file that was checked, even if a newer one arrives in the drop folder meanwhile.
    Write-GuiLog (T 'logPfxStarted')
    Start-Engine @('-ImportPfx', '-PfxPath', "`"$($plan.File)`"") (T 'donePfx') (T 'gPfx')
}

function Start-PfxImport {
    Write-GuiLog (T 'logPlan')
    $a = @('-ImportPfx', '-PlanOnly', '-NonInteractive')
    if ($txtPfxFile.Text.Trim()) { $a += @('-PfxPath', "`"$($txtPfxFile.Text.Trim())`"") }
    Start-EngineCapture $a '' { param($output) Complete-PfxPlan $output }
}

function Invoke-Status { Write-GuiLog (T 'logStatus'); Start-EngineCapture @('-Status') }

# Open an Explorer window on the engine's log directory (<Home>\logs); if this month's
# log file exists, select it so the focus lands on the log itself.
function Open-LogDir {
    $homeDir = if ($txtHome.Text.Trim()) { $txtHome.Text.Trim() } else { 'C:\Tools\AcmeExchange' }
    $logDir = Join-Path $homeDir 'logs'
    $logFile = Join-Path $logDir ("acme-{0}.log" -f (Get-Date -Format 'yyyyMM'))
    if (Test-Path $logFile)     { Start-Process explorer.exe "/select,`"$logFile`"" }
    elseif (Test-Path $logDir)  { Start-Process explorer.exe "`"$logDir`"" }
    else { Write-GuiLog ((T 'logNoLogDir') -f $logDir) }
}

# About dialog with a clickable blog link.
function Show-About {
    $dlg = New-Object System.Windows.Forms.Form
    $dlg.Text = T 'aboutTitle'
    $dlg.FormBorderStyle = 'FixedDialog'; $dlg.StartPosition = 'CenterParent'
    $dlg.MaximizeBox = $false; $dlg.MinimizeBox = $false; $dlg.ShowInTaskbar = $false
    $dlg.ClientSize = New-Object System.Drawing.Size(470, 200)
    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Text = (T 'aboutBody') -f $BundleRoot, $ConfigPath
    $lbl.Location = New-Object System.Drawing.Point(16, 16); $lbl.Size = New-Object System.Drawing.Size(438, 120)
    $dlg.Controls.Add($lbl)
    $link = New-Object System.Windows.Forms.LinkLabel
    $link.Text = $script:BlogUrl; $link.AutoSize = $true
    $link.Location = New-Object System.Drawing.Point(16, 140)
    $link.Add_LinkClicked({ try { Start-Process $script:BlogUrl } catch { } })
    $dlg.Controls.Add($link)
    $ok = New-Object System.Windows.Forms.Button
    $ok.Text = 'OK'; $ok.DialogResult = 'OK'
    $ok.Location = New-Object System.Drawing.Point(374, 162); $ok.Size = New-Object System.Drawing.Size(80, 28)
    $dlg.Controls.Add($ok); $dlg.AcceptButton = $ok
    [void]$dlg.ShowDialog($form); $dlg.Dispose()
}

# --------------------------------------------------------------- events
$miLoad.Add_Click({ try { Load-GuiConfig } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } })
$miSave.Add_Click({ try { Save-GuiConfig } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } })
$miExit.Add_Click({ $form.Close() })
$miDe.Add_Click({ Set-Language 'de'; Write-GuiLog (T 'logLangSet') })
$miEn.Add_Click({ Set-Language 'en'; Write-GuiLog (T 'logLangSet') })
$miStatusM.Add_Click({ try { Invoke-Status } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } })
$miLogDir.Add_Click({ try { Open-LogDir } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } })
$miAbout.Add_Click({ try { Show-About } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) } })

$btnDiscover.Add_Click({
    try {
        Write-GuiLog (T 'logDiscover')
        $srv = @(Get-MailboxServer)
        $txtServers.Text = ($srv -join ', ')
        Write-GuiLog ((T 'logFound') -f ($srv -join ', '))
    } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})

$btnPfxFile.Add_Click({
    $dlg = New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter = T 'pfxFilter'; $dlg.CheckFileExists = $true
    if ($dlg.ShowDialog($form) -eq 'OK') { $txtPfxFile.Text = $dlg.FileName }
    $dlg.Dispose()
})
$btnDrop.Add_Click({
    $dlg = New-Object System.Windows.Forms.FolderBrowserDialog
    if ($txtDrop.Text.Trim()) { $dlg.SelectedPath = $txtDrop.Text.Trim() }
    if ($dlg.ShowDialog($form) -eq 'OK') { $txtDrop.Text = $dlg.SelectedPath }
    $dlg.Dispose()
})

# Run now - Step 1: prepare Azure only (no certificate, no server change). Needs the device-code sign-in.
$btnSetup.Add_Click({
    try {
        if ((Test-Busy) -or -not (Confirm-Input 'Setup')) { return }
        Save-GuiConfig
        if ($rbPfx.Checked) { Save-PfxPassword; return }
        $azure = $cboProvider.SelectedItem -eq 'Azure'
        $title = if ($azure) { T 'mbSetupTitle' } else { T 'mbPrepTitle' }
        $what  = if ($azure) { T 'mbSetupBody' } else { (T 'mbPrepBody') -f $cboProvider.SelectedItem }
        $r = [System.Windows.Forms.MessageBox]::Show($what + (T 'mbSetupTail'), $title, 'YesNo', 'Question')
        if ($r -ne 'Yes') { return }
        $script:CfgWatchMtime = if (Test-Path $ConfigPath) { (Get-Item $ConfigPath).LastWriteTime } else { [datetime]'1970-01-01' }
        $script:ExpectReload = $true
        Write-GuiLog $(if ($azure) { T 'logSetupStarted' } else { T 'logPrepStarted' })
        Start-Engine @('-Setup') (T 'doneSetup') $title
    } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})

# Run now - Step 2: issue the certificate and install it on the servers (also the renewal path).
$btnRenew.Add_Click({
    try {
        if ((Test-Busy) -or -not (Confirm-Input 'Renew')) { return }
        # A rehearsal installs nothing, so neither the servers nor the mails matter for it.
        if (($rbPfx.Checked -or -not $chkStaging.Checked) -and -not ((Confirm-ServerList) -and (Confirm-NoMail))) { return }
        Save-GuiConfig
        if ($rbPfx.Checked) { Start-PfxImport; return }
        $srv = (Split-Csv $txtServers.Text) -join ', '
        if ($chkStaging.Checked) { $detail = (T 'mbRenewStaging') -f $srv; $icon = 'Question' }
        else                     { $detail = (T 'mbRenewProd')    -f $srv; $icon = 'Warning' }
        $r = [System.Windows.Forms.MessageBox]::Show($detail + (T 'mbConsoleTail'), (T 'mbRenewTitle'), 'YesNo', $icon)
        if ($r -ne 'Yes') { return }
        $a = @('-Renew')
        if ($chkStaging.Checked) { $a += @('-Staging', '-SkipInstall') }   # staging only issues, never installs
        # hand non-Azure API secrets to the engine transiently (consumed + deleted there; then kept
        # encrypted by Posh-ACME). The child process inherits ACME_PLUGIN_SECRETS from us.
        $secrets = Get-ProviderSecrets
        try {
            if ($secrets.Count) {
                $secFile = Join-Path $env:TEMP ("acme-sec-{0}.json" -f [guid]::NewGuid())
                ($secrets | ConvertTo-Json) | Set-Content -Path $secFile -Encoding UTF8
                $env:ACME_PLUGIN_SECRETS = $secFile
                Write-GuiLog (T 'logSecrets')
            }
            Write-GuiLog ((T 'logRenewStarted') -f $(if ($chkStaging.Checked) { T 'modeStaging' } else { T 'modeProd' }))
            Start-Engine $a (T 'doneRenew') (T 'mbRenewTitle')
        } finally { $env:ACME_PLUGIN_SECRETS = $null }
    } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})

$btnTaskAdd.Add_Click({
    try {
        if ((Test-Busy) -or -not (Confirm-Input 'Task') -or -not (Confirm-ServerList) -or -not (Confirm-NoMail)) { return }
        Save-GuiConfig
        Start-EngineCapture @('-InstallTask') ((T 'logTaskFixed') -f $InstallDir)
    }
    catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})
$btnTaskDel.Add_Click({
    try { Start-EngineCapture @('-RemoveTask') (T 'logTaskDel') }
    catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})
$btnTestMail.Add_Click({
    try {
        Save-GuiConfig
        Write-GuiLog ((T 'logTestMail') -f $txtTo.Text, $txtSmtp.Text, $txtPort.Text)
        Start-EngineCapture @('-TestMail')
    } catch { Write-GuiLog ((T 'err') -f $_.Exception.Message) }
})

# first-start fill-in help: grey placeholder cues (not saved) + a computed App-name suggestion
function Update-AppCue {
    $d = Split-Csv $txtDomains.Text
    $first = if ($d.Count) { $d[0] -replace '^\*\.', '' } else { 'contoso.com' }
    Set-Cue $txtApp "ACME-DNS-$first"
}
function Set-PfxCues {
    Set-Cue $txtPfxFile (T 'cuePfxFile')
    Set-Cue $txtDrop (Join-Path $(if ($txtHome.Text.Trim()) { $txtHome.Text.Trim() } else { 'C:\Tools\AcmeExchange' }) 'pfx')
}
$txtHome.Add_TextChanged({ Set-PfxCues })
function Set-InitialCues {
    Set-Cue $txtContact 'acme@contoso.com'
    Set-Cue $txtDomains '*.contoso.com, contoso.com'
    Set-Cue $txtServers 'EX01, EX02'
    Set-Cue $txtSub 'abcdef12-3456-7890-abcd-ef1234567890'
    Set-Cue $txtFrom 'acme@contoso.com'
    Set-Cue $txtTo 'admin@contoso.com, ops@contoso.com'
    Update-AppCue
}
$txtDomains.Add_TextChanged({ Update-AppCue })
$txtDomains.Add_Leave({
    $d = @(Split-Csv $txtDomains.Text)
    if ($d.Count -and -not $txtFrom.Text.Trim()) { $txtFrom.Text = 'acme@' + ($d[0] -replace '^\*\.', '') }
})
$form.Add_Shown({ Set-InitialCues; try { Write-TaskHint } catch { } })
$form.Add_FormClosing({
    if ($script:Cap.Proc -and -not $script:Cap.Proc.HasExited -and (Show-Question (T 'mbCloseBody') (T 'mbCloseTitle') 'YesNo' 'Button2') -ne 'Yes') { $_.Cancel = $true }
})

# initial language + load
Set-Language $script:Lang
try { Load-GuiConfig } catch { }
Write-GuiLog ((T 'logBundle') -f $BundleRoot)
Write-GuiLog ((T 'logConfig') -f $ConfigPath)

if ($SelfTest) {
    Write-Host 'GUI self-test: form built OK'
    if ($env:ACMEGUI_HEIGHT) { $form.Height = Get-WindowHeight $fullHeight ([int]$env:ACMEGUI_HEIGHT) }   # dev-only: a low screen
    $form.PerformLayout()
    Write-Host ("Layout: height={0} log={1} of {2} scroll={3} needed={4}" -f $form.Height, $logPanel.Bottom, $form.ClientSize.Height, ($body.DisplayRectangle.Height -gt $body.ClientSize.Height), $fullHeight)
    if ($env:ACMEGUI_SHOT) {
        try {
            if ($env:ACMEGUI_FILLLOG) {
                # dev-only: exercise the log pane with long lines to check the horizontal scrollbar
                1..12 | ForEach-Object { Write-GuiLog "[$_] Sample very long log line to test horizontal scrolling: C:\Program Files\Vendor\A Very Long Folder Name\Invoke-AcmeExchangeCert.ps1 -Renew -ConfigPath C:\Tools\AcmeExchange\config.json (event=$_)" }
            }
            if ($env:ACMEGUI_REALSHOT) {
                # dev-only: show the window on-screen and grab the REAL pixels (incl. native
                # scrollbars, which DrawToBitmap does not paint).
                $form.StartPosition = 'Manual'; $form.Location = New-Object System.Drawing.Point(80, 40); $form.ShowInTaskbar = $true; $form.TopMost = $true
                $form.Show(); 1..20 | ForEach-Object { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 80 }
                Write-Host ("Form bounds: {0}x{1} at {2},{3}  Screen WA: {4}" -f $form.Width, $form.Height, $form.Left, $form.Top, [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea)
                $sb = [System.Windows.Forms.Screen]::PrimaryScreen.Bounds
                $bmp = New-Object System.Drawing.Bitmap($sb.Width, $sb.Height)
                $g = [System.Drawing.Graphics]::FromImage($bmp)
                $g.CopyFromScreen(0, 0, 0, 0, $sb.Size)
                $g.Dispose()
            } else {
                $form.StartPosition = 'Manual'; $form.Location = New-Object System.Drawing.Point(-4000, -4000); $form.ShowInTaskbar = $false
                $form.Show(); 1..8 | ForEach-Object { [System.Windows.Forms.Application]::DoEvents(); Start-Sleep -Milliseconds 60 }
                $bmp = New-Object System.Drawing.Bitmap($form.Width, $form.Height)
                $form.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle(0, 0, $form.Width, $form.Height)))
            }
            $bmp.Save($env:ACMEGUI_SHOT, [System.Drawing.Imaging.ImageFormat]::Png)
            $form.Close()
            Write-Host "Screenshot: $($env:ACMEGUI_SHOT)"
        } catch { Write-Host "Screenshot failed: $($_.Exception.Message)" }
    }
    $form.Dispose(); return
}
[void]$form.ShowDialog()
$form.Dispose()
