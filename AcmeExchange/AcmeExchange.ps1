<#
.SYNOPSIS
    AcmeExchange: certificates for Exchange Server in one window. An assistant sets everything up, an
    overview shows afterwards whether it works.

.DESCRIPTION
    The window collects the input, writes config.json and starts Invoke-AcmeExchangeCert.ps1. The engine does
    the work in its own process and reports with lines "EVENT:{json}", which the window puts into words.

    As AcmeExchange.exe the engine and Posh-ACME are inside the file. They are unpacked to
    C:\Program Files\AcmeExchange, where only administrators can write: the engine runs with administrative
    rights and in the scheduled task as SYSTEM. Without a scheduled task the folder is removed when the
    window closes.

    The assistant works on a draft of the configuration. The one in use changes only when you start the
    installation.

.PARAMETER ConfigPath
    Configuration to work with. Default: C:\Tools\AcmeExchange\config.json, or the one an existing
    scheduled task uses.

.PARAMETER EnginePath
    Engine to start. Default: the one inside the EXE, or the one next to this script.

.PARAMETER SelfTest
    Loads everything and returns before a window opens. For the tests.

.NOTES
    Run on an Exchange server with administrative rights. License: MIT.
#>
[CmdletBinding()]
param(
    [string]$ConfigPath,
    [string]$EnginePath,
    [switch]$SelfTest
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'

# Single place for the version number; build and release tag read it from here.
$script:Version = '2.1.0'
$script:EngineName = 'Invoke-AcmeExchangeCert.ps1'
$script:PackageName = 'AcmeExchange.pkg'
$script:TaskName = 'ACME Exchange Certificate Renewal'
$script:DefaultConfigPath = 'C:\Tools\AcmeExchange\config.json'
$script:InstallDir = Join-Path $env:ProgramFiles 'AcmeExchange'   # same place as in the engine
$script:BootstrapClientId = '1950a258-227b-4e31-a9cf-717495945fc2'

# AcmeExchange.exe asks for administrative rights by itself; started as a script, restart with them.
if ($PSCommandPath -and -not $SelfTest) {
    $me = New-Object Security.Principal.WindowsPrincipal ([Security.Principal.WindowsIdentity]::GetCurrent())
    if (-not $me.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
        $again = @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
        if ($ConfigPath) { $again += @('-ConfigPath', "`"$ConfigPath`"") }
        if ($EnginePath) { $again += @('-EnginePath', "`"$EnginePath`"") }
        Start-Process -FilePath powershell.exe -Verb RunAs -ArgumentList $again
        return
    }
}
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.IO.Compression

#region ---------------------------------------------------------------- Program files
function Get-PackageStream {
    # The package inside the EXE, nothing when running as a script.
    $exe = [Reflection.Assembly]::GetEntryAssembly()
    if (-not $exe) { return }
    $name = @($exe.GetManifestResourceNames() | Where-Object { $_ -like "*$script:PackageName" })
    if ($name.Count) { return $exe.GetManifestResourceStream($name[0]) }
}

function Read-PackageFile {
    <# Content of one file of the package as bytes. #>
    param([Parameter(Mandatory)][IO.Stream]$Package, [Parameter(Mandatory)][string]$Name)
    $Package.Position = 0
    $zip = New-Object IO.Compression.ZipArchive ($Package, [IO.Compression.ZipArchiveMode]::Read, $true)
    try {
        $entry = $zip.GetEntry($Name)
        if (-not $entry) { throw "$Name is missing in the package." }
        $from = $entry.Open(); $to = New-Object IO.MemoryStream
        try { $from.CopyTo($to); return , $to.ToArray() } finally { $from.Dispose(); $to.Dispose() }
    } finally { $zip.Dispose() }
}

function Expand-Package {
    <# Unpacks into an empty folder. An entry that points outside of it is an error. #>
    param([Parameter(Mandatory)][IO.Stream]$Package, [Parameter(Mandatory)][string]$Folder)
    $root = [IO.Path]::GetFullPath($Folder).TrimEnd('\') + '\'
    $Package.Position = 0
    $zip = New-Object IO.Compression.ZipArchive ($Package, [IO.Compression.ZipArchiveMode]::Read, $true)
    try {
        foreach ($entry in $zip.Entries) {
            if (-not $entry.Name) { continue }
            $file = [IO.Path]::GetFullPath((Join-Path $root $entry.FullName))
            if (-not $file.StartsWith($root, [StringComparison]::OrdinalIgnoreCase)) { throw "The package names a file outside of its folder: $($entry.FullName)" }
            $null = [IO.Directory]::CreateDirectory((Split-Path $file -Parent))
            $from = $entry.Open(); $to = [IO.File]::Create($file)
            try { $from.CopyTo($to) } finally { $to.Dispose(); $from.Dispose() }
        }
    } finally { $zip.Dispose() }
}

function Get-WeakWriter {
    <# Accounts other than administrators and the system that may write into the folder. #>
    param([Parameter(Mandatory)][string]$Folder)
    $strong = 'S-1-5-18', 'S-1-5-32-544', 'S-1-3-0', 'S-1-5-80-956008885-3418522649-1831038044-1853292631-2271478464'
    $write = [Security.AccessControl.FileSystemRights]'WriteData, AppendData, Delete, DeleteSubdirectoriesAndFiles, ChangePermissions, TakeOwnership'
    foreach ($rule in (Get-Acl -LiteralPath $Folder).GetAccessRules($true, $true, [Security.Principal.SecurityIdentifier])) {
        if ("$($rule.AccessControlType)" -eq 'Allow' -and $rule.IdentityReference.Value -notin $strong -and ([int64]$rule.FileSystemRights -band [int64]$write)) { $rule.IdentityReference.Value }
    }
}

function Get-EngineVersion {
    param([string]$Text)
    if ($Text -match "ScriptVersion\s*=\s*'([\d.]+)'") { return [version]$Matches[1] }
}

function Install-Program {
    <# Puts engine and library from the package to Program Files and returns the path of the engine. The same
       version stays as it is, a newer one is never replaced. #>
    param([Parameter(Mandatory)][IO.Stream]$Package)
    $target = Join-Path $script:InstallDir $script:EngineName
    if (Test-Path -LiteralPath $target) {
        $there = Get-EngineVersion ([IO.File]::ReadAllText($target))
        if ($there -eq [version]$script:Version) { return $target }
        if ($there -gt [version]$script:Version) { throw ((T 'errNewer') -f $there, $script:Version) }
    }
    $parent = Split-Path $script:InstallDir -Parent
    $weak = @(Get-WeakWriter $parent)
    if ($weak.Count) { throw ((T 'errWeak') -f $parent, ($weak -join ', ')) }
    $stage = "$script:InstallDir.setup-$([guid]::NewGuid().ToString('N').Substring(0, 8))"
    try {
        Expand-Package -Package $Package -Folder $stage
        return (Install-Engine -Source (Join-Path $stage $script:EngineName))
    } finally { if (Test-Path -LiteralPath $stage) { Remove-Item -LiteralPath $stage -Recurse -Force -ErrorAction SilentlyContinue } }
}

function Remove-ProgramRest {
    <# ps2exe writes the package next to the engine at every start. It is not used from there. #>
    $rest = Join-Path $script:InstallDir $script:PackageName
    if (Test-Path -LiteralPath $rest) { Remove-Item -LiteralPath $rest -Force -ErrorAction SilentlyContinue }
    if ((Test-Path -LiteralPath $script:InstallDir) -and -not @(Get-ChildItem -LiteralPath $script:InstallDir -Force).Count) {
        Remove-Item -LiteralPath $script:InstallDir -Force -ErrorAction SilentlyContinue
    }
}

function Remove-UnusedProgram {
    <# Without a scheduled task nobody needs the folder any more. If the tasks cannot be read it stays. #>
    if (-not (Test-Path -LiteralPath (Join-Path $script:InstallDir $script:EngineName))) { return }
    try { $tasks = @(Get-ScheduledTask -ErrorAction Stop) } catch { return }
    foreach ($t in $tasks) { foreach ($a in @($t.Actions)) { if ("$($a.Arguments)" -like "*$script:InstallDir*") { return } } }
    Uninstall-Engine
}

function Initialize-Engine {
    <# The path of the engine, unpacked first if necessary. #>
    if ($script:EngineReady) { return $script:EngineReady }
    if ($EnginePath) { $script:EngineReady = $EnginePath }
    else { $script:EngineReady = Install-Program -Package $script:Package }
    return $script:EngineReady
}

function Import-EngineFunction {
    <# Takes functions over from the text of the engine. Only functions with param() inside the body: names in
       parentheses behind the function name would get lost. #>
    param([Parameter(Mandatory)][string]$Text, [Parameter(Mandatory)][string[]]$Name)
    $ast = [Management.Automation.Language.Parser]::ParseInput($Text, [ref]$null, [ref]$null)
    foreach ($n in $Name) {
        $def = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $false)
        if (-not $def) { throw "$n is missing in the engine." }
        if ($def.Parameters) { throw "$n cannot be taken over from the engine this way." }
        Set-Item -Path "function:script:$n" -Value $def.Body.GetScriptBlock()
    }
}

function Write-Log {
    # Called by the functions taken over from the engine.
    param([string]$Message, [string]$Level = 'INFO')
    Add-Detail "[$Level] $Message"
}

$script:Package = Get-PackageStream
if ($script:Package) {
    Remove-ProgramRest
    $engineText = [Text.Encoding]::UTF8.GetString((Read-PackageFile -Package $script:Package -Name $script:EngineName)).TrimStart([char]0xFEFF)
} else {
    # An EXE has no $PSScriptRoot. Without its package it stops here: an engine that merely lies next to it
    # must not run with administrative rights.
    if (-not $PSScriptRoot -and -not $EnginePath) { throw "$([Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) is incomplete, the program files are missing. Please download it again." }
    if (-not $EnginePath) { $EnginePath = Join-Path $PSScriptRoot $script:EngineName }
    if (-not (Test-Path -LiteralPath $EnginePath)) { throw "Engine script not found: $EnginePath" }
    $engineText = [IO.File]::ReadAllText($EnginePath)
}
Import-EngineFunction -Text $engineText -Name 'Get-DefaultConfig', 'Get-DnsProviders', 'Test-PublicName', 'Protect-PfxPath', 'Move-FolderAside', 'Install-Engine', 'Uninstall-Engine', 'Get-TaskEnginePath' -ErrorAction Stop
$script:Providers = Get-DnsProviders
#endregion

#region ---------------------------------------------------------------- Texts
# key | German | English
$script:TextTable = @{}
foreach ($line in (@'
back|Zurück|Back
next|Weiter|Next
later|Später|Later
cancel|Abbrechen|Cancel
save|Speichern|Save
apply|Übernehmen|Apply
again|Nochmal versuchen|Try again
advanced|Erweitert ...|Advanced ...
settings|Einstellungen|Settings
log|Protokoll|Log
testmail|Test-Mail senden|Send test mail
otherLang|English|Deutsch
details|Einzelheiten anzeigen|Show details
detailsOff|Einzelheiten ausblenden|Hide details
technical|Technische Meldung anzeigen|Show technical message
technicalOff|Technische Meldung ausblenden|Hide technical message
s_source|Zertifikat|Certificate
s_names|Namen|Names
s_dns|DNS|DNS
s_file|Datei|File
s_servers|Server und Mail|Servers and mail
s_plan|Zusammenfassung|Summary
s_run|Einrichten|Set up
sourceT|Woher kommt dein Zertifikat?|Where does your certificate come from?
sourceU|Du kannst das später jederzeit umstellen.|You can change this at any time.
acmeT|Let's Encrypt|Let's Encrypt
acmeU|Kostenlos und erneuert sich danach von selbst. Du brauchst Zugriff auf das DNS deiner Domäne.|Free, and renews by itself afterwards. You need access to the DNS of your domain.
pfxT|Eigene PFX-Datei|Your own PFX file
pfxU|Zertifikat einer anderen Zertifizierungsstelle. Neue Dateien legst du später nur noch in einen Ordner.|A certificate from another certification authority. Later you only put new files into a folder.
unpackHint|Mit „Weiter“ legt AcmeExchange seine Programmdateien unter {0} ab und liest die Exchange-Einstellungen. An Exchange ändert sich nichts.|“Next” puts the program files of AcmeExchange into {0} and reads the Exchange settings. Nothing changes in Exchange.
discoverT|Exchange wird gelesen|Reading Exchange
discoverU|Server, Adressen und heutige Zertifikate. Das dauert etwa eine halbe Minute.|Servers, addresses and today's certificates. This takes about half a minute.
namesT|Für welche Namen soll es gelten?|Which names should it cover?
namesU|Diese Namen stehen in der Exchange-Konfiguration und im heutigen Zertifikat. Lässt du einen von Exchange benutzten Namen ohne Haken, wirst du deswegen später nicht gewarnt.|These names are in the Exchange configuration and in today's certificate. If you leave a name Exchange uses without a tick, you will not be warned about it later.
namesNone|In der Exchange-Konfiguration steht kein öffentlicher Name. Trage die Namen unten ein.|The Exchange configuration contains no public name. Enter the names below.
use_mail|Outlook, OWA, Smartphones|Outlook, OWA, smartphones
use_autodiscover|automatische Einrichtung von Outlook|automatic setup of Outlook
use_smtp|Mailverkehr (Connectors)|mail traffic (connectors)
use_popimap|POP und IMAP|POP and IMAP
use_cert|nur im heutigen Zertifikat, in der Exchange-Konfiguration nicht gefunden|only in today's certificate, not found in the Exchange configuration
use_config|aus deinen Einstellungen|from your settings
use_added|von dir eingetragen|entered by you
coveredBy|schon durch {0} abgedeckt|already covered by {0}
extraName|Weiterer Name|Another name
extraAdd|Hinzufügen|Add
extraHint|Nur den Namen, ohne https://. Mehrere mit Komma trennen. Ein Stern wie *.contoso.com gilt für alle Namen dieser Ebene.|Only the name, without https://. Separate several with commas. A star such as *.contoso.com covers all names of this level.
contact|E-Mail für das Konto bei Let's Encrypt|E-mail for the account at Let's Encrypt
dnsT|Wo liegt dein DNS?|Where is your DNS?
dnsU|Let's Encrypt prüft damit, dass dir die Domäne gehört. Das Tool legt dafür kurz einen TXT-Eintrag an.|Let's Encrypt uses it to check that the domain is yours. The tool creates a TXT record for a short time.
provider|Anbieter|Provider
p_Azure|Azure DNS|Azure DNS
p_Cloudflare|Cloudflare|Cloudflare
p_Route53|Amazon Route 53|Amazon Route 53
p_GoDaddy|GoDaddy|GoDaddy
p_DigitalOcean|DigitalOcean|DigitalOcean
p_IONOS|IONOS|IONOS
guessed|Erkannt an den Nameservern von {0}.|Recognised by the name servers of {0}.
notGuessed|Die Nameserver von {0} gehören zu keinem Anbieter dieser Liste. Bitte prüfe, wo die öffentliche Zone liegt.|The name servers of {0} belong to no provider in this list. Please check where the public zone is hosted.
azT|Einmal bei Azure anmelden|Sign in to Azure once
azRoles|Nötig ist jetzt ein Konto mit den Rollen Globaler Administrator und Besitzer des Abonnements. Danach werden diese Rechte nicht mehr gebraucht.|This needs an account that is Global Administrator and Owner of the subscription. Afterwards these rights are no longer needed.
azCreates|Angelegt werden: eine App-Registrierung in Entra ID, die Rolle „DNS TXT Contributor“ für deine DNS-Zone und ein Anmeldezertifikat auf diesem Server. Die App darf in der Zone nur TXT-Einträge schreiben.|This creates an app registration in Entra ID, the role “DNS TXT Contributor” for your DNS zone and a sign-in certificate on this server. In the zone the app may only write TXT records.
azStart|Anmelden|Sign in
azPrepare|Anmeldung wird vorbereitet ...|Preparing the sign-in ...
azCopy|Code kopieren|Copy code
azCopied|Code ist in der Zwischenablage|Code is in the clipboard
azOpen|Anmeldeseite öffnen|Open sign-in page
azWait|Warte auf die Anmeldung ... Der Code gilt noch {0} Minuten.|Waiting for the sign-in ... The code is valid for another {0} minutes.
azAnywhere|Du kannst die Seite {0} auch auf einem anderen Gerät öffnen.|You can also open the page {0} on another device.
azStop|Anmeldung abbrechen|Cancel sign-in
azWorking|Angemeldet als {0}. Der Zugang zum DNS wird eingerichtet ...|Signed in as {0}. Access to DNS is being set up ...
azReadyT|Der Zugang zu Azure DNS ist eingerichtet|Access to Azure DNS is set up
azReadyU|App {0}, gültig bis {1}.|App {0}, valid until {1}.
azAgain|Neu anmelden|Sign in again
credT|Zugangsdaten von {0}|Credentials of {0}
credU|Sie werden nur verschlüsselt gespeichert, nie in der Konfigurationsdatei.|They are only stored encrypted, never in the configuration file.
credStored|Gespeichert. Nur ausfüllen, wenn sich die Zugangsdaten geändert haben.|Stored. Fill in only if the credentials changed.
fileT|Welche Datei soll installiert werden?|Which file should be installed?
fileU|Die PFX-Datei muss den privaten Schlüssel und die Zwischenzertifikate enthalten.|The PFX file must contain the private key and the intermediate certificates.
file|PFX-Datei|PFX file
browse|Durchsuchen ...|Browse ...
fileHint|Leer lassen für die neueste Datei im Ordner {0}.|Leave empty for the newest file in the folder {0}.
filePw|Kennwort der Datei|Password of the file
filePwHint|Wird verschlüsselt für diesen Rechner gespeichert. Die automatische Prüfung braucht es für neue Dateien.|Stored encrypted for this computer. The automatic check needs it for new files.
filePwStored|Es ist ein Kennwort gespeichert. Nur ausfüllen, wenn die neue Datei ein anderes hat.|A password is stored. Fill in only if the new file has another one.
checkT|Die Datei wird geprüft|Checking the file
checkU|Kennwort, Schlüssel, Gültigkeit und Zwischenzertifikate.|Password, key, validity and intermediate certificates.
serversT|Welche Server, und wer bekommt Bescheid?|Which servers, and who gets notified?
srvLocal|dieser Server, erreichbar|this server, reachable
srvLocalOff|dieser Server, HTTPS antwortet nicht. Prüfe IIS, bevor du weitermachst.|this server, HTTPS does not answer. Check IIS before you continue.
srvOn|erreichbar|reachable
srvOff|nicht erreichbar. Starte den Server zuerst oder nimm den Haken weg, sonst bleibt er unfertig.|not reachable. Start the server first or clear the tick, otherwise it stays unfinished.
srvConfig|aus deinen Einstellungen, nicht in Exchange gefunden|from your settings, not found in Exchange
srvLeft|Ohne Haken behalten sie ihr altes Zertifikat, bis es abläuft: {0}|Without a tick they keep their old certificate until it expires: {0}
to|Mail bei Problemen an|Mail about problems to
toHint|Ohne Empfänger läuft ein Zertifikat unbemerkt ab, wenn eine Erneuerung scheitert.|Without a recipient a certificate expires unnoticed if a renewal fails.
mailRun|Wird gesendet ...|Sending ...
mailOk|Um {0} Uhr an den Mailserver übergeben. Sieh im Postfach nach.|Handed to the mail server at {0}. Check the mailbox.
mailFail|Nicht gesendet: {0}|Not sent: {0}
planT|Das passiert jetzt|This will happen now
planU|An Exchange hat sich noch nichts geändert.|Nothing has changed in Exchange yet.
planGet|Zertifikat von Let's Encrypt holen|Get a certificate from Let's Encrypt
planFile|Zertifikat aus {0}|Certificate from {0}
planFileU|{0}, gültig bis {1}|{0}, valid until {1}
planInstall|Auf {0} installieren|Install on {0}
planInstallU|{0}. Outlook und OWA sind je Server etwa eine Minute unterbrochen.|{0}. Outlook and OWA are interrupted for about a minute per server.
planInstallK|{0}, das Standardzertifikat für SMTP bleibt. Outlook und OWA sind je Server etwa eine Minute unterbrochen.|{0}, the default SMTP certificate stays. Outlook and OWA are interrupted for about a minute per server.
planOld|Altes Zertifikat entfernen|Remove the old certificate
planOldMany|Alte Zertifikate entfernen|Remove the old certificates
planOldRead|wird nachgesehen ...|looking it up ...
planOldNone|Kein altes Zertifikat zu entfernen|No old certificate to remove
planOldNoneU|{0} ist auf keinem der Server mit demselben Hauptnamen vorhanden. Andere Zertifikate bleiben.|No server has a certificate with the same main name {0}. Other certificates stay.
planOldKeep|Alte Zertifikate bleiben|Old certificates stay
planOldKeepU|So steht es unter „Erweitert“.|Set under “Advanced”.
planOldErr|Die Liste ließ sich nicht lesen. Entfernt werden Zertifikate mit demselben Hauptnamen.|The list could not be read. Certificates with the same main name are removed.
planOldLine|{0}: gültig bis {1}, Aussteller {2}, Fingerabdruck endet auf {3}|{0}: valid until {1}, issuer {2}, thumbprint ends with {3}
planTask|Automatisch erneuern|Renew automatically
planTaskU|täglich um {0} Uhr geprüft|checked every day at {0}
planTaskPfx|Neue Dateien automatisch einspielen|Install new files automatically
planTaskPfxU|täglich um {0} Uhr, aus dem Ordner {1}|every day at {0}, from the folder {1}
rehearseHint|Der Probelauf holt nur ein Testzertifikat und ändert nichts an den Servern.|The rehearsal only gets a test certificate and changes nothing on the servers.
rehearse|Probelauf|Rehearsal
go|Jetzt einrichten|Set up now
goPfx|Jetzt installieren|Install now
goForce|Jetzt erneuern|Renew now
nothingMailT|Ohne Empfänger für Warnmails weitermachen?|Continue without a recipient for warning mails?
nothingMailU|Scheitert später eine Erneuerung, erfährst du es nur, wenn du nachsiehst.|If a renewal fails later, you only find out by looking.
running|Einrichtung läuft|Setup is running
runForce|Erneuerung läuft|Renewal is running
runRetry|Wiederholung läuft|Retry is running
runRehearse|Probelauf läuft|Rehearsal is running
runU|Lass das Fenster offen. Du kannst etwas anderes tun.|Leave the window open. You can do something else.
i_file|PFX-Datei geprüft|PFX file checked
i_dns|DNS-Eintrag anlegen|Create the DNS record
i_validate|Prüfung durch Let's Encrypt|Check by Let's Encrypt
i_finish|Connectors umstellen, Altes aufräumen|Switch connectors, clean up
i_task|Automatische Erneuerung einrichten|Set up automatic renewal
r_validate|Let's Encrypt fragt das DNS ab. Das dauert meist ein bis drei Minuten.|Let's Encrypt queries the DNS. This usually takes one to three minutes.
r_import|Zertifikat wird übertragen ...|Transferring the certificate ...
r_iis|IIS startet neu ...|IIS is restarting ...
r_check|HTTPS wird geprüft ...|Checking HTTPS ...
r_srvOk|zeigt das neue Zertifikat|presents the new certificate
r_srvBefore|hatte das Zertifikat schon|already had the certificate
r_have|war schon vorhanden|was already there
r_notNeeded|nicht nötig|not necessary
doneT|Der Probelauf hat geklappt|The rehearsal worked
doneU|DNS und Let's Encrypt arbeiten zusammen. Der Probelauf hat an den Servern nichts geändert.|DNS and Let's Encrypt work together. The rehearsal changed nothing on the servers.
doneBack|Zur Zusammenfassung|To the summary
loadT|Zustand wird geprüft|Checking the state
loadU|Alle Server werden nach ihrem Zertifikat gefragt.|All servers are asked for their certificate.
okT|Alles in Ordnung|Everything is fine
okU|{0} ist auf allen Servern gültig bis {1}.|{0} is valid on all servers until {1}.
warnT|Ein Punkt braucht dich|One item needs you
warnTn|{0} Punkte brauchen dich|{0} items need you
failT|Es gibt ein Problem|There is a problem
warnU|Das Zertifikat {0} gilt bis {1}.|The certificate {0} is valid until {1}.
notYet|Noch kein Zertifikat von AcmeExchange installiert.|No certificate installed by AcmeExchange yet.
o_ok|HTTPS und SMTP zeigen das aktuelle Zertifikat|HTTPS and SMTP present the current certificate
o_okHttps|HTTPS zeigt das aktuelle Zertifikat|HTTPS presents the current certificate
o_noHttps|antwortet nicht auf HTTPS|does not answer on HTTPS
o_noSmtp|antwortet nicht auf SMTP|does not answer on SMTP
o_expired|Zertifikat abgelaufen oder Gültigkeit nicht lesbar|certificate expired or its validity cannot be read
o_soon|läuft bald ab und wurde nicht erneuert|expires soon and was not renewed
o_mixed|HTTPS, SMTP und Exchange nennen nicht dasselbe Zertifikat|HTTPS, SMTP and Exchange do not name the same certificate
o_days|noch {0} Tage|{0} days left
o_day|noch 1 Tag|1 day left
o_task|Automatische Erneuerung|Automatic renewal
o_taskPfx|Neue PFX-Dateien einspielen|Install new PFX files
o_taskRun|letzte Prüfung {0}, nächste {1}|last check {0}, next {1}
o_taskNew|erste Prüfung {0}|first check {0}
o_taskNone|Nicht eingerichtet. Das Zertifikat läuft unbemerkt ab.|Not set up. The certificate will expire unnoticed.
o_taskMissing|Das Programm der Aufgabe fehlt: {0}|The program of the task is missing: {0}
o_taskOther|Sie startet noch aus {0}. Wird dieser Ordner gelöscht, erneuert sich nichts mehr. „Umstellen“ legt sie neu an, deine Einstellungen bleiben.|It still starts from {0}. If that folder is deleted, nothing renews any more. “Move” creates it again, your settings stay.
o_taskOff|Die Aufgabe ist ausgeschaltet.|The task is switched off.
o_taskMode|Sie ist noch für die andere Zertifikatsquelle eingestellt und spielt nichts Neues ein.|It is still set to the other certificate source and installs nothing new.
o_taskError|letzte Prüfung {0} mit Fehler beendet|last check {0} ended with an error
o_renew|erneuert ab {0}|renews from {0}
o_doTask|Einrichten|Set up
o_doMove|Umstellen|Move
o_doLog|Protokoll|Log
o_mail|Warnmails an {0}|Warning mails to {0}
o_mailNone|Warnmails|Warning mails
o_mailNoneU|Niemand erfährt, wenn eine Erneuerung scheitert.|Nobody is told if a renewal fails.
o_mailTested|Test-Mail am {0} an den Mailserver übergeben|test mail handed to the mail server on {0}
o_mailNew|noch nicht getestet|not tested yet
o_doMail|Eintragen|Enter
o_azure|Zugang zu Azure DNS|Access to Azure DNS
o_until|gültig bis {0}|valid until {0}
o_azureSoon|läuft am {0} ab und lässt sich nicht von selbst erneuern|expires on {0} and cannot renew by itself
o_azureGone|Das Anmeldezertifikat fehlt auf diesem Server.|The sign-in certificate is missing on this server.
o_drop|Ordner für neue Dateien|Folder for new files
o_dropN|{0}, wartende Dateien: {1}|{0}, waiting files: {1}
o_pwNone|Es ist kein Kennwort für neue Dateien gespeichert.|No password for new files is stored.
o_pwBad|Das gespeicherte Kennwort ist auf diesem Rechner nicht lesbar.|The stored password cannot be read on this computer.
o_doPw|Kennwort eingeben|Enter password
o_staging|Testserver eingestellt|Test server in use
o_stagingU|Es kommen nur Testzertifikate, sie werden nicht installiert.|Only test certificates are issued, they are not installed.
o_doWizard|Assistent öffnen|Open assistant
o_names|Im Zertifikat fehlen Namen|Names are missing in the certificate
o_name|Im Zertifikat fehlt {0}|{0} is missing in the certificate
o_namesUse|Benutzt für: {0}.|Used for: {0}.
o_namesMore|und {0} weitere|and {0} more
o_namesDo|Das kann zu Zertifikatsfehlern führen. Setze im Assistenten den Haken. Soll der Name nicht hinein, lass den Haken weg und schließe den Assistenten ab.|This can cause certificate errors. Tick it in the assistant. If the name should stay out, leave the tick off and finish the assistant.
o_namesDoN|Das kann zu Zertifikatsfehlern führen. Setze im Assistenten die Haken. Soll ein Name nicht hinein, lass den Haken weg und schließe den Assistenten ab.|This can cause certificate errors. Tick them in the assistant. If a name should stay out, leave the tick off and finish the assistant.
o_namesDoPfx|Das kann zu Zertifikatsfehlern führen. Lass fehlende Namen in die nächste PFX-Datei aufnehmen oder trage sie in den Einstellungen unter „Namen ohne Warnung“ ein.|This can cause certificate errors. Have missing names included in the next PFX file, or enter them in the settings under “Names without a warning”.
o_other|win-acme ist auf {0} noch aktiv|win-acme is still active on {0}
o_otherU|Die Aufgabe {0} kann ein eigenes Zertifikat holen und deines ersetzen. Deaktiviere sie dort in der Aufgabenplanung. Brauchst du sie für etwas anderes, schalte diese Warnung in den Einstellungen aus.|The task {0} can get its own certificate and replace yours. Disable it there in the Task Scheduler. If you need it for something else, switch this warning off in the settings.
g_hints|Warnungen|Warnings
ignore|Namen ohne Warnung|Names without a warning
ignoreHint|Diese Namen benutzt Exchange, sie fehlen aber mit Absicht im Zertifikat. Mehrere mit Komma trennen.|Exchange uses these names, but they are left out of the certificate on purpose. Separate several with commas.
c_Others|Warnen, wenn auf den Servern noch win-acme-Aufgaben aktiv sind|Warn if win-acme tasks are still active on the servers
v_many|Let's Encrypt erlaubt höchstens 100 Namen je Zertifikat, ausgewählt sind {0}.|Let's Encrypt allows 100 names per certificate at most, {0} are selected.
newFile|Neue Datei einspielen|Install a new file
refresh|Neu prüfen|Check again
today|heute {0} Uhr|today {0}
tomorrow|morgen {0} Uhr|tomorrow {0}
at|{0}, {1} Uhr|{0}, {1}
setT|Einstellungen|Settings
advT|Erweitert|Advanced
advU|Diese Werte passen für die meisten Umgebungen.|These values fit most environments.
g_cert|Installation|Installation
c_IIS|IIS (Outlook, OWA, Smartphones)|IIS (Outlook, OWA, smartphones)
c_SMTP|SMTP (Mailverkehr mit TLS)|SMTP (mail traffic with TLS)
c_Keep|Standardzertifikat für SMTP nicht ändern|Leave the default SMTP certificate unchanged
c_KeepU|Damit verschlüsseln die Exchange-Server untereinander. Das selbstsignierte reicht dafür.|The Exchange servers use it to encrypt between each other. The self-signed one is enough for that.
c_Connectors|Connectors auf das neue Zertifikat umstellen|Move connectors to the new certificate
c_RemoveOld|Alte Zertifikate mit demselben Hauptnamen entfernen|Remove old certificates with the same main name
g_mail|Mail|Mail
smtpServer|Mailserver|Mail server
port|Port|Port
c_Ssl|Verschlüsselt senden (STARTTLS)|Send encrypted (STARTTLS)
from|Absender|Sender
warnDays|Warnen, wenn weniger Tage übrig sind als|Warn when fewer days are left than
c_Success|Auch nach jeder erfolgreichen Erneuerung eine Mail senden|Also send a mail after each successful renewal
g_task|Automatische Erneuerung|Automatic renewal
taskTime|Uhrzeit der täglichen Prüfung|Time of the daily check
taskOff|Automatische Erneuerung ausschalten|Switch off automatic renewal
taskOffQ|Danach erneuert sich das Zertifikat nicht mehr von selbst. Ausschalten?|Afterwards the certificate no longer renews by itself. Switch it off?
g_azure|Azure|Azure
subscription|Abonnement-ID|Subscription ID
subscriptionU|Leer lassen: Das Tool findet das Abonnement mit deiner DNS-Zone.|Leave empty: the tool finds the subscription with your DNS zone.
appName|Name der App|Name of the app
g_folders|Ordner|Folders
home|Arbeitsordner für Protokolle, Zertifikate und Sicherungen|Working folder for logs, certificates and backups
drop|Ordner für neue PFX-Dateien|Folder for new PFX files
g_change|Zertifikat, Namen, DNS oder Server ändern|Change certificate, names, DNS or servers
problemT|Das fehlt noch|Still missing
v_names|Wähle mindestens einen Namen aus.|Select at least one name.
v_name|{0} ist kein Name, den eine öffentliche Zertifizierungsstelle ausstellt.|{0} is not a name a public certification authority issues.
v_contact|Trage eine gültige E-Mail-Adresse für das Konto ein.|Enter a valid e-mail address for the account.
v_login|Melde dich zuerst bei Azure an.|Sign in to Azure first.
v_zone|Der eingerichtete Zugang gilt nicht für {0}. Melde dich neu an.|The access that is set up does not cover {0}. Sign in again.
v_cred|{0} fehlt.|{0} is missing.
v_file|Die Datei gibt es nicht: {0}|This file does not exist: {0}
v_pw|Gib das Kennwort der Datei ein.|Enter the password of the file.
v_servers|Wähle mindestens einen Server aus.|Select at least one server.
v_to|{0} ist keine E-Mail-Adresse.|{0} is not an e-mail address.
v_toNeeded|Trage zuerst einen Empfänger ein.|Enter a recipient first.
v_from|Der Absender ist keine E-Mail-Adresse.|The sender is not an e-mail address.
v_smtp|Der Mailserver fehlt.|The mail server is missing.
v_port|Der Port muss zwischen 1 und 65535 liegen.|The port must be between 1 and 65535.
v_days|Die Zahl der Tage muss zwischen 1 und {0} liegen.|The number of days must be between 1 and {0}.
v_time|Die Uhrzeit braucht die Form 04:30.|The time needs the form 04:30.
v_services|Wähle IIS, SMTP oder beides.|Select IIS, SMTP or both.
v_path|{0} ist kein vollständiger Ordnerpfad.|{0} is not a full folder path.
whatNow|Was du tun kannst|What you can do
nightly|Tust du nichts, versucht es die tägliche Prüfung um {0} Uhr von selbst wieder.|If you do nothing, the daily check at {0} tries again by itself.
unchanged|In diesem Lauf wurde an den Servern nichts geändert.|This run changed nothing on the servers.
e_server_t|{0} ist noch nicht fertig|{0} is not finished yet
e_server_tn|{0} sind noch nicht fertig|{0} are not finished yet
e_server_u|{0} arbeitet schon mit dem neuen Zertifikat.|{0} already works with the new certificate.
e_server_un|{0} arbeiten schon mit dem neuen Zertifikat.|{0} already work with the new certificate.
e_server_u0|Auf keinem Server ist das neue Zertifikat aktiv.|The new certificate is not active on any server.
e_server_1|Prüfe, ob {0} läuft und im Netz erreichbar ist.|Check that {0} is running and reachable on the network.
e_server_2|Klicke auf „{0}“. Fertige Server bleiben dabei unberührt.|Click “{0}”. Servers that are done are left alone.
e_srvOk|neues Zertifikat aktiv|new certificate active
e_srvOkUntil|neues Zertifikat, gültig bis {0}|new certificate, valid until {0}
e_offline|nicht erreichbar.|not reachable.
e_https|HTTPS zeigt das neue Zertifikat nicht.|HTTPS does not present the new certificate.
e_error|Die Installation wurde abgebrochen.|The installation was aborted.
e_oldUntil|Dort gilt weiter das alte Zertifikat bis {0}.|The old certificate stays in use there until {0}.
retryOne|Nur {0} wiederholen|Retry {0} only
e_codeExpired_t|Die Anmeldung hat zu lange gedauert|The sign-in took too long
e_codeExpired_1|Klicke auf „Neu anmelden“ und gib den neuen Code innerhalb von 15 Minuten ein.|Click “Sign in again” and enter the new code within 15 minutes.
e_declined_t|Die Anmeldung wurde abgelehnt|The sign-in was declined
e_declined_1|Klicke auf „Neu anmelden“ und bestätige die Anfrage im Browser.|Click “Sign in again” and confirm the request in the browser.
e_declined_2|Verbietet deine Organisation die Anmeldung mit Code, muss eine Richtlinie für bedingten Zugriff sie für dieses Konto erlauben.|If your organisation blocks signing in with a code, a conditional access policy has to allow it for this account.
e_rights_t|Dem Konto fehlen Rechte|The account lacks rights
e_rights_1|Nimm ein Konto, das Globaler Administrator und Besitzer des Abonnements mit der DNS-Zone ist.|Use an account that is Global Administrator and Owner of the subscription with the DNS zone.
e_rights_2|Ist die Rolle nur vorgemerkt (PIM), aktiviere sie zuerst.|If the role is only eligible (PIM), activate it first.
e_zone_t|In Azure gibt es keine passende DNS-Zone|Azure has no matching DNS zone
e_zone_1|Prüfe, ob die öffentliche Zone deiner Domäne wirklich in Azure DNS liegt.|Check that the public zone of your domain really is in Azure DNS.
e_zone_2|Melde dich mit einem Konto an, das dieses Abonnement sieht.|Sign in with an account that can see this subscription.
e_rateLimit_t|Let's Encrypt nimmt gerade keine Anfragen mehr an|Let's Encrypt accepts no more requests right now
e_rateLimit_1|Für dieselben Namen gibt es nur wenige Zertifikate je Woche. Die technische Meldung nennt den Zeitpunkt, ab dem es wieder geht.|There are only a few certificates per week for the same names. The technical message names the time from which it works again.
e_rateLimit_2|Nutze bis dahin für Tests den Probelauf, er zählt nicht mit.|Until then use the rehearsal for tests, it does not count.
e_caa_t|Dein DNS erlaubt Let's Encrypt nicht|Your DNS does not allow Let's Encrypt
e_caa_1|Ergänze in der Zone einen CAA-Eintrag: 0 issue "letsencrypt.org".|Add a CAA record to the zone: 0 issue "letsencrypt.org".
e_validation_t|Let's Encrypt fand den DNS-Eintrag nicht|Let's Encrypt did not find the DNS record
e_validation_1|Prüfe, ob der ausgewählte Anbieter die öffentliche Zone der Domäne führt.|Check that the selected provider hosts the public zone of the domain.
e_validation_2|Manchmal braucht das DNS nur länger. Versuche es in ein paar Minuten nochmal.|Sometimes DNS just needs longer. Try again in a few minutes.
e_credentials_t|Die Zugangsdaten für das DNS fehlen|The credentials for DNS are missing
e_credentials_1|Gib sie im Schritt DNS ein.|Enter them in the DNS step.
e_dnsLogin_t|Der DNS-Anbieter lehnt die Anmeldung ab|The DNS provider rejects the sign-in
e_dnsLogin_1|Prüfe die Zugangsdaten und ob sie TXT-Einträge in der Zone schreiben dürfen.|Check the credentials and whether they may write TXT records in the zone.
e_dnsLogin_2|Wurde der Zugang gerade erst angelegt, warte ein paar Minuten.|If the access was only just created, wait a few minutes.
e_pfxPassword_t|Das Kennwort passt nicht|The password does not fit
e_pfxPassword_1|Gib das Kennwort ein, mit dem die Datei exportiert wurde.|Enter the password the file was exported with.
e_pfxPassword_2|Bleibt es dabei, ist die Datei vielleicht keine PFX-Datei oder beschädigt.|If it still fails, the file may not be a PFX file or may be damaged.
e_pfxKey_t|In der Datei fehlt der private Schlüssel|The file lacks the private key
e_pfxKey_1|Exportiere das Zertifikat dort neu, wo der Schlüssel liegt, und wähle „Ja, privaten Schlüssel exportieren“.|Export the certificate again where the key is, and choose “Yes, export the private key”.
e_pfxDate_t|Das Zertifikat in der Datei gilt nicht|The certificate in the file is not valid
e_pfxDate_1|Es ist abgelaufen oder gilt erst später. Wähle eine aktuelle Datei.|It has expired or becomes valid later. Choose a current file.
e_pfxChain_t|In der Datei fehlt ein Zwischenzertifikat|The file lacks an intermediate certificate
e_pfxChain_1|Exportiere sie mit „Alle Zertifikate im Zertifizierungspfad einbeziehen“. Sonst lehnen manche Geräte das Zertifikat ab.|Export it with “Include all certificates in the certification path”. Otherwise some devices reject the certificate.
e_pfxMissing_t|Es ist keine PFX-Datei da|There is no PFX file
e_pfxMissing_1|Wähle eine Datei aus oder lege sie in den Ordner für neue Dateien.|Choose a file or put it into the folder for new files.
e_exchange_t|Hier läuft kein Exchange|No Exchange here
e_exchange_1|Starte AcmeExchange auf einem Exchange-Postfachserver.|Start AcmeExchange on an Exchange mailbox server.
e_network_t|Keine Verbindung ins Internet|No connection to the internet
e_network_1|Der Server muss per HTTPS Let's Encrypt und deinen DNS-Anbieter erreichen.|The server must reach Let's Encrypt and your DNS provider via HTTPS.
e_network_2|Prüfe Firewall und Proxy. Die tägliche Aufgabe läuft als SYSTEM und nutzt nicht die Proxy-Einstellungen deines Kontos.|Check firewall and proxy. The daily task runs as SYSTEM and does not use the proxy settings of your account.
e_other_t|Das hat nicht geklappt|That did not work
e_other_1|Versuche es nochmal. Hilft das nicht, steht der Grund in der technischen Meldung und im Protokoll.|Try again. If that does not help, the technical message and the log name the reason.
e_changed|Ein Teil der Server hat das neue Zertifikat schon.|Some of the servers already have the new certificate.
errNewer|Auf diesem Server ist schon AcmeExchange {0} eingerichtet. Diese Datei enthält {1}. Bitte die neuere Datei benutzen.|AcmeExchange {0} is already set up on this server. This file contains {1}. Please use the newer file.
errWeak|In den Ordner {0} dürfen auch andere Konten schreiben ({1}). Dort wird nichts abgelegt, was mit Administratorrechten läuft.|Other accounts may write to the folder {0} as well ({1}). Nothing that runs with administrative rights is put there.
errConfig|Die Konfiguration {0} ist nicht lesbar: {1}. Sie bleibt unverändert. Benenne sie um, wenn du neu anfangen willst.|The configuration {0} cannot be read: {1}. It stays unchanged. Rename it if you want to start over.
errBusy|Es läuft noch ein Vorgang. Warte, bis er fertig ist.|Something is still running. Wait until it is finished.
errExit|Der Vorgang endete mit Code {0}.|The process ended with code {0}.
closeT|Es läuft noch ein Vorgang|Something is still running
closeQ|Der laufende Schritt arbeitet ohne Fenster weiter, danach folgt nichts mehr.|The current step continues without the window, nothing follows after it.
pfxFilter|PFX-Dateien|PFX files
extraDel|Entfernen|Remove
coveredOff|{0} ist schon durch einen Stern abgedeckt und deshalb abgewählt. Let's Encrypt lehnt beides zusammen ab.|{0} is already covered by a star name and therefore no longer ticked. Let's Encrypt refuses both together.
azOther|Auch jemand anderes mit diesen Rollen kann sich anmelden. Gib den Code nur an diese Person weiter.|Someone else with these roles can sign in as well. Pass the code on to that person only.
toLocal|Die Domäne hat keinen Punkt: {0}. Das passt nur, wenn dein Mailserver sie kennt.|The domain has no dot: {0}. This is only right if your mail server knows it.
planSoFar|Schon angelegt: {0}.|Already created: {0}.
soFarProgram|die Programmdateien|the program files
soFarAzure|die App in Azure und ihr Anmeldezertifikat auf diesem Server|the app in Azure and its sign-in certificate on this server
planCert|Zertifikat|Certificate
planNone|Kein neues Zertifikat nötig|No new certificate needed
planNoneU|Das vorhandene gilt bis {0} und ist auf {1} aktiv. Es wird keins geholt und nichts installiert.|The present one is valid until {0} and active on {1}. None is requested and nothing is installed.
planHave|Zertifikat ist schon vorhanden|Certificate is already there
planHaveU|Es gilt bis {0} und wird nur noch installiert.|It is valid until {0} and only needs to be installed.
planSave|Einstellungen speichern|Store the settings
planSaveU|An den Servern ändert sich nichts.|Nothing changes on the servers.
planConn|Connectors umstellen|Switch connectors
planConnU|Connectors, die ein Zertifikat mit demselben Hauptnamen nennen, nennen danach das neue.|Connectors that name a certificate with the same main name will name the new one.
planConnKeep|Connectors bleiben, wie sie sind|Connectors stay as they are
planGone|{0} ist nicht erreichbar|{0} is not reachable
planGoneU|Dort ließ sich nicht nachsehen, und die Installation wird dort offen bleiben. Starte den Server zuerst oder geh zurück und nimm den Haken weg.|It could not be looked up there, and the installation will stay open there. Start the server first, or go back and clear the tick.
planOldGone|{0}: nicht lesbar. Auch dort werden Zertifikate mit demselben Hauptnamen entfernt.|{0}: cannot be read. Certificates with the same main name are removed there as well.
goSave|Jetzt speichern|Store now
finishLater|noch offen, folgt nach {0}|still open, follows after {0}
changeFile|Datei ändern|Change file
o_gone|Nicht erreichbar. Prüfe, ob der Server läuft und im Netz erreichbar ist.|Not reachable. Check that the server is running and reachable on the network.
o_goneHttps|HTTPS antwortet, aber Exchange lässt sich nicht abfragen. Prüfe den Server und die Firewall.|HTTPS answers, but Exchange cannot be queried. Check the server and the firewall.
o_old|zeigt noch nicht das neue Zertifikat|does not present the new certificate yet
o_renewT|Erneuerung überfällig|Renewal overdue
o_renewLate|Sie war ab {0} fällig und ist noch nicht gelungen. Den Grund nennt das Protokoll.|It was due from {0} and has not succeeded yet. The log names the reason.
o_orderT|Keine Erneuerung vorgemerkt|No renewal scheduled
o_orderU|Zu diesem Zertifikat gibt es keinen Auftrag bei Let's Encrypt, es gilt noch {0} Tage. Der Assistent holt ein neues.|There is no order at Let's Encrypt for this certificate, it is valid for another {0} days. The assistant gets a new one.
certDetails|Zertifikate im Einzelnen|Certificate details
certDetailsOff|Zertifikate ausblenden|Hide certificate details
certNames|Namen|Names
certIssuer|Aussteller|Issuer
certUntil|Gültig bis|Valid until
certThumb|Fingerabdruck|Thumbprint
certError|Fehler|Error
moved|Die Aufgabe startet jetzt aus {0}. Der alte Ordner {1} wird nicht mehr gebraucht und darf gelöscht werden.|The task now starts from {0}. The old folder {1} is no longer needed and may be deleted.
movedKeep|Die Aufgabe startet jetzt aus {0}. Lass den Ordner {1} stehen, dort liegen deine Einstellungen oder Dateien.|The task now starts from {0}. Keep the folder {1}, your settings or files are in it.
nextTime|Gilt ab der nächsten Erneuerung.|Applies from the next renewal on.
warnDaysHint|Bei Let's Encrypt höchstens 14. Erneuert wird erst, wenn noch etwa ein Drittel der Laufzeit übrig ist.|With Let's Encrypt at most 14. Renewal only starts when about a third of the lifetime is left.
warnDaysHigh|Mit {0} Tagen kann eine Warnung schon vor der regulären Erneuerung kommen. Nimm höchstens 14.|With {0} days a warning can come before the regular renewal. Use 14 at most.
unsavedT|Einstellungen speichern?|Store the settings?
unsavedQ|Du hast Einstellungen geändert. „Ja“ speichert sie, „Nein“ verwirft sie, „Abbrechen“ bleibt auf dieser Seite.|You changed settings. “Yes” stores them, “No” discards them, “Cancel” stays on this page.
e_names_t|Ein Name ist doppelt abgedeckt|A name is covered twice
e_names_1|Ein Stern wie *.contoso.com gilt schon für mail.contoso.com. Let's Encrypt lehnt beides zusammen ab.|A star such as *.contoso.com already covers mail.contoso.com. Let's Encrypt refuses both together.
e_names_2|Öffne die Namen. „Weiter“ wählt die doppelten ab.|Open the names. “Next” clears the duplicates.
closeTask|Die automatische Erneuerung wird dann nicht eingerichtet.|Automatic renewal is then not set up.
closeAsk|Fenster trotzdem schließen?|Close the window anyway?
'@ -split "`r?`n")) {
    if (-not $line.Trim()) { continue }
    $part = $line.Split('|')
    if ($part.Count -ne 3) { throw "Text table: $line" }
    $script:TextTable[$part[0]] = @($part[1], $part[2])
}

function T {
    param([string]$Key)
    $both = $script:TextTable[$Key]
    if (-not $both) { throw "Text '$Key' is missing." }
    if ($script:S.Lang -eq 'en') { $both[1] } else { $both[0] }
}

function Format-Date {
    # Date from the engine (yyyy-MM-dd or yyyy-MM-ddTHH:mm) in the notation of the language.
    param([string]$Value, [switch]$Short)
    if (-not $Value) { return '' }
    $d = [datetime]::Parse($Value, [Globalization.CultureInfo]::InvariantCulture)
    $day = if ($script:S.Lang -eq 'en') { $d.ToString('d MMM yyyy', [Globalization.CultureInfo]::GetCultureInfo('en-US')) } else { $d.ToString('dd.MM.yyyy') }
    if ($Value -notmatch 'T' -or $Short) { return $day }
    $time = $d.ToString('HH:mm')
    if ($d.Date -eq (Get-Date).Date) { return (T 'today') -f $time }
    if ($d.Date -eq (Get-Date).Date.AddDays(1)) { return (T 'tomorrow') -f $time }
    return (T 'at') -f $day, $time
}
#endregion

#region ---------------------------------------------------------------- State and configuration
function New-State {
    <# Everything the window shows. The views are built from it, the inputs write into it. #>
    $script:S = @{
        View = 'source'; Back = @(); Lang = $(if ([cultureinfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
        Mode = 'acme'; Names = @(); Extra = ''; Contact = ''
        Provider = 'Azure'; Guess = $null; Cred = @{}
        Servers = @(); Certs = @(); To = ''; MailTested = ''; MailTestedFor = ''
        PfxFile = ''; PfxPw = ''; PfxPlan = $null; Drop = ''
        IIS = $true; SMTP = $true; Keep = $false; Connectors = $true; RemoveOld = $true
        SmtpServer = 'localhost'; Port = '25'; Ssl = $false; From = ''; WarnDays = '14'; Success = $true; Ignore = ''; Others = $true
        TaskTime = '03:00'; Subscription = ''; AppName = ''; Home = 'C:\Tools\AcmeExchange'
        Discovered = $false; Plan = $null; PlanState = 'none'
        Login = @{ State = 'none' }; Mail = @{ State = 'none' }
        Run = $null; Fail = $null; Status = $null; Problems = @(); Details = $false; Note = ''
        Configured = $false; Force = $false; Direct = ''; Advanced = $false; Return = ''; Undo = $null; NewTime = $false; Then = $null; FailFrom = ''
    }
}

function Split-List {
    param([string]$Text)
    # Every entry once, in the order in which it was typed.
    $seen = @()
    foreach ($one in ($Text -split '[,;\s]+')) { if ($one -and $seen -notcontains $one) { $seen += $one } }
    $seen
}
function Test-Mail {
    # -Public: an address on the internet. An internal mail server may know domains without a dot.
    param([string]$Text, [switch]$Public)
    return ($Text -match '^[^@\s,;]+@([^@\s,;]+)$' -and (-not $Public -or (Test-PublicName $Matches[1].ToLower())))
}
function Get-MailNote {
    # Not an error, but often a typing mistake.
    $local = @(Split-List $script:S.To | Where-Object { (Test-Mail $_) -and $_ -notmatch '@.*\.' })
    if ($local.Count) { (T 'toLocal') -f ($local -join ', ') } else { '' }
}
function Get-MailKey {
    # What a test mail proves something about: these recipients through this mail server.
    $S = $script:S
    return "$((@(Split-List $S.To | ForEach-Object { $_.ToLower() } | Sort-Object)) -join ',') $($S.SmtpServer.Trim().ToLower()):$("$($S.Port)".Trim()) $([bool]$S.Ssl)"
}
function Format-Clock { param([string]$Text) $Text.Trim() -replace '^(\d):', '0$1:' }
function Get-Field {
    # A value of an object from JSON that an older file may lack.
    param($Object, [string]$Name, $Default)
    if ($Object -and $Object.PSObject.Properties[$Name] -and $null -ne $Object.$Name) { return $Object.$Name }
    return $Default
}

function Get-DraftPath { Join-Path (Split-Path $ConfigPath -Parent) 'config.draft.json' }
function Get-DraftPasswordPath { Join-Path (Split-Path $ConfigPath -Parent) 'pfxpass.draft.dat' }

function Read-ConfigFile {
    param([string]$Path)
    if (-not (Test-Path -LiteralPath $Path)) { return }
    try { $c = [IO.File]::ReadAllText($Path) | ConvertFrom-Json; if (-not $c) { throw 'empty file' }; return $c }
    catch { throw ((T 'errConfig') -f $Path, $_.Exception.Message) }
}

function Find-ConfigPath {
    <# An existing task may use a configuration in another place. Then the window works with that one. #>
    if (Test-Path -LiteralPath $script:DefaultConfigPath) { return $script:DefaultConfigPath }
    $task = try { Get-ScheduledTask -TaskName $script:TaskName -ErrorAction Stop } catch { $null }
    if ($task -and "$(@($task.Actions)[0].Arguments)" -match '-ConfigPath "([^"]+)"' -and (Test-Path -LiteralPath $Matches[1])) { return $Matches[1] }
    return $script:DefaultConfigPath
}

function Import-Config {
    <# Fills the state from a configuration, also from one of an older version. #>
    param($Cfg)
    $S = $script:S
    $acme = Get-Field $Cfg 'Acme'; $ex = Get-Field $Cfg 'Exchange'; $n = Get-Field $Cfg 'Notify'; $pfx = Get-Field $Cfg 'Pfx'; $az = Get-Field $Cfg 'Azure'; $ui = Get-Field $Cfg 'Ui'
    $S.Lang = if ((Get-Field $ui 'Language' $S.Lang) -eq 'en') { 'en' } else { 'de' }
    $S.MailTested = [string](Get-Field $ui 'MailTested' ''); $S.MailTestedFor = [string](Get-Field $ui 'MailTestedFor' '')
    $S.Mode = if (Get-Field $pfx 'Enabled' $false) { 'pfx' } else { 'acme' }
    $S.Names = @(@(Get-Field $acme 'Domains' @()) | Where-Object { $_ } | ForEach-Object { @{ Name = "$_"; Use = 'config'; On = $true } })
    $S.Contact = [string](Get-Field $acme 'Contact' '')
    $S.Provider = [string](Get-Field $acme 'DnsProvider' 'Azure')
    if (-not $script:Providers.Contains($S.Provider)) { $S.Provider = 'Azure' }
    $S.Cred = @{}
    $plain = Get-Field $acme 'DnsPluginArgs'
    foreach ($f in $script:Providers[$S.Provider].Fields) { if (-not $f.Secure) { $S.Cred[$f.Key] = [string](Get-Field $plain $f.Key '') } }
    $S.Servers = @(@(Get-Field $ex 'Servers' @()) | Where-Object { $_ } | ForEach-Object { @{ Name = "$_".ToUpper(); On = $true; Local = ("$_" -ieq $env:COMPUTERNAME); Online = $null; Found = $false } })
    $svc = [string](Get-Field $ex 'Services' 'IIS,SMTP')
    $S.IIS = $svc -match 'IIS'; $S.SMTP = $svc -match 'SMTP'
    $S.Keep = [bool](Get-Field $ex 'KeepDefaultSmtpCertificate' $false)
    $S.Connectors = [bool](Get-Field $ex 'UpdateConnectors' $true)
    $S.RemoveOld = [bool](Get-Field $ex 'RemoveOldCertificate' $true)
    $S.To = @(Split-List (@(Get-Field $n 'To' @()) -join ',')) -join ', '
    $S.From = [string](Get-Field $n 'From' ''); $S.SmtpServer = [string](Get-Field $n 'SmtpServer' 'localhost')
    $S.Port = [string](Get-Field $n 'Port' 25); $S.Ssl = [bool](Get-Field $n 'UseSsl' $false)
    $S.WarnDays = [string](Get-Field $n 'WarnDaysBeforeExpiry' 14); $S.Success = [bool](Get-Field $n 'SendSuccessMail' $true)
    $S.Ignore = @(Split-List (@(Get-Field $n 'IgnoreNames' @()) -join ',')) -join ', '; $S.Others = [bool](Get-Field $n 'WarnOtherRenewals' $true)
    $S.TaskTime = Format-Clock ([string](Get-Field (Get-Field $Cfg 'Task') 'Time' '03:00'))
    $S.Subscription = [string](Get-Field $az 'SubscriptionId' ''); $S.AppName = [string](Get-Field $az 'AppDisplayName' '')
    $S.Home = [string](Get-Field (Get-Field $Cfg 'Paths') 'Home' 'C:\Tools\AcmeExchange')
    $S.Drop = [string](Get-Field $pfx 'DropFolder' '')
}

function ConvertTo-Config {
    <# The configuration for the state. Everything the window does not show keeps the value it has in $Base. #>
    param($Base)
    $S = $script:S; $cfg = Get-DefaultConfig; $other = @()
    if ($Base) {
        foreach ($sec in $Base.PSObject.Properties) {
            if ($cfg.Contains($sec.Name) -and $cfg[$sec.Name] -is [Collections.IDictionary]) {
                if ($sec.Value) { foreach ($p in $sec.Value.PSObject.Properties) { $cfg[$sec.Name][$p.Name] = $p.Value } }
            } else { $cfg[$sec.Name] = $sec.Value }
        }
        $other = @(Split-List ([string]$cfg.Exchange.Services) | Where-Object { $_ -notin 'IIS', 'SMTP' })
    }
    $cfg.Acme.Domains = @($S.Names | Where-Object { $_.On } | ForEach-Object { $_.Name })
    $cfg.Acme.Contact = $S.Contact.Trim()
    $cfg.Acme.DnsProvider = $S.Provider
    if ($S.Provider -ne 'Azure') {
        $plain = @{}
        foreach ($f in $script:Providers[$S.Provider].Fields) { if (-not $f.Secure -and "$($S.Cred[$f.Key])".Trim()) { $plain[$f.Key] = $S.Cred[$f.Key].Trim() } }
        $cfg.Acme.DnsPluginArgs = $plain
    }
    $cfg.Azure.DnsZoneIds = @($cfg.Azure.DnsZoneIds)
    $cfg.Azure.SubscriptionId = $S.Subscription.Trim()
    if ($S.AppName.Trim()) { $cfg.Azure.AppDisplayName = $S.AppName.Trim() }
    $cfg.Exchange.Servers = @($S.Servers | Where-Object { $_.On } | ForEach-Object { $_.Name })
    $cfg.Exchange.Services = (@($(if ($S.IIS) { 'IIS' }), $(if ($S.SMTP) { 'SMTP' })) + $other | Where-Object { $_ }) -join ','
    $cfg.Exchange.KeepDefaultSmtpCertificate = [bool]$S.Keep
    $cfg.Exchange.UpdateConnectors = [bool]$S.Connectors
    $cfg.Exchange.RemoveOldCertificate = [bool]$S.RemoveOld
    $cfg.Notify.To = @(Split-List $S.To)
    $cfg.Notify.From = Get-Sender
    $cfg.Notify.SmtpServer = $S.SmtpServer.Trim(); $cfg.Notify.UseSsl = [bool]$S.Ssl
    $cfg.Notify.Port = [int]$S.Port; $cfg.Notify.WarnDaysBeforeExpiry = [int]$S.WarnDays; $cfg.Notify.SendSuccessMail = [bool]$S.Success
    $cfg.Notify.IgnoreNames = @(Split-List $S.Ignore.ToLower()); $cfg.Notify.WarnOtherRenewals = [bool]$S.Others
    $cfg.Pfx.Enabled = $S.Mode -eq 'pfx'; $cfg.Pfx.DropFolder = $S.Drop.Trim()
    $cfg.Paths.Home = $S.Home.Trim(); $cfg.Task.Time = Format-Clock $S.TaskTime
    $cfg.Ui = [ordered]@{ Language = $S.Lang; MailTested = $S.MailTested; MailTestedFor = $S.MailTestedFor }
    return $cfg
}

function Get-Sender {
    # Without a sender of its own: acme@<domain>, from the recipient or the certificate.
    if ($script:S.From.Trim()) { return $script:S.From.Trim() }
    $to = @(Split-List $script:S.To)
    if ($to.Count -and $to[0] -match '@(.+)$') { return "acme@$($Matches[1])" }
    $on = @($script:S.Names | Where-Object { $_.On })
    if ($on.Count) { return 'acme@' + ($on[0].Name -replace '^\*\.', '') }
    return ''
}

function Write-ConfigFile {
    param($Cfg, [string]$Path)
    $dir = Split-Path $Path -Parent
    if (-not (Test-Path -LiteralPath $dir)) {
        $null = New-Item -ItemType Directory -Path $dir -Force
        Protect-PfxPath -Path $dir      # the task runs as SYSTEM with this file: administrators only
    }
    [IO.File]::WriteAllText($Path, ($Cfg | ConvertTo-Json -Depth 6), (New-Object Text.UTF8Encoding $false))
}

function Save-Draft {
    <# The assistant works on a copy. An abandoned assistant must not change what the task does at night. #>
    $draft = Get-DraftPath
    $base = if (Test-Path -LiteralPath $draft) { Read-ConfigFile $draft } else { Read-ConfigFile $ConfigPath }
    $cfg = ConvertTo-Config $base
    $cfg.Acme.Server = 'LE_PROD'        # the rehearsal chooses the test server by itself
    if ($script:S.Mode -eq 'pfx' -and $script:S.PfxPw) { $cfg.Pfx.PasswordFile = Get-DraftPasswordPath }
    elseif ($cfg.Pfx.PasswordFile -eq (Get-DraftPasswordPath)) { $cfg.Pfx.PasswordFile = '' }
    Write-ConfigFile $cfg $draft
}

function Complete-Draft {
    <# Puts the draft into use. #>
    Save-Draft
    $cfg = Read-ConfigFile (Get-DraftPath)
    $live = Read-ConfigFile $ConfigPath
    $cfg.Pfx.PasswordFile = [string](Get-Field (Get-Field $live 'Pfx') 'PasswordFile' '')
    Write-ConfigFile $cfg $ConfigPath
    Remove-Draft
}

function Remove-Draft { foreach ($f in (Get-DraftPath), (Get-DraftPasswordPath)) { if (Test-Path -LiteralPath $f) { Remove-Item -LiteralPath $f -Force } } }

function Sync-AzureLogin {
    param([switch]$All)     # -All: the sign-in was started from the overview, everything about it applies
    <# A new sign-in replaces the key of the app. The configuration in use needs it too, otherwise the task
       could not sign in any more if the assistant is abandoned here. #>
    $live = Read-ConfigFile $ConfigPath; $draft = Read-ConfigFile (Get-DraftPath)
    if (-not $live -or -not $draft) { return }
    $a = Get-Field $live 'Azure'; $b = Get-Field $draft 'Azure'
    if ($All) { $live.Azure = $b; Write-ConfigFile $live $ConfigPath; return }
    if (-not (Get-Field $a 'AppObjectId' '') -or $a.AppObjectId -ne (Get-Field $b 'AppObjectId' '') -or $a.AuthCertThumbprint -eq $b.AuthCertThumbprint) { return }
    $live.Azure.AuthCertThumbprint = $b.AuthCertThumbprint
    Write-ConfigFile $live $ConfigPath
}

function Get-StoreFolder { if ($script:S.Home.Trim()) { $script:S.Home.Trim() } else { 'C:\Tools\AcmeExchange' } }
function Get-DropFolder { if ($script:S.Drop.Trim()) { $script:S.Drop.Trim() } else { Join-Path (Get-StoreFolder) 'pfx' } }

function Test-StoredCredential {
    <# Has Posh-ACME an order for the main name with the plugin of the selected provider? It keeps the credentials. #>
    $on = @($script:S.Names | Where-Object { $_.On })
    if (-not $on.Count) { return $false }
    foreach ($f in @(Get-ChildItem (Join-Path (Get-StoreFolder) 'Posh-ACME\LE_PROD') -Filter order.json -Recurse -ErrorAction SilentlyContinue)) {
        try { $o = [IO.File]::ReadAllText($f.FullName) | ConvertFrom-Json } catch { continue }
        if ((Get-Field $o 'MainDomain' '') -eq $on[0].Name -and @(Get-Field $o 'Plugin' @()) -contains $script:Providers[$script:S.Provider].Plugin) { return $true }
    }
    return $false
}

function Test-StoredPassword {
    $live = try { Read-ConfigFile $ConfigPath } catch { $null }
    $file = [string](Get-Field (Get-Field $live 'Pfx') 'PasswordFile' '')
    return (Test-Path -LiteralPath $(if ($file) { $file } else { Join-Path (Get-StoreFolder) 'pfxpass.dat' }))
}

function Get-AzureAccess {
    <# Access that is set up: state ok, none or zone (it does not cover a selected name). #>
    $path = if (Test-Path -LiteralPath (Get-DraftPath)) { Get-DraftPath } else { $ConfigPath }
    $az = Get-Field $(try { Read-ConfigFile $path } catch { $null }) 'Azure'
    $tp = [string](Get-Field $az 'AuthCertThumbprint' '')
    if (-not $tp -or -not (Get-Field $az 'AppId' '')) { return @{ State = 'none' } }
    $cert = Get-AccessCertificate $tp
    if (-not $cert -or $cert.NotAfter -lt (Get-Date)) { return @{ State = 'none' } }
    $zones = @(@(Get-Field $az 'DnsZoneIds' @()) | Where-Object { $_ } | ForEach-Object { ($_ -split '/')[-1] })
    foreach ($n in @($script:S.Names | Where-Object { $_.On })) {
        $bare = $n.Name -replace '^\*\.', ''
        if (-not @($zones | Where-Object { $bare -eq $_ -or $bare.EndsWith(".$_") }).Count) { return @{ State = 'zone'; Name = $n.Name } }
    }
    return @{ State = 'ok'; App = [string](Get-Field $az 'AppDisplayName' ''); Until = $cert.NotAfter.ToString('yyyy-MM-dd') }
}
function Get-AccessCertificate {
    param([string]$Thumbprint)
    Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue | Where-Object { $_.Thumbprint -eq $Thumbprint } | Select-Object -First 1
}
#endregion

#region ---------------------------------------------------------------- What the engine found
function Merge-Discovery {
    <# Combines what Exchange says with what is already selected. #>
    param($Ev)
    $S = $script:S; $have = @($S.Names); $first = -not $have.Count
    foreach ($n in @($Ev.names | Where-Object { $_ })) {
        $use = @($n.uses) -join '+'
        $old = $have | Where-Object { $_.Name -eq $n.name } | Select-Object -First 1
        if ($old) { $old.Use = $use } else { $have += @{ Name = $n.name; Use = $use; On = $first } }
    }
    foreach ($n in @(@($Ev.certs | Where-Object { $_ }) | ForEach-Object { $_.names } | Where-Object { $_ } | Select-Object -Unique)) {
        if (-not @($have | Where-Object { $_.Name -eq $n }).Count) { $have += @{ Name = $n; Use = 'cert'; On = $false } }
    }
    # The first name becomes the main name: one for the clients before the others.
    if ($first) { $rank = 0; foreach ($h in $have) { $h.Rank = $rank++ }; $have = @($have | Sort-Object { $_.Use -eq 'cert' }, { $_.Use -notmatch 'mail' }, { $_.Rank }) }
    $S.Names = @($have)
    $null = Update-Cover
    $known = @($S.Servers); $list = @()
    foreach ($r in @($Ev.servers | Where-Object { $_ })) {
        $old = $known | Where-Object { ($_.Name -split '\.')[0] -eq $r.server } | Select-Object -First 1
        $list += @{ Name = $(if ($old) { $old.Name } else { $r.server }); On = [bool]($old -or -not $known.Count); Local = [bool]$r.local; Online = [bool]$r.online; Found = $true }
    }
    foreach ($k in $known) { if (-not @($list | Where-Object { $_.Name -eq $k.Name }).Count) { $list += $k } }
    $S.Servers = @($list | Sort-Object { -not $_.Local }, { $_.Name })
    $S.Certs = @($Ev.certs | Where-Object { $_ })
    if ($Ev.zone) { $S.Guess = @{ Zone = $Ev.zone; Provider = $Ev.provider } }
    if ($Ev.provider -and -not $S.Configured) { $S.Provider = $Ev.provider }
    $S.Discovered = $true
}

function Get-UseText { param([string]$Use) @($Use -split '\+' | ForEach-Object { T "use_$_" }) -join '; ' }
function Update-Ignore {
    <# Names of Exchange without a tick are left out on purpose: no warning about them. A tick ends that. #>
    $S = $script:S
    $on = @($S.Names | Where-Object { $_.On } | ForEach-Object { $_.Name })
    $off = @($S.Names | Where-Object { -not $_.On -and -not $_['Cover'] -and $_.Use -notin 'cert', 'config', 'added' } | ForEach-Object { $_.Name })
    $S.Ignore = @(Split-List ((@(Split-List $S.Ignore | Where-Object { $on -notcontains $_ }) + $off) -join ',')) -join ', '
}

function Add-ExtraName {
    <# Takes the names from the input field into the list. Returns the ones that cannot be used. #>
    $S = $script:S
    $bad = @()
    foreach ($n in @(Split-List $S.Extra.ToLower())) {
        if (-not (Test-PublicName $n)) { $bad += $n; continue }
        $old = $S.Names | Where-Object { $_.Name -eq $n } | Select-Object -First 1
        if ($old) { $old.On = $true } else { $S.Names += @{ Name = $n; Use = 'added'; On = $true } }
    }
    $S.Extra = $bad -join ', '
    return $bad
}

function Update-Cover {
    <# Marks the names a selected star name covers and clears their ticks: Let's Encrypt refuses an order with
       both. Returns the names that had a tick. #>
    $S = $script:S
    $stars = @($S.Names | Where-Object { $_.On -and $_.Name.StartsWith('*.') } | ForEach-Object { $_.Name })
    foreach ($n in $S.Names) {
        $star = '*.' + ($n.Name -replace '^[^.]+\.', '')
        $n.Cover = if (-not $n.Name.StartsWith('*.') -and $stars -contains $star) { $star } else { '' }
        if ($n.Cover -and $n.On) { $n.On = $false; $n.Name }
    }
}
function Set-CoverNote {
    # Clears covered names and says so. True if there was one.
    $off = @(Update-Cover)
    if ($off.Count) { $script:S.Note = (T 'coveredOff') -f ($off -join ', ') }
    return [bool]$off.Count
}

function Get-StepList {
    if ($script:S.Mode -eq 'pfx') { 'source', 'file', 'servers', 'plan', 'run' } else { 'source', 'names', 'dns', 'servers', 'plan', 'run' }
}

function Get-StepProblem {
    <# What is still missing on a page, in words. Nothing when it is complete. #>
    param([string]$View)
    $S = $script:S
    switch ($View) {
        'names' {
            foreach ($b in @(Add-ExtraName)) { (T 'v_name') -f $b }
            if (-not @($S.Names | Where-Object { $_.On }).Count -and -not $S.Extra) { T 'v_names' }
            foreach ($n in @($S.Names | Where-Object { $_.On -and -not (Test-PublicName $_.Name) })) { (T 'v_name') -f $n.Name }
            $on = @($S.Names | Where-Object { $_.On }).Count; if ($on -gt 100) { (T 'v_many') -f $on }
            if (-not (Test-Mail $S.Contact.Trim() -Public)) { T 'v_contact' }
        }
        'dns' {
            if ($S.Provider -eq 'Azure') {
                $a = Get-AzureAccess
                if ($a.State -eq 'none') { T 'v_login' } elseif ($a.State -eq 'zone') { (T 'v_zone') -f $a.Name }
            } else {
                $fields = @($script:Providers[$S.Provider].Fields)
                $filled = @($fields | Where-Object { $_.Secure -and "$($S.Cred[$_.Key])".Trim() })
                if (-not (Test-StoredCredential) -or $filled.Count) {
                    foreach ($f in $fields) { if (-not "$($S.Cred[$f.Key])".Trim()) { (T 'v_cred') -f $f.Label } }
                }
            }
        }
        'file' {
            $f = $S.PfxFile.Trim().Trim('"')
            if ($f -and -not (Test-Path -LiteralPath $f -PathType Leaf)) { (T 'v_file') -f $f }
            if (-not $S.PfxPw -and -not (Test-StoredPassword)) { T 'v_pw' }
        }
        'servers' {
            if (-not @($S.Servers | Where-Object { $_.On }).Count) { T 'v_servers' }
            Get-MailProblem
        }
        'settings' {
            Get-MailProblem
            if ($S.From.Trim() -and -not (Test-Mail $S.From.Trim())) { T 'v_from' }
            if (-not $S.SmtpServer.Trim()) { T 'v_smtp' }
            $n = 0
            if (-not [int]::TryParse($S.Port.Trim(), [ref]$n) -or $n -lt 1 -or $n -gt 65535) { T 'v_port' }
            if (-not [int]::TryParse($S.WarnDays.Trim(), [ref]$n) -or $n -lt 1 -or $n -gt (Get-WarnLimit)) {
                # A higher value from an older configuration may stay, the page explains what it causes.
                if ($n -lt 1 -or $n -gt 89 -or -not $S.Undo -or "$($S.Undo.WarnDays)".Trim() -ne $S.WarnDays.Trim()) { (T 'v_days') -f (Get-WarnLimit) }
            }
            if ($S.TaskTime.Trim() -notmatch '^([01]?\d|2[0-3]):[0-5]\d$') { T 'v_time' }
            if (-not $S.IIS -and -not $S.SMTP) { T 'v_services' }
            foreach ($i in @(Split-List $S.Ignore.ToLower() | Where-Object { -not (Test-PublicName $_) })) { (T 'v_name') -f $i }
            foreach ($p in $S.Home, $S.Drop) { if ($p.Trim() -and $p.Trim() -notmatch '^([A-Za-z]:\\|\\\\[^\\]+\\[^\\]+)') { (T 'v_path') -f $p.Trim() } }
            if (-not $S.Home.Trim()) { (T 'v_path') -f (T 'home') }
        }
    }
}
function Get-WarnLimit {
    # Renewal starts with a third of the lifetime left: 30 days of 90, 21 of 64, 15 of 45. A warning before that is a false alarm.
    if ($script:S.Mode -eq 'acme') { 14 } else { 89 }
}
function Get-MailProblem { foreach ($m in @(Split-List $script:S.To)) { if (-not (Test-Mail $m)) { (T 'v_to') -f $m } } }
#endregion

#region ---------------------------------------------------------------- Progress and result
function New-Run {
    <# The lines of the progress page. Kind: setup, force, retry or rehearse. #>
    param([string]$Kind)
    $S = $script:S; $items = [ordered]@{}
    if ($S.Mode -eq 'pfx') { $items['file'] = 'i_file' } else { $items['dns'] = 'i_dns'; $items['validate'] = 'i_validate' }
    if ($Kind -ne 'rehearse') {
        foreach ($one in @($S.Servers | Where-Object { $_.On })) { $items["srv:$(($one.Name -split '\.')[0])"] = '' }
        $items['finish'] = 'i_finish'
        if ($Kind -ne 'force') { $items['task'] = 'i_task' }
    }
    $run = @{ Kind = $Kind; Items = [ordered]@{}; Result = ''; Until = ''; Done = $false; Fail = $null }
    foreach ($k in $items.Keys) { $run.Items[$k] = @{ Title = $items[$k]; State = 'open'; Text = ''; Time = ''; Reason = '' } }
    $S.Run = $run; $S.Fail = $null; $S.Details = $false
}

function Set-RunItem {
    param([string]$Id, [string]$State, [string]$Text = '', [string]$Reason = '')
    $run = $script:S.Run
    if (-not $run -or -not $run.Items.Contains($Id)) { return }
    $i = $run.Items[$Id]
    if ($i.State -eq 'ok' -and $State -eq 'run') { return }     # several names: the DNS part comes once per name
    $i.State = $State; $i.Text = $Text; $i.Reason = $Reason
    if ($State -in 'ok', 'fail') { $i.Time = (Get-Date).ToString('HH:mm') }
}

function Update-Run {
    <# Turns one event of the engine into the state of a line. #>
    param($Ev)
    $run = $script:S.Run
    if (-not $run) { return }
    switch ($Ev.type) {
        'step' {
            $text = if ($Ev.id -eq 'validate' -and $Ev.state -eq 'run') { 'r_validate' } else { '' }
            Set-RunItem $Ev.id $Ev.state $text
        }
        'server' {
            # The certificate is there as soon as the first server gets it, also when it came from an earlier run.
            foreach ($id in 'dns', 'validate', 'file') { if ($run.Items.Contains($id) -and $run.Items[$id].State -ne 'ok') { Set-RunItem $id 'ok' $(if ($id -ne 'file') { 'r_have' }) } }
            $id = "srv:$($Ev.server)"
            switch ($Ev.state) {
                'ok'    { Set-RunItem $id 'ok' $(if (Get-Field $Ev 'before' $false) { 'r_srvBefore' } else { 'r_srvOk' }) }
                'fail'  { Set-RunItem $id 'fail' "e_$($Ev.reason)" $Ev.message }
                'query' { }
                default { Set-RunItem $id 'run' "r_$($Ev.state)" }
            }
        }
        'result' {
            $run.Result = $Ev.result; $run.Until = [string](Get-Field $Ev 'until' '')
            foreach ($id in @($run.Items.Keys)) {
                if ($id -eq 'task' -or $run.Items[$id].State -eq 'ok') { continue }
                $have = $Ev.result -eq 'current'
                Set-RunItem $id 'ok' $(if (-not $have) { '' } elseif ($id -like 'srv:*') { 'r_srvBefore' } elseif ($id -eq 'finish') { 'r_notNeeded' } else { 'r_have' })
            }
        }
        'fail' {
            $run.Fail = @{ Kind = $Ev.kind; Message = $Ev.message }
            foreach ($id in @($run.Items.Keys)) { if ($run.Items[$id].State -eq 'run') { Set-RunItem $id 'fail' } }
        }
    }
}

function Get-FailureView {
    <# Words for a failure: title, subtitle, steps, and what the main button does. #>
    param([string]$Kind, $Run)
    $v = @{ Title = ''; Sub = ''; Steps = @(); Action = 'retry'; Label = T 'again'; Nightly = $false }
    if (-not $script:TextTable.ContainsKey("e_${Kind}_t") -and $Kind -ne 'server') { $Kind = 'other' }
    $ok = @(); $bad = @()
    if ($Run) {
        $srv = @($Run.Items.Keys | Where-Object { $_ -like 'srv:*' })
        $ok  = @($srv | Where-Object { $Run.Items[$_].State -eq 'ok' } | ForEach-Object { $_.Substring(4) })
        $bad = @($srv | Where-Object { $Run.Items[$_].State -eq 'fail' } | ForEach-Object { $_.Substring(4) })
    }
    if ($Kind -eq 'server' -and -not $bad.Count) { $Kind = 'other' }
    if ($Kind -eq 'server') {
        $names = $bad -join ', '
        $v.Title = (T $(if ($bad.Count -gt 1) { 'e_server_tn' } else { 'e_server_t' })) -f $names
        $v.Sub = if (-not $ok.Count) { T 'e_server_u0' } else { (T $(if ($ok.Count -gt 1) { 'e_server_un' } else { 'e_server_u' })) -f ($ok -join ', ') }
        $v.Label = if ($ok.Count) { (T 'retryOne') -f $names } else { T 'again' }
        $v.Steps = @(((T 'e_server_1') -f $names), ((T 'e_server_2') -f $v.Label))
        # The task repeats a certificate from Let's Encrypt, and a PFX only if it is in the folder it watches.
        $taskOk = $Run.Kind -eq 'force' -or ($Run.Items.Contains('task') -and $Run.Items['task'].State -eq 'ok')
        $v.Nightly = $taskOk -and ($script:S.Mode -eq 'acme' -or -not $script:S.PfxFile.Trim() -or (Split-Path $script:S.PfxFile.Trim() -Parent) -ieq (Get-DropFolder))
        return $v
    }
    $v.Title = T "e_${Kind}_t"
    $v.Steps = @(1..2 | Where-Object { $script:TextTable.ContainsKey("e_${Kind}_$_") } | ForEach-Object { T "e_${Kind}_$_" })
    # Said about a run only, and only if it did not get as far as a server.
    if ($ok.Count) { $v.Sub = T 'e_changed' } elseif ($Run -and -not $bad.Count) { $v.Sub = T 'unchanged' }
    switch -Regex ($Kind) {
        '^(codeExpired|declined|rights|zone)$' { $v.Action = 'login'; $v.Label = T 'azAgain' }
        '^(credentials|dnsLogin)$'             { if ($script:S.Provider -eq 'Azure') { $v.Action = 'retry' } else { $v.Action = 'dns'; $v.Label = T 's_dns' } }
        '^pfx'                                 { $v.Action = 'file'; $v.Label = T 'changeFile' }
        '^names$'                              { $v.Action = 'names'; $v.Label = T 's_names' }
        '^rateLimit$'                          { $v.Action = '' }
    }
    return $v
}

function Get-Overview {
    <# The traffic lights of the overview. Every line: level (ok, warn, fail), title, text, value, action. #>
    param($St)
    $S = $script:S; $servers = @(); $rows = @()
    $warn = [int](Get-Field $St 'warn' 14); $min = $null
    if ($St.mode -eq 'acme') { $warn = [math]::Min($warn, 14) }     # an older configuration may have more, see Get-WarnLimit
    $after = [string](Get-Field $St 'renewAfter' ''); $issued = [string](Get-Field $St 'issued' '')
    $notDue = $after -and [datetime]$after -gt (Get-Date)
    foreach ($r in @($St.servers | Where-Object { $_ })) {
        $action = ''; $label = ''
        $level = 'ok'; $text = if ($S.SMTP) { 'o_ok' } else { 'o_okHttps' }
        $days = if ($r.days -ge 0) { if ($r.days -eq 1) { T 'o_day' } else { (T 'o_days') -f $r.days } } else { '' }
        if (Get-Field $r 'problem' '') { $level = 'fail'; $text = if ($r.https) { 'o_goneHttps' } else { 'o_gone' }; $days = ''; $action = 'refresh'; $label = T 'refresh' }
        elseif (-not $r.https) { $level = 'fail'; $text = 'o_noHttps' }
        elseif (-not $r.smtp -and $S.SMTP) { $level = 'fail'; $text = 'o_noSmtp' }
        elseif ($r.days -lt 0 -and $r.smtp) { $level = 'fail'; $text = 'o_expired' }
        elseif ($notDue -and $issued -and (Get-Field $r 'thumb' $issued) -ne $issued) { $level = 'warn'; $text = 'o_old'; $action = 'repair'; $label = (T 'retryOne') -f $r.server }
        elseif (-not $r.same -and ($S.SMTP -or $r.days -lt 0)) { $level = 'warn'; $text = 'o_mixed' }
        elseif ($r.days -le $warn) { $level = 'warn'; $text = 'o_soon' }
        if ($r.days -ge 0 -and ($null -eq $min -or $r.days -lt $min)) { $min = $r.days }
        $servers += @{ Level = $level; Title = $r.server; Text = T $text; Value = $days; Action = $action; Label = $label }
    }
    if ($St.staging) { $rows += @{ Level = 'warn'; Title = T 'o_staging'; Text = T 'o_stagingU'; Value = ''; Action = 'wizard'; Label = T 'o_doWizard' } }
    $late = $St.mode -eq 'acme' -and -not $St.staging -and $after -and ([datetime]$after).AddDays(2) -lt (Get-Date)
    if ($late) { $rows += @{ Level = 'warn'; Title = T 'o_renewT'; Text = (T 'o_renewLate') -f (Format-Date $after); Value = ''; Action = 'force'; Label = T 'goForce' } }
    elseif ($St.mode -eq 'acme' -and -not $St.staging -and $St.subject -and -not $after -and $null -ne $min -and $min -le 30) {
        $rows += @{ Level = 'warn'; Title = T 'o_orderT'; Text = (T 'o_orderU') -f $min; Value = ''; Action = 'wizard'; Label = T 'o_doWizard' }
    }
    $gap = @(Get-Field $St 'missing' @() | Where-Object { $_ })
    if ($gap.Count) {
        $list = @($gap | Select-Object -First 5 | ForEach-Object { $_.name }) -join ', '
        if ($gap.Count -gt 5) { $list += ' ' + ((T 'o_namesMore') -f ($gap.Count - 5)) }
        $use = (T 'o_namesUse') -f (Get-UseText (@($gap | ForEach-Object { $_.uses } | Select-Object -Unique) -join '+')); $pfx = $St.mode -eq 'pfx'
        $do = T $(if ($pfx) { 'o_namesDoPfx' } elseif ($gap.Count -eq 1) { 'o_namesDo' } else { 'o_namesDoN' })
        $rows += @{ Level = 'warn'; Title = $(if ($gap.Count -eq 1) { (T 'o_name') -f $list } else { T 'o_names' }); Text = "$(if ($gap.Count -gt 1) { "$list. " })$use $do"; Value = ''
            Action = $(if ($pfx) { 'settings' } else { 'wizard' }); Label = T $(if ($pfx) { 'settings' } else { 'o_doWizard' }) }
    }
    foreach ($g in @(Get-Field $St 'others' @() | Where-Object { $_ } | Group-Object server)) {
        $rows += @{ Level = 'warn'; Title = (T 'o_other') -f $g.Name; Text = (T 'o_otherU') -f (@($g.Group | ForEach-Object { "$([char]0x201E)$($_.task)$([char]0x201C)" }) -join ', '); Value = ''; Action = 'refresh'; Label = T 'refresh' }
    }
    $t = $St.task; $title = T $(if ($St.mode -eq 'pfx') { 'o_taskPfx' } else { 'o_task' })
    $row = @{ Level = 'ok'; Title = $title; Text = ''; Value = ''; Action = ''; Label = '' }
    $last = Format-Date (Get-Field $t 'last' ''); $next = Format-Date (Get-Field $t 'next' '')
    switch ($t.state) {
        'none'    { $row.Level = 'warn'; $row.Text = T 'o_taskNone'; $row.Action = 'task'; $row.Label = T 'o_doTask' }
        'missing' { $row.Level = 'fail'; $row.Text = (T 'o_taskMissing') -f $t.path; $row.Action = 'task'; $row.Label = T 'o_doTask' }
        'other'   { $row.Level = 'warn'; $row.Text = (T 'o_taskOther') -f (Split-Path $t.path -Parent); $row.Action = 'task'; $row.Label = T 'o_doMove' }
        'off'     { $row.Level = 'warn'; $row.Text = T 'o_taskOff'; $row.Action = 'task'; $row.Label = T 'o_doTask' }
        default {
            $result = [long](Get-Field $t 'result' 0)
            if ($t.mode -ne $St.mode) { $row.Level = 'warn'; $row.Text = T 'o_taskMode'; $row.Action = 'task'; $row.Label = T 'o_doMove' }
            elseif ($last -and $result -notin 0, 267009, 267011) { $row.Level = 'warn'; $row.Text = (T 'o_taskError') -f $last; $row.Action = 'log'; $row.Label = T 'o_doLog' }
            else {
                $row.Text = if ($last) { (T 'o_taskRun') -f $last, $next } else { (T 'o_taskNew') -f $next }
                if ($after -and -not $late) { $row.Value = (T 'o_renew') -f (Format-Date $St.renewAfter) }
            }
        }
    }
    $rows += $row
    $to = @(Split-List $S.To)
    if ($S.Mail.State -in 'run', 'fail' -and $to.Count) {
        $rows += @{ Level = $(if ($S.Mail.State -eq 'run') { 'ok' } else { 'warn' }); Title = (T 'o_mail') -f ($to -join ', '); Text = $S.Mail.Text; Value = ''; Action = $(if ($S.Mail.State -eq 'fail') { 'settings' }); Label = T 'settings' }
    } elseif ($to.Count) {
        $rows += @{ Level = 'ok'; Title = (T 'o_mail') -f ($to -join ', '); Text = $(if ($S.MailTested -and $S.MailTestedFor -eq (Get-MailKey)) { (T 'o_mailTested') -f (Format-Date $S.MailTested -Short) } else { T 'o_mailNew' }); Value = ''; Action = ''; Label = '' }
    } else { $rows += @{ Level = 'warn'; Title = T 'o_mailNone'; Text = T 'o_mailNoneU'; Value = ''; Action = 'settings'; Label = T 'o_doMail' } }
    if ($St.PSObject.Properties['azure']) {
        $row = @{ Level = 'ok'; Title = T 'o_azure'; Text = ''; Value = ''; Action = ''; Label = '' }
        if (-not $St.azure) { $row.Level = 'fail'; $row.Text = T 'o_azureGone'; $row.Action = 'login'; $row.Label = T 'azAgain' }
        elseif (([datetime]$St.azure - (Get-Date)).TotalDays -lt 60) { $row.Level = 'warn'; $row.Text = (T 'o_azureSoon') -f (Format-Date $St.azure); $row.Action = 'login'; $row.Label = T 'azAgain' }
        else { $row.Value = (T 'o_until') -f (Format-Date $St.azure) }
        $rows += $row
    }
    if ($St.PSObject.Properties['pfx']) {
        $p = $St.pfx; $row = @{ Level = 'ok'; Title = T 'o_drop'; Text = (T 'o_dropN') -f $p.drop, $p.waiting; Value = ''; Action = ''; Label = '' }
        if ($p.password -ne 'ok') { $row.Level = 'warn'; $row.Text = T $(if ($p.password -eq 'none') { 'o_pwNone' } else { 'o_pwBad' }); $row.Action = 'newfile'; $row.Label = T 'o_doPw' }
        $rows += $row
    }
    $all = @($servers + $rows); $bad = @($all | Where-Object { $_.Level -ne 'ok' })
    $level = if (@($bad | Where-Object { $_.Level -eq 'fail' }).Count) { 'fail' } elseif ($bad.Count) { 'warn' } else { 'ok' }
    $until = if ($null -ne $min) { Format-Date (Get-Date).AddDays($min).ToString('yyyy-MM-dd') } else { '' }
    $head = switch ($level) { 'ok' { T 'okT' } 'fail' { T 'failT' } default { if ($bad.Count -eq 1) { T 'warnT' } else { (T 'warnTn') -f $bad.Count } } }
    $sub = if (-not $St.subject) { T 'notYet' } elseif ($level -eq 'ok') { (T 'okU') -f $St.subject, $until } elseif ($until) { (T 'warnU') -f $St.subject, $until } else { '' }
    return @{ Level = $level; Title = $head; Sub = $sub; Servers = $servers; Rows = $rows }
}

function Get-CertText {
    <# All names, issuer and thumbprint of the certificate in use, per server. #>
    param($St)
    $lines = foreach ($r in @($St.servers | Where-Object { $_ })) {
        $r.server
        $c = Get-Field $r 'cert'
        if ($c) { "  $(T 'certNames'): $(@($c.names) -join ', ')"; "  $(T 'certIssuer'): $($c.issuer)"; "  $(T 'certUntil'): $(Format-Date $c.until)" }
        if (Get-Field $r 'thumb' '') { "  $(T 'certThumb'): $($r.thumb)" }
        if (Get-Field $r 'problem' '') { "  $(T 'certError'): $($r.problem)" }
    }
    return ($lines -join "`n")
}
function Get-IssuerName {
    # "CN=R11, O=Let's Encrypt, C=US" becomes "Let's Encrypt R11".
    param([string]$Issuer)
    $o = if ($Issuer -match '(^|,\s*)O="?([^",]+)') { $Matches[2] }; $cn = if ($Issuer -match '(^|,\s*)CN="?([^",]+)') { $Matches[2] }
    $name = @($o, $cn | Where-Object { $_ } | Select-Object -Unique) -join ' '
    if ($name) { $name } else { $Issuer }
}
#endregion

#region ---------------------------------------------------------------- Running the engine
# The engine runs in its own minimized process and writes to files; a timer reads them, so the window
# never stands still. Several steps run one after the other.
$script:Job = $null
$script:DetailLines = New-Object Collections.Generic.List[string]
$script:Timer = New-Object Windows.Threading.DispatcherTimer
$script:Timer.Interval = [timespan]::FromMilliseconds(200)
$script:Timer.Add_Tick({ try { Update-Job } catch { Show-Unexpected $_ } })

function Add-Detail {
    param([string]$Line)
    $script:DetailLines.Add($Line)
    if ($script:DetailLines.Count -gt 3000) { $script:DetailLines.RemoveRange(0, 500) }
}

function Start-EngineQueue {
    <# Steps: Args; Config; Secrets and Password hand credentials over; AfterServer: also runs after some
       servers failed; Item: the line of the progress page that starts with it. #>
    param([Parameter(Mandatory)][hashtable[]]$Step, [Parameter(Mandatory)][scriptblock]$OnDone)
    if ($script:Job) { throw (T 'errBusy') }
    $script:DetailLines.Clear(); $script:S.Fail = $null; $script:S.Details = $false
    $script:Job = @{ Queue = New-Object Collections.Queue; OnDone = $OnDone; Failed = $false; Proc = $null; Secret = $null
        ReadOnly = -not @($Step | Where-Object { -not @($_.Args | Where-Object { $_ -in '-Status', '-Discover', '-PlanOnly' }).Count }).Count }
    foreach ($one in $Step) { $script:Job.Queue.Enqueue($one) }
    try { Start-NextStep } catch { $script:Job = $null; throw }
}

function Start-NextStep {
    $job = $script:Job
    while ($job.Queue.Count) {
        $step = $job.Queue.Dequeue()
        if ($job.Failed -and -not ($step['AfterServer'] -and $script:S.Fail -and $script:S.Fail.Kind -eq 'server')) { continue }
        if ($step['Item']) { Set-RunItem $step.Item 'run' }
        Start-EngineProcess $step
        $script:Timer.Start()
        return
    }
    $script:Timer.Stop(); $script:Job = $null
    & $job.OnDone (-not $job.Failed)
    Show-View
}

function Stop-Engine {
    # Only for steps that change nothing, or that wait for the user. What was to come after them is left out.
    if (-not $script:Job) { return }
    $script:Timer.Stop(); $job = $script:Job; $script:Job = $null
    if ($job.Proc -and -not $job.Proc.HasExited) { $job.Proc.Kill(); $null = $job.Proc.WaitForExit(5000) }
    foreach ($f in $job.Out.Path, $job.Err.Path, $job.Secret) { if ($f) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
}

function Start-EngineProcess {
    param([hashtable]$Step)
    $job = $script:Job; $engine = Initialize-Engine
    $config = if ($Step['Config']) { $Step.Config } else { $ConfigPath }
    $line = @('-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', "`"$engine`"") + $Step.Args + @('-NonInteractive', '-Events', '-ConfigPath', "`"$config`"")
    foreach ($k in 'Out', 'Err') { $job[$k] = @{ Path = Join-Path $env:TEMP "acme-$k-$([guid]::NewGuid()).log"; Pos = [long]0; Rest = '' } }
    try {
        if ($Step['Password']) { $env:ACME_PFX_PASSWORD = ConvertTo-HandoverText $script:S.PfxPw }
        if ($Step['Secrets']) { $env:ACME_PLUGIN_SECRETS = $job.Secret = Write-SecretFile }
        $job.Proc = Start-Process powershell.exe -ArgumentList ($line -join ' ') -WindowStyle Minimized -PassThru -RedirectStandardOutput $job.Out.Path -RedirectStandardError $job.Err.Path
        $null = $job.Proc.Handle      # keeps it open; without that Windows PowerShell 5.1 returns no ExitCode later
    } finally { $env:ACME_PFX_PASSWORD = $null; $env:ACME_PLUGIN_SECRETS = $null }
}

function ConvertTo-HandoverText {
    # Encrypted for this user: neither a command line nor a file nor the log ever holds the password.
    param([string]$Text)
    $secure = New-Object Security.SecureString
    try { foreach ($c in $Text.ToCharArray()) { $secure.AppendChar($c) }; return (ConvertFrom-SecureString $secure) } finally { $secure.Dispose() }
}

function Write-SecretFile {
    <# The engine reads the file once and deletes it. It is in the protected folder of the configuration. #>
    $secret = @{}
    foreach ($f in $script:Providers[$script:S.Provider].Fields) { if ("$($script:S.Cred[$f.Key])".Trim()) { $secret[$f.Key] = $script:S.Cred[$f.Key].Trim() } }
    if (-not @($script:Providers[$script:S.Provider].Fields | Where-Object { $_.Secure -and $secret[$_.Key] }).Count) { return }
    $file = Join-Path (Split-Path $ConfigPath -Parent) "handover-$([guid]::NewGuid()).json"
    [IO.File]::WriteAllText($file, '')
    Protect-PfxPath -Path $file
    [IO.File]::WriteAllText($file, ($secret | ConvertTo-Json), (New-Object Text.UTF8Encoding $false))
    return $file
}

function Read-EngineOutput {
    param([hashtable]$Stream, [switch]$Last)
    if (-not (Test-Path -LiteralPath $Stream.Path)) { return }
    $fs = [IO.File]::Open($Stream.Path, 'Open', 'Read', 'ReadWrite')
    try {
        $null = $fs.Seek($Stream.Pos, 'Begin')
        $reader = New-Object IO.StreamReader ($fs, [Text.Encoding]::GetEncoding([cultureinfo]::InstalledUICulture.TextInfo.OEMCodePage))
        $text = $Stream.Rest + $reader.ReadToEnd(); $Stream.Pos = $fs.Position
    } finally { $fs.Dispose() }
    $lines = $text -split "`r?`n"
    $Stream.Rest = if ($Last) { '' } else { $lines[-1] }       # an unfinished line waits for its end
    $lines[0..($lines.Count - $(if ($Last) { 1 } else { 2 }))] | Where-Object { $lines.Count -gt 1 -or $Last } | Where-Object { "$_".Trim() }
}

function Update-Job {
    $job = $script:Job
    if (-not $job -or -not $job.Proc) { return }
    $gone = $job.Proc.HasExited; $changed = $false
    foreach ($k in 'Out', 'Err') { foreach ($l in @(Read-EngineOutput $job[$k] -Last:$gone)) { $changed = $true; Receive-Line $l } }
    if (-not $gone) {
        if ($changed) { Show-View } elseif ($script:S.Login.State -eq 'code') { Update-CodeTime }
        return
    }
    $code = $job.Proc.ExitCode
    foreach ($f in $job.Out.Path, $job.Err.Path, $job.Secret) { if ($f -and (Test-Path -LiteralPath $f)) { Remove-Item -LiteralPath $f -Force -ErrorAction SilentlyContinue } }
    $job.Proc = $null; $job.Secret = $null
    if ($code -ne 0) {
        $job.Failed = $true
        if (-not $script:S.Fail) { $script:S.Fail = @{ Kind = 'other'; Message = (T 'errExit') -f $code } }
    }
    Start-NextStep
    if ($script:Job) { Show-View }
}

function Receive-Line {
    param([string]$Line)
    if ($Line -like 'PLAN:*') { $script:S.Plan = $Line.Substring(5) | ConvertFrom-Json; return }
    if ($Line -notlike 'EVENT:*') { Add-Detail $Line; return }
    Receive-Event ($Line.Substring(6) | ConvertFrom-Json)
}

function Receive-Event {
    param($Ev)
    $S = $script:S
    switch ($Ev.type) {
        'code'     { $S.Login = @{ State = 'code'; Code = $Ev.code; Url = $Ev.url; Until = (Get-Date).AddSeconds($Ev.seconds); Copied = $false } }
        'discover' { Merge-Discovery $Ev }
        'status'   { $S.Status = $Ev }
        'mail'     {
            if ($S.Mail.State -eq 'run') {
                $key = [string]$S.Mail['Key']
                if ($Ev.ok) { $S.Mail = @{ State = 'ok'; Text = (T 'mailOk') -f (Get-Date).ToString('HH:mm') }; $S.MailTested = (Get-Date).ToString('yyyy-MM-dd'); $S.MailTestedFor = $key }
                else { $S.Mail = @{ State = 'fail'; Text = (T 'mailFail') -f $Ev.message } }
            }
        }
        'fail'     { $S.Fail = @{ Kind = $Ev.kind; Message = $Ev.message } }
        'step'     { if ($Ev.id -eq 'login' -and $S.Login.State -ne 'none') { $S.Login = @{ State = 'working'; Who = $Ev.detail } } }
    }
    Update-Run $Ev
}
#endregion

#region ---------------------------------------------------------------- Building blocks of the views
function X {
    # Text for an XAML attribute. A leading brace would start a markup extension.
    param([string]$Text)
    $t = [Security.SecurityElement]::Escape($Text) -replace "`r?`n", '&#10;'
    if ($t.StartsWith('{')) { return "{}$t" }
    return $t
}
$script:Color = @{ ok = '#107C10', '&#xE73E;'; warn = '#BC4B09', '&#xE7BA;'; fail = '#C50F1F', '&#xE711;'; run = '#0F6CBD', '&#xE895;'; open = '#C7C7C7', '' }

function Get-Heading { param([string]$Text, [string]$Sub)
    "<TextBlock Text='$(X $Text)' FontSize='24' FontWeight='SemiBold' TextWrapping='Wrap' AutomationProperties.HeadingLevel='Level1'/>"
    if ($Sub) { "<TextBlock Text='$(X $Sub)' Foreground='#5C5C5C' TextWrapping='Wrap' Margin='0,6,0,0'/>" }
    "<Border Height='20'/>" }
function Get-Para { param([string]$Text, [string]$Color = '#5C5C5C', [string]$Margin = '0,4,0,0', [string]$Name)
    "<TextBlock $(if ($Name) { "x:Name='$Name' " })Text='$(X $Text)' Foreground='$Color' TextWrapping='Wrap' Margin='$Margin'/>" }
function Get-Label { param([string]$Text) "<TextBlock Text='$(X $Text)' FontWeight='SemiBold' TextWrapping='Wrap' Margin='0,14,0,5'/>" }
function Get-Button { param([string]$Text, [string]$Action, [switch]$Main, [switch]$Off, [string]$Margin = '8,0,0,0', [string]$Prefix = 'b_')
    "<Button x:Name='$Prefix$($Action -replace '\W', '_')' Content='$(X $Text)' Tag='$Action' Margin='$Margin'$(if ($Main) { " Style='{DynamicResource Main}' IsDefault='True'" })$(if ($Off) { " IsEnabled='False'" })/>" }
function Get-Link { param([string]$Text, [string]$Action, [string]$Margin = '0,8,0,0')
    "<Button x:Name='b_$($Action -replace '\W', '_')' Content='$(X $Text)' Tag='$Action' Margin='$Margin' HorizontalAlignment='Left' Style='{DynamicResource Link}'/>" }
function Get-Input { param([string]$Label, [string]$Key, [string]$Value, [string]$Hint, [int]$Width = 420, [switch]$Secret, [string]$After)
    $id = "i_$($Key -replace '\W', '_')"
    Get-Label $Label
    $size = "Width='$Width' HorizontalAlignment='Left'"
    $box = if ($Secret) { "<PasswordBox x:Name='$id' Tag='$Key' $size AutomationProperties.Name='$(X $Label)'/>" }
           else { "<TextBox x:Name='$id' Tag='$Key' $size Text='$(X $Value)' AutomationProperties.Name='$(X $Label)'/>" }
    if ($After) { "<StackPanel Orientation='Horizontal'>$box$After</StackPanel>" } else { $box }
    if ($Hint) { Get-Para $Hint } }
function Get-Check { param([string]$Text, [string]$Key, [bool]$On, [string]$Sub, [string]$Margin = '0,0,0,12', [string]$Color = '#5C5C5C')
    "<CheckBox x:Name='c_$($Key -replace '\W', '_')' Tag='$Key' IsChecked='$On' Margin='$Margin' AutomationProperties.Name='$(X $Text)'><StackPanel><TextBlock Text='$(X $Text)' TextWrapping='Wrap'/>$(if ($Sub) { Get-Para $Sub $Color -Margin '0,2,0,0' })</StackPanel></CheckBox>" }
function Get-Choice { param([string]$Text, [string]$Sub, [string]$Key, [bool]$On)
    "<RadioButton x:Name='r_$($Key -replace '\W', '_')' Tag='$Key' GroupName='source' IsChecked='$On' Margin='0,0,0,12' AutomationProperties.Name='$(X $Text)'><StackPanel><TextBlock Text='$(X $Text)' FontWeight='SemiBold' FontSize='15'/>$(Get-Para $Sub)</StackPanel></RadioButton>" }
function Get-Card { param([string]$Inner, [string]$Margin = '0,0,0,12', [string]$Edge = '#E0E0E0', [string]$Back = 'White')
    "<Border Background='$Back' BorderBrush='$Edge' BorderThickness='1' CornerRadius='8' Padding='18,12' Margin='$Margin'><StackPanel>$Inner</StackPanel></Border>" }
function Get-Dot { param([string]$State, [int]$Size = 22)
    $c = $script:Color[$State]
    "<Border Width='$Size' Height='$Size' CornerRadius='$($Size / 2)' Background='$($c[0])' VerticalAlignment='Center'><TextBlock Text='$($c[1])' FontFamily='Segoe MDL2 Assets' FontSize='$([int]($Size / 2))' Foreground='White' HorizontalAlignment='Center' VerticalAlignment='Center'/></Border>" }
function Get-Row { param([string]$State, [string]$Title, [string]$Text, [string]$Value, [string]$Action, [string]$Label, [switch]$Last)
    $right = if ($Action) { "<Border DockPanel.Dock='Right' VerticalAlignment='Center'>$(Get-Button $Label $Action -Prefix 'row_')</Border>" }
             elseif ($Value) { "<TextBlock DockPanel.Dock='Right' Text='$(X $Value)' Foreground='#5C5C5C' VerticalAlignment='Center'/>" }
    "<Border BorderBrush='#EDEDED' BorderThickness='0,0,0,$(if ($Last) { 0 } else { 1 })' Padding='0,10'><DockPanel>$(Get-Dot $State)$right<StackPanel Margin='12,0,12,0' VerticalAlignment='Center'><TextBlock Text='$(X $Title)' FontWeight='SemiBold' TextWrapping='Wrap'/>$(if ($Text) { Get-Para $Text -Margin '0,2,0,0' })</StackPanel></DockPanel></Border>" }
function Get-RowList { param([hashtable[]]$Row)
    for ($n = 0; $n -lt $Row.Count; $n++) { $r = $Row[$n]; Get-Row $r.Level $r.Title $r.Text $r.Value $r.Action $r.Label -Last:($n -eq $Row.Count - 1) } }
function Get-DetailBox { param([string]$Open, [string]$Close, [string]$Text)
    Get-Link (T $(if ($script:S.Details) { $Close } else { $Open })) 'details'
    if ($script:S.Details) { "<TextBox x:Name='detailBox' Text='$(X $Text)' IsReadOnly='True' FontFamily='Consolas' FontSize='12' Height='170' Margin='0,8,0,0' TextWrapping='NoWrap' VerticalScrollBarVisibility='Auto' HorizontalScrollBarVisibility='Auto' VerticalContentAlignment='Top'/>" } }
function Get-Busy { param([string]$Title, [string]$Sub)
    Get-Heading $Title $Sub
    "<ProgressBar IsIndeterminate='True' Height='4' Foreground='#0F6CBD' Background='#E6E6E6' BorderThickness='0'/>" }

$script:Styles = @'
<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">
<Style x:Key="Ring"><Setter Property="Control.Template"><Setter.Value><ControlTemplate><Rectangle Margin="-3" StrokeThickness="2" Stroke="#242424" RadiusX="6" RadiusY="6"/></ControlTemplate></Setter.Value></Setter></Style>
<Style TargetType="Button"><Setter Property="Background" Value="White"/><Setter Property="Foreground" Value="#242424"/><Setter Property="BorderBrush" Value="#C7C7C7"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Padding" Value="17,7"/><Setter Property="FocusVisualStyle" Value="{StaticResource Ring}"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border x:Name="B" Background="{TemplateBinding Background}" BorderBrush="{TemplateBinding BorderBrush}" BorderThickness="1" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
<ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="#F0F0F0"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter TargetName="B" Property="Background" Value="#E0E0E0"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Background" Value="#F0F0F0"/><Setter TargetName="B" Property="BorderBrush" Value="#E0E0E0"/><Setter Property="Foreground" Value="#8A8A8A"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
<Style x:Key="Main" TargetType="Button"><Setter Property="Background" Value="#0F6CBD"/><Setter Property="Foreground" Value="White"/><Setter Property="FontWeight" Value="SemiBold"/><Setter Property="Padding" Value="18,8"/><Setter Property="FocusVisualStyle" Value="{StaticResource Ring}"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border x:Name="B" Background="{TemplateBinding Background}" CornerRadius="4" Padding="{TemplateBinding Padding}"><ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center" RecognizesAccessKey="False"/></Border>
<ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="B" Property="Background" Value="#115EA3"/></Trigger><Trigger Property="IsPressed" Value="True"><Setter TargetName="B" Property="Background" Value="#0C3B5E"/></Trigger><Trigger Property="IsEnabled" Value="False"><Setter TargetName="B" Property="Background" Value="#E0E0E0"/><Setter Property="Foreground" Value="#707070"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
<Style x:Key="Link" TargetType="Button"><Setter Property="Foreground" Value="#0F6CBD"/><Setter Property="Cursor" Value="Hand"/><Setter Property="FocusVisualStyle" Value="{StaticResource Ring}"/>
<Setter Property="Template"><Setter.Value><ControlTemplate TargetType="Button"><Border Background="Transparent" Padding="0,3"><TextBlock x:Name="L" Text="{TemplateBinding Content}"/></Border><ControlTemplate.Triggers><Trigger Property="IsMouseOver" Value="True"><Setter TargetName="L" Property="TextDecorations" Value="Underline"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
<ControlTemplate x:Key="Box" TargetType="Control"><Border x:Name="B" Background="White" BorderBrush="#8A8A8A" BorderThickness="1" CornerRadius="4"><ScrollViewer x:Name="PART_ContentHost" Margin="6,5"/></Border><ControlTemplate.Triggers><Trigger Property="IsKeyboardFocusWithin" Value="True"><Setter TargetName="B" Property="BorderBrush" Value="#0F6CBD"/><Setter TargetName="B" Property="BorderThickness" Value="2"/><Setter TargetName="PART_ContentHost" Property="Margin" Value="5,4"/></Trigger></ControlTemplate.Triggers></ControlTemplate>
<Style TargetType="TextBox"><Setter Property="Template" Value="{StaticResource Box}"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="MinHeight" Value="34"/></Style>
<Style TargetType="PasswordBox"><Setter Property="Template" Value="{StaticResource Box}"/><Setter Property="VerticalContentAlignment" Value="Center"/><Setter Property="MinHeight" Value="34"/></Style>
<Style TargetType="ComboBox"><Setter Property="MinHeight" Value="34"/><Setter Property="Padding" Value="8,6"/><Setter Property="VerticalContentAlignment" Value="Center"/></Style>
<Style TargetType="CheckBox"><Setter Property="FocusVisualStyle" Value="{StaticResource Ring}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="CheckBox"><DockPanel Background="Transparent"><Border x:Name="B" Width="20" Height="20" CornerRadius="4" BorderBrush="#616161" BorderThickness="1" Background="White" VerticalAlignment="Top"><TextBlock x:Name="M" Text="&#xE73E;" FontFamily="Segoe MDL2 Assets" FontSize="12" Foreground="White" HorizontalAlignment="Center" VerticalAlignment="Center" Visibility="Collapsed"/></Border><ContentPresenter Margin="10,0,0,0"/></DockPanel>
<ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="B" Property="Background" Value="#0F6CBD"/><Setter TargetName="B" Property="BorderBrush" Value="#0F6CBD"/><Setter TargetName="M" Property="Visibility" Value="Visible"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
<Style TargetType="RadioButton"><Setter Property="FocusVisualStyle" Value="{StaticResource Ring}"/><Setter Property="Template"><Setter.Value><ControlTemplate TargetType="RadioButton"><Border x:Name="C" Background="White" BorderBrush="#E0E0E0" BorderThickness="1" CornerRadius="8" Padding="18,14"><DockPanel><Border x:Name="B" Width="20" Height="20" CornerRadius="10" BorderBrush="#616161" BorderThickness="1" Background="White" VerticalAlignment="Top" Margin="0,1,0,0"/><ContentPresenter Margin="12,0,0,0"/></DockPanel></Border>
<ControlTemplate.Triggers><Trigger Property="IsChecked" Value="True"><Setter TargetName="C" Property="Background" Value="#F5FAFF"/><Setter TargetName="C" Property="BorderBrush" Value="#0F6CBD"/><Setter TargetName="B" Property="BorderBrush" Value="#0F6CBD"/><Setter TargetName="B" Property="BorderThickness" Value="6"/></Trigger></ControlTemplate.Triggers></ControlTemplate></Setter.Value></Setter></Style>
</ResourceDictionary>
'@
#endregion

#region ---------------------------------------------------------------- Views
# Every view returns Body and the buttons on the left and on the right.
function Get-ProblemCard {
    if (-not @($script:S.Problems).Count) { return }
    Get-Card ("<TextBlock x:Name='problems' Text='$(X (T 'problemT'))' FontWeight='SemiBold'/>" + -join ($script:S.Problems | ForEach-Object { Get-Para $_ '#242424' })) -Edge '#F1BBBC' -Back '#FDF6F6'
}
function Get-NoteCard { if ($script:S.Note) { Get-Card "<TextBlock x:Name='note' Text='$(X $script:S.Note)' TextWrapping='Wrap'/>" -Edge '#B4D6FA' -Back '#EBF3FC' } }
function Get-Cancel { param([switch]$Off, [string]$Margin = '8,0,0,0') Get-Button (T 'cancel') 'cancel' -Off:$Off -Margin $Margin }
function Get-SourceView {
    $S = $script:S
    @{ Body = (Get-Heading (T 'sourceT') (T 'sourceU')) + (Get-Choice (T 'acmeT') (T 'acmeU') 'Mode:acme' ($S.Mode -eq 'acme')) + (Get-Choice (T 'pfxT') (T 'pfxU') 'Mode:pfx' ($S.Mode -eq 'pfx')) +
            $(if ($script:Package -and -not (Test-Path -LiteralPath $script:InstallDir)) { Get-Para ((T 'unpackHint') -f $script:InstallDir) -Margin '0,8,0,0' })
       Left = Get-Cancel -Margin '0'; Right = Get-Button (T 'next') 'next' -Main }
}
function Get-DiscoverView { @{ Body = Get-Busy (T 'discoverT') (T 'discoverU'); Left = Get-Cancel -Margin '0' } }
function Get-CheckView { @{ Body = Get-Busy (T 'checkT') (T 'checkU'); Left = Get-Cancel -Margin '0' } }
function Get-LoadView { @{ Body = Get-Busy (T 'loadT') (T 'loadU') } }
function Get-NamesView {
    $S = $script:S; $body = (Get-Heading (T 'namesT') (T $(if ($S.Names.Count) { 'namesU' } else { 'namesNone' }))) + (Get-ProblemCard) + (Get-NoteCard)
    for ($n = 0; $n -lt $S.Names.Count; $n++) { $x = $S.Names[$n]
        $sub = if ($x['Cover'] -and -not $x.On) { (T 'coveredBy') -f $x.Cover } else { Get-UseText $x.Use }
        $line = Get-Check $x.Name "Name:$n" $x.On $sub
        if ($x.Use -eq 'added') { $line = "<DockPanel><Border DockPanel.Dock='Right' VerticalAlignment='Top'>$(Get-Link -Text (T 'extraDel') -Action "delname:$n" -Margin '12,0,0,0')</Border>$line</DockPanel>" }
        $body += $line }
    $body += (Get-Input (T 'extraName') 'Extra' $S.Extra (T 'extraHint') -After (Get-Button (T 'extraAdd') 'addname')) + (Get-Input (T 'contact') 'Contact' $S.Contact)
    @{ Body = $body; Left = Get-Cancel -Margin '0'; Right = (Get-Button (T 'back') 'back') + (Get-Button (T 'next') 'next' -Main) }
}
function Get-DnsView {
    $S = $script:S; $direct = $S['Direct'] -eq 'login'; $busy = $S.Login.State -ne 'none'
    $body = Get-Heading (T $(if ($direct) { 'o_azure' } else { 'dnsT' })) $(if (-not $direct) { T 'dnsU' })
    $body += Get-ProblemCard
    if (-not $direct) {
        $body += (Get-Label (T 'provider')) + "<ComboBox x:Name='i_Provider' Tag='Provider' Width='420' HorizontalAlignment='Left' IsEnabled='$(-not $busy)' AutomationProperties.Name='$(X (T 'provider'))'>" +
            (-join ($script:Providers.Keys | ForEach-Object { "<ComboBoxItem Tag='$_' Content='$(X (T "p_$_"))' IsSelected='$($_ -eq $S.Provider)'/>" })) + '</ComboBox>'
        if ($S.Guess) { $body += Get-Para $(if (-not $S.Guess.Provider) { (T 'notGuessed') -f $S.Guess.Zone } elseif ($S.Guess.Provider -eq $S.Provider) { (T 'guessed') -f $S.Guess.Zone }) }
        $body += "<Border Height='18'/>"
    }
    $ready = $true
    if ($S.Provider -eq 'Azure') {
        $a = Get-AzureAccess; $ready = $a.State -eq 'ok' -and -not $busy
        $card = "<TextBlock Text='$(X (T 'azT'))' FontWeight='SemiBold' FontSize='15'/>" + (Get-Para (T 'azRoles'))
        switch ($S.Login.State) {
            'none' {
                if ($a.State -eq 'ok') { $card = (Get-Row 'ok' (T 'azReadyT') ((T 'azReadyU') -f $a.App, (Format-Date $a.Until)) '' 'login' (T 'azAgain') -Last) }
                else { $card += (Get-Para (T 'azCreates')) + (Get-Para (T 'azOther')) + $(if ($a.State -eq 'zone') { Get-Para ((T 'v_zone') -f $a.Name) '#BC4B09' }) + "<StackPanel Orientation='Horizontal' Margin='0,14,0,0'>$(Get-Button (T 'azStart') 'login' -Main -Margin '0')</StackPanel>" }
            }
            'start' { $card += Get-Para (T 'azPrepare') '#0F6CBD' '0,12,0,0' }
            'code' {
                $card += "<WrapPanel Margin='0,14,0,0'><Border Background='#F0F0F0' CornerRadius='4' Padding='16,4' Margin='0,0,8,8'><TextBlock x:Name='codeBox' Text='$(X $S.Login.Code)' FontFamily='Consolas' FontSize='22'/></Border>" +
                    (Get-Button (T $(if ($S.Login.Copied) { 'azCopied' } else { 'azCopy' })) 'copycode' -Margin '0,0,8,8') + (Get-Button (T 'azOpen') 'openpage' -Main -Margin '0,0,8,8') + '</WrapPanel>'
                $card += (Get-Para (Get-CodeTime) '#0F6CBD' '0,6,0,0' 'codeTime') + (Get-Para ((T 'azAnywhere') -f $S.Login.Url)) + (Get-Link (T 'azStop') 'stoplogin')
            }
            'working' { $card += Get-Para ((T 'azWorking') -f $S.Login.Who) '#0F6CBD' '0,12,0,0' }
        }
        $body += Get-Card $card
    } else {
        $stored = Test-StoredCredential
        $body += "<TextBlock Text='$(X ((T 'credT') -f (T "p_$($S.Provider)")))' FontWeight='SemiBold' FontSize='15'/>" + (Get-Para (T $(if ($stored) { 'credStored' } else { 'credU' })))
        foreach ($f in $script:Providers[$S.Provider].Fields) { $body += Get-Input $f.Label "Cred:$($f.Key)" "$($S.Cred[$f.Key])" -Secret:$f.Secure }
    }
    if ($direct) { return @{ Body = $body; Right = Get-Button (T 'back') 'overview' -Off:$busy } }
    @{ Body = $body; Left = (Get-Button (T 'advanced') 'advanced' -Margin '0' -Off:$busy) + (Get-Cancel -Off:$busy); Right = (Get-Button (T 'back') 'back' -Off:$busy) + (Get-Button (T 'next') 'next' -Main:$ready -Off:(-not $ready)) }
}
function Get-CodeTime { (T 'azWait') -f [math]::Max(0, [int][math]::Ceiling(($script:S.Login.Until - (Get-Date)).TotalMinutes)) }
function Update-CodeTime { $t = $script:Ui['codeTime']; if ($t) { $t.Text = Get-CodeTime } }
function Get-FileView {
    $S = $script:S
    @{ Body = (Get-Heading (T 'fileT') (T 'fileU')) + (Get-ProblemCard) + (Get-Input (T 'file') 'PfxFile' $S.PfxFile ((T 'fileHint') -f (Get-DropFolder)) -After (Get-Button (T 'browse') 'browse')) +
            (Get-Input (T 'filePw') 'PfxPw' '' (T $(if (Test-StoredPassword) { 'filePwStored' } else { 'filePwHint' })) -Secret)
       Left = (Get-Button (T 'advanced') 'advanced' -Margin '0') + (Get-Cancel); Right = (Get-Button (T 'back') 'back') + (Get-Button (T 'next') 'next' -Main) }
}
function Get-ServersView {
    $S = $script:S; $list = ''
    for ($n = 0; $n -lt $S.Servers.Count; $n++) { $x = $S.Servers[$n]
        $sub = if (-not $S.Discovered) { '' } elseif (-not $x.Found) { T 'srvConfig' } elseif ($x.Local) { T $(if ($x.Online) { 'srvLocal' } else { 'srvLocalOff' }) } else { T $(if ($x.Online) { 'srvOn' } else { 'srvOff' }) }
        $list += Get-Check $x.Name "Server:$n" $x.On $sub -Margin $(if ($n -eq $S.Servers.Count - 1) { '0' } else { '0,0,0,12' }) -Color $(if ($S.Discovered -and $x.On -and -not $x.Online) { '#BC4B09' } else { '#5C5C5C' }) }
    $off = @($S.Servers | Where-Object { -not $_.On } | ForEach-Object { $_.Name })
    $body = (Get-Heading (T 'serversT')) + (Get-ProblemCard) + (Get-Card $list) + $(if ($off.Count) { Get-Para ((T 'srvLeft') -f ($off -join ', ')) '#BC4B09' }) + (Get-Input (T 'to') 'To' $S.To (T 'toHint')) + (Get-MailNotePara)
    $color = @{ ok = '#107C10'; fail = '#C50F1F'; run = '#5C5C5C'; none = '#5C5C5C' }[$S.Mail.State]
    $body += "<StackPanel Orientation='Horizontal' Margin='0,14,0,0'>$(Get-Button (T 'testmail') 'testmail' -Margin '0' -Off:($S.Mail.State -eq 'run'))</StackPanel>"
    if ($S.Mail.State -ne 'none') { $body += Get-Para $S.Mail.Text $color '0,8,0,0' }
    $busy = $S.Mail.State -eq 'run'
    @{ Body = $body; Left = (Get-Button (T 'advanced') 'advanced' -Margin '0' -Off:$busy) + (Get-Cancel -Off:$busy); Right = (Get-Button (T 'back') 'back' -Off:$busy) + (Get-Button (T 'next') 'next' -Main -Off:$busy) }
}
function Get-MailNotePara {
    # Always there, so that it can appear while typing.
    $text = Get-MailNote
    (Get-Para $text '#BC4B09' -Name 'mailNote').Replace('<TextBlock ', "<TextBlock Visibility='$(if ($text) { 'Visible' } else { 'Collapsed' })' ")
}
function Update-MailNote { $t = $script:Ui['mailNote']; if ($t) { $t.Text = Get-MailNote; $t.Visibility = if ($t.Text) { 'Visible' } else { 'Collapsed' } } }
function Get-DoneSoFar {
    # What the assistant has already created before the first change in Exchange.
    $S = $script:S
    if ($S.Force -or $S.Configured) { return }
    $list = @($(if (Test-Path -LiteralPath $script:InstallDir) { T 'soFarProgram' }), $(if ($S.Mode -eq 'acme' -and $S.Provider -eq 'Azure' -and (Get-AzureAccess).State -eq 'ok') { T 'soFarAzure' }) | Where-Object { $_ })
    if ($list.Count) { ' ' + ((T 'planSoFar') -f ($list -join ', ')) }
}
function Get-OldRow {
    # The certificates that will be removed, and the servers whose list could not be read.
    $S = $script:S; $p = $S.Plan
    if (-not $S.RemoveOld) { return @{ Title = T 'planOldKeep'; Text = T 'planOldKeepU' } }
    if ($S.PlanState -eq 'run') { return @{ Title = T 'planOld'; Text = T 'planOldRead' } }
    if (-not $p) { return @{ Title = T 'planOldMany'; Text = T 'planOldErr' } }
    $old = @($p.Old | Where-Object { $_ })
    $text = @($old | ForEach-Object { (T 'planOldLine') -f $_.server, (Format-Date $_.until), (Get-IssuerName $_.issuer), $_.thumb.Substring([math]::Max(0, $_.thumb.Length - 8)) })
    $gone = @(Get-Field $p 'Unread' @() | Where-Object { $_ })
    if ($gone.Count) { $text += (T 'planOldGone') -f ($gone -join ', ') } elseif ($p.OldError) { $text += T 'planOldErr' }
    if ($text.Count) { return @{ Title = T $(if ($text.Count -gt 1 -or $p.OldError) { 'planOldMany' } else { 'planOld' }); Text = $text -join "`n" } }
    return @{ Title = T 'planOldNone'; Text = (T 'planOldNoneU') -f ($p.Subject -replace '^CN=', '' -replace ',.*$', '') }
}
function Test-PlanEmpty {
    # The engine found nothing to request and nothing to install.
    $p = $script:S.Plan
    return [bool]($p -and (Get-Field $p 'Need' '') -in 'current', 'file' -and -not @($p.Install | Where-Object { $_ }).Count)
}
function Get-PlanView {
    $S = $script:S; $p = $S.Plan; $busy = $S.PlanState -eq 'run'
    $names = @($S.Names | Where-Object { $_.On } | ForEach-Object { $_.Name })
    $servers = @($S.Servers | Where-Object { $_.On } | ForEach-Object { $_.Name })
    $rows = @(); $need = [string](Get-Field $p 'Need' ''); $none = Test-PlanEmpty
    if ($need -in 'current', 'file' -and -not $none) { $servers = @($p.Install | Where-Object { $_ }) }
    $gone = @(@($(if ($p) { Get-Field $p 'Unread' @() })) + @($S.Servers | Where-Object { $_.On -and $S.Discovered -and $_.Found -and -not $_.Online } | ForEach-Object { $_.Name }) | Where-Object { $_ } | Select-Object -Unique)
    if ($gone.Count -and -not $none) { $rows += @{ Level = 'warn'; Title = (T 'planGone') -f ($gone -join ', '); Text = T 'planGoneU' } }
    if ($S.Mode -eq 'pfx') {
        $rows += if ($p) { @{ Title = (T 'planFile') -f (Split-Path $p.File -Leaf); Text = (T 'planFileU') -f ($p.Subject -replace '^CN=', '' -replace ',.*$', ''), (Format-Date $p.NotAfter) } } else { @{ Title = (T 'planFile') -f (Split-Path "$($S.PfxFile)" -Leaf); Text = T 'planOldRead' } }
    } elseif ($busy) { $rows += @{ Title = T 'planCert'; Text = T 'planOldRead' } }
    elseif ($need -eq 'current' -and -not $none) { $rows += @{ Title = T 'planHave'; Text = (T 'planHaveU') -f (Format-Date $p.Until) } }
    elseif (-not $none) { $rows += @{ Title = T 'planGet'; Text = $names -join ', ' } }
    if ($none) {
        $until = if ($S.Mode -eq 'pfx') { $p.NotAfter } else { $p.Until }
        $rows += @{ Title = T 'planNone'; Text = (T 'planNoneU') -f (Format-Date $until), (@($p.Servers) -join ', ') }
        if (-not $S.Force) { $rows += @{ Title = T 'planSave'; Text = T 'planSaveU' } }
    } else {
        $svc = @($(if ($S.IIS) { 'IIS' }), $(if ($S.SMTP) { 'SMTP' }) | Where-Object { $_ }) -join ' + '
        $rows += @{ Title = (T 'planInstall') -f ($servers -join ', '); Text = (T $(if ($S.SMTP -and $S.Keep) { 'planInstallK' } else { 'planInstallU' })) -f $svc }
        $rows += if ($S.Connectors) { @{ Title = T 'planConn'; Text = T 'planConnU' } } else { @{ Title = T 'planConnKeep'; Text = T 'planOldKeepU' } }
        $rows += Get-OldRow
    }
    if (-not $S.Force) { $rows += if ($S.Mode -eq 'pfx') { @{ Title = T 'planTaskPfx'; Text = (T 'planTaskPfxU') -f (Format-Clock $S.TaskTime), (Get-DropFolder) } } else { @{ Title = T 'planTask'; Text = (T 'planTaskU') -f (Format-Clock $S.TaskTime) } } }
    foreach ($r in $rows) { if (-not $r['Level']) { $r.Level = 'open' }; $r.Value = ''; $r.Action = ''; $r.Label = '' }
    $go = if ($none -and -not $S.Force) { 'goSave' } elseif ($S.Mode -eq 'pfx') { 'goPfx' } elseif ($S.Force) { 'goForce' } else { 'go' }
    @{ Body = (Get-Heading (T 'planT') ((T 'planU') + (Get-DoneSoFar))) + (Get-Card (-join (Get-RowList $rows))) + $(if ($S.Mode -eq 'acme') { Get-Para (T 'rehearseHint') })
       Left = $(if (-not $S.Force) { (Get-Button (T 'advanced') 'advanced' -Margin '0' -Off:$busy) + (Get-Cancel) })
       Right = (Get-Button (T 'back') $(if ($S.Force) { 'overview' } else { 'back' }) -Off:$busy) + $(if ($S.Mode -eq 'acme') { Get-Button (T 'rehearse') 'rehearse' -Off:$busy }) + (Get-Button (T $go) 'go' -Main -Off:$busy) }
}
function Get-RunRow {
    foreach ($id in $script:S.Run.Items.Keys) { $i = $script:S.Run.Items[$id]
        @{ Id = $id; Level = $i.State; Title = $(if ($id -like 'srv:*') { $id.Substring(4) } else { T $i.Title }); Text = $(if ($i.Text) { T $i.Text }); Value = $i.Time; Action = ''; Label = '' } }
}
function Get-DetailText { ($script:DetailLines -join "`n") }
function Get-RunView {
    $title = @{ force = 'runForce'; retry = 'runRetry'; rehearse = 'runRehearse'; setup = 'running' }[$script:S.Run.Kind]
    @{ Body = (Get-Heading (T $title) (T 'runU')) + (Get-Card (-join (Get-RowList @(Get-RunRow)))) + (-join (Get-DetailBox 'details' 'detailsOff' (Get-DetailText))) }
}
function Get-DoneView {
    @{ Left = Get-Cancel -Margin '0'; Body = (Get-Heading (T 'doneT') (T 'doneU')) + (Get-Card (-join (Get-RowList @(Get-RunRow)))); Right = Get-Button (T 'doneBack') 'plan' -Main }
}
function Get-FailView {
    $S = $script:S; $run = if ($S.FailFrom -in 'run', 'rehearse') { $S.Run }
    $v = Get-FailureView $S.Fail.Kind $run
    $body = Get-Heading $v.Title $v.Sub
    if ($run) {
        $rows = @(foreach ($r in @(Get-RunRow)) {
            if ($r.Level -eq 'open') {
                # Connectors and old certificates come last, once every server is done.
                $bad = @($run.Items.Keys | Where-Object { $_ -like 'srv:*' -and $run.Items[$_].State -eq 'fail' } | ForEach-Object { $_.Substring(4) })
                if ($r.Id -ne 'finish' -or -not $bad.Count -or -not ($S.Connectors -or $S.RemoveOld)) { continue }
                $r.Level = 'warn'; $r.Text = (T 'finishLater') -f ($bad -join ', ')
            }
            if ($r.Id -like 'srv:*' -and $r.Level -eq 'fail') {
                $c = $S.Certs | Where-Object { $_.server -eq $r.Title } | Select-Object -First 1
                if ($c) { $r.Text += ' ' + ((T 'e_oldUntil') -f (Format-Date $c.until)) }
            }
            $r })
        if ($rows.Count) { $body += Get-Card (-join (Get-RowList $rows)) }
    }
    $steps = ''; $n = 0
    foreach ($line in $v.Steps) { $n++; $steps += Get-Para "$(if ($v.Steps.Count -gt 1) { "$n.  " })$line" }
    if ($v.Nightly) { $steps += Get-Para ((T 'nightly') -f $S.TaskTime) -Margin '0,10,0,0' }
    $body += Get-Card ("<TextBlock Text='$(X (T 'whatNow'))' FontWeight='SemiBold'/>" + $steps) '0,0,0,4' '#F1BBBC' '#FDF6F6'
    $body += -join (Get-DetailBox 'technical' 'technicalOff' ("$($S.Fail.Message)`n`n$(Get-DetailText)".Trim()))
    $left = Get-Button (T 'log') 'log' -Margin '0'
    $right = if ($S.FailFrom -in 'status', 'task') { Get-Button (T 'settings') 'settings' } elseif ($S.Configured -and $S.FailFrom -in 'run') { Get-Button (T 'later') 'overview' } elseif ($S.FailFrom -ne 'start' -and -not ($S.FailFrom -eq 'check' -and $v.Action -eq 'file')) { Get-Button (T 'back') 'failback' }
    if ($S.FailFrom -in 'discover', 'check', 'rehearse' -or ($S.FailFrom -eq 'login' -and $S['Direct'] -ne 'login')) { $left += Get-Cancel }
    if ($v.Action -and $S.FailFrom -ne 'start') { $right += Get-Button $v.Label $(if ($v.Action -eq 'retry') { 'retry' } else { "goto_$($v.Action)" }) -Main }
    @{ Body = $body; Left = $left; Right = $right }
}
function Get-OverviewView {
    $o = Get-Overview $script:S.Status; $S = $script:S
    $body = "<DockPanel Margin='0,0,0,20'>$(Get-Dot $o.Level 44)<StackPanel Margin='16,0,0,0'><TextBlock Text='$(X $o.Title)' FontSize='24' FontWeight='SemiBold' TextWrapping='Wrap'/>$(if ($o.Sub) { Get-Para $o.Sub -Margin '0' })</StackPanel></DockPanel>" + (Get-NoteCard)
    $all = @($o.Servers + $o.Rows)
    $bad = @($all | Where-Object { $_.Level -eq 'fail' }) + @($all | Where-Object { $_.Level -eq 'warn' })
    $servers = @($o.Servers | Where-Object { $_.Level -eq 'ok' }); $good = @($o.Rows | Where-Object { $_.Level -eq 'ok' })
    if ($bad.Count) {
        $red = @($bad | Where-Object { $_.Level -eq 'fail' }).Count
        $body += Get-Card (-join (Get-RowList $bad)) -Edge $(if ($red) { '#F1BBBC' } else { '#F4BFAB' }) -Back $(if ($red) { '#FDF6F6' } else { '#FDF6F3' })
    }
    if ($servers.Count) { $body += Get-Card (-join (Get-RowList $servers)) }
    if ($good.Count) { $body += Get-Card (-join (Get-RowList $good)) }
    $body += -join (Get-DetailBox 'certDetails' 'certDetailsOff' (Get-CertText $S.Status))
    $busy = $S.Mail.State -eq 'run'
    @{ Body = $body; Left = (Get-Button (T 'log') 'log' -Margin '0') + (Get-Button (T 'testmail') 'testmail' -Off:$busy) + (Get-Button (T 'refresh') 'refresh' -Off:$busy)
       Right = (Get-Button (T 'settings') 'settings' -Off:$busy) + (Get-Button (T $(if ($S.Mode -eq 'pfx') { 'newFile' } else { 'goForce' })) $(if ($S.Mode -eq 'pfx') { 'newfile' } else { 'force' }) -Main -Off:$busy) }
}
function Get-SettingsView {
    $S = $script:S; $live = -not $S.Advanced
    $sec = { param($key) "<TextBlock Text='$(X (T $key))' FontWeight='SemiBold' FontSize='16' Margin='0,24,0,8'/>" }
    $body = (Get-Heading (T $(if ($live) { 'setT' } else { 'advT' })) $(if (-not $live) { T 'advU' })) + (Get-ProblemCard)
    if ($live) { $body += Get-Card ("<DockPanel><Border DockPanel.Dock='Right'>$(Get-Button (T 'o_doWizard') 'wizard')</Border><TextBlock Text='$(X (T 'g_change'))' VerticalAlignment='Center' TextWrapping='Wrap'/></DockPanel>") }
    $body += (& $sec 'g_cert').Replace("0,24,0,8", "0,8,0,8")
    if ($live) { $body += Get-Para (T 'nextTime') -Margin '0,0,0,12' }
    $body += (Get-Check (T 'c_IIS') 'IIS' $S.IIS) + (Get-Check (T 'c_SMTP') 'SMTP' $S.SMTP) + (Get-Check (T 'c_Keep') 'Keep' $S.Keep (T 'c_KeepU')) + (Get-Check (T 'c_Connectors') 'Connectors' $S.Connectors) + (Get-Check (T 'c_RemoveOld') 'RemoveOld' $S.RemoveOld)
    $body += & $sec 'g_mail'
    if ($live) { $body += (Get-Input (T 'to') 'To' $S.To (T 'toHint')) + (Get-MailNotePara) }
    $body += (Get-Input (T 'from') 'From' $(if ($S.From) { $S.From } else { Get-Sender })) + (Get-Input (T 'smtpServer') 'SmtpServer' $S.SmtpServer) + (Get-Input (T 'port') 'Port' $S.Port -Width 90)
    $body += (Get-Check (T 'c_Ssl') 'Ssl' $S.Ssl -Margin '0,14,0,0') + (Get-Input (T 'warnDays') 'WarnDays' $S.WarnDays $(if ($S.Mode -eq 'acme') { T 'warnDaysHint' }) -Width 90) + $(if ($S.Mode -eq 'acme' -and $S.WarnDays -match '^\s*\d{1,3}\s*$' -and [int]$S.WarnDays -gt 25) { Get-Para ((T 'warnDaysHigh') -f $S.WarnDays.Trim()) '#BC4B09' }) + (Get-Check (T 'c_Success') 'Success' $S.Success -Margin '0,14,0,0')
    if ($live) { $body += (& $sec 'g_hints') + (Get-Input (T 'ignore') 'Ignore' $S.Ignore (T 'ignoreHint')) + $(if ($S.Mode -eq 'acme') { Get-Check (T 'c_Others') 'Others' $S.Others -Margin '0,14,0,0' }) }
    $body += (& $sec 'g_task') + (Get-Input (T 'taskTime') 'TaskTime' $S.TaskTime -Width 90)
    if ($live -and $S.Status -and $S.Status.task.state -ne 'none') { $body += Get-Link (T 'taskOff') 'taskoff' }
    if ($S.Mode -eq 'acme' -and $S.Provider -eq 'Azure' -and -not $live) { $body += (& $sec 'g_azure') + (Get-Input (T 'subscription') 'Subscription' $S.Subscription (T 'subscriptionU')) + (Get-Input (T 'appName') 'AppName' $S.AppName) }
    if (-not $S.Configured -or $S.Mode -eq 'pfx') { $body += & $sec 'g_folders' }
    if (-not $S.Configured) { $body += Get-Input (T 'home') 'Home' $S.Home }
    if ($S.Mode -eq 'pfx') { $body += Get-Input (T 'drop') 'Drop' $(if ($S.Drop) { $S.Drop } else { Get-DropFolder }) }
    @{ Body = $body; Right = (Get-Button (T 'cancel') 'setcancel') + (Get-Button (T $(if ($live) { 'save' } else { 'apply' })) 'setsave' -Main) }
}

function Get-StepBar {
    $S = $script:S; $steps = @(Get-StepList)
    $at = switch ($S.View) { 'discover' { 0 } 'check' { [array]::IndexOf($steps, 'file') } 'fail' { [array]::IndexOf($steps, $(switch ($S.FailFrom) { 'discover' { 'source' } 'login' { 'dns' } 'check' { 'file' } 'rehearse' { 'plan' } default { 'run' } })) } 'done' { [array]::IndexOf($steps, 'plan') } 'settings' { [array]::IndexOf($steps, $S.Return) } default { [array]::IndexOf($steps, $S.View) } }
    $x = ''
    for ($n = 0; $n -lt $steps.Count; $n++) {
        $now = $n -eq $at; $done = $n -lt $at
        $x += "<DockPanel Margin='0,0,0,20'><Border Width='26' Height='26' CornerRadius='13' VerticalAlignment='Top' Background='$(if ($now) { '#0F6CBD' } elseif ($done) { '#107C10' } else { '#E6E6E6' })'><TextBlock $(if ($done) { "Text='&#xE73E;' FontFamily='Segoe MDL2 Assets' FontSize='12'" } else { "Text='$($n + 1)'" }) Foreground='$(if ($now -or $done) { 'White' } else { '#5C5C5C' })' HorizontalAlignment='Center' VerticalAlignment='Center'/></Border><TextBlock Text='$(X (T "s_$($steps[$n])"))' Margin='12,3,0,0' TextWrapping='Wrap' FontWeight='$(if ($now) { 'SemiBold' } else { 'Normal' })' Foreground='$(if ($now -or $done) { '#242424' } else { '#616161' })'/></DockPanel>"
    }
    "<Border DockPanel.Dock='Left' Width='216' Background='#FAFAFA' BorderBrush='#E5E5E5' BorderThickness='0,0,1,0'><DockPanel Margin='20,28,12,14' LastChildFill='False'><StackPanel DockPanel.Dock='Top'>$x</StackPanel><Border DockPanel.Dock='Bottom'>$(Get-Link (T 'otherLang') 'lang' '0')</Border></DockPanel></Border>"
}
function Test-StepView {
    # Wizard pages carry the steps on the left, the overview and its pages do not.
    $S = $script:S
    if ($S.View -in 'overview', 'load' -or $S.Force -or $S['Direct'] -eq 'login') { return $false }
    if ($S.View -eq 'settings') { return $S.Advanced }
    return -not ($S.View -eq 'fail' -and $S.FailFrom -in 'status', 'task', 'start')
}

$script:Ui = @{}
function Get-ElementList {
    param($Root)
    $Root
    foreach ($c in [Windows.LogicalTreeHelper]::GetChildren($Root)) { if ($c -is [Windows.DependencyObject]) { Get-ElementList $c } }
}

function Show-View {
    <# Builds the current page. Focus, caret and scroll position stay when it is the same page. #>
    $S = $script:S; $keep = $null
    if ($script:Ui['view'] -eq $S.View) {
        $f = [Windows.Input.FocusManager]::GetFocusedElement($script:Win)
        $keep = @{ Name = $(if ($f -is [Windows.FrameworkElement]) { $f.Name }); Caret = $(if ($f -is [Windows.Controls.TextBox]) { $f.CaretIndex }); Scroll = $(if ($script:Ui['scroll']) { $script:Ui['scroll'].VerticalOffset }) }
    }
    $v = & "Get-$($S.View)View"
    $bar = if (Test-StepView) { Get-StepBar } else { '' }
    $left = "$($v['Left'])"; if (-not $bar) { $left = (Get-Link (T 'otherLang') 'lang' '0,0,18,0').Replace("HorizontalAlignment='Left'", "VerticalAlignment='Center'") + $left }
    $xaml = "<DockPanel xmlns='http://schemas.microsoft.com/winfx/2006/xaml/presentation' xmlns:x='http://schemas.microsoft.com/winfx/2006/xaml' Background='White'>$bar" +
        "<Border DockPanel.Dock='Bottom' BorderBrush='#E5E5E5' BorderThickness='0,1,0,0' Background='#FAFAFA' Padding='28,14' MinHeight='65'><DockPanel LastChildFill='False'><StackPanel Orientation='Horizontal'>$left</StackPanel><StackPanel DockPanel.Dock='Right' Orientation='Horizontal'>$($v['Right'] -join '')</StackPanel></DockPanel></Border>" +
        "<ScrollViewer x:Name='scroll' VerticalScrollBarVisibility='Auto' Focusable='False'><StackPanel Margin='32,26,32,20' MaxWidth='760' HorizontalAlignment='Stretch'>$($v.Body -join '')</StackPanel></ScrollViewer></DockPanel>"
    $root = [Windows.Markup.XamlReader]::Parse($xaml)
    $script:Ui = @{ view = $S.View; quiet = $true }
    foreach ($e in @(Get-ElementList $root)) {
        if ($e -isnot [Windows.FrameworkElement]) { continue }
        if ($e.Name) { $script:Ui[$e.Name] = $e }
        if (-not $e.Tag) { continue }
        if ($e -is [Windows.Controls.Button]) { $e.Add_Click({ Invoke-Action "$($this.Tag)" }) }
        elseif ($e -is [Windows.Controls.TextBox]) { $e.Add_TextChanged({ Set-Input "$($this.Tag)" $this.Text }) }
        elseif ($e -is [Windows.Controls.PasswordBox]) {
            $e.Password = "$(if ($e.Tag -eq 'PfxPw') { $S.PfxPw } else { $S.Cred[$e.Tag.Substring(5)] })"
            $e.Add_PasswordChanged({ Set-Input "$($this.Tag)" $this.Password })
        }
        elseif ($e -is [Windows.Controls.RadioButton]) { $e.Add_Checked({ Set-Input "$($this.Tag)" $true }) }
        elseif ($e -is [Windows.Controls.CheckBox]) {
            # Not Click: a screen reader or a script switches the box without it.
            $e.Add_Checked({ Set-Input "$($this.Tag)" $true }); $e.Add_Unchecked({ Set-Input "$($this.Tag)" $false })
        }
        elseif ($e -is [Windows.Controls.ComboBox]) { $e.Add_SelectionChanged({ Set-Input "$($this.Tag)" "$($this.SelectedItem.Tag)" }) }
    }
    $script:Win.Content = $root
    $script:Ui.quiet = $false
    if ($keep) {
        if ($keep.Scroll) { $script:Ui['scroll'].ScrollToVerticalOffset($keep.Scroll) }
        if ($keep.Name -and $script:Ui[$keep.Name]) { $null = $script:Ui[$keep.Name].Focus(); if ($null -ne $keep.Caret) { $script:Ui[$keep.Name].CaretIndex = $keep.Caret } }
    }
    if ($script:Ui['detailBox'] -and $S.View -eq 'run') { $script:Ui['detailBox'].ScrollToEnd() }
}
#endregion

#region ---------------------------------------------------------------- Actions
function Confirm-Question {
    param([string]$Title, [string]$Text)
    # No is the default: an accidental Enter changes nothing.
    [Windows.MessageBox]::Show($script:Win, $Text, $Title, 'YesNo', 'Warning', 'No') -eq 'Yes'
}

function Read-SaveChoice {
    # save, discard or stay. Staying is the default.
    switch ("$([Windows.MessageBox]::Show($script:Win, (T 'unsavedQ'), (T 'unsavedT'), 'YesNoCancel', 'Question', 'Cancel'))") { 'Yes' { 'save' } 'No' { 'discard' } default { 'stay' } }
}
function Close-Window { $script:Win.Close() }

function Show-Unexpected {
    # An error in the window itself becomes an error page instead of ending the program.
    param($Err)
    $script:S.Fail = @{ Kind = 'other'; Message = $Err.Exception.Message }
    Add-Detail "$($Err.Exception.Message) $($Err.InvocationInfo.PositionMessage)"
    if (-not $script:S.FailFrom -or $script:S.View -ne 'fail') { $script:S.FailFrom = Get-FailOrigin }
    $script:S.View = 'fail'
    try { Show-View } catch { [void][Windows.MessageBox]::Show($Err.Exception.Message, 'AcmeExchange', 'OK', 'Error') }
}
function Get-FailOrigin {
    switch ($script:S.View) { 'overview' { 'status' } 'load' { 'status' } 'run' { 'run' } 'dns' { 'login' } 'check' { 'check' } 'plan' { 'rehearse' } default { 'discover' } }
}

function Set-Input {
    param([string]$Key, $Value)
    if ($script:Ui['quiet']) { return }
    $S = $script:S; $a, $b = $Key.Split(':', 2)
    switch ($a) {
        'Mode'     { $S.Mode = $b }
        'Name'     { $S.Names[[int]$b].On = $Value }
        'Server'   { $S.Servers[[int]$b].On = $Value; Show-View }
        'Cred'     { $S.Cred[$b] = $Value }
        'Provider' { if ($Value -and $Value -ne $S.Provider) { $S.Provider = $Value; $S.Problems = @(); Show-View } }
        'To'       { $S.To = $Value; if ($S.Mail.State -ne 'run') { $S.Mail = @{ State = 'none' } }; Update-MailNote }
        default    { $S[$a] = $Value }
    }
}

function Set-Page {
    param([string]$View)
    $script:S.View = $View; $script:S.Problems = @()
}

function Show-Failure {
    param([string]$From)
    if (-not $script:S.Fail) { $script:S.Fail = @{ Kind = 'other'; Message = '' } }
    $script:S.FailFrom = $From; Set-Page 'fail'
}

function Start-Status {
    Set-Page 'load'; $S = $script:S; $S.Force = $false; $S.Direct = ''; $S.Status = $null; $S.Login = @{ State = 'none' }
    Start-EngineQueue @{ Args = @('-Status') } { param($ok) if ($ok -and $script:S.Status) { Set-Page 'overview' } else { Show-Failure 'status' } }
}
function Start-Discover {
    Set-Page 'discover'
    Start-EngineQueue @{ Args = @('-Discover') } { param($ok) if ($ok -and $script:S.Discovered) { Set-Page (@(Get-StepList)[1]) } else { Show-Failure 'discover' } }
}
function Start-Login {
    $S = $script:S
    if ((Get-AzureAccess).State -eq 'zone' -and -not $S.Undo) { $S.Subscription = '' }      # the new zone may be in another subscription
    Save-Draft
    $S.Login = @{ State = 'start' }; $S.Problems = @()
    Start-EngineQueue @{ Args = @('-Setup', '-DnsOnly'); Config = (Get-DraftPath) } {
        param($ok)
        $script:S.Login = @{ State = 'none' }
        if (-not $ok) { Show-Failure 'login'; return }
        $az = Get-Field (Read-ConfigFile (Get-DraftPath)) 'Azure'
        $script:S.Subscription = [string]$az.SubscriptionId; $script:S.AppName = [string]$az.AppDisplayName
        if ($script:S.Direct -eq 'login') { Sync-AzureLogin -All; Remove-Draft; Start-Status } else { Sync-AzureLogin }
    }
}
function Stop-Login {
    # Only while the engine waits for the sign-in: until then it has not created anything.
    if (-not $script:Job -or $script:S.Login.State -ne 'code') { return }
    Stop-Engine
    $script:S.Login = @{ State = 'none' }
}
function Get-PfxArgument { $f = $script:S.PfxFile.Trim().Trim('"'); if ($f) { '-PfxPath'; "`"$f`"" } }
function Start-FileCheck {
    Save-Draft; Set-Page 'check'; $script:S.Plan = $null
    $step = @()
    if ($script:S.PfxPw) { $step += @{ Args = @('-SetPfxPassword'); Config = (Get-DraftPath); Password = $true } }
    $step += @{ Args = @('-ImportPfx', '-PlanOnly') + @(Get-PfxArgument); Config = (Get-DraftPath) }
    Start-EngineQueue $step { param($ok) if ($ok) { Set-Page 'servers' } else { Show-Failure 'check' } }
}
function Start-Plan {
    <# Shows the page at once; the old certificates follow as soon as Exchange has named them. #>
    $S = $script:S; Set-Page 'plan'; $S.Plan = $null; $S.PlanState = 'run'
    $mode = if ($S.Mode -eq 'pfx') { @('-ImportPfx', '-PlanOnly') + @(Get-PfxArgument) } else { @($(if ($S.Force) { '-ForceRenew' } else { '-Renew' }), '-PlanOnly') }
    if (-not $S.Force) { Save-Draft }
    Start-EngineQueue @{ Args = $mode; Config = $(if (-not $S.Force) { Get-DraftPath }) } {
        param($ok)
        $script:S.PlanState = 'none'
        if (-not $ok -and $script:S.Mode -eq 'pfx') { Show-Failure 'check' }
    }
}
function Start-Rehearsal {
    $S = $script:S; $config = $(if (-not $S.Force) { Save-Draft; Get-DraftPath })
    New-Run 'rehearse'; Set-RunItem 'dns' 'run'; Set-Page 'run'
    $step = @(); if ($S.Provider -ne 'Azure') { $step += @{ Args = @('-Setup', '-DnsOnly'); Config = $config } }
    # -ForceRenew: a second rehearsal has to check the DNS again instead of finding the first certificate.
    $step += @{ Args = @('-ForceRenew', '-Staging'); Config = $config; Secrets = $true }
    Start-EngineQueue $step { param($ok) if ($ok) { Set-Page 'done' } else { Show-Failure 'rehearse' } }
}
function Start-Install {
    <# The only place that changes the servers. #>
    param([string]$Kind)
    $S = $script:S
    if ($Kind -eq 'setup') { Complete-Draft; $S.Configured = $true }
    New-Run $Kind; Set-Page 'run'
    $step = @()
    if ($S.Mode -eq 'pfx') {
        Set-RunItem 'file' 'run'
        if ($S.PfxPw) { $step += @{ Args = @('-SetPfxPassword'); Password = $true } }
        $step += @{ Args = @('-ImportPfx') + @(Get-PfxArgument) }
    } else {
        Set-RunItem 'dns' 'run'
        if ($S.Provider -ne 'Azure' -and $Kind -ne 'force') { $step += @{ Args = @('-Setup', '-DnsOnly') } }
        $step += @{ Args = @($(if ($Kind -eq 'force') { '-ForceRenew' } else { '-Renew' })); Secrets = $true }
    }
    if ($Kind -ne 'force') { $step += @{ Args = @('-InstallTask'); AfterServer = $true; Item = 'task' } }
    Start-EngineQueue $step {
        param($ok)
        if (-not $ok) { Show-Failure 'run'; return }
        $S = $script:S; $S.PfxPw = ''; $S.PfxFile = ''
        foreach ($f in $script:Providers[$S.Provider].Fields) { if ($f.Secure) { $S.Cred[$f.Key] = '' } }
        Start-Status
    }
}
function Restart-Failed {
    $S = $script:S
    switch ($S.FailFrom) {
        'discover' { Start-Discover } 'login' { Set-Page 'dns' } 'check' { Start-FileCheck } 'rehearse' { Start-Rehearsal }
        'task'     { Start-Task '-InstallTask' }
        'run'      { # a new certificate is only requested again if none was issued
            $again = $S.Run.Kind -eq 'force' -and $S.Run.Items['validate'].State -ne 'ok'
            Start-Install $(if ($again) { 'force' } else { 'retry' }) }
        default    { Start-Status }
    }
}
function Start-Task {
    param([string]$Mode, [scriptblock]$Then = { Start-Status })
    Set-Page 'load'; $script:S.Then = $Then
    Start-EngineQueue @{ Args = @($Mode) } { param($ok) if ($ok) { & $script:S.Then } else { Show-Failure 'task' } }
}
function Start-TestMail {
    $S = $script:S; $view = $S.View; $S.Problems = @()
    if (-not @(Split-List $S.To).Count) { if ($view -eq 'overview') { Open-Settings } else { $S.Problems = @(T 'v_toNeeded') }; return }
    $S.Problems = @(Get-MailProblem); if ($S.Problems.Count) { return }
    if ($view -ne 'overview') { Save-Draft }
    $S.Mail = @{ State = 'run'; Text = T 'mailRun'; Key = Get-MailKey }
    Start-EngineQueue @{ Args = @('-TestMail'); Config = $(if ($view -ne 'overview') { Get-DraftPath }) } {
        param($ok)
        $S = $script:S
        if ($S.Mail.State -eq 'run') { $S.Mail = @{ State = 'fail'; Text = (T 'mailFail') -f $(if ($S.Fail) { $S.Fail.Message }) } }
        if ($S.Mail.State -eq 'ok') { Save-WindowValue }
    }
}
function Save-WindowValue {
    # Language and last test mail: only these two, only if there is a configuration.
    $live = Read-ConfigFile $ConfigPath
    if (-not $live) { return }
    $live | Add-Member -NotePropertyName Ui -NotePropertyValue ([pscustomobject]@{ Language = $script:S.Lang; MailTested = $script:S.MailTested; MailTestedFor = $script:S.MailTestedFor }) -Force
    Write-ConfigFile $live $ConfigPath
}

$script:SettingKeys = 'IIS', 'SMTP', 'Keep', 'Connectors', 'RemoveOld', 'To', 'From', 'SmtpServer', 'Port', 'Ssl', 'WarnDays', 'Success', 'Ignore', 'Others', 'TaskTime', 'Subscription', 'AppName', 'Home', 'Drop'
function Open-Settings {
    param([switch]$Advanced)
    $S = $script:S; $S.Return = $S.View; $S.Advanced = [bool]$Advanced; $S.Undo = @{}
    foreach ($k in $script:SettingKeys) { $S.Undo[$k] = $S[$k] }
    Set-Page 'settings'
}
function Undo-Setting { $S = $script:S; foreach ($k in $script:SettingKeys) { $S[$k] = $S.Undo[$k] } }
function Test-Setting {
    # True if the values can be used. Otherwise the page says what is wrong.
    $S = $script:S; $S.TaskTime = Format-Clock $S.TaskTime; $S.To = @(Split-List $S.To) -join ', '
    $S.Problems = @(Get-StepProblem 'settings')
    return (-not $S.Problems.Count)
}
function Exit-Settings {
    <# Before another page replaces the settings: asks if something was changed. False means stay.
       Sets NewTime if the task has to be created again. #>
    $S = $script:S; $S.NewTime = $false
    if ($S.View -ne 'settings' -or $S.Advanced) { return $true }
    if (@($script:SettingKeys | Where-Object { "$($S[$_])" -cne "$($S.Undo[$_])" }).Count) {
        switch (Read-SaveChoice) {
            'stay' { return $false }
            'discard' { Undo-Setting }
            default {
                if (-not (Test-Setting)) { return $false }
                $S.NewTime = $S.Undo.TaskTime -ne $S.TaskTime -and $S.Status -and $S.Status.task.state -ne 'none'
                Write-ConfigFile (ConvertTo-Config (Read-ConfigFile $ConfigPath)) $ConfigPath
            }
        }
    }
    $S.Undo = $null
    return $true
}
function Close-Settings {
    param([switch]$Save)
    $S = $script:S
    if (-not $Save) { Undo-Setting } elseif (-not (Test-Setting)) { return }
    $time = $S.Undo.TaskTime -ne $S.TaskTime; $S.Undo = $null
    # A test mail proves nothing about another mail server.
    if ($S.Mail.State -in 'ok', 'fail' -and $S.Mail['Key'] -ne (Get-MailKey)) { $S.Mail = @{ State = 'none' } }
    if ($S.Advanced) { if ($Save -and $S.Return -eq 'plan') { Start-Plan } else { Set-Page $S.Return }; return }
    if ($Save) {
        Write-ConfigFile (ConvertTo-Config (Read-ConfigFile $ConfigPath)) $ConfigPath
        if ($time -and $S.Status -and $S.Status.task.state -ne 'none') { Start-Task '-InstallTask'; return }
    }
    if ($Save -or -not $S.Status) { Start-Status } else { Set-Page 'overview' }
}

function Open-Wizard {
    param([string]$View, [string]$Direct = '')
    $S = $script:S; Remove-Draft
    Import-Config (Read-ConfigFile $ConfigPath)
    $S.Discovered = $false; $S.Force = $false; $S.Direct = $Direct; $S.PfxFile = ''; $S.PfxPw = ''; $S.Login = @{ State = 'none' }; $S.Mail = @{ State = 'none' }
    if ($View -eq 'file') { $S.Mode = 'pfx' }
    Set-Page $View
}

function Move-Next {
    $S = $script:S; $steps = @(Get-StepList)
    $S.Problems = @(Get-StepProblem $S.View)
    if ($S.Problems.Count) { return }
    if ($S.View -eq 'names' -and (Set-CoverNote)) { return }      # the page says what was cleared, the next click goes on
    switch ($S.View) {
        'source'  { if ($S.Discovered) { Set-Page $steps[1] } else { Start-Discover } }
        'names'   { Update-Ignore; Set-Page 'dns' }
        'dns'     { Set-Page 'servers' }
        'file'    { Start-FileCheck }
        'servers' { if (@(Split-List $S.To).Count -or (Confirm-Question (T 'nothingMailT') (T 'nothingMailU'))) { Start-Plan } }
    }
}

function Get-MoveNote {
    <# After the task was moved: may the folder it started from go? Not if settings or files are in it. #>
    $S = $script:S
    if (-not $S.Status -or $S.Status.task.state -ne 'other') { return '' }
    $old = (Split-Path $S.Status.task.path -Parent).TrimEnd('\')
    $inside = @($ConfigPath, (Get-StoreFolder), (Get-DropFolder) | Where-Object { "$($_.TrimEnd('\'))\".StartsWith("$old\", [StringComparison]::OrdinalIgnoreCase) })
    return (T $(if ($inside.Count) { 'movedKeep' } else { 'moved' })) -f $script:InstallDir, $old
}
function Get-CloseQuestion {
    # What is lost if the window closes now.
    $S = $script:S; $text = T 'closeQ'; $task = if ($S.Run) { $S.Run.Items['task'] }
    $there = $S.Status -and $S.Status.task.state -eq 'ok'
    if ($S.View -eq 'run' -and $task -and $task.State -eq 'open' -and -not $there) { $text += ' ' + (T 'closeTask') }
    return "$text $(T 'closeAsk')"
}

function Open-Log {
    $dir = Join-Path (Get-StoreFolder) 'logs'; $file = Join-Path $dir "acme-$(Get-Date -Format 'yyyyMM').log"
    $what = if (Test-Path -LiteralPath $file) { "/select,`"$file`"" } elseif (Test-Path -LiteralPath $dir) { "`"$dir`"" }
    if ($what) { Start-Process explorer.exe $what } else { $script:S.Details = $true }
}

function Invoke-Action {
    param([string]$Name)
    $S = $script:S; $Name, $which = $Name.Split(':', 2)
    if ($Name -notin 'details', 'lang', 'log') { $S.Note = '' }
    try {
        switch ($Name) {
            'next'      { Move-Next }
            'back'      { $steps = @(Get-StepList); Set-Page $steps[[math]::Max(0, [array]::IndexOf($steps, $S.View) - 1)] }
            'addname'   { $S.Problems = @(Add-ExtraName | ForEach-Object { (T 'v_name') -f $_ }); $null = Set-CoverNote }
            'delname'   { $S.Names = @(for ($n = 0; $n -lt $S.Names.Count; $n++) { if ($n -ne [int]$which) { $S.Names[$n] } }); $null = Update-Cover }
            'cancel'    {
                Stop-Engine; $S.PlanState = 'none'
                if ($S.Configured) { Open-Wizard 'source'; Start-Status } else { Close-Window; return }
            }
            'login'     { if ($S.View -eq 'overview') { Open-Wizard 'dns' 'login' }; Start-Login }
            'stoplogin' { Stop-Login }
            'copycode'  { [Windows.Clipboard]::SetText($S.Login.Code); $S.Login.Copied = $true }
            'openpage'  { Start-Process "$($S.Login.Url)" }
            'browse'    {
                $dlg = New-Object Microsoft.Win32.OpenFileDialog
                $dlg.Filter = "$(T 'pfxFilter')|*.pfx;*.p12"
                if ($dlg.ShowDialog($script:Win)) { $S.PfxFile = $dlg.FileName }
            }
            'testmail'  { Start-TestMail }
            'advanced'  { Open-Settings -Advanced }
            'settings'  { Open-Settings }
            'setcancel' { Close-Settings }
            'setsave'   { Close-Settings -Save }
            'plan'      { Start-Plan }
            'rehearse'  { Start-Rehearsal }
            'go'        { Start-Install $(if ($S.Force) { 'force' } else { 'setup' }) }
            'retry'     { Restart-Failed }
            'failback'  { if ($S.FailFrom -in 'run', 'rehearse') { Start-Plan } else { Set-Page @{ discover = 'source'; login = 'dns'; check = 'file' }[$S.FailFrom] } }
            'goto_login' { if (-not $S.Configured -or $S.View -eq 'fail' -and $S.FailFrom -in 'login', 'rehearse') { Set-Page 'dns' } else { Open-Wizard 'dns' 'login' }; Start-Login }
            'goto_names' { $S.Force = $false; Set-Page 'names' }
            'goto_dns'  { $S.Force = $false; Set-Page 'dns' }
            'goto_file' { $S.Force = $false; Set-Page 'file' }
            'overview'  { Start-Status }
            'refresh'   { $S.Mail = @{ State = 'none' }; Start-Status }
            'task'      { $S.Note = Get-MoveNote; Start-Task '-InstallTask' }
            'repair'    { Start-Install 'retry' }
            'taskoff'   { if ((Confirm-Question (T 'taskOff') (T 'taskOffQ')) -and (Exit-Settings)) { Start-Task '-RemoveTask' } }
            'wizard'    { if (Exit-Settings) { if ($S.NewTime) { Start-Task '-InstallTask' { Open-Wizard 'source' } } else { Open-Wizard 'source' } } }
            'newfile'   { Open-Wizard 'file' }
            'force'     { $S.Force = $true; Start-Plan }
            'details'   { $S.Details = -not $S.Details }
            'log'       { Open-Log }
            'lang'      { $S.Lang = if ($S.Lang -eq 'en') { 'de' } else { 'en' }; $S.Problems = @(); Save-WindowValue }
            default     { throw "Unknown action: $Name" }
        }
        Show-View
    } catch { Show-Unexpected $_ }
}
#endregion

#region ---------------------------------------------------------------- Start
if (-not $ConfigPath) { $ConfigPath = Find-ConfigPath }
New-State
$script:Win = New-Object Windows.Window
$script:Win.Title = "AcmeExchange $script:Version"
$script:Win.Width = 940; $script:Win.Height = 720; $script:Win.MinWidth = 820; $script:Win.MinHeight = 480
$area = [Windows.SystemParameters]::WorkArea
if ($area.Height -gt 480) { $script:Win.Height = [math]::Min(720, $area.Height) }
$script:Win.WindowStartupLocation = 'CenterScreen'
$script:Win.FontFamily = 'Segoe UI'; $script:Win.FontSize = 14
$script:Win.Foreground = [Windows.Media.BrushConverter]::new().ConvertFromString('#242424')
$script:Win.UseLayoutRounding = $true; $script:Win.Background = 'White'
$script:Win.Resources.MergedDictionaries.Add([Windows.Markup.XamlReader]::Parse($script:Styles))
$script:Win.Add_Closing({
    if (-not $script:Job) { return }
    if ($script:S.Login.State -eq 'code') { Stop-Login; return }
    if ($script:Job.ReadOnly) { Stop-Engine; return }
    # The run goes on while the question is open. If it has ended by then, the answer no longer fits: show the result.
    $job = $script:Job; $close = Confirm-Question (T 'closeT') (Get-CloseQuestion)
    if (-not $close -or -not [object]::ReferenceEquals($job, $script:Job)) { $_.Cancel = $true }
})

function Initialize-Window {
    <# First page: the overview if there is a configuration, else the assistant. #>
    try {
        $live = Read-ConfigFile $ConfigPath
        if ($live) { Import-Config $live; $script:S.Configured = $true; Start-Status }
        else {
            $draft = try { Read-ConfigFile (Get-DraftPath) } catch { $null }
            if ($draft) { Import-Config $draft }
        }
        Show-View
    } catch { $script:S.Fail = @{ Kind = 'other'; Message = $_.Exception.Message }; $script:S.FailFrom = 'start'; $script:S.View = 'fail'; $script:S.Details = $true; Show-View }
}

function Close-Program {
    # A process that still runs needs the folder and its files.
    if ($script:Job) { return }
    try {
        if (Test-Path -LiteralPath (Get-DraftPasswordPath)) { Remove-Item -LiteralPath (Get-DraftPasswordPath) -Force }
        if ($script:S.Configured) { Remove-Draft }
        if ($script:Package) { Remove-UnusedProgram }
    } catch { }
}

# After the first drawing, so that the window is there while the engine is unpacked. ContentRendered would never
# come in a session without a display.
$script:Win.Add_Loaded({ $null = $script:Win.Dispatcher.BeginInvoke([Windows.Threading.DispatcherPriority]::Background, [action]{ Initialize-Window }) })
if ($SelfTest) { return }
$iconBytes = if ($script:Package) { Read-PackageFile -Package $script:Package -Name 'icon.ico' } elseif ($PSScriptRoot -and (Test-Path -LiteralPath (Join-Path $PSScriptRoot 'icon.ico'))) { , [IO.File]::ReadAllBytes((Join-Path $PSScriptRoot 'icon.ico')) }
if ($iconBytes) { $script:Win.Icon = [Windows.Media.Imaging.BitmapFrame]::Create((New-Object IO.MemoryStream (, [byte[]]$iconBytes)), 'None', 'OnLoad') }
$null = $script:Win.ShowDialog()
Close-Program
#endregion
