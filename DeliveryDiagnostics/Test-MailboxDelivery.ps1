<#
.SYNOPSIS
    Diagnose für "SMTP delivery to mailbox schlägt fehl / socket error", wenn es nur mit
    Datenbanken auf einem bestimmten Server auftritt. Vergleicht den kaputten Server mit dem
    funktionierenden - rein lesend, ändert nichts.

.DESCRIPTION
    Zustellweg in Exchange 2013+: Transportdienst -> SMTP an Port 475 (Mailbox Transport
    Delivery) DES SERVERS MIT DER AKTIVEN DATENBANKKOPIE. Diese Verbindung ist per
    X-ANONYMOUSTLS verschlüsselt und benutzt das INTERNE TRANSPORTZERTIFIKAT des Zielservers.
    Ist dieser Pfad gestört, bleibt die Queue stehen - aber nur, solange Datenbanken auf dem
    betroffenen Server aktiv sind.

    Geprüft wird je Server:
      1. Queues und deren letzter Fehler
      2. Dienste (Transport, Delivery, Submission)
      3. Port 475: lauscht er, ist er erreichbar, kommt ein SMTP-Dialog zustande,
         gelingt der TLS-Handshake (X-ANONYMOUSTLS)
      4. Internes Transportzertifikat: vorhanden, gültig, privater Schlüssel lesbar
      5. Back Pressure (Ressourcendruck), freier Plattenplatz
      6. Schannel-/TLS-Einstellungen und .NET-Strong-Crypto
      7. Netzwerkkarten-Offload (häufige Ursache für abbrechende Verbindungen)
      8. Ereignisprotokoll der letzten Stunden
    Zum Schluss werden die Unterschiede zwischen den Servern hervorgehoben.

    Ohne -BadServer fragt das Skript nach den beiden Servern und schlägt den Server vor, auf dem
    die Datenbank mit den meisten wartenden Nachrichten aktiv ist.

    Das Ergebnis steht zusätzlich in einer Textdatei. Sie wächst mit jedem Abschnitt; lässt sie sich
    nicht schreiben, läuft die Prüfung weiter und meldet das.

.PARAMETER OutFolder
    Ordner für den Bericht, Vorgabe %TEMP%\MailboxDelivery. Dateiname:
    MailboxDelivery_<BadServer>_<Datum_Zeit>.txt

.EXAMPLE
    .\Test-MailboxDelivery.ps1
    .\Test-MailboxDelivery.ps1 -BadServer SRVA -GoodServer SRVB
    .\Test-MailboxDelivery.ps1 -BadServer SRVA -GoodServer SRVB -EventHours 24
    .\Test-MailboxDelivery.ps1 -BadServer SRVA -OutFolder D:\Temp
#>
[CmdletBinding()]
param(
    [string]$BadServer,
    [string]$GoodServer,
    [int]$EventHours = 6,
    [string]$OutFolder = (Join-Path $env:TEMP 'MailboxDelivery'),
    [switch]$SkipRemote          # nur lokal prüfbare Dinge (wenn kein WinRM zum Zielserver)
)

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.2.0'

$ErrorActionPreference = 'Continue'
$script:Findings = New-Object Collections.ArrayList
$script:Uebersprungen = 0
$script:TlsGescheitert = @()
$script:NichtErreichbar = @()

$script:Buffer = New-Object Text.StringBuilder
$script:BerichtFehler = ''

function Out-Both {
    # Schreibt auf die Konsole und in den Bericht. Dort ersetzt -Marke die Farbe.
    param([string]$Text, [string]$Color = 'Gray', [string]$Marke)
    Write-Host $Text -ForegroundColor $Color
    [void]$script:Buffer.AppendLine($(if ($Marke) { "[$Marke]".PadRight(7) + $Text } else { $Text }))
}
function Save-Report {
    # Der Bericht ist eine Beigabe: Ein Schreibfehler wird vermerkt und hält die Prüfung nicht auf.
    try {
        if (-not (Test-Path -LiteralPath $OutFolder)) { $null = New-Item -ItemType Directory -Path $OutFolder -Force -ErrorAction Stop }
        [IO.File]::WriteAllText($outFile, $script:Buffer.ToString(), (New-Object Text.UTF8Encoding $true))
        $script:BerichtFehler = ''
    } catch { $script:BerichtFehler = $_.Exception.GetBaseException().Message }
}
function Section([string]$T) { Save-Report; Out-Both ''; Out-Both "=== $T ===" 'Cyan' }
function Line([string]$T, [string]$Level = 'INFO') {
    $c = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'BAD' { 'Red' } default { 'Gray' } }
    Out-Both "  $T" $c $(if ($Level -ne 'INFO') { $Level })
    if ($Level -in 'WARN', 'BAD') { [void]$script:Findings.Add("[$Level] $T") }
}

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-ExchangeServer', 'Get-ExchangeCertificate', 'Get-Queue')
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
# Scheitert der Start, bleibt der Grund lesbar stehen, auch nach "Mit PowerShell ausführen".
if ($true) {
trap { Write-Host "$($_.Exception.Message)" -ForegroundColor Red; Wait-ToolWindow; break }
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

function Get-SuspectServer {
    # Wartet Post für eine Datenbank, steht die Warteschlange auf dem sendenden Server und nennt als
    # Ziel die Datenbank. Verdächtig ist der Server, auf dem diese Datenbank gerade aktiv ist.
    param([string[]]$Names)
    $stau = @(foreach ($n in $Names) {
        try {
            Get-Queue -Server $n -ResultSize Unlimited -ErrorAction Stop |
                Where-Object { "$($_.DeliveryType)" -eq 'SmtpDeliveryToMailbox' -and $_.MessageCount -gt 0 }
        } catch { Write-Host (Get-ToolText "  Warteschlangen auf $n nicht abfragbar: $($_.Exception.Message)" "  Queues on $n could not be queried: $($_.Exception.Message)") -ForegroundColor Yellow }
    })
    $db = $stau | Group-Object { "$($_.NextHopDomain)" } |
          Sort-Object { ($_.Group | Measure-Object MessageCount -Sum).Sum } -Descending | Select-Object -First 1
    if (-not $db) { return '' }
    try { return ("$((Get-MailboxDatabase -Identity $db.Name -Status -ErrorAction Stop).MountedOnServer)" -split '\.')[0] }
    catch { return '' }
}

function Read-DeliveryServer {
    # Fragt nach dem betroffenen und dem Vergleichsserver. Rückgabe: @{ Bad = Name; Good = Name oder '' }
    $namen = @(Get-ExchangeServer -ErrorAction Stop | Where-Object { "$($_.ServerRole)" -match 'Mailbox' } |
               Sort-Object Name | ForEach-Object { "$($_.Name)" })
    if (-not $namen.Count) { throw (Get-ToolText 'Exchange nennt keinen Mailbox-Server. Bitte den Server mit -BadServer angeben.' 'Exchange reports no Mailbox server. Please specify the server with -BadServer.') }
    Write-Host (Get-ToolText 'Warteschlangen werden gelesen, um den betroffenen Server vorzuschlagen ...' 'Reading queues to suggest the affected server ...') -ForegroundColor Gray
    $verdacht = Get-SuspectServer $namen
    $vorgabe = 0; $grund = ''
    for ($i = 0; $i -lt $namen.Count; $i++) { if ($namen[$i] -eq $env:COMPUTERNAME) { $vorgabe = $i } }
    for ($i = 0; $i -lt $namen.Count; $i++) {
        if ($verdacht -and $namen[$i] -eq $verdacht) { $vorgabe = $i; $grund = Get-ToolText '   <- hier ist die Datenbank mit den meisten wartenden Nachrichten aktiv' '   <- here the database with the most waiting messages is active' }
    }
    $zeilen = @($namen); $zeilen[$vorgabe] += $grund
    $schlecht = $namen[(Read-ToolChoice -Prompt (Get-ToolText 'Auf welchem Server scheitert die Zustellung ins Postfach?' 'On which server does delivery to the mailbox fail?') -Options $zeilen -Default $vorgabe -ParameterName '-BadServer')]
    $andere = @($namen | Where-Object { $_ -ne $schlecht })
    $gut = ''
    if ($andere.Count) {
        $wahl = Read-ToolChoice -Prompt (Get-ToolText 'Mit welchem funktionierenden Server vergleichen?' 'Which working server to compare with?') -Options (@($andere) + (Get-ToolText 'mit keinem' 'with none')) -ParameterName '-GoodServer'
        if ($wahl -lt $andere.Count) { $gut = $andere[$wahl] }
    }
    return @{ Bad = $schlecht; Good = $gut }
}

if (-not $BadServer) {
    if (-not (Test-ToolInteractive)) { throw (Get-ToolText 'Es fehlt eine Angabe: der Server, auf dem die Zustellung scheitert. Bitte als Parameter -BadServer übergeben.' 'A value is missing: the server on which delivery fails. Please pass it as parameter -BadServer.') }
    $gewaehlt = Read-DeliveryServer
    $BadServer = $gewaehlt.Bad
    if (-not $GoodServer) { $GoodServer = $gewaehlt.Good }
    Write-Host ((Get-ToolText "`nBeim nächsten Mal direkt: .\Test-MailboxDelivery.ps1 -BadServer {0}{1}" "`nNext time directly: .\Test-MailboxDelivery.ps1 -BadServer {0}{1}") -f $BadServer, $(if ($GoodServer) { " -GoodServer $GoodServer" })) -ForegroundColor Cyan
}
}
$servers = @($BadServer) + @($GoodServer | Where-Object { $_ })

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Zustellungs-Diagnose' 'Delivery diagnostics') + "  -  $script:BlogUrl" } catch { }

$outFile = Join-Path $OutFolder ("MailboxDelivery_{0}_{1}.txt" -f ($BadServer -replace '[\\/:*?"<>|]', '_'), (Get-Date -Format 'yyyyMMdd_HHmmss'))
Out-Both ((Get-ToolText "Zustelldiagnose - {0} - {1}" "Delivery diagnostics - {0} - {1}") -f ($servers -join (Get-ToolText ' im Vergleich mit ' ' compared with ')), (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) 'White'
Out-Both ((Get-ToolText "Erhoben von {0} auf {1}" "Collected by {0} on {1}") -f $env:USERNAME, $env:COMPUTERNAME)

#--------------------------------------------------------------------- Hilfsfunktionen
function Invoke-OnServer {
    # ArgumentList ist Pflicht: GetNewClosure() wirkt NUR lokal - bei Invoke-Command kämen die
    # Variablen des Aufrufers nicht mit, der Scriptblock liefe mit leeren Parametern.
    param([string]$Name, [scriptblock]$Script, [object[]]$ArgumentList = @())
    $local = ($Name -eq $env:COMPUTERNAME -or $Name -like "$env:COMPUTERNAME.*")
    if ($local) { return (& $Script @ArgumentList) }
    if ($SkipRemote) { $script:Uebersprungen++; return 'übersprungen (-SkipRemote)' }
    try { return (Invoke-Command -ComputerName $Name -ScriptBlock $Script -ArgumentList $ArgumentList -ErrorAction Stop) }
    catch { return "nicht abfragbar: $($_.Exception.Message)" }
}

function Get-TextLevel([string]$Text) {
    # Kommt statt eines Ergebnisses ein Text zurück, wurde nichts geprüft: bewusst übersprungen
    # oder nicht abfragbar. Beides ist kein Befund am Server.
    if ($Text -like 'übersprungen*') { 'INFO' } else { 'WARN' }
}

function Test-DeliveryPort {
    <#
      Spricht Port 475 an wie der Transportdienst: Begrüßung lesen, EHLO, und prüfen ob
      X-ANONYMOUSTLS angeboten wird. Danach den TLS-Handshake tatsächlich versuchen.
    #>
    param([string]$Fqdn, [int]$Port = 475, [int]$TimeoutMs = 10000)
    $res = [ordered]@{ Reachable = $false; Banner = ''; AnonymousTls = $false; TlsHandshake = ''; Error = '' }
    $tcp = New-Object Net.Sockets.TcpClient
    try {
        if (-not $tcp.ConnectAsync($Fqdn, $Port).Wait($TimeoutMs)) { $res.Error = Get-ToolText 'Zeitüberschreitung beim Verbinden' 'Timed out while connecting'; return [pscustomobject]$res }
        $res.Reachable = $true
        $stream = $tcp.GetStream(); $stream.ReadTimeout = $TimeoutMs
        $reader = New-Object IO.StreamReader($stream)
        $writer = New-Object IO.StreamWriter($stream); $writer.AutoFlush = $true
        $res.Banner = $reader.ReadLine()
        $writer.WriteLine("EHLO $env:COMPUTERNAME")
        $caps = @()
        while ($null -ne ($l = $reader.ReadLine())) {
            $caps += $l
            if ($l -match '^\d{3} ') { break }
        }
        $res.AnonymousTls = [bool]($caps -match 'X-ANONYMOUSTLS')
        if ($res.AnonymousTls) {
            $writer.WriteLine('X-ANONYMOUSTLS')
            $r = $reader.ReadLine()
            if ($r -match '^220') {
                try {
                    $ssl = New-Object Net.Security.SslStream($stream, $false, { $true })
                    $ssl.AuthenticateAsClient($Fqdn)
                    $cert = New-Object Security.Cryptography.X509Certificates.X509Certificate2($ssl.RemoteCertificate)
                    $res.TlsHandshake = "OK - " + (Get-ToolText "Zertifikat $($cert.Thumbprint) ($($cert.Subject)), gültig bis $($cert.NotAfter.ToString('yyyy-MM-dd'))" "certificate $($cert.Thumbprint) ($($cert.Subject)), valid until $($cert.NotAfter.ToString('yyyy-MM-dd'))")
                } catch { $res.TlsHandshake = (Get-ToolText "FEHLGESCHLAGEN: $($_.Exception.GetBaseException().Message)" "FAILED: $($_.Exception.GetBaseException().Message)") }
            } else { $res.TlsHandshake = (Get-ToolText "X-ANONYMOUSTLS abgelehnt: $r" "X-ANONYMOUSTLS rejected: $r") }
        }
    } catch { $res.Error = $_.Exception.GetBaseException().Message }
    finally { $tcp.Close() }
    return [pscustomobject]$res
}

#--------------------------------------------------------------------- 1. Queues
Section (Get-ToolText '1. Warteschlangen und letzter Fehler' '1. Queues and last error')
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    # Eine gescheiterte Abfrage ist kein "keine auffälligen Warteschlangen".
    try { $q = @(Get-Queue -Server $s -ErrorAction Stop | Where-Object { $_.MessageCount -gt 0 -or $_.Status -ne 'Ready' }) }
    catch { Line (Get-ToolText "Warteschlangen nicht prüfbar: $($_.Exception.Message)" "Queues not checkable: $($_.Exception.Message)") 'WARN'; continue }
    if (-not $q.Count) { Line (Get-ToolText 'keine auffälligen Warteschlangen' 'no notable queues') 'OK' }
    foreach ($item in $q) {
        $lvl = if ($item.LastError) { 'BAD' } else { 'INFO' }
        Line ((Get-ToolText "{0} | Status={1} | Nachrichten={2} | NextHop={3}" "{0} | Status={1} | Messages={2} | NextHop={3}") -f $item.Identity, $item.Status, $item.MessageCount, $item.NextHopDomain) $lvl
        if ($item.LastError) { Line ((Get-ToolText "   letzter Fehler: {0}" "   last error: {0}") -f $item.LastError) 'BAD' }
    }
}

#--------------------------------------------------------------------- 2. Dienste
Section (Get-ToolText '2. Transportdienste' '2. Transport services')
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $svc = Invoke-OnServer $s { Get-Service MSExchangeTransport, MSExchangeDelivery, MSExchangeSubmission, MSExchangeIS -ErrorAction SilentlyContinue |
                                 # Als Text: Aus einer Remotesitzung kommt der Status sonst als Zahl zurück.
                                 Select-Object Name, @{n='Status';e={"$($_.Status)"}} }
    if ($svc -is [string]) { Line $svc (Get-TextLevel $svc) }
    else { foreach ($x in $svc) { Line ("{0,-24} {1}" -f $x.Name, $x.Status) $(if ($x.Status -ne 'Running') { 'BAD' } else { 'OK' }) } }
}

#--------------------------------------------------------------------- 3. Port 475
Section (Get-ToolText '3. Zustellport 475 (Mailbox Transport Delivery)' '3. Delivery port 475 (Mailbox Transport Delivery)')
foreach ($s in $servers) {
    $fqdn = (Get-ExchangeServer $s).Fqdn
    Out-Both "$s ($fqdn)" 'White'
    $listen = Invoke-OnServer $s {
        $err = $null
        $tcp = @(Get-NetTCPConnection -LocalPort 475 -State Listen -ErrorAction SilentlyContinue -ErrorVariable err)
        # ObjectNotFound heißt: kein Eintrag. Alles andere ist eine gescheiterte Abfrage.
        $echt = @($err | Where-Object { $_.CategoryInfo.Category -ne 'ObjectNotFound' })
        if ($echt) { return "Port 475 nicht prüfbar: $($echt[0].Exception.Message)" }
        @($tcp | Select-Object LocalAddress, @{n='Process';e={(Get-Process -Id $_.OwningProcess -ErrorAction SilentlyContinue).Name}})
    }
    if ($listen -is [string]) { Line $listen (Get-TextLevel $listen) }
    elseif (-not $listen) { Line (Get-ToolText 'NIEMAND lauscht auf Port 475 - MSExchangeDelivery läuft nicht oder ist blockiert' 'NOBODY is listening on port 475 - MSExchangeDelivery is not running or is blocked') 'BAD' }
    else { foreach ($x in $listen) { Line ((Get-ToolText "lauscht auf {0} (Prozess {1})" "listening on {0} (process {1})") -f $x.LocalAddress, $x.Process) 'OK' } }

    $probe = Test-DeliveryPort -Fqdn $fqdn
    if (-not $probe.Reachable) { $script:NichtErreichbar += $s; Line ((Get-ToolText "Port 475 von hier NICHT erreichbar: {0}" "Port 475 NOT reachable from here: {0}") -f $probe.Error) 'BAD' }
    else {
        Line ((Get-ToolText "Verbindung steht, Begrüßung: {0}" "Connection established, banner: {0}") -f $probe.Banner) 'OK'
        if (-not $probe.AnonymousTls) { Line (Get-ToolText 'X-ANONYMOUSTLS wird NICHT angeboten - genau das braucht die interne Zustellung' 'X-ANONYMOUSTLS is NOT offered - that is exactly what internal delivery needs') 'BAD' }
        else {
            if ($probe.TlsHandshake -notlike 'OK*') { $script:TlsGescheitert += $s }
            Line (("TLS-Handshake: {0}") -f $probe.TlsHandshake) $(if ($probe.TlsHandshake -like 'OK*') { 'OK' } else { 'BAD' })
        }
    }
}

#--------------------------------------------------------------------- 4. Internes Transportzertifikat
Section (Get-ToolText '4. Internes Transportzertifikat (wird für X-ANONYMOUSTLS benutzt)' '4. Internal transport certificate (used for X-ANONYMOUSTLS)')
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $srv = Get-ExchangeServer $s
    $thumb = $null
    try {
        $de = New-Object DirectoryServices.DirectoryEntry("LDAP://$($srv.DistinguishedName)")
        $raw = $de.Properties['msExchServerInternalTLSCert'].Value
        if ($raw) {
            $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
            $coll.Import([byte[]]$raw)
            if ($coll.Count) {
                $c = @($coll)[0]; $thumb = $c.Thumbprint
                $days = [math]::Floor(($c.NotAfter - (Get-Date)).TotalDays)
                $lvl = if ($days -lt 0) { 'BAD' } elseif ($days -lt 30) { 'WARN' } else { 'OK' }
                Line ((Get-ToolText "laut AD: {0} | {1} | gültig bis {2} ({3} Tage)" "per AD: {0} | {1} | valid until {2} ({3} days)") -f $c.Thumbprint, $c.Subject, $c.NotAfter.ToString('yyyy-MM-dd'), $days) $lvl
            }
        } else { Line (Get-ToolText 'AD-Attribut msExchServerInternalTLSCert ist leer' 'AD attribute msExchServerInternalTLSCert is empty') 'BAD' }
    } catch { Line (Get-ToolText "AD-Abfrage fehlgeschlagen: $($_.Exception.Message)" "AD query failed: $($_.Exception.Message)") 'WARN' }

    if ($thumb) {
        # Ganze Liste statt -Thumbprint: Exchange meldet dort auch ein unbekanntes Zertifikat als Fehler.
        try { $store = Get-ExchangeCertificate -Server $s -ErrorAction Stop | Where-Object { $_.Thumbprint -eq $thumb } | Select-Object -First 1 }
        catch { Line (Get-ToolText "Zertifikatspeicher nicht prüfbar: $($_.Exception.Message)" "Certificate store not checkable: $($_.Exception.Message)") 'WARN'; continue }
        if (-not $store) { Line (Get-ToolText 'Dieses Zertifikat liegt NICHT im Speicher des Servers - die interne TLS-Aushandlung kann so nicht gelingen' 'This certificate is NOT in the server''s store - the internal TLS negotiation cannot succeed this way') 'BAD' }
        else {
            Line ((Get-ToolText "im Speicher: Status={0} | Dienste={1} | PrivateKey={2}" "in store: Status={0} | Services={1} | PrivateKey={2}") -f $store.Status, $store.Services, $store.HasPrivateKey) `
                 $(if ($store.Status -ne 'Valid' -or -not $store.HasPrivateKey) { 'BAD' } else { 'OK' })
            if ($store.Services -notmatch 'SMTP') { Line (Get-ToolText 'Der SMTP-Dienst ist für dieses Zertifikat NICHT aktiviert' 'The SMTP service is NOT enabled for this certificate') 'BAD' }
            # Zugriff auf den privaten Schlüssel (ACL) prüfen - reiner Lesetest
            $keyCheck = Invoke-OnServer $s {
                param($tp)
                try {
                    $c = Get-Item "Cert:\LocalMachine\My\$tp" -ErrorAction Stop
                    if (-not $c.HasPrivateKey) { return 'kein privater Schlüssel am Zertifikat' }
                    $null = $c.PrivateKey
                    return 'privater Schlüssel lesbar'
                } catch { return "privater Schlüssel NICHT lesbar: $($_.Exception.Message)" }
            } -ArgumentList @($thumb)
            if ($keyCheck -is [string]) { Line $keyCheck $(if ($keyCheck -like 'privater Schlüssel lesbar*') { 'OK' } elseif ($keyCheck -match '^(übersprungen|nicht abfragbar)') { Get-TextLevel $keyCheck } else { 'BAD' }) }
        }
    }
}

#--------------------------------------------------------------------- 5. Ressourcendruck
Section (Get-ToolText '5. Ressourcendruck (Back Pressure) und Plattenplatz' '5. Resource pressure (back pressure) and disk space')
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $bp = Invoke-OnServer $s {
        $evErr = $null
        try {
            $ev = Get-EventLog -LogName Application -Source MSExchangeTransport -Newest 200 -ErrorAction Stop |
                  Where-Object { $_.EventID -in 15004, 15005, 15006, 15007 } | Select-Object -First 3
        } catch { $ev = $null; if ($_.CategoryInfo.Category -ne 'ObjectNotFound') { $evErr = $_.Exception.Message } }
        $disk = Get-CimInstance Win32_LogicalDisk -Filter "DriveType=3" |
                Select-Object DeviceID, @{n='FreeGB';e={[math]::Round($_.FreeSpace/1GB,1)}}, @{n='PctFree';e={[math]::Round(100*$_.FreeSpace/$_.Size,1)}}
        [pscustomobject]@{ Events = $ev; EventError = $evErr; Disks = $disk }
    }
    if ($bp -is [string]) { Line $bp (Get-TextLevel $bp); continue }
    foreach ($d in $bp.Disks) {
        $lvl = if ($d.PctFree -lt 10) { 'BAD' } elseif ($d.PctFree -lt 20) { 'WARN' } else { 'OK' }
        Line ((Get-ToolText "{0} frei: {1} GB ({2} %)" "{0} free: {1} GB ({2} %)") -f $d.DeviceID, $d.FreeGB, $d.PctFree) $lvl
    }
    if ($bp.EventError) { Line (Get-ToolText "Back-Pressure-Ereignisse nicht prüfbar: $($bp.EventError)" "Back pressure events not checkable: $($bp.EventError)") 'WARN' }
    elseif (@($bp.Events | Where-Object EventID).Count) { foreach ($e in @($bp.Events | Where-Object EventID)) { Line ((Get-ToolText "Back-Pressure-Ereignis {0}: {1}" "Back pressure event {0}: {1}") -f $e.EventID, ($e.Message -split "`n")[0]) 'BAD' } }
    else { Line (Get-ToolText 'keine Back-Pressure-Ereignisse' 'no back pressure events') 'OK' }
}

#--------------------------------------------------------------------- 6. TLS-Einstellungen
Section (Get-ToolText '6. Schannel/TLS und .NET-Strong-Crypto (Unterschiede sind hier besonders verdächtig)' '6. Schannel/TLS and .NET strong crypto (differences are especially suspicious here)')
$tlsData = @{}
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $tls = Invoke-OnServer $s {
        $out = [ordered]@{}
        $base = 'HKLM:\SYSTEM\CurrentControlSet\Control\SecurityProviders\SCHANNEL\Protocols'
        foreach ($p in 'TLS 1.0', 'TLS 1.1', 'TLS 1.2', 'TLS 1.3') {
            foreach ($r in 'Client', 'Server') {
                $k = Join-Path $base "$p\$r"
                if (Test-Path $k) {
                    $v = Get-ItemProperty $k -ErrorAction SilentlyContinue
                    $out["$p/$r"] = "Enabled=$($v.Enabled) DisabledByDefault=$($v.DisabledByDefault)"
                } else { $out["$p/$r"] = 'kein Schlüssel (Standard)' }
            }
        }
        foreach ($k in 'HKLM:\SOFTWARE\Microsoft\.NETFramework\v4.0.30319', 'HKLM:\SOFTWARE\WOW6432Node\Microsoft\.NETFramework\v4.0.30319') {
            $v = Get-ItemProperty $k -ErrorAction SilentlyContinue
            $out[$k] = "SchUseStrongCrypto=$($v.SchUseStrongCrypto) SystemDefaultTlsVersions=$($v.SystemDefaultTlsVersions)"
        }
        $out
    }
    if ($tls -is [string]) { Line $tls (Get-TextLevel $tls); continue }
    $tlsData[$s] = $tls
    foreach ($k in $tls.Keys) { Line ("{0,-28} {1}" -f $k, $tls[$k]) }
}

#--------------------------------------------------------------------- 7. Netzwerkkarte
Section (Get-ToolText '7. Netzwerkkarten-Offload (häufige Ursache abbrechender Verbindungen)' '7. Network adapter offload (common cause of dropping connections)')
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $nic = Invoke-OnServer $s {
        Get-NetAdapter -Physical | Where-Object Status -eq 'Up' | ForEach-Object {
            $a = $_
            $adv = Get-NetAdapterAdvancedProperty -Name $a.Name -ErrorAction SilentlyContinue |
                   Where-Object { $_.DisplayName -match 'Offload|RSS|Jumbo|Large Send|Checksum|Flow Control|Receive Side' }
            [pscustomobject]@{
                Name = $a.Name; Speed = $a.LinkSpeed; MTU = $a.MtuSize
                Props = ($adv | ForEach-Object { "$($_.DisplayName)=$($_.DisplayValue)" })
            }
        }
    }
    if ($nic -is [string]) { Line $nic (Get-TextLevel $nic); continue }
    foreach ($n in $nic) {
        Line ("{0} | {1} | MTU {2}" -f $n.Name, $n.Speed, $n.MTU)
        foreach ($p in $n.Props) { Line ("   $p") }
    }
}

#--------------------------------------------------------------------- 8. Ereignisse
Section (Get-ToolText "8. Ereignisprotokoll der letzten $EventHours Stunden (Transport/Delivery/Schannel)" "8. Event log of the last $EventHours hours (Transport/Delivery/Schannel)")
foreach ($s in $servers) {
    Out-Both "$s" 'White'
    $ev = Invoke-OnServer $s {
        param($h)
        # "Keine Treffer" meldet Get-WinEvent auch als Fehler (ObjectNotFound). Jeder andere Fehler
        # geht als Text zurück, damit eine gescheiterte Abfrage nicht wie ein ruhiges Protokoll aussieht.
        $err = $null
        try { $alle = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application', 'System'; StartTime = (Get-Date).AddHours(-$h); Level = 1, 2, 3 } -ErrorAction SilentlyContinue -ErrorVariable err) }
        catch { $alle = @(); $err = @($_) }
        $echt = @($err | Where-Object { $_.CategoryInfo.Category -ne 'ObjectNotFound' })
        if ($echt) { "Ereignisse nicht vollständig prüfbar: $($echt[0].Exception.Message)" }
        $alle |
            Where-Object { $_.ProviderName -match 'MSExchangeTransport|MSExchangeDelivery|MSExchangeSubmission|Schannel|MSExchange Common' } |
            # 14000 protokolliert die Überwachung (MSExchangeHM) bei jedem Lauf. Mit der Zustellung hat es nichts zu tun.
            Where-Object { -not ($_.ProviderName -eq 'MSExchange Common' -and $_.Id -eq 14000) } |
            Select-Object -First 15 TimeCreated, ProviderName, Id, LevelDisplayName, @{n='Msg';e={ ($_.Message -split "`n")[0].Trim() }}
    } -ArgumentList @($EventHours)
    $hinweis = @($ev | Where-Object { $_ -is [string] })
    $ev = @($ev | Where-Object { $_ -and $_ -isnot [string] })
    foreach ($t in $hinweis) { Line $t 'WARN' }
    if (-not $ev -and $hinweis) { continue }
    if (-not $ev) { Line (Get-ToolText 'keine passenden Ereignisse' 'no matching events') 'OK'; continue }
    # Gleiche Ereignis-ID nur einmal melden, sonst erschlaegt Routine-Rauschen die echten Funde.
    $seen = @{}
    foreach ($e in $ev) {
        $key = "$($e.ProviderName)/$($e.Id)"
        if ($seen.ContainsKey($key)) { $seen[$key]++; continue }
        $seen[$key] = 1
        $lvl = if ($e.LevelDisplayName -match 'Fehler|Error') { 'BAD' } else { 'WARN' }
        # Schannel nennt die Gegenstelle nicht: Es kann auch ein fremder Client gewesen sein.
        if ($e.ProviderName -eq 'Schannel' -and $lvl -eq 'BAD') { $lvl = 'WARN' }
        # "Zertifikat laeuft bald ab" ist ein Hinweis, kein Stoerungsgrund
        if ($e.Id -eq 12017) { $lvl = 'INFO' }
        Line ("{0:HH:mm} {1} ({2}): {3}" -f $e.TimeCreated, $e.ProviderName, $e.Id, $e.Msg) $lvl
    }
    foreach ($k in ($seen.Keys | Where-Object { $seen[$_] -gt 1 })) { Line ((Get-ToolText "   ({0} weitere Ereignisse von {1})" "   ({0} more events from {1})") -f ($seen[$k] - 1), $k) }
}

#--------------------------------------------------------------------- Unterschiede
if ($GoodServer -and $tlsData.Count -eq 2) {
    Section (Get-ToolText 'Unterschiede der TLS-Einstellungen zwischen beiden Servern' 'Differences in the TLS settings between the two servers')
    $a = $tlsData[$BadServer]; $b = $tlsData[$GoodServer]
    $diff = $false
    foreach ($k in $a.Keys) {
        if ("$($a[$k])" -ne "$($b[$k])") {
            Line ("{0}:`n     {1}: {2}`n     {3}: {4}" -f $k, $BadServer, $a[$k], $GoodServer, $b[$k]) 'WARN'
            $diff = $true
        }
    }
    if (-not $diff) { Line (Get-ToolText 'keine Unterschiede in den TLS-Einstellungen' 'no differences in the TLS settings') 'OK' }
}

Section (Get-ToolText 'Zusammenfassung der Auffälligkeiten' 'Summary of findings')
if (-not $script:Findings.Count) { Out-Both (Get-ToolText '  nichts Auffälliges gefunden' '  nothing notable found') 'Green' }
else { foreach ($f in $script:Findings) { Out-Both "  $f" $(if ($f -like '`[BAD`]*') { 'Red' } else { 'Yellow' }) } }
if ($script:Uebersprungen) {
    Out-Both (Get-ToolText "  $($script:Uebersprungen) Prüfungen auf entfernten Servern übersprungen (-SkipRemote), das Ergebnis ist unvollständig." "  $($script:Uebersprungen) checks on remote servers skipped (-SkipRemote), the result is incomplete.") 'Yellow'
}
if ($script:TlsGescheitert) {
    Out-Both ''
    Out-Both (Get-ToolText "Nächster Schritt für $($script:TlsGescheitert -join ', '): Port 475 antwortet, aber der TLS-Handshake scheitert." "Next step for $($script:TlsGescheitert -join ', '): port 475 answers, but the TLS handshake fails.") 'Cyan'
    Out-Both (Get-ToolText '  Abschnitt 4 zeigt, ob das interne Transportzertifikat fehlt, abgelaufen ist oder der private Schlüssel klemmt.' '  Section 4 shows whether the internal transport certificate is missing, expired or its private key is stuck.')
    Out-Both (Get-ToolText '  Prüfen und beheben: Repair-ExchangeSmtpCertificate.ps1 aus ExchangeCertFix, mit -DiagnoseOnly ohne Änderung.' '  Check and fix: Repair-ExchangeSmtpCertificate.ps1 from ExchangeCertFix, with -DiagnoseOnly for no change.')
}
if ($script:NichtErreichbar) {
    Out-Both ''
    Out-Both (Get-ToolText "Nächster Schritt für $($script:NichtErreichbar -join ', '): Port 475 ist nicht erreichbar." "Next step for $($script:NichtErreichbar -join ', '): port 475 is not reachable.") 'Cyan'
    Out-Both (Get-ToolText '  Läuft MSExchangeDelivery (Abschnitt 2), dann Virenschutz/EDR und die lokale Firewall auf dem Server prüfen -' '  If MSExchangeDelivery is running (section 2), then check antivirus/EDR and the local firewall on the server -')
    Out-Both (Get-ToolText '  Port 475 wird gern von Mail-Scannern abgefangen.' '  port 475 is often intercepted by mail scanners.')
}
Save-Report
Write-Host ''
if ($script:BerichtFehler) { Write-Host (Get-ToolText "Der Bericht ließ sich nicht schreiben: $($script:BerichtFehler)" "The report could not be written: $($script:BerichtFehler)") -ForegroundColor Yellow }
else {
    Write-Host (Get-ToolText "Bericht: $outFile" "Report: $outFile") -ForegroundColor Green
    if (-not $PSBoundParameters.Count) { Open-ToolResult $outFile }
}
Wait-ToolWindow
