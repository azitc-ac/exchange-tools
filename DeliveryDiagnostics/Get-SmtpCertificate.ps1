<#
.SYNOPSIS
    Zeigt, welches Zertifikat für SMTP wirklich gilt - in vier Abschnitten, rein lesend.

.DESCRIPTION
    1. GEMESSEN:  Was der Server beim STARTTLS-Handshake tatsächlich vorzeigt (Port 25/587/465).
                  Das ist die einzige Ebene, die nicht lügen kann.
    2. AD:        Das interne Transportzertifikat (Server-zu-Server-TLS). Es steht im
                  AD-Attribut msExchServerInternalTLSCert am Exchange-Serverobjekt und taucht in
                  Get-ExchangeCertificate NICHT als solches auf.
    3. CONFIG:    Zertifikate mit aktiviertem SMTP-Dienst.
    4. CONFIG:    Connectoren, die per TlsCertificateName ein bestimmtes Zertifikat erzwingen.

    Die Abschnitte 1 und 2 dürfen verschiedene Zertifikate zeigen: Das interne Transportzertifikat
    ist meist selbstsigniert, das beim STARTTLS vorgezeigte kommt von einer öffentlichen Stelle.

.EXAMPLE
    .\Get-SmtpCertificate.ps1
    .\Get-SmtpCertificate.ps1 -Server EX01 -ExternalHost mail.contoso.com
#>
[CmdletBinding()]
param(
    [string[]]$Server,
    [string[]]$ExternalHost,
    [int[]]$Ports = @(25, 587)
)
$ErrorActionPreference = 'Continue'

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-ExchangeCertificate', 'Get-ExchangeServer', 'Get-ReceiveConnector', 'Get-SendConnector')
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
}

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'SMTP-Zertifikat' 'SMTP certificate') + "  -  $script:BlogUrl" } catch { }

if (-not $Server) { $Server = @((Get-ExchangeServer | Where-Object { $_.ServerRole -match 'Mailbox' }).Name) }

function Get-StartTlsCertificate {
    <# Führt einen echten STARTTLS-Handshake und gibt das vorgezeigte Zertifikat zurück. #>
    param([string]$HostName, [int]$Port, [int]$TimeoutMs = 8000)
    $tcp = New-Object Net.Sockets.TcpClient
    try {
        if (-not $tcp.ConnectAsync($HostName, $Port).Wait($TimeoutMs)) { return (Get-ToolText "Zeitüberschreitung: keine Verbindung nach $($TimeoutMs / 1000) s" "Timeout: no connection after $($TimeoutMs / 1000) s") }
        # Ohne Zeitgrenze wartet ReadLine endlos auf ein Ziel, das annimmt und dann schweigt.
        $stream = $tcp.GetStream(); $stream.ReadTimeout = $TimeoutMs
        $reader = New-Object IO.StreamReader($stream)
        $writer = New-Object IO.StreamWriter($stream); $writer.AutoFlush = $true
        if ($Port -eq 465) {
            # impliziter TLS, kein STARTTLS-Dialog
        } else {
            [void]$reader.ReadLine()                      # Begrüßung
            $writer.WriteLine("EHLO $env:COMPUTERNAME")
            $sawStartTls = $false
            while ($null -ne ($line = $reader.ReadLine())) {
                if ($line -match 'STARTTLS') { $sawStartTls = $true }
                if ($line -match '^\d{3} ') { break }     # letzte Zeile der EHLO-Antwort
            }
            if (-not $sawStartTls) { return (Get-ToolText 'STARTTLS wird nicht angeboten' 'STARTTLS is not offered') }
            $writer.WriteLine('STARTTLS')
            $resp = $reader.ReadLine()
            if ($resp -notmatch '^220') { return (Get-ToolText "STARTTLS abgelehnt: $resp" "STARTTLS rejected: $resp") }
        }
        $ssl = New-Object Net.Security.SslStream($stream, $false, { $true })
        $ssl.AuthenticateAsClient($HostName)
        return (New-Object Security.Cryptography.X509Certificates.X509Certificate2($ssl.RemoteCertificate))
    } catch { return (Get-ToolText "Fehler: $($_.Exception.GetBaseException().Message)" "Error: $($_.Exception.GetBaseException().Message)") }
    finally { $tcp.Close() }
}

function Get-InternalTransportCertificate {
    <#
      Liest msExchServerInternalTLSCert am Exchange-Serverobjekt. Das Attribut enthält eine
      serialisierte Zertifikatsstruktur; das eigentliche X.509-Zertifikat steckt darin als
      DER-Block, der mit 0x30 0x82 beginnt.
    #>
    param([string]$ServerName)
    try {
        $srv = Get-ExchangeServer $ServerName -ErrorAction Stop
        $de = New-Object DirectoryServices.DirectoryEntry("LDAP://$($srv.DistinguishedName)")
        $raw = $de.Properties['msExchServerInternalTLSCert'].Value
        if (-not $raw) { return (Get-ToolText 'Attribut ist leer' 'attribute is empty') }
        $bytes = [byte[]]$raw
        # Der Blob ist ein serialisierter Zertifikatsspeicher - den liest .NET direkt.
        try {
            $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
            $coll.Import($bytes)
            if ($coll.Count) { return @($coll)[0] }
        } catch { }
        # Fallback: eingebetteten DER-Block suchen (SEQUENCE, lange Längenform)
        for ($i = 0; $i -lt $bytes.Length - 4; $i++) {
            if ($bytes[$i] -eq 0x30 -and $bytes[$i + 1] -eq 0x82) {
                $len = ($bytes[$i + 2] -shl 8) -bor $bytes[$i + 3]
                if ($i + 4 + $len -le $bytes.Length) {
                    $der = New-Object byte[] ($len + 4)
                    [Array]::Copy($bytes, $i, $der, 0, $len + 4)
                    try {
                        $c = New-Object Security.Cryptography.X509Certificates.X509Certificate2(, $der)
                        if ($c.Subject) { return $c }
                    } catch { }
                }
            }
        }
        return (Get-ToolText "Attribut vorhanden ($($bytes.Length) Byte), aber kein Zertifikat erkannt" "attribute present ($($bytes.Length) bytes), but no certificate recognized")
    } catch { return (Get-ToolText "Fehler: $($_.Exception.Message)" "Error: $($_.Exception.Message)") }
}

function Show-Cert {
    param($Cert, [string]$Prefix = '  ')
    if ($Cert -is [string] -or -not $Cert) { Write-Host "$Prefix$Cert" -ForegroundColor Yellow; return }
    Write-Host ("$Prefix{0}" -f $Cert.Thumbprint) -ForegroundColor Green
    Write-Host ((Get-ToolText "$Prefix  Antragsteller : {0}" "$Prefix  Subject       : {0}") -f $Cert.Subject)
    Write-Host ((Get-ToolText "$Prefix  Aussteller    : {0}" "$Prefix  Issuer        : {0}") -f $Cert.Issuer)
    Write-Host ((Get-ToolText "$Prefix  Gültig        : {0} bis {1}" "$Prefix  Valid         : {0} to {1}") -f $Cert.NotBefore.ToString('yyyy-MM-dd'), $Cert.NotAfter.ToString('yyyy-MM-dd'))
}

Write-Host ''
Write-Host (Get-ToolText '=== 1. GEMESSEN: Was beim STARTTLS wirklich vorgezeigt wird ===' '=== 1. MEASURED: What is actually presented during STARTTLS ===') -ForegroundColor Cyan
$targets = @()
foreach ($s in $Server) { $targets += (Get-ExchangeServer $s).Fqdn }
foreach ($h in $ExternalHost) { $targets += $h }
foreach ($t in ($targets | Select-Object -Unique)) {
    foreach ($p in $Ports) {
        Write-Host ("{0}:{1}" -f $t, $p)
        Show-Cert (Get-StartTlsCertificate -HostName $t -Port $p)
    }
}

Write-Host ''
Write-Host (Get-ToolText '=== 2. AD: internes Transportzertifikat (Server-zu-Server-TLS) ===' '=== 2. AD: internal transport certificate (server-to-server TLS) ===') -ForegroundColor Cyan
foreach ($s in $Server) {
    Write-Host "$s"
    Show-Cert (Get-InternalTransportCertificate -ServerName $s)
}

Write-Host ''
Write-Host (Get-ToolText '=== 3. CONFIG: Zertifikate mit SMTP-Dienst ===' '=== 3. CONFIG: certificates with the SMTP service ===') -ForegroundColor Cyan
foreach ($s in $Server) {
    Write-Host "$s"
    Get-ExchangeCertificate -Server $s | Where-Object { $_.Services -match 'SMTP' } |
        Sort-Object NotAfter -Descending |
        Format-Table @{n='Thumbprint';e={$_.Thumbprint}},
                     @{n='Subject';e={$_.Subject}},
                     @{n='NotAfter';e={$_.NotAfter.ToString('yyyy-MM-dd')}},
                     @{n='Services';e={$_.Services}},
                     @{n='SelfSigned';e={$_.IsSelfSigned}} -AutoSize | Out-String | Write-Host
}

Write-Host (Get-ToolText '=== 4. CONFIG: Connectoren, die ein Zertifikat erzwingen ===' '=== 4. CONFIG: connectors that enforce a certificate ===') -ForegroundColor Cyan
Write-Host (Get-ToolText 'Send-Connectoren:' 'Send connectors:')
Get-SendConnector | Select-Object Name, @{n='TlsCertificateName';e={$_.TlsCertificateName}} |
    Format-Table -AutoSize -Wrap | Out-String | Write-Host
Write-Host (Get-ToolText 'Receive-Connectoren (nur solche mit gesetztem TlsCertificateName):' 'Receive connectors (only those with TlsCertificateName set):')
foreach ($s in $Server) {
    Get-ReceiveConnector -Server $s | Where-Object { $_.TlsCertificateName } |
        Select-Object Identity, @{n='TlsCertificateName';e={$_.TlsCertificateName}}, @{n='Bindings';e={$_.Bindings -join ', '}} |
        Format-Table -AutoSize -Wrap | Out-String | Write-Host
}

Write-Host (Get-ToolText '=== So liest man das Ergebnis ===' '=== How to read the result ===') -ForegroundColor Cyan
Write-Host (Get-ToolText '  Abschnitt 1 ist die Wahrheit: was der Server im Handshake liefert.' '  Section 1 is the truth: what the server delivers in the handshake.')
Write-Host (Get-ToolText '  Setzt ein Connector TlsCertificateName (Abschnitt 4), gilt genau dieses Zertifikat' '  If a connector sets TlsCertificateName (section 4), exactly that certificate applies')
Write-Host (Get-ToolText '    - die Angabe ist "<I>Aussteller<S>Antragsteller", NICHT der Fingerabdruck.' '    - the value is "<I>Issuer<S>Subject", NOT the thumbprint.')
Write-Host (Get-ToolText '  Ohne TlsCertificateName wählt Exchange selbst - normalerweise das Zertifikat mit' '  Without TlsCertificateName Exchange chooses itself - usually the certificate with')
Write-Host (Get-ToolText '    SMTP-Dienst, dessen Name zum FQDN des Connectors passt.' '    the SMTP service whose name matches the connector''s FQDN.')
Write-Host (Get-ToolText '  Abschnitt 2 gilt nur für Server-zu-Server-TLS innerhalb der Organisation.' '  Section 2 applies only to server-to-server TLS within the organization.')
Wait-ToolWindow
