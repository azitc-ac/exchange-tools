<#
.SYNOPSIS
    Zeigt das TLS-Zertifikat, das ein SMTP-Server präsentiert, mit allen
    üblichen Details (Seriennummer, Thumbprint, Aussteller, Antragsteller,
    Gültigkeit, SANs, ...) und exportiert es optional als .cer-Datei.

.DESCRIPTION
    Unterstützt sowohl STARTTLS (Ports 587 / 25) als auch implizites TLS
    (Port 465). Das Server-Zertifikat wird auch dann ausgelesen, wenn es
    ungültig/abgelaufen/selbstsigniert ist (Validierung wird nur zur
    Anzeige nicht erzwungen).

.PARAMETER Server
    FQDN oder IP des SMTP-Servers, z. B. smtp.office365.com. Ohne Angabe fragt das Skript danach
    und nach dem Port.

.PARAMETER Port
    TCP-Port. Standard 587 (Submission/STARTTLS). 465 = implizites TLS,
    25 = klassisches SMTP mit STARTTLS.

.PARAMETER Mode
    Auto (Standard), StartTls oder ImplicitTls. Bei Auto wird 465 als
    implizites TLS behandelt, alle anderen Ports als STARTTLS.

.PARAMETER ExportPath
    Optionaler Pfad. Ist es ein Ordner, wird "<Server>_<Port>.cer" darin
    abgelegt; ist es ein Dateiname, wird genau dieser verwendet. Export
    erfolgt als DER-kodierte .cer (Base64/PEM zusätzlich als .pem).

.PARAMETER ExportChain
    Exportiert zusätzlich die Zertifikatskette als PKCS#7 (.p7b), wie dieser
    Rechner sie gebildet hat. Wirkt nur zusammen mit -ExportPath.

.PARAMETER TimeoutSeconds
    Verbindungs-Timeout. Standard 10 Sekunden.

.EXAMPLE
    .\Get-SmtpTlsCertificate.ps1 -Server smtp.office365.com

.EXAMPLE
    .\Get-SmtpTlsCertificate.ps1 -Server mail.contoso.com -Port 465 -ExportPath C:\Temp

.EXAMPLE
    .\Get-SmtpTlsCertificate.ps1 -Server mail.contoso.com -Port 25 -ExportPath C:\Temp\contoso.cer -ExportChain
#>
[CmdletBinding()]
param(
    [string]$Server,

    [int]$Port = 587,

    [ValidateSet('Auto','StartTls','ImplicitTls')]
    [string]$Mode = 'Auto',

    [string]$ExportPath,

    [switch]$ExportChain,

    [int]$TimeoutSeconds = 10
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

$ErrorActionPreference = 'Stop'
# Scheitert die Prüfung, bleibt der Grund lesbar stehen, auch nach "Mit PowerShell ausführen".
trap { Write-Host "$($_.Exception.GetBaseException().Message)" -ForegroundColor Red; Wait-ToolWindow; break }

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'SMTP-TLS-Zertifikat' 'SMTP TLS certificate') + "  -  $script:BlogUrl" } catch { }

# --- Fehlende Angaben erfragen ---------------------------------------------
if (-not $Server) {
    $Server = Read-ToolValue -Prompt (Get-ToolText 'SMTP-Server, Name oder IP (z. B. mail.contoso.com)' 'SMTP server, name or IP (e.g. mail.contoso.com)') -ParameterName 'Server' -Check {
        param($v)
        try { $null = [Net.Dns]::GetHostAddresses($v) } catch { Get-ToolText "'$v' lässt sich nicht auflösen. Bitte die Schreibweise prüfen." "'$v' cannot be resolved. Please check the spelling." }
    }
    if (-not $PSBoundParameters.ContainsKey('Port')) {
        $ports = 25, 587, 465
        $Port = $ports[(Read-ToolChoice -Prompt (Get-ToolText 'Welcher Port?' 'Which port?') -ParameterName '-Port' -Options @(
            (Get-ToolText '25   Empfang von anderen Mailservern (STARTTLS)' '25   Receiving from other mail servers (STARTTLS)')
            (Get-ToolText '587  Versand durch Programme und Clients (STARTTLS)' '587  Sending by programs and clients (STARTTLS)')
            (Get-ToolText '465  Versand mit TLS von Anfang an' '465  Sending with TLS from the start')))]
    }
    Write-Host (Get-ToolText "`nBeim nächsten Mal direkt: .\Get-SmtpTlsCertificate.ps1 -Server $Server -Port $Port" "`nNext time directly: .\Get-SmtpTlsCertificate.ps1 -Server $Server -Port $Port") -ForegroundColor Cyan
}
if ($ExportChain -and -not $ExportPath) {
    Write-Warning (Get-ToolText '-ExportChain wirkt nur zusammen mit -ExportPath. Es wird nichts gespeichert.' '-ExportChain only works together with -ExportPath. Nothing will be saved.')
}

# --- Modus bestimmen -------------------------------------------------------
if ($Mode -eq 'Auto') {
    $Mode = if ($Port -eq 465) { 'ImplicitTls' } else { 'StartTls' }
}

Write-Host (Get-ToolText "Verbinde zu $Server`:$Port  (Modus: $Mode)" "Connecting to $Server`:$Port  (mode: $Mode)") -ForegroundColor Cyan

# --- Hilfsfunktion: eine SMTP-Antwortzeile lesen ---------------------------
function Read-SmtpLine {
    param($Reader)
    $line = $Reader.ReadLine()
    Write-Verbose "S: $line"
    return $line
}

$tcp        = $null
$rawStream  = $null
$ssl        = $null
$capturedCert   = $null
$capturedChainCerts = New-Object System.Collections.Generic.List[object]
$capturedChainStatus = @()
$capturedErrors = [System.Net.Security.SslPolicyErrors]::None

try {
    # --- TCP-Verbindung mit Timeout ---------------------------------------
    $tcp = New-Object System.Net.Sockets.TcpClient
    $iar = $tcp.BeginConnect($Server, $Port, $null, $null)
    if (-not $iar.AsyncWaitHandle.WaitOne([TimeSpan]::FromSeconds($TimeoutSeconds))) {
        throw (Get-ToolText "Timeout beim Verbinden zu $Server`:$Port nach $TimeoutSeconds s." "Timeout connecting to $Server`:$Port after $TimeoutSeconds s.")
    }
    $tcp.EndConnect($iar)
    $tcp.ReceiveTimeout = $TimeoutSeconds * 1000
    $tcp.SendTimeout    = $TimeoutSeconds * 1000
    $rawStream = $tcp.GetStream()

    # --- Bei STARTTLS: SMTP-Handshake im Klartext -------------------------
    if ($Mode -eq 'StartTls') {
        $reader = New-Object System.IO.StreamReader($rawStream, [System.Text.Encoding]::ASCII)
        $writer = New-Object System.IO.StreamWriter($rawStream, [System.Text.Encoding]::ASCII)
        $writer.NewLine = "`r`n"
        $writer.AutoFlush = $true

        # Server-Begruessung (220 ...)
        $banner = Read-SmtpLine $reader
        if ($banner -notmatch '^220') { throw (Get-ToolText "Unerwartete Begrüßung: $banner" "Unexpected banner: $banner") }

        # EHLO
        $writer.WriteLine("EHLO $([System.Net.Dns]::GetHostName())")
        do { $line = Read-SmtpLine $reader } while ($line -match '^250-')
        if ($line -notmatch '^250') { throw (Get-ToolText "EHLO fehlgeschlagen: $line" "EHLO failed: $line") }

        # STARTTLS
        $writer.WriteLine("STARTTLS")
        $line = Read-SmtpLine $reader
        if ($line -notmatch '^220') { throw (Get-ToolText "STARTTLS abgelehnt: $line" "STARTTLS rejected: $line") }
        # ab hier wird der Stream auf TLS hochgestuft
    }

    # --- TLS-Handshake; Zertifikat via Callback abgreifen -----------------
    $validationCallback = {
        param($senderObj, $certificate, $chain, $sslPolicyErrors)
        # Kopie: Das übergebene Objekt gibt .NET nach dem Handshake frei, danach sind alle Felder leer.
        $script:capturedCert   = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($certificate)
        $script:capturedErrors = $sslPolicyErrors
        # Kette JETZT herauskopieren - das $chain-Objekt ist nach dem
        # Handshake nicht mehr gueltig.
        if ($chain) {
            foreach ($el in $chain.ChainElements) {
                $script:capturedChainCerts.Add(
                    (New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($el.Certificate)))
            }
            $script:capturedChainStatus = $chain.ChainStatus
        }
        return $true   # trotz evtl. Fehlern akzeptieren, nur zur Anzeige
    }

    $ssl = New-Object System.Net.Security.SslStream(
        $rawStream, $false,
        [System.Net.Security.RemoteCertificateValidationCallback]$validationCallback)

    # SNI = Servername; Protokoll aushandeln lassen
    $ssl.AuthenticateAsClient($Server)

    if (-not $script:capturedCert) {
        throw (Get-ToolText "Kein Zertifikat empfangen (TLS-Handshake ohne Server-Zertifikat?)." "No certificate received (TLS handshake without a server certificate?).")
    }

    $cert = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2($script:capturedCert)

    # --- Ausgabe: Verbindung ----------------------------------------------
    Write-Host ""
    Write-Host (Get-ToolText "=== TLS-Verbindung ===" "=== TLS connection ===") -ForegroundColor Green
    [PSCustomObject]([ordered]@{
        (Get-ToolText 'TLS-Protokoll' 'TLS protocol')      = $ssl.SslProtocol
        'Cipher'                                           = $ssl.CipherAlgorithm
        (Get-ToolText 'Cipher-Stärke' 'Cipher strength')   = "$($ssl.CipherStrength) bit"
        'Hash'                                             = $ssl.HashAlgorithm
        'Key-Exchange'                                     = $ssl.KeyExchangeAlgorithm
        (Get-ToolText 'Policy-Fehler' 'Policy errors')     = $script:capturedErrors
    }) | Format-List

    # --- Ausgabe: Zertifikat ----------------------------------------------
    $sanExt = $cert.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.17' }
    $san = if ($sanExt) { $sanExt.Format($false) } else { Get-ToolText '(keine)' '(none)' }

    $daysLeft = [math]::Round(($cert.NotAfter - (Get-Date)).TotalDays, 1)

    Write-Host (Get-ToolText "=== Server-Zertifikat ===" "=== Server certificate ===") -ForegroundColor Green
    [PSCustomObject]([ordered]@{
        (Get-ToolText 'Antragsteller (Subject)' 'Subject')        = $cert.Subject
        (Get-ToolText 'Aussteller (Issuer)' 'Issuer')             = $cert.Issuer
        (Get-ToolText 'Seriennummer' 'Serial number')             = $cert.SerialNumber
        'Thumbprint (SHA1)'                                       = $cert.Thumbprint
        (Get-ToolText 'Gültig ab' 'Valid from')                   = $cert.NotBefore
        (Get-ToolText 'Gültig bis' 'Valid until')                 = $cert.NotAfter
        (Get-ToolText 'Verbleibende Tage' 'Days remaining')       = $daysLeft
        (Get-ToolText 'Aktuell gültig' 'Currently valid')         = ($cert.NotBefore -le (Get-Date)) -and ($cert.NotAfter -ge (Get-Date))
        (Get-ToolText 'Signatur-Algorithmus' 'Signature algorithm')   = $cert.SignatureAlgorithm.FriendlyName
        (Get-ToolText 'Public-Key-Algorithmus' 'Public key algorithm') = $cert.PublicKey.Oid.FriendlyName
        (Get-ToolText 'Schlüssellänge' 'Key length')              = "$($cert.PublicKey.Key.KeySize) bit"
        'Subject Alt. Names'                                      = $san
        'Version'                                                 = "v$($cert.Version)"
    }) | Format-List

    # SHA-256 Thumbprint (nicht direkt als Property vorhanden)
    $sha256 = [System.Security.Cryptography.SHA256]::Create()
    $hash256 = ($sha256.ComputeHash($cert.RawData) | ForEach-Object { $_.ToString('X2') }) -join ''
    Write-Host "Thumbprint (SHA256): $hash256" -ForegroundColor Gray

    # --- Kette ausgeben ----------------------------------------------------
    if ($script:capturedChainCerts.Count -gt 0) {
        Write-Host ""
        Write-Host (Get-ToolText "=== Zertifikatskette (auf diesem Rechner gebildet) ===" "=== Certificate chain (built on this computer) ===") -ForegroundColor Green
        $i = 0
        foreach ($c in $script:capturedChainCerts) {
            Write-Host ("[{0}] {1}" -f $i, $c.Subject)
            Write-Host ((Get-ToolText "     Aussteller: {0}" "     Issuer: {0}") -f $c.Issuer)
            Write-Host ((Get-ToolText "     Gültig bis: {0}  Thumbprint: {1}" "     Valid until: {0}  Thumbprint: {1}") -f $c.NotAfter, $c.Thumbprint)
            $i++
        }
        if ($script:capturedChainStatus.Count -gt 0) {
            Write-Host (Get-ToolText "Ketten-Status:" "Chain status:") -ForegroundColor Yellow
            $script:capturedChainStatus | ForEach-Object {
                Write-Host ("     {0}: {1}" -f $_.Status, $_.StatusInformation.Trim()) -ForegroundColor Yellow
            }
        }
    }

    # --- Export ------------------------------------------------------------
    if ($ExportPath) {
        # Ziel-Dateinamen bestimmen
        if ((Test-Path -LiteralPath $ExportPath -PathType Container) -or
            $ExportPath.EndsWith('\') -or $ExportPath.EndsWith('/')) {
            $safeName = ($Server -replace '[^\w\.\-]', '_')
            $cerPath  = Join-Path $ExportPath "$($safeName)_$Port.cer"
        } else {
            $cerPath = $ExportPath
            $dir = Split-Path -Parent $cerPath
            if ($dir -and -not (Test-Path -LiteralPath $dir)) {
                New-Item -ItemType Directory -Path $dir -Force | Out-Null
            }
        }

        # DER (.cer)
        [System.IO.File]::WriteAllBytes($cerPath, $cert.Export(
            [System.Security.Cryptography.X509Certificates.X509ContentType]::Cert))
        Write-Host ""
        Write-Host (Get-ToolText "Exportiert (DER):  $cerPath" "Exported (DER):  $cerPath") -ForegroundColor Cyan

        # PEM (.pem) zusaetzlich
        $pemPath = [System.IO.Path]::ChangeExtension($cerPath, '.pem')
        $b64 = [Convert]::ToBase64String($cert.RawData, 'InsertLineBreaks')
        $pem = "-----BEGIN CERTIFICATE-----`r`n$b64`r`n-----END CERTIFICATE-----`r`n"
        [System.IO.File]::WriteAllText($pemPath, $pem)
        Write-Host (Get-ToolText "Exportiert (PEM):  $pemPath" "Exported (PEM):  $pemPath") -ForegroundColor Cyan

        # Kette als PKCS#7 (.p7b)
        if ($ExportChain -and $script:capturedChainCerts.Count -gt 0) {
            $p7bPath = [System.IO.Path]::ChangeExtension($cerPath, '.p7b')
            $col = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2Collection
            foreach ($c in $script:capturedChainCerts) { $col.Add($c) | Out-Null }
            [System.IO.File]::WriteAllBytes($p7bPath, $col.Export(
                [System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs7))
            Write-Host (Get-ToolText "Exportiert (Kette, PKCS#7): $p7bPath" "Exported (chain, PKCS#7): $p7bPath") -ForegroundColor Cyan
        }
    }
}
finally {
    if ($ssl)       { $ssl.Dispose() }
    if ($rawStream) { $rawStream.Dispose() }
    if ($tcp)       { $tcp.Close() }
}
Wait-ToolWindow
