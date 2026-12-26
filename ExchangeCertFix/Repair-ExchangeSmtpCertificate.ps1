<#
.SYNOPSIS
    Diagnoses and remediates issues preventing the default SMTP certificate
    from being replaced on Exchange Server.

.DESCRIPTION
    Common root causes covered by this script:
      1. Private key stored in a CNG Key Storage Provider (KSP) instead of a
         legacy CSP. Exchange transport cannot use CNG keys reliably.
      2. Missing ACL on the private key for NETWORK SERVICE. Import-ExchangeCertificate
         does not grant it; Enable-ExchangeCertificate -Services SMTP does (measured on
         Exchange SE: no ACE after import, Read ACE right after enabling SMTP).
      3. The "Overwrite the existing default SMTP certificate?" question. Without -Force
         Exchange asks it AFTER it has already added SMTP and the ACL; answering No keeps
         the internal transport certificate (msExchServerInternalTLSCert), Yes or -Force
         replaces it. In a non-interactive session the question throws instead.
      4. Receive Connectors with a hard-coded TlsCertificateName pointing to an
         superseded, expired or missing certificate, which overrides the default SMTP
         certificate. Connectors that name another valid certificate are only listed.
      5. Stale expired certificates still carrying the SMTP service flag.
      6. Transport services holding a handle on the previous certificate.
      7. Internal transport certificate pointing to a certificate that is gone from
         the store or expired (transport event 12013 "could not load the certificate
         with thumbprint ... from the personal store"). Fix: make the target the
         default, restore a valid self-signed Exchange certificate as default
         (Microsoft's recommendation), or create a new self-signed one.
      8. "Exchange Back End" site (port 444) bound to a certificate that is expired
         or gone - typically after the self-signed certificate reached its 5 years.

    The script is read-only by default. Every write operation is presented as an
    explicit prompt. Nothing is changed without confirmation.

.PARAMETER Thumbprint
    Target certificate thumbprint. If omitted, a numbered list of all Exchange
    certificates is shown; Enter takes the newest valid CA-issued one.

.PARAMETER WorkingFolder
    Folder used for temporary PFX export during CSP conversion.
    Default: $env:TEMP

.PARAMETER DiagnoseOnly
    Runs all checks and prints the report, but never offers any remediation.

.PARAMETER KeepDefaultSmtp
    Enables SMTP on the target certificate WITHOUT making it the internal transport
    (default SMTP) certificate. Without this switch the script recommends Yes or No
    based on the current default and asks.

.PARAMETER RestoreSelfSignedDefault
    Makes a valid self-signed Exchange certificate (CN=<server>) the internal transport
    certificate again - or creates a new one if none is valid. Runs even if no other
    issue was found. Microsoft: "Typically, you don't need to replace the default
    certificate with a certificate from a commercial CA".

.EXAMPLE
    .\Repair-ExchangeSmtpCertificate.ps1

.EXAMPLE
    .\Repair-ExchangeSmtpCertificate.ps1 -Thumbprint AABBCC... -DiagnoseOnly

.NOTES
    Author  : AZITC - Alexander Zarenko IT Consulting
    Requires: Exchange Management Shell, PowerShell 5.1, local administrator
    Tested  : Exchange 2016 / 2019 / SE
#>

[CmdletBinding()]
param(
    [Parameter(Mandatory = $false)]
    [ValidatePattern('^[0-9A-Fa-f]{40}$')]
    [string]$Thumbprint,

    [Parameter(Mandatory = $false)]
    [string]$WorkingFolder = $env:TEMP,

    [Parameter(Mandatory = $false)]
    [switch]$DiagnoseOnly,

    [Parameter(Mandatory = $false)]
    [switch]$KeepDefaultSmtp,

    [Parameter(Mandatory = $false)]
    [switch]$RestoreSelfSignedDefault
)

if ($KeepDefaultSmtp -and $RestoreSelfSignedDefault) {
    throw '-KeepDefaultSmtp and -RestoreSelfSignedDefault exclude each other.'
}

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.4.0'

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



#region ---------------------------------------------------------- Helper functions

$script:ChangeLog = New-Object System.Collections.ArrayList

function Write-Section {
    param([string]$Text)
    Write-Host ''
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
    Write-Host "  $Text" -ForegroundColor Cyan
    Write-Host ('=' * 78) -ForegroundColor DarkCyan
}

function Write-Info    { param([string]$m) Write-Host "[INFO]  $m" -ForegroundColor Gray }
function Write-Ok      { param([string]$m) Write-Host "[OK]    $m" -ForegroundColor Green }
function Write-Warn    { param([string]$m) Write-Host "[WARN]  $m" -ForegroundColor Yellow }
function Write-Problem { param([string]$m) Write-Host "[ISSUE] $m" -ForegroundColor Red }
function Write-Action  { param([string]$m) Write-Host "[WRITE] $m" -ForegroundColor Magenta }

function Confirm-Write {
    <#
        Central confirmation gate. Every write operation in this script must be
        routed through this function. Returns $true only on explicit consent.
    #>
    param(
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $false)][string]$Detail,
        [Parameter(Mandatory = $false)][string]$Impact
    )

    if ($DiagnoseOnly) {
        Write-Info (Get-ToolText "Modus DiagnoseOnly - Behebung übersprungen: $Action" "DiagnoseOnly mode - skipping remediation: $Action")
        return $false
    }

    Write-Host ''
    Write-Host '---------------------------------------------------------------' -ForegroundColor DarkYellow
    Write-Action (Get-ToolText "Vorgeschlagene Änderung: $Action" "Proposed change: $Action")
    if ($Detail) { Write-Host (Get-ToolText "        Detail : $Detail" "        Detail : $Detail") -ForegroundColor Gray }
    if ($Impact) { Write-Host (Get-ToolText "        Auswirkung: $Impact" "        Impact : $Impact") -ForegroundColor Yellow }
    Write-Host '---------------------------------------------------------------' -ForegroundColor DarkYellow

    do {
        $answer = Read-Host (Get-ToolText 'Änderung anwenden? [j] Ja  [n] Nein  [a] Skript abbrechen' 'Apply this change? [y] Yes  [n] No  [a] Abort script')
        switch ($answer.ToLower()) {
            'y' { return $true }
            'j' { return $true }
            'n' { Write-Info (Get-ToolText 'Vom Benutzer übersprungen.' 'Skipped by user.'); return $false }
            'a' { Stop-ByUser }
            default { Write-Host (Get-ToolText 'Bitte j, n oder a eingeben.' 'Please enter y, n or a.') -ForegroundColor Red }
        }
    } while ($true)
}

function Stop-ByUser {
    # Changes made before the abort stay in place, so name them and what is still missing.
    Write-Warn (Get-ToolText 'Vom Benutzer abgebrochen.' 'Aborted by user.')
    if ($script:ChangeLog.Count) {
        Write-Host (Get-ToolText 'Vor dem Abbruch bereits geändert:' 'Already changed before the abort:') -ForegroundColor Yellow
        foreach ($entry in $script:ChangeLog) { Write-Host "  * $entry" -ForegroundColor Yellow }
        if ($restartRequired) {
            Write-Warn (Get-ToolText 'Erst nach einem Neustart der Transportdienste aktiv:' 'Not active until the transport services are restarted:')
            Write-Host '        Restart-Service MSExchangeTransport, MSExchangeFrontEndTransport' -ForegroundColor Gray
        }
    }
    else { Write-Info (Get-ToolText 'Es wurden keine Änderungen vorgenommen.' 'No changes were applied.') }
    Wait-ToolWindow
    exit 1
}

function Add-ChangeLogEntry {
    param([string]$Entry)
    [void]$script:ChangeLog.Add($Entry)
}

function Add-Unchecked {
    # A failed query is neither OK nor an issue: name it now and again in the summary.
    param([string]$What, [string]$Reason)
    Write-Warn (Get-ToolText "$What - konnte nicht geprüft werden: $Reason" "$What - could not be checked: $Reason")
    [void]$script:Unchecked.Add("$What ($Reason)")
}

function Find-ExchangeCertificate {
    # The certificate with this thumbprint, $null if there is none. Throws if the query fails:
    # with -Thumbprint, Exchange reports both cases as an error.
    param([Parameter(Mandatory = $true)][string]$Thumbprint)
    Get-ExchangeCertificate -ErrorAction Stop | Where-Object { $_.Thumbprint -eq $Thumbprint } | Select-Object -First 1
}

function Test-ExchangeShell {
    # Started outside the Exchange Management Shell, the snap-in is loaded here.
    if (-not (Get-Command Get-ExchangeCertificate -ErrorAction SilentlyContinue)) {
        if ($PSVersionTable.PSEdition -eq 'Core') {
            Write-Problem (Get-ToolText 'Dieses Skript braucht Windows PowerShell 5.1. Mit powershell.exe statt pwsh.exe starten.' 'This script needs Windows PowerShell 5.1. Start it with powershell.exe instead of pwsh.exe.')
            return $false
        }
        $snapin = 'Microsoft.Exchange.Management.PowerShell.SnapIn'
        if (Get-PSSnapin -Registered -Name $snapin -ErrorAction SilentlyContinue) {
            try { Add-PSSnapin $snapin -ErrorAction Stop }
            catch { Write-Problem (Get-ToolText "Das Exchange-Snap-in ließ sich nicht laden: $($_.Exception.Message)" "The Exchange snap-in could not be loaded: $($_.Exception.Message)") }
        }
    }
    if (-not (Get-Command Get-ExchangeCertificate -ErrorAction SilentlyContinue)) {
        Write-Problem (Get-ToolText 'Exchange-Cmdlets sind in dieser Sitzung nicht verfügbar.' 'Exchange cmdlets are not available in this session.')
        Write-Info    (Get-ToolText 'Dieses Skript auf einem Exchange-Server ausführen.' 'Run this script on an Exchange server.')
        return $false
    }
    return $true
}

function Test-Elevation {
    $id = [Security.Principal.WindowsIdentity]::GetCurrent()
    $pr = New-Object Security.Principal.WindowsPrincipal($id)
    return $pr.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Restart-Elevated {
    # Starts the script again with administrative rights and the same parameters.
    param([Collections.IDictionary]$Parameters)
    $list = @('-NoProfile', '-NoExit', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"")
    foreach ($k in $Parameters.Keys) {
        if ($Parameters[$k] -is [switch]) { if ($Parameters[$k]) { $list += "-$k" } }
        else { $list += @("-$k", "`"$($Parameters[$k])`"") }
    }
    Write-Info (Get-ToolText 'Administratorrechte werden gebraucht. Neustart in einem neuen Fenster ...' 'Administrative rights are needed. Restarting in a new window ...')
    Start-Process -FilePath powershell.exe -Verb RunAs -ArgumentList $list -ErrorAction Stop
}

function Get-CertificateProviderName {
    <#
        Returns the cryptographic provider name of the private key.
        A CNG provider ("Key Storage Provider") is the primary root cause for
        SMTP certificates that cannot be activated by Exchange.
    #>
    param([Parameter(Mandatory = $true)][string]$Thumbprint)

    $result = [PSCustomObject]@{
        ProviderName = $null
        IsCng        = $false
        HasPrivateKey = $false
        KeyContainer = $null
    }

    $cert = Get-Item -Path ("Cert:\LocalMachine\My\$Thumbprint") -ErrorAction SilentlyContinue
    if (-not $cert) { return $result }

    $result.HasPrivateKey = $cert.HasPrivateKey
    if (-not $cert.HasPrivateKey) { return $result }

    # certutil is the most reliable way to read the provider on PS 5.1 without
    # touching the CNG/CAPI interop APIs directly.
    $certutil = certutil -store My $Thumbprint 2>&1 | Out-String

    $match = [regex]::Match($certutil, 'Provider\s*=\s*(.+)')
    if ($match.Success) {
        $result.ProviderName = $match.Groups[1].Value.Trim()
    }

    $containerMatch = [regex]::Match($certutil, 'Key Container\s*=\s*(.+)')
    if ($containerMatch.Success) {
        $result.KeyContainer = $containerMatch.Groups[1].Value.Trim()
    }

    if ($result.ProviderName -and $result.ProviderName -match 'Key Storage Provider') {
        $result.IsCng = $true
    }

    # Fallback detection when certutil output is unexpected
    if (-not $result.ProviderName) {
        try {
            if ($cert.PrivateKey -eq $null) {
                # No legacy CSP object exposed -> almost certainly CNG
                $result.IsCng = $true
                $result.ProviderName = 'Unknown (no legacy CSP handle - likely CNG)'
            }
            else {
                $result.ProviderName = $cert.PrivateKey.CspKeyContainerInfo.ProviderName
            }
        }
        catch {
            $result.IsCng = $true
            $result.ProviderName = 'Unknown (private key not accessible via CSP)'
        }
    }

    return $result
}

function Get-PrivateKeyFilePath {
    <#
        Resolves the on-disk private key file for a certificate so that its ACL
        can be inspected and corrected.
    #>
    param([Parameter(Mandatory = $true)][string]$Thumbprint)

    $cert = Get-Item -Path ("Cert:\LocalMachine\My\$Thumbprint") -ErrorAction SilentlyContinue
    if (-not $cert -or -not $cert.HasPrivateKey) { return $null }

    $containerName = $null

    try {
        if ($cert.PrivateKey -and $cert.PrivateKey.CspKeyContainerInfo) {
            $containerName = $cert.PrivateKey.CspKeyContainerInfo.UniqueKeyContainerName
        }
    }
    catch { }

    if (-not $containerName) {
        try {
            $cng = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($cert)
            if ($cng -and $cng.Key) {
                $containerName = $cng.Key.UniqueName
            }
        }
        catch { }
    }

    if (-not $containerName) { return $null }

    $searchRoots = @(
        (Join-Path $env:ProgramData 'Microsoft\Crypto\RSA\MachineKeys'),
        (Join-Path $env:ProgramData 'Microsoft\Crypto\Keys')
    )

    foreach ($root in $searchRoots) {
        if (-not (Test-Path $root)) { continue }
        $file = Join-Path $root $containerName
        if (Test-Path $file) { return $file }
    }

    return $null
}

function Test-PrivateKeyAcl {
    <#
        Exchange transport runs as NETWORK SERVICE and requires read access to
        the private key file.
    #>
    param([Parameter(Mandatory = $true)][string]$KeyFilePath)

    $result = [PSCustomObject]@{
        Path              = $KeyFilePath
        NetworkServiceOk  = $false
        Identities        = @()
    }

    try {
        $acl = Get-Acl -Path $KeyFilePath -ErrorAction Stop
        $result.Identities = $acl.Access | ForEach-Object {
            '{0} : {1}' -f $_.IdentityReference, $_.FileSystemRights
        }

        foreach ($ace in $acl.Access) {
            $identity = $ace.IdentityReference.Value
            if ($identity -match 'NETWORK SERVICE|NETZWERKDIENST|S-1-5-20') {
                $read = [System.Security.AccessControl.FileSystemRights]::Read
                if ($ace.AccessControlType -eq 'Allow' -and
                    ((($ace.FileSystemRights -band $read) -eq $read) -or
                     $ace.FileSystemRights.ToString() -match 'FullControl')) {
                    $result.NetworkServiceOk = $true
                }
            }
        }
    }
    catch {
        Write-Warn (Get-ToolText "ACL von '$KeyFilePath' nicht lesbar: $($_.Exception.Message)" "Could not read ACL of '$KeyFilePath': $($_.Exception.Message)")
    }

    return $result
}

function Get-InternalTransportCertificate {
    <#
        Reads the internal transport ("default SMTP") certificate of a server from AD
        (msExchServerInternalTLSCert). Get-TransportService caches this value per
        session, so AD is the authoritative source. Returns $null if the attribute is
        empty, or an object with Error set if it cannot be read.
    #>
    param([string]$Server = $env:COMPUTERNAME)
    try {
        $cfg = ([ADSI]'LDAP://RootDSE').configurationNamingContext.ToString()
        $searcher = New-Object System.DirectoryServices.DirectorySearcher(
            [ADSI]"LDAP://$cfg", "(&(objectClass=msExchExchangeServer)(cn=$Server))")
        [void]$searcher.PropertiesToLoad.Add('msexchserverinternaltlscert')
        $hit = $searcher.FindOne()
        if (-not $hit) { return [PSCustomObject]@{ Error = (Get-ToolText "Exchange-Serverobjekt '$Server' nicht im AD gefunden." "Exchange server object '$Server' not found in AD.") } }
        $raw = $hit.Properties['msexchserverinternaltlscert']
        if (-not $raw -or $raw.Count -eq 0) { return $null }
        $c = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2(, [byte[]]$raw[0])
        return [PSCustomObject]@{
            Thumbprint   = $c.Thumbprint
            Subject      = $c.Subject
            NotAfter     = $c.NotAfter
            IsSelfSigned = ($c.Subject -eq $c.Issuer)
            InStore      = [bool](Test-Path -LiteralPath "Cert:\LocalMachine\My\$($c.Thumbprint)")
            Error        = $null
        }
    }
    catch {
        return [PSCustomObject]@{ Error = $_.Exception.Message }
    }
}

function Get-DefaultSmtpRecommendation {
    <#
        What to do with the internal transport (default SMTP) certificate. Pure function
        (no Exchange calls) so it can be tested.
          Keep              - current default is a valid self-signed Exchange certificate
          RestoreSelfSigned - default is CA-issued or broken, and a valid self-signed
                              Exchange certificate exists (Microsoft's recommendation)
          CreateSelfSigned  - default is broken and no valid self-signed one exists
          Overwrite         - default is a valid CA-issued certificate and no valid
                              self-signed one exists: move it to the target
          AlreadyDefault    - the target already is the default (and it is self-signed,
                              or no self-signed alternative exists)
          Broken            - $true when the current default is missing, gone or expired
    #>
    param(
        $Current,
        [Parameter(Mandatory = $true)]$Target,
        [bool]$SelfSignedAvailable = $false,
        [datetime]$Now = (Get-Date)
    )
    $r = { param($a, $why, $broken) [PSCustomObject]@{ Action = $a; Reason = $why; Broken = [bool]$broken } }
    if ($Current -and $Current.Error) {
        return & $r 'Unknown' (Get-ToolText "Das interne Transportzertifikat ließ sich nicht lesen: $($Current.Error)" "The internal transport certificate could not be read: $($Current.Error)") $false
    }

    $why = $null
    if ($null -eq $Current)            { $why = Get-ToolText 'Für diesen Server ist kein internes Transportzertifikat gesetzt.' 'No internal transport certificate is set for this server.' }
    elseif (-not $Current.InStore)     { $why = Get-ToolText "Der Standard verweist auf $($Current.Thumbprint), das nicht mehr im lokalen Speicher liegt (Transport-Ereignis 12013)." "The default points to $($Current.Thumbprint), which is no longer in the local store (transport event 12013)." }
    elseif ($Current.NotAfter -lt $Now){ $why = Get-ToolText "Der Standard $($Current.Thumbprint) ist am $($Current.NotAfter.ToString('yyyy-MM-dd')) abgelaufen." "The default $($Current.Thumbprint) expired on $($Current.NotAfter.ToString('yyyy-MM-dd'))." }
    if ($why) {
        if ($SelfSignedAvailable) { return & $r 'RestoreSelfSigned' ($why + (Get-ToolText ' Ein gültiges selbstsigniertes Exchange-Zertifikat ist vorhanden - es zum Standard machen.' ' A valid self-signed Exchange certificate exists - make it the default.')) $true }
        return & $r 'CreateSelfSigned' ($why + (Get-ToolText ' Kein gültiges selbstsigniertes Exchange-Zertifikat vorhanden - ein neues anlegen.' ' No valid self-signed Exchange certificate exists - create a new one.')) $true
    }

    if ($Current.IsSelfSigned) {
        if ($Current.Thumbprint -eq $Target.Thumbprint) { return & $r 'AlreadyDefault' (Get-ToolText 'Das Ziel ist bereits das interne Transportzertifikat.' 'The target already is the internal transport certificate.') $false }
        return & $r 'Keep' (Get-ToolText 'Der Standard ist ein gültiges selbstsigniertes Exchange-Zertifikat. Für TLS zwischen Exchange-Servern behalten; es folgt nicht dem öffentlichen Erneuerungszyklus.' 'The default is a valid self-signed Exchange certificate. Keep it for TLS between Exchange servers; it does not follow the public renewal cycle.') $false
    }

    # Valid, CA-issued default.
    if ($SelfSignedAvailable) {
        return & $r 'RestoreSelfSigned' (Get-ToolText "Der Standard ist das CA-ausgestellte Zertifikat $($Current.Subject). Microsoft: Für internes SMTP ist ein kommerzielles Zertifikat normalerweise nicht nötig - es ist ein gültiges selbstsigniertes Exchange-Zertifikat vorhanden, das wieder zum Standard machen." "The default is the CA-issued certificate $($Current.Subject). Microsoft: a commercial certificate is typically not needed for internal SMTP - a valid self-signed Exchange certificate exists, make it the default again.") $false
    }
    if ($Current.Thumbprint -eq $Target.Thumbprint) { return & $r 'AlreadyDefault' (Get-ToolText 'Das Ziel ist bereits das interne Transportzertifikat.' 'The target already is the internal transport certificate.') $false }
    return & $r 'Overwrite' (Get-ToolText "Der Standard ist das CA-ausgestellte Zertifikat $($Current.Subject) - meist genau das abzulösende, und es gibt keine gültige selbstsignierte Alternative. Den Standard auf das Ziel verschieben." "The default is the CA-issued certificate $($Current.Subject) - usually the one being replaced, and no valid self-signed alternative exists. Move the default to the target.") $false
}

function ConvertFrom-NetshSslCert {
    <#
        Parses "netsh http show sslcert" output into bindings (IpPort, Thumbprint,
        AppId). Pure function so it can be tested; field names are matched loosely
        because netsh labels are localized only in parts.
    #>
    param([string]$Text)
    $result = @()
    $cur = $null
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^\s*(IP:port|Hostname:port)\s*:\s*(\S+)') {
            if ($cur) { $result += [PSCustomObject]$cur }
            $cur = [ordered]@{ IpPort = $Matches[2]; Thumbprint = $null; AppId = $null }
        }
        elseif ($cur -and $line -match '^\s*Certificate Hash\s*:\s*([0-9a-fA-F]{40})') { $cur.Thumbprint = $Matches[1].ToUpper() }
        elseif ($cur -and $line -match '^\s*Application ID\s*:\s*(\{[0-9a-fA-F-]{36}\})') { $cur.AppId = $Matches[1] }
    }
    if ($cur) { $result += [PSCustomObject]$cur }
    return $result
}

function Get-BackendBinding {
    <#
        HTTPS bindings of the "Exchange Back End" site (port 444) with the state of the
        bound certificate.
    #>
    $text = (netsh http show sslcert 2>$null | Out-String)
    $bindings = @(ConvertFrom-NetshSslCert -Text $text | Where-Object { $_.IpPort -match ':444$' })
    foreach ($b in $bindings) {
        $c = if ($b.Thumbprint) { Get-Item -LiteralPath "Cert:\LocalMachine\My\$($b.Thumbprint)" -ErrorAction SilentlyContinue }
        $b | Add-Member -NotePropertyName InStore  -NotePropertyValue ([bool]$c)
        $b | Add-Member -NotePropertyName NotAfter -NotePropertyValue $(if ($c) { $c.NotAfter } else { $null })
        $b | Add-Member -NotePropertyName Subject  -NotePropertyValue $(if ($c) { $c.Subject } else { $null })
    }
    return $bindings
}

function Get-SelfSignedCandidate {
    <#
        A valid self-signed Exchange server certificate (CN=<server>, private key,
        more than 30 days left). Prefers the one bound to the Exchange Back End site.
        Throws if the certificates cannot be read; $null means there is none.
    #>
    param([string[]]$PreferThumbprint = @())
    $limit = (Get-Date).AddDays(30)
    $all = @(Get-ExchangeCertificate -ErrorAction Stop | Where-Object {
        $_.IsSelfSigned -and $_.Subject -eq "CN=$env:COMPUTERNAME" -and $_.HasPrivateKey -and $_.NotAfter -gt $limit
    })
    if ($all.Count -eq 0) { return $null }
    $preferred = @($all | Where-Object { $PreferThumbprint -contains $_.Thumbprint })
    if ($preferred.Count -gt 0) { return $preferred[0] }
    return ($all | Sort-Object NotAfter -Descending | Select-Object -First 1)
}

function New-SelfSignedExchangeCertificate {
    <#
        Creates a new self-signed Exchange certificate like Setup does (CN=<server>,
        SAN server name + FQDN, 5 years), but WITHOUT services - so it cannot take
        over the IIS front end binding. Services are assigned explicitly afterwards.
    #>
    $fqdn = (Get-ExchangeServer -Identity $env:COMPUTERNAME -ErrorAction Stop).Fqdn
    $names = @($env:COMPUTERNAME, $fqdn) | Select-Object -Unique
    return New-ExchangeCertificate -SubjectName "CN=$env:COMPUTERNAME" -DomainName $names `
        -FriendlyName 'Microsoft Exchange' -Services None -PrivateKeyExportable $true -Force -ErrorAction Stop
}

function Get-SmtpCertificateSnapshot {
    <#
        Returns the current state of all Exchange certificates carrying the SMTP
        service flag, plus the TlsCertificateName of every Receive Connector.
        Used for the before/after comparison.
    #>
    $snapshot = [PSCustomObject]@{
        Timestamp          = Get-Date
        SmtpCertificates   = @()
        SmtpError          = $null
        ReceiveConnectors  = @()
        ConnectorError     = $null
        InternalTransport  = Get-InternalTransportCertificate
        Backend            = @(Get-BackendBinding)
    }

    try { $snapshot.SmtpCertificates = @(
        Get-ExchangeCertificate -ErrorAction Stop |
            Where-Object { $_.Services -match 'SMTP' } |
            Select-Object Thumbprint,
                          Subject,
                          NotAfter,
                          IsSelfSigned,
                          @{ Name = 'Services'; Expression = { $_.Services.ToString() } }
    ) } catch { $snapshot.SmtpError = $_.Exception.Message }

    try { $snapshot.ReceiveConnectors = @(
        Get-ReceiveConnector -ErrorAction Stop |
            Select-Object @{ Name = 'Identity';           Expression = { $_.Identity.ToString() } },
                          @{ Name = 'TlsCertificateName'; Expression = { if ($_.TlsCertificateName) { $_.TlsCertificateName.ToString() } else { '<not set>' } } }
    ) } catch { $snapshot.ConnectorError = $_.Exception.Message }

    return $snapshot
}

function Show-SmtpCertificateSnapshot {
    param(
        [Parameter(Mandatory = $true)]$Snapshot,
        [Parameter(Mandatory = $true)][string]$Label
    )

    Write-Section (Get-ToolText "$Label - Zustand des Standard-SMTP-Zertifikats" "$Label - default SMTP certificate state")

    if ($Snapshot.SmtpError) {
        Write-Warn (Get-ToolText "Zertifikate mit SMTP-Dienstkennzeichen: nicht lesbar: $($Snapshot.SmtpError)" "Certificates with SMTP service flag: not readable: $($Snapshot.SmtpError)")
    }
    elseif ($Snapshot.SmtpCertificates.Count -eq 0) {
        Write-Warn (Get-ToolText 'Derzeit trägt kein Zertifikat das SMTP-Dienstkennzeichen.' 'No certificate currently carries the SMTP service flag.')
    }
    else {
        Write-Host ''
        Write-Host (Get-ToolText 'Zertifikate mit SMTP-Dienstkennzeichen:' 'Certificates with SMTP service flag:') -ForegroundColor White
        $Snapshot.SmtpCertificates |
            Format-Table Thumbprint, Subject, NotAfter, IsSelfSigned, Services -AutoSize |
            Out-String -Width 200 |
            Write-Host
    }

    $it = $Snapshot.InternalTransport
    Write-Host (Get-ToolText 'Internes Transportzertifikat (Standard-SMTP), aus dem AD:' 'Internal transport (default SMTP) certificate, from AD:') -ForegroundColor White
    if ($null -eq $it)   { Write-Host (Get-ToolText '  <nicht gesetzt>' '  <not set>') -ForegroundColor Yellow }
    elseif ($it.Error)   { Write-Host (Get-ToolText "  <nicht lesbar: $($it.Error)>" "  <unreadable: $($it.Error)>") -ForegroundColor Yellow }
    else {
        $flags = @()
        if ($it.IsSelfSigned)              { $flags += (Get-ToolText 'selbstsigniert' 'self-signed') }
        if (-not $it.InStore)              { $flags += (Get-ToolText 'NICHT IM SPEICHER' 'NOT IN STORE') }
        if ($it.NotAfter -lt (Get-Date))   { $flags += (Get-ToolText 'ABGELAUFEN' 'EXPIRED') }
        Write-Host ((Get-ToolText "  {0}  {1}  bis {2}  {3}" "  {0}  {1}  until {2}  {3}") -f $it.Thumbprint, $it.Subject, $it.NotAfter.ToString('yyyy-MM-dd'), ($flags -join ', '))
    }
    Write-Host ''

    Write-Host (Get-ToolText 'Bindung der Website "Exchange Back End" (Port 444):' 'Exchange Back End site (port 444) binding:') -ForegroundColor White
    if ($Snapshot.Backend.Count -eq 0) { Write-Host (Get-ToolText '  <keine Bindung auf Port 444 gefunden>' '  <no binding on port 444 found>') -ForegroundColor Yellow }
    foreach ($b in $Snapshot.Backend) {
        $state = if (-not $b.InStore) { Get-ToolText 'NICHT IM SPEICHER' 'NOT IN STORE' } elseif ($b.NotAfter -lt (Get-Date)) { Get-ToolText 'ABGELAUFEN' 'EXPIRED' } else { Get-ToolText "bis $($b.NotAfter.ToString('yyyy-MM-dd'))" "until $($b.NotAfter.ToString('yyyy-MM-dd'))" }
        Write-Host ("  {0}  {1}  {2}  {3}" -f $b.IpPort, $b.Thumbprint, $b.Subject, $state)
    }
    Write-Host ''

    Write-Host (Get-ToolText 'TLS-Zertifikatbindungen der Receive Connectors:' 'Receive Connector TLS certificate bindings:') -ForegroundColor White
    if ($Snapshot.ConnectorError) { Write-Host (Get-ToolText "  <nicht lesbar: $($Snapshot.ConnectorError)>" "  <not readable: $($Snapshot.ConnectorError)>") -ForegroundColor Yellow }
    $Snapshot.ReceiveConnectors |
        Format-Table Identity, TlsCertificateName -AutoSize |
        Out-String -Width 200 |
        Write-Host
}

function Select-ExchangeCertificate {
    <#
        Interactive selection dialog for the target certificate.
    #>
    $certs = @(Get-ExchangeCertificate -ErrorAction Stop | Sort-Object NotAfter -Descending)

    if ($certs.Count -eq 0) {
        Write-Problem (Get-ToolText 'Auf diesem Server wurden keine Exchange-Zertifikate gefunden.' 'No Exchange certificates found on this server.')
        return $null
    }

    Write-Section (Get-ToolText 'Zielzertifikat auswählen' 'Select target certificate')

    $index = 0
    $table = foreach ($c in $certs) {
        $index++
        $daysLeft = [math]::Round(($c.NotAfter - (Get-Date)).TotalDays)
        [PSCustomObject]@{
            '#'          = $index
            Thumbprint   = $c.Thumbprint
            Subject      = $c.Subject
            NotAfter     = $c.NotAfter.ToString('yyyy-MM-dd')
            DaysLeft     = $daysLeft
            Services     = $c.Services.ToString()
            SelfSigned   = $c.IsSelfSigned
        }
    }

    $table | Format-Table -AutoSize | Out-String -Width 220 | Write-Host

    # Suggestion: the CA-issued certificate that is valid now and expires last.
    $suggested = 0
    for ($i = 0; $i -lt $certs.Count -and -not $suggested; $i++) {
        if (-not $certs[$i].IsSelfSigned -and $certs[$i].NotAfter -gt (Get-Date) -and $certs[$i].NotBefore -le (Get-Date)) { $suggested = $i + 1 }
    }
    $hint = if ($suggested) { " [$suggested]" } else { '' }

    do {
        $choice = Read-Host (Get-ToolText "Nummer 1-$($certs.Count) eingeben, oder 'a' zum Abbrechen$hint" "Enter number 1-$($certs.Count), or 'a' to abort$hint")
        if ($choice -eq 'a') { Stop-ByUser }
        if (-not $choice -and $suggested) { $choice = "$suggested" }
        $parsed = 0
        $valid = [int]::TryParse($choice, [ref]$parsed) -and $parsed -ge 1 -and $parsed -le $certs.Count
        if (-not $valid) { Write-Host (Get-ToolText 'Ungültige Auswahl.' 'Invalid selection.') -ForegroundColor Red }
    } while (-not $valid)

    return $certs[$parsed - 1]
}

function Get-TlsCertificateName {
    <#
        Builds the "<I>Issuer<S>Subject" string required by Set-ReceiveConnector.
    #>
    param([Parameter(Mandatory = $true)]$Certificate)
    return ('<I>{0}<S>{1}' -f $Certificate.Issuer, $Certificate.Subject)
}

function Get-ConnectorBindingState {
    <#
        Judges the TlsCertificateName of a Receive Connector. Pure function (no Exchange calls).
          Match      - names the target certificate
          Superseded - names another certificate with the subject of the target (earlier issuer)
          Stale      - names a certificate that is missing or expired on this server
          Other      - names a different, valid certificate: deliberate, leave it alone
    #>
    param([string]$TlsName, $Target, [object[]]$Certificates)
    $norm = { param($s) ("$s" -replace '\s', '').ToUpperInvariant() }
    $name = & $norm $TlsName
    if ($name -eq (& $norm (Get-TlsCertificateName -Certificate $Target))) { return 'Match' }
    if ($name.EndsWith((& $norm "<S>$($Target.Subject)"))) { return 'Superseded' }
    $valid = @($Certificates | Where-Object { $_.NotAfter -gt (Get-Date) -and (& $norm (Get-TlsCertificateName -Certificate $_)) -eq $name })
    if ($valid.Count) { return 'Other' }
    return 'Stale'
}

function Get-ConnectorReport {
    <#
        Receive Connectors with a TlsCertificateName and their state. Connectors of other servers
        get the state 'Remote': their certificate store is not known here. Throws if a query fails.
    #>
    param([Parameter(Mandatory = $true)]$Target)
    $certs = @(Get-ExchangeCertificate -ErrorAction Stop)
    foreach ($rc in @(Get-ReceiveConnector -ErrorAction Stop)) {
        if (-not $rc.TlsCertificateName) { continue }
        $server = ($rc.Identity.ToString() -split '\\')[0]
        [PSCustomObject]@{
            Identity = $rc.Identity
            Current  = $rc.TlsCertificateName.ToString()
            State    = if ($server -ne $env:COMPUTERNAME) { 'Remote' }
                       else { Get-ConnectorBindingState -TlsName $rc.TlsCertificateName.ToString() -Target $Target -Certificates $certs }
        }
    }
}

#endregion

#region ---------------------------------------------------------- Preflight

Clear-Host
# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'SMTP-Zertifikat reparieren' 'Repair SMTP certificate') + "  -  $script:BlogUrl" } catch { }

Write-Section (Get-ToolText 'Exchange-SMTP-Zertifikat - Diagnose und Behebung' 'Exchange SMTP certificate - diagnostics and remediation')
Write-Info (Get-ToolText "Server        : $env:COMPUTERNAME" "Server        : $env:COMPUTERNAME")
Write-Info (Get-ToolText "Ausgeführt als: $env:USERDOMAIN\$env:USERNAME" "Run as        : $env:USERDOMAIN\$env:USERNAME")
Write-Info (Get-ToolText "Modus         : $(if ($DiagnoseOnly) { 'NUR DIAGNOSE (nur lesen)' } else { 'INTERAKTIV (Änderungen brauchen Bestätigung)' })" `
                         "Mode          : $(if ($DiagnoseOnly) { 'DIAGNOSE ONLY (read-only)' } else { 'INTERACTIVE (write operations require confirmation)' })")
Write-Info (Get-ToolText "Arbeitsordner : $WorkingFolder" "Working folder: $WorkingFolder")

if (-not (Test-Elevation)) {
    if ((Test-ToolInteractive) -and $PSCommandPath) {
        try { Restart-Elevated -Parameters $PSBoundParameters; exit 0 }
        catch { Write-Problem (Get-ToolText "Neustart mit Administratorrechten gescheitert: $($_.Exception.Message)" "Restarting with administrative rights failed: $($_.Exception.Message)") }
    }
    Write-Problem (Get-ToolText 'Dieses Skript muss mit erhöhten Rechten laufen (als Administrator ausführen).' 'This script must run elevated (Run as Administrator).')
    Wait-ToolWindow
    exit 1
}
if (-not (Test-ExchangeShell)) { Wait-ToolWindow; exit 1 }

if (-not (Test-ToolInteractive)) {
    if (-not $Thumbprint) { Write-Problem (Get-ToolText 'Kein Zertifikat angegeben. Ohne Bediener bitte -Thumbprint übergeben.' 'No certificate given. Without an operator, pass -Thumbprint.'); exit 1 }
    if (-not $DiagnoseOnly) {
        Write-Warn (Get-ToolText 'In dieser Sitzung kann niemand Änderungen bestätigen. Läuft als -DiagnoseOnly.' 'Nobody can confirm changes in this session. Running as -DiagnoseOnly.')
        $DiagnoseOnly = $true
    }
}
Write-Ok (Get-ToolText 'Exchange-Verwaltungsshell erkannt und Sitzung ist erhöht.' 'Exchange Management Shell detected and session is elevated.')

if (-not (Test-Path $WorkingFolder)) {
    Write-Problem (Get-ToolText "Arbeitsordner existiert nicht: $WorkingFolder" "Working folder does not exist: $WorkingFolder")
    Wait-ToolWindow
    exit 1
}

#endregion

#region ---------------------------------------------------------- BEFORE snapshot

$before = Get-SmtpCertificateSnapshot
Show-SmtpCertificateSnapshot -Snapshot $before -Label (Get-ToolText 'VORHER' 'BEFORE')

#endregion

#region ---------------------------------------------------------- Target selection

if ($Thumbprint) {
    try { $target = Find-ExchangeCertificate -Thumbprint $Thumbprint }
    catch {
        Write-Problem (Get-ToolText "Die Exchange-Zertifikate sind nicht lesbar: $($_.Exception.Message)" "The Exchange certificates cannot be read: $($_.Exception.Message)")
        Wait-ToolWindow
        exit 1
    }
    if (-not $target) {
        Write-Problem (Get-ToolText "Zertifikat mit Fingerabdruck '$Thumbprint' nicht gefunden." "Certificate with thumbprint '$Thumbprint' not found.")
        Wait-ToolWindow
        exit 1
    }
}
else {
    try { $target = Select-ExchangeCertificate }
    catch { $target = $null; Write-Problem (Get-ToolText "Die Exchange-Zertifikate sind nicht lesbar: $($_.Exception.Message)" "The Exchange certificates cannot be read: $($_.Exception.Message)") }
    if (-not $target) { Wait-ToolWindow; exit 1 }
    Write-Info (Get-ToolText "Nächstes Mal direkt: .\$(Split-Path $PSCommandPath -Leaf) -Thumbprint $($target.Thumbprint)" "Next time directly: .\$(Split-Path $PSCommandPath -Leaf) -Thumbprint $($target.Thumbprint)")
}

Write-Section (Get-ToolText 'Zielzertifikat' 'Target certificate')
Write-Host "  Thumbprint : $($target.Thumbprint)"
Write-Host (Get-ToolText "  Subject    : $($target.Subject)" "  Subject    : $($target.Subject)")
Write-Host (Get-ToolText "  Aussteller : $($target.Issuer)" "  Issuer     : $($target.Issuer)")
Write-Host (Get-ToolText "  Gültig bis : $($target.NotAfter)" "  Valid until: $($target.NotAfter)")
Write-Host (Get-ToolText "  Dienste    : $($target.Services)" "  Services   : $($target.Services)")
Write-Host (Get-ToolText "  Selbstsign.: $($target.IsSelfSigned)" "  Self-signed: $($target.IsSelfSigned)")
Write-Host "  SAN        : $(($target.CertificateDomains | ForEach-Object { $_.Address }) -join ', ')"

#endregion

#region ---------------------------------------------------------- Diagnostics

Write-Section (Get-ToolText 'Diagnose' 'Diagnostics')

$issues = New-Object System.Collections.ArrayList
$script:Unchecked = New-Object System.Collections.ArrayList

# --- Check 1: certificate validity -------------------------------------------
if ($target.NotAfter -lt (Get-Date)) {
    Write-Problem (Get-ToolText "Zertifikat ist ABGELAUFEN (NotAfter: $($target.NotAfter))." "Certificate is EXPIRED (NotAfter: $($target.NotAfter)).")
    [void]$issues.Add('Expired')
}
elseif ($target.NotBefore -gt (Get-Date)) {
    Write-Problem (Get-ToolText "Zertifikat ist noch nicht gültig (NotBefore: $($target.NotBefore))." "Certificate is not yet valid (NotBefore: $($target.NotBefore)).")
    [void]$issues.Add('NotYetValid')
}
else {
    Write-Ok (Get-ToolText "Gültigkeitszeitraum des Zertifikats ist in Ordnung (läuft $($target.NotAfter.ToString('yyyy-MM-dd')) ab)." "Certificate validity period is OK (expires $($target.NotAfter.ToString('yyyy-MM-dd'))).")
}

# --- Check 2: private key present --------------------------------------------
$providerInfo = Get-CertificateProviderName -Thumbprint $target.Thumbprint

if (-not $providerInfo.HasPrivateKey) {
    Write-Problem (Get-ToolText 'Zertifikat hat KEINEN privaten Schlüssel. Es kann nicht für SMTP verwendet werden.' 'Certificate has NO private key. It cannot be used for SMTP.')
    [void]$issues.Add('NoPrivateKey')
}
else {
    Write-Ok (Get-ToolText 'Privater Schlüssel ist vorhanden.' 'Private key is present.')
    Write-Info (Get-ToolText "Anbieter: $($providerInfo.ProviderName)" "Provider: $($providerInfo.ProviderName)")
    if ($providerInfo.KeyContainer) {
        Write-Info (Get-ToolText "Schlüsselcontainer: $($providerInfo.KeyContainer)" "Key container: $($providerInfo.KeyContainer)")
    }
}

# --- Check 3: CNG vs CSP (primary root cause) --------------------------------
if ($providerInfo.HasPrivateKey) {
    if ($providerInfo.IsCng) {
        Write-Problem (Get-ToolText 'Privater Schlüssel verwendet einen CNG Key Storage Provider (KSP).' 'Private key uses a CNG Key Storage Provider (KSP).')
        Write-Info    (Get-ToolText 'Exchange-Transport braucht einen Legacy-CSP wie' 'Exchange transport requires a legacy CSP such as')
        Write-Info    '"Microsoft RSA SChannel Cryptographic Provider".'
        Write-Info    (Get-ToolText 'Das ist der häufigste Grund, warum sich das Standard-SMTP-' 'This is the most common reason why the default SMTP')
        Write-Info    (Get-ToolText 'Zertifikat nicht überschreiben lässt.' 'certificate cannot be overwritten.')
        [void]$issues.Add('CngProvider')
    }
    else {
        Write-Ok (Get-ToolText 'Privater Schlüssel verwendet einen Legacy-CSP - mit Exchange-Transport verträglich.' 'Private key uses a legacy CSP - compatible with Exchange transport.')
    }
}

# --- Check 4: private key ACL -------------------------------------------------
$keyFile = $null
if ($providerInfo.HasPrivateKey) {
    $keyFile = Get-PrivateKeyFilePath -Thumbprint $target.Thumbprint
    if (-not $keyFile) {
        Write-Warn (Get-ToolText 'Die private Schlüsseldatei auf der Festplatte ließ sich nicht ermitteln. ACL-Prüfung übersprungen.' 'Could not resolve the private key file on disk. ACL check skipped.')
    }
    else {
        Write-Info (Get-ToolText "Private Schlüsseldatei: $keyFile" "Private key file: $keyFile")
        $aclInfo = Test-PrivateKeyAcl -KeyFilePath $keyFile
        if ($aclInfo.NetworkServiceOk) {
            Write-Ok (Get-ToolText 'NETWORK SERVICE hat Lesezugriff auf den privaten Schlüssel.' 'NETWORK SERVICE has read access to the private key.')
        }
        else {
            Write-Problem (Get-ToolText 'NETWORK SERVICE hat KEINEN Lesezugriff auf den privaten Schlüssel.' 'NETWORK SERVICE has NO read access to the private key.')
            Write-Info    (Get-ToolText 'Exchange-Transport kann dieses Zertifikat dann nicht laden.' 'Exchange transport will fail to load this certificate.')
            [void]$issues.Add('MissingAcl')
        }
    }
}

# --- Check 5: SMTP flag already set on target --------------------------------
$targetHasSmtp = ($target.Services -match 'SMTP')
if ($targetHasSmtp) {
    Write-Ok (Get-ToolText 'Zielzertifikat trägt bereits das SMTP-Dienstkennzeichen.' 'Target certificate already carries the SMTP service flag.')
}
else {
    Write-Warn (Get-ToolText 'Zielzertifikat trägt noch NICHT das SMTP-Dienstkennzeichen.' 'Target certificate does NOT carry the SMTP service flag yet.')
    [void]$issues.Add('SmtpFlagMissing')
}

# --- Check 6: competing certificates with SMTP flag --------------------------
$competing = @()
$queryError = $null
try {
    $competing = @(
        Get-ExchangeCertificate -ErrorAction Stop |
            Where-Object { $_.Services -match 'SMTP' -and $_.Thumbprint -ne $target.Thumbprint }
    )
} catch { $queryError = $_.Exception.Message }

if ($queryError) { Add-Unchecked (Get-ToolText 'Konkurrierende Zertifikate mit SMTP-Kennzeichen' 'Competing certificates with SMTP flag') $queryError }
elseif ($competing.Count -gt 0) {
    Write-Warn (Get-ToolText "$($competing.Count) weitere(s) Zertifikat(e) tragen ebenfalls das SMTP-Kennzeichen:" "$($competing.Count) other certificate(s) also carry the SMTP flag:")
    foreach ($c in $competing) {
        $expiredTag = if ($c.NotAfter -lt (Get-Date)) { Get-ToolText ' [ABGELAUFEN]' ' [EXPIRED]' } else { '' }
        $selfTag    = if ($c.IsSelfSigned) { Get-ToolText ' [selbstsigniert]' ' [self-signed]' } else { '' }
        Write-Host "         $($c.Thumbprint) - $($c.Subject)$expiredTag$selfTag" -ForegroundColor Yellow
    }
    Write-Info (Get-ToolText 'Hinweis: Das selbstsignierte Exchange-Zertifikat behält SMTP zu Recht' 'Note: the Exchange self-signed certificate legitimately keeps SMTP')
    Write-Info (Get-ToolText 'für die interne Transport-TLS. Abgelaufene Fremdzertifikate nicht.' 'for internal transport TLS. Expired third-party certificates do not.')

    $expiredCompeting = @($competing | Where-Object { $_.NotAfter -lt (Get-Date) -and -not $_.IsSelfSigned })
    if ($expiredCompeting.Count -gt 0) {
        [void]$issues.Add('StaleSmtpCertificates')
    }
}
else {
    Write-Ok (Get-ToolText 'Kein konkurrierendes Zertifikat hält das SMTP-Kennzeichen.' 'No competing certificates hold the SMTP flag.')
}

# --- Check 7: Receive Connector TlsCertificateName ---------------------------
$connectorReport = @()
$queryError = $null
try { $connectorReport = @(Get-ConnectorReport -Target $target) } catch { $queryError = $_.Exception.Message }
$mismatchedConnectors = @($connectorReport | Where-Object { $_.State -in 'Superseded', 'Stale' })
$otherConnectors      = @($connectorReport | Where-Object { $_.State -in 'Other', 'Remote' })

if ($queryError) { Add-Unchecked (Get-ToolText 'Receive Connector TlsCertificateName' 'Receive Connector TlsCertificateName') $queryError }
elseif ($mismatchedConnectors.Count -gt 0) {
    Write-Problem (Get-ToolText "$($mismatchedConnectors.Count) Receive Connector(en) nennen ein Zertifikat, das abgelöst, abgelaufen oder nicht vorhanden ist." "$($mismatchedConnectors.Count) Receive Connector(s) name a certificate that is superseded, expired or missing.")
    Write-Info (Get-ToolText 'Enable-ExchangeCertificate wirkt auf diese Connectors nicht.' 'Enable-ExchangeCertificate has no effect on these connectors.')
    foreach ($m in $mismatchedConnectors) {
        Write-Host "         $($m.Identity)" -ForegroundColor Yellow
        Write-Host (Get-ToolText "           aktuell : $($m.Current)" "           current : $($m.Current)") -ForegroundColor DarkGray
    }
    [void]$issues.Add('ConnectorTlsMismatch')
}
else {
    Write-Ok (Get-ToolText 'Kein Receive Connector hat eine widersprüchliche TlsCertificateName-Bindung.' 'No Receive Connector has a conflicting TlsCertificateName binding.')
}
foreach ($o in $otherConnectors) {
    $why = if ($o.State -eq 'Remote') { Get-ToolText 'gehört zu einem anderen Server, dort das Skript ausführen, um ihn zu prüfen' 'belongs to another server, run the script there to check it' } else { Get-ToolText 'nennt ein anderes gültiges Zertifikat, was gewollt sein kann. Er wird nicht geändert' 'names a different valid certificate, which can be intended. It is not changed' }
    Write-Info "$($o.Identity) $why."
    Write-Host (Get-ToolText "           aktuell : $($o.Current)" "           current : $($o.Current)") -ForegroundColor DarkGray
}

# --- Check 8: internal transport (default SMTP) certificate ------------------
$internalTransport = $before.InternalTransport
$backendThumbs     = @($before.Backend | ForEach-Object { $_.Thumbprint })
$selfSignedCand    = $null
try { $selfSignedCand = Get-SelfSignedCandidate -PreferThumbprint $backendThumbs }
catch { Add-Unchecked (Get-ToolText 'Gültiges selbstsigniertes Exchange-Zertifikat' 'Valid self-signed Exchange certificate') $_.Exception.Message }
$defaultAdvice     = Get-DefaultSmtpRecommendation -Current $internalTransport -Target $target -SelfSignedAvailable ([bool]$selfSignedCand)
if ($defaultAdvice.Broken) {
    Write-Problem (Get-ToolText "Internes Transportzertifikat ist defekt. $($defaultAdvice.Reason)" "Internal transport certificate is broken. $($defaultAdvice.Reason)")
    [void]$issues.Add('InternalTransportCertBroken')
}
elseif ($defaultAdvice.Action -in @('AlreadyDefault', 'Keep')) { Write-Ok (Get-ToolText "Internes Transportzertifikat: $($defaultAdvice.Reason)" "Internal transport certificate: $($defaultAdvice.Reason)") }
elseif ($defaultAdvice.Action -eq 'Unknown')                  { Write-Warn $defaultAdvice.Reason }
else {
    Write-Info (Get-ToolText "Internes Transportzertifikat: $($defaultAdvice.Reason)" "Internal transport certificate: $($defaultAdvice.Reason)")
    if ($defaultAdvice.Action -eq 'RestoreSelfSigned') {
        Write-Info (Get-ToolText "Mit -RestoreSelfSignedDefault ausführen, um den Standard auf $($selfSignedCand.Thumbprint) umzustellen." "Run with -RestoreSelfSignedDefault to switch the default to $($selfSignedCand.Thumbprint).")
    }
}

# --- Check 9: Exchange Back End binding (port 444) --------------------------
$brokenBackend = @($before.Backend | Where-Object { -not $_.InStore -or $_.NotAfter -lt (Get-Date) })
if ($before.Backend.Count -eq 0) {
    Write-Warn (Get-ToolText 'Keine HTTPS-Bindung auf Port 444 gefunden (Exchange Back End). Nicht weiter geprüft.' 'No HTTPS binding on port 444 found (Exchange Back End). Not checked further.')
}
elseif ($brokenBackend.Count -gt 0) {
    foreach ($b in $brokenBackend) {
        Write-Problem (Get-ToolText "Exchange-Back-End-Bindung $($b.IpPort) verwendet $($b.Thumbprint), das $(if (-not $b.InStore) { 'nicht mehr im Speicher' } else { 'abgelaufen' }) ist." "Exchange Back End binding $($b.IpPort) uses $($b.Thumbprint), which is $(if (-not $b.InStore) { 'no longer in the store' } else { 'expired' }).")
    }
    [void]$issues.Add('BackendCertBroken')
}
else {
    Write-Ok (Get-ToolText 'Exchange Back End (Port 444) ist an ein gültiges Zertifikat gebunden.' 'Exchange Back End (port 444) is bound to a valid certificate.')
}

# --- Summary ------------------------------------------------------------------
Write-Section (Get-ToolText 'Diagnose-Zusammenfassung' 'Diagnostic summary')
if ($issues.Count -eq 0 -and $script:Unchecked.Count -gt 0) {
    Write-Warn (Get-ToolText 'Keine Probleme erkannt, aber die Diagnose ist unvollständig.' 'No issues detected, but the diagnosis is incomplete.')
}
elseif ($issues.Count -eq 0) {
    Write-Ok (Get-ToolText 'Keine Probleme erkannt. Das Zertifikat sollte für SMTP verwendbar sein.' 'No issues detected. The certificate should be usable for SMTP.')
}
else {
    Write-Host (Get-ToolText "Gefundene Probleme: $($issues.Count)" "Issues found: $($issues.Count)") -ForegroundColor Red
    foreach ($i in $issues) { Write-Host "  - $i" -ForegroundColor Red }
}
if ($script:Unchecked.Count -gt 0) {
    Write-Host (Get-ToolText "Nicht geprüft: $($script:Unchecked.Count)" "Not checked: $($script:Unchecked.Count)") -ForegroundColor Yellow
    foreach ($u in $script:Unchecked) { Write-Host "  - $u" -ForegroundColor Yellow }
}

if ($DiagnoseOnly) {
    Write-Section (Get-ToolText 'Modus DiagnoseOnly - es wurden keine Änderungen vorgenommen' 'DiagnoseOnly mode - no changes were made')
    Wait-ToolWindow
    return
}

if ($issues.Count -eq 0 -and -not $RestoreSelfSignedDefault) {
    if ($script:Unchecked.Count -gt 0) { Write-Warn (Get-ToolText 'Es wurde nichts geändert. Die gescheiterten Abfragen oben klären und erneut ausführen.' 'Nothing was changed. Resolve the failed queries above and run again.') }
    else { Write-Info (Get-ToolText 'Nichts zu beheben.' 'Nothing to remediate.') }
    $after = Get-SmtpCertificateSnapshot
    Show-SmtpCertificateSnapshot -Snapshot $after -Label (Get-ToolText 'NACHHER (unverändert)' 'AFTER (unchanged)')
    Wait-ToolWindow
    return
}

#endregion

#region ---------------------------------------------------------- Remediation

Write-Section (Get-ToolText 'Behebung' 'Remediation')

$activeThumbprint = $target.Thumbprint
$activeCert       = $target
$restartRequired  = $false

# --- Blocking conditions -----------------------------------------------------
if ($issues -contains 'NoPrivateKey') {
    Write-Problem (Get-ToolText 'Keine Behebung möglich: Das Zertifikat hat keinen privaten Schlüssel.' 'Cannot remediate: the certificate has no private key.')
    Write-Info    (Get-ToolText 'Das Zertifikat mit New-ExchangeCertificate -GenerateRequest neu anfordern,' 'Re-request the certificate using New-ExchangeCertificate -GenerateRequest')
    Write-Info    (Get-ToolText 'damit der Schlüssel von Anfang an im richtigen CSP entsteht.' 'so the key is created in the correct CSP from the start.')
    Wait-ToolWindow
    return
}

if ($issues -contains 'Expired') {
    Write-Problem (Get-ToolText 'Keine Behebung möglich: Das Zertifikat ist abgelaufen. Zuerst ein neues Zertifikat beschaffen.' 'Cannot remediate: the certificate is expired. Obtain a new certificate first.')
    Wait-ToolWindow
    return
}

# --- Remediation 1: CNG -> CSP conversion via export/reimport ----------------
if ($issues -contains 'CngProvider') {

    $pfxPath = Join-Path $WorkingFolder ("ExchCert_{0}_{1}.pfx" -f $target.Thumbprint.Substring(0, 8), (Get-Date -Format 'yyyyMMdd_HHmmss'))

    $ok = Confirm-Write `
        -Action (Get-ToolText 'Privaten Schlüssel von CNG (KSP) auf Legacy-CSP umstellen' 'Convert private key from CNG (KSP) to legacy CSP') `
        -Detail (Get-ToolText "Zertifikat nach '$pfxPath' exportieren, dann per Import-ExchangeCertificate neu importieren. Dabei kann ein NEUER Fingerabdruck entstehen." "Export certificate to '$pfxPath', then reimport via Import-ExchangeCertificate. A NEW thumbprint may be generated.") `
        -Impact (Get-ToolText 'Eine temporäre PFX-Datei mit dem privaten Schlüssel wird auf die Festplatte geschrieben und danach gelöscht. Das vorhandene Zertifikatobjekt wird nicht entfernt.' 'Temporary PFX file containing the private key will be written to disk and deleted afterwards. Existing certificate object is not removed.')

    if ($ok) {
        try {
            $pfxPassword = Read-Host -AsSecureString -Prompt (Get-ToolText 'Ein temporäres PFX-Kennwort eingeben' 'Enter a temporary PFX password')
            $pfxConfirm  = Read-Host -AsSecureString -Prompt (Get-ToolText 'Das PFX-Kennwort bestätigen' 'Confirm the PFX password')

            # Klartext nur für den Vergleich und sofort wieder weg. NetworkCredential statt
            # Marshal: dort gibt .NET den nicht verwalteten Zwischenspeicher selbst frei.
            $gleich = (New-Object System.Management.Automation.PSCredential('pfx', $pfxPassword)).GetNetworkCredential().Password -ceq
                      (New-Object System.Management.Automation.PSCredential('pfx', $pfxConfirm)).GetNetworkCredential().Password

            if (-not $gleich) {
                Write-Problem (Get-ToolText 'Kennwörter stimmen nicht überein. Umstellung abgebrochen.' 'Passwords do not match. Conversion aborted.')
            }
            else {
                Write-Info (Get-ToolText 'Exportiere Zertifikat einschließlich privatem Schlüssel...' 'Exporting certificate including private key...')
                Export-ExchangeCertificate -Thumbprint $target.Thumbprint `
                                           -FileName $pfxPath `
                                           -BinaryEncoded `
                                           -Password $pfxPassword `
                                           -ErrorAction Stop | Out-Null
                Write-Ok (Get-ToolText "Exportiert nach $pfxPath" "Exported to $pfxPath")
                Add-ChangeLogEntry "Exported certificate $($target.Thumbprint) to $pfxPath"

                Write-Info (Get-ToolText 'Importiere erneut per Import-ExchangeCertificate (Schlüssel wird in einem Legacy-CSP neu erstellt)...' 'Reimporting via Import-ExchangeCertificate (key will be recreated in a legacy CSP)...')
                $fileData = [Byte[]](Get-Content -Path $pfxPath -Encoding Byte -ReadCount 0)

                $imported = Import-ExchangeCertificate -FileData $fileData `
                                                       -Password $pfxPassword `
                                                       -PrivateKeyExportable $true `
                                                       -ErrorAction Stop

                if ($imported -and $imported.Thumbprint) {
                    $activeThumbprint = $imported.Thumbprint
                    Write-Ok (Get-ToolText "Neu importiert. Aktiver Fingerabdruck ist jetzt: $activeThumbprint" "Reimported. Active thumbprint is now: $activeThumbprint")
                    Add-ChangeLogEntry "Reimported certificate as $activeThumbprint (CSP conversion)"
                }
                else {
                    Write-Warn (Get-ToolText 'Import lieferte keinen Fingerabdruck zurück. Weiter mit dem ursprünglichen Fingerabdruck.' 'Import returned no thumbprint. Continuing with the original thumbprint.')
                }

                # Verify the conversion actually worked
                $newProvider = Get-CertificateProviderName -Thumbprint $activeThumbprint
                if ($newProvider.IsCng) {
                    Write-Warn (Get-ToolText 'Privater Schlüssel wird nach dem erneuten Import IMMER NOCH als CNG gemeldet.' 'Private key is STILL reported as CNG after reimport.')
                    Write-Info (Get-ToolText 'Versuche ersatzweise einen ausdrücklichen CSP-Import per certutil...' 'Attempting explicit CSP import via certutil as a fallback...')

                    $ok2 = Confirm-Write `
                        -Action (Get-ToolText 'CSP-Import per certutil erzwingen' 'Force CSP import via certutil') `
                        -Detail "certutil -csp `"Microsoft RSA SChannel Cryptographic Provider`" -importpfx `"$pfxPath`"" `
                        -Impact (Get-ToolText 'Installiert das Zertifikat in LocalMachine\My mit einem ausdrücklich erzwungenen Legacy-CSP.' 'Installs the certificate into LocalMachine\My with an explicitly forced legacy CSP.')

                    if ($ok2) {
                        # Kein -p: das Kennwort stünde sonst auf der Befehlszeile und damit in
                        # Prozesslisten und Befehlszeilen-Protokollen. Ohne -p fragt certutil
                        # selbst verdeckt an der Konsole; die Ausgabe darf dafür nicht umgeleitet sein.
                        Write-Info (Get-ToolText 'certutil fragt jetzt nach dem temporären PFX-Kennwort, das du oben eingegeben hast.' 'certutil now asks for the temporary PFX password you entered above.')
                        & certutil.exe -csp 'Microsoft RSA SChannel Cryptographic Provider' -importpfx $pfxPath
                        $certutilExit = $LASTEXITCODE
                        if ($certutilExit -ne 0) {
                            Write-Problem ((Get-ToolText "certutil-Import gescheitert (Exit-Code {0})." "certutil import failed (exit code {0}).") -f $certutilExit)
                        }
                        Add-ChangeLogEntry ("Forced CSP import via certutil (exit code {0})" -f $certutilExit)

                        $recheck = Get-CertificateProviderName -Thumbprint $activeThumbprint
                        if ($recheck.IsCng) {
                            Write-Problem (Get-ToolText 'CSP-Umstellung gescheitert.' 'CSP conversion failed.')
                            Write-Info    (Get-ToolText 'Ein neues Zertifikat mit New-ExchangeCertificate -GenerateRequest anfordern;' 'Request a new certificate with New-ExchangeCertificate -GenerateRequest;')
                            Write-Info    (Get-ToolText 'dessen Schlüssel entsteht dann von Anfang an in einem Legacy-CSP.' 'its key is then created in a legacy CSP from the start.')
                        }
                        else {
                            Write-Ok (Get-ToolText "Anbieter ist jetzt: $($recheck.ProviderName)" "Provider is now: $($recheck.ProviderName)")
                        }
                    }
                }
                else {
                    Write-Ok (Get-ToolText "Anbieter ist jetzt: $($newProvider.ProviderName)" "Provider is now: $($newProvider.ProviderName)")
                }

                $restartRequired = $true
            }
        }
        catch {
            Write-Problem (Get-ToolText "CSP-Umstellung gescheitert: $($_.Exception.Message)" "CSP conversion failed: $($_.Exception.Message)")
        }
        finally {
            # Always remove the PFX - it contains the private key
            if (Test-Path $pfxPath) {
                Remove-Item -Path $pfxPath -Force -ErrorAction SilentlyContinue
                Write-Info (Get-ToolText 'Temporäre PFX-Datei entfernt.' 'Temporary PFX file removed.')
            }
            # Kein Klartext-Kennwort in einer Variable: es wird nur dort umgewandelt, wo es
            # gebraucht wird (Vergleich, certutil). Das Ergebnis des Vergleichs ist kein Geheimnis.
            $gleich = $null
            [GC]::Collect()
        }

        # Refresh the certificate object after a possible thumbprint change
        $activeCert = $null
        $queryError = Get-ToolText 'nicht gefunden' 'not found'
        try { $activeCert = Find-ExchangeCertificate -Thumbprint $activeThumbprint } catch { $queryError = $_.Exception.Message }
        if (-not $activeCert) {
            Write-Problem (Get-ToolText "Zertifikat nach der Umstellung nicht wieder ladbar ($queryError). Abbruch." "Could not reload the certificate after conversion ($queryError). Aborting.")
            Wait-ToolWindow
            return
        }
    }
}

# --- Remediation 2: private key ACL ------------------------------------------
$currentKeyFile = Get-PrivateKeyFilePath -Thumbprint $activeThumbprint
if ($currentKeyFile) {
    $aclCheck = Test-PrivateKeyAcl -KeyFilePath $currentKeyFile
    if (-not $aclCheck.NetworkServiceOk) {

        $ok = Confirm-Write `
            -Action (Get-ToolText 'NETWORK SERVICE Lesezugriff auf den privaten Schlüssel gewähren' 'Grant NETWORK SERVICE read access to the private key') `
            -Detail (Get-ToolText "Schlüsseldatei: $currentKeyFile" "Key file: $currentKeyFile") `
            -Impact (Get-ToolText 'Fügt einen Lese-ACE für NT AUTHORITY\NETWORK SERVICE hinzu. Es werden keine bestehenden Rechte entfernt.' 'Adds a Read ACE for NT AUTHORITY\NETWORK SERVICE. No existing permissions are removed.')

        if ($ok) {
            try {
                $acl  = Get-Acl -Path $currentKeyFile
                $rule = New-Object System.Security.AccessControl.FileSystemAccessRule(
                    'NT AUTHORITY\NETWORK SERVICE',
                    'Read',
                    'Allow'
                )
                $acl.AddAccessRule($rule)
                Set-Acl -Path $currentKeyFile -AclObject $acl -ErrorAction Stop
                Write-Ok (Get-ToolText 'ACL aktualisiert - NETWORK SERVICE hat jetzt Lesezugriff.' 'ACL updated - NETWORK SERVICE now has read access.')
                Add-ChangeLogEntry "Granted NETWORK SERVICE Read on $currentKeyFile"
                $restartRequired = $true
            }
            catch {
                Write-Problem (Get-ToolText "ACL konnte nicht aktualisiert werden: $($_.Exception.Message)" "Failed to update ACL: $($_.Exception.Message)")
            }
        }
    }
}

# --- Remediation 3: remove SMTP flag from stale certificates -----------------
$staleCerts = @()
try {
    $staleCerts = @(
        Get-ExchangeCertificate -ErrorAction Stop |
            Where-Object {
                $_.Services -match 'SMTP' -and
                $_.Thumbprint -ne $activeThumbprint -and
                $_.NotAfter -lt (Get-Date) -and
                -not $_.IsSelfSigned
            }
    )
}
catch { Add-Unchecked (Get-ToolText 'Behebung: SMTP-Kennzeichen an abgelaufenen Zertifikaten' 'Remediation: SMTP flag on expired certificates') $_.Exception.Message }

foreach ($stale in $staleCerts) {

    $ok = Confirm-Write `
        -Action (Get-ToolText 'SMTP-Dienstkennzeichen von einem abgelaufenen Zertifikat entfernen' 'Remove SMTP service flag from an expired certificate') `
        -Detail (Get-ToolText "Fingerabdruck: $($stale.Thumbprint)  Subject: $($stale.Subject)  Abgelaufen: $($stale.NotAfter.ToString('yyyy-MM-dd'))" "Thumbprint: $($stale.Thumbprint)  Subject: $($stale.Subject)  Expired: $($stale.NotAfter.ToString('yyyy-MM-dd'))") `
        -Impact (Get-ToolText 'Setzt Services an diesem Zertifikat auf None. Das Zertifikat selbst wird NICHT gelöscht.' 'Sets Services to None on this certificate. The certificate itself is NOT deleted.')

    if ($ok) {
        try {
            Enable-ExchangeCertificate -Thumbprint $stale.Thumbprint -Services None -Force -ErrorAction Stop
            Write-Ok (Get-ToolText "SMTP-Kennzeichen von $($stale.Thumbprint) entfernt." "SMTP flag removed from $($stale.Thumbprint).")
            Add-ChangeLogEntry "Removed SMTP flag from expired certificate $($stale.Thumbprint)"
            $restartRequired = $true
        }
        catch {
            Write-Problem (Get-ToolText "SMTP-Kennzeichen konnte nicht entfernt werden: $($_.Exception.Message)" "Failed to remove SMTP flag: $($_.Exception.Message)")
        }
    }
}

# --- Remediation 4: SMTP on the target + internal transport (default) certificate
# Without the list of certificates the script would offer a new self-signed one although one exists.
$activeCert = $null
$selfSigned = $null
try {
    $activeCert = Find-ExchangeCertificate -Thumbprint $activeThumbprint
    if ($activeCert) { $selfSigned = Get-SelfSignedCandidate -PreferThumbprint @($before.Backend | ForEach-Object { $_.Thumbprint }) }
    else { Write-Problem (Get-ToolText "Zertifikat $activeThumbprint ist nicht mehr da. SMTP und das Standardzertifikat wurden NICHT geändert." "Certificate $activeThumbprint is no longer there. SMTP and the default certificate were NOT changed.") }
}
catch {
    $activeCert = $null
    Add-Unchecked (Get-ToolText 'Behebung: SMTP am Ziel und Standardzertifikat, NICHT geändert' 'Remediation: SMTP on the target and default certificate, NOT changed') $_.Exception.Message
}
$needEnable  = [bool]($activeCert -and $activeCert.Services -notmatch 'SMTP')
$needDefault = [bool]($activeCert -and (($issues -contains 'InternalTransportCertBroken') -or $RestoreSelfSignedDefault))

if ($needEnable -or $needDefault) {

    # Services: asked only if SMTP is missing on the target.
    $services = $null
    if ($needEnable) {
        Write-Host ''
        Write-Host (Get-ToolText 'Welche Dienste sollen am Zielzertifikat aktiviert werden?' 'Which services should be enabled on the target certificate?') -ForegroundColor White
        Write-Host (Get-ToolText '  [1] Nur SMTP' '  [1] SMTP only')
        Write-Host (Get-ToolText '  [2] SMTP und IIS  (empfohlen für ein Standard-Exchange-Zertifikat)' '  [2] SMTP and IIS  (recommended for a standard Exchange certificate)')
        Write-Host '  [3] SMTP, IIS, IMAP, POP'
        Write-Host (Get-ToolText '  [4] Überspringen' '  [4] Skip')

        do {
            $svcChoice = Read-Host (Get-ToolText 'Auswahl [1-4]' 'Selection [1-4]')
        } while ($svcChoice -notin @('1', '2', '3', '4'))

        $services = switch ($svcChoice) {
            '1' { 'SMTP' }
            '2' { 'SMTP,IIS' }
            '3' { 'SMTP,IIS,IMAP,POP' }
            '4' { $null }
        }
    }

    # Default SMTP certificate: keep / target / restore self-signed / new self-signed
    $advice     = Get-DefaultSmtpRecommendation -Current (Get-InternalTransportCertificate) -Target $activeCert -SelfSignedAvailable ([bool]$selfSigned)

    if ($KeepDefaultSmtp) {
        $defaultMode = 'keep'
        Write-Info (Get-ToolText '-KeepDefaultSmtp: Das interne Transportzertifikat wird NICHT geändert.' '-KeepDefaultSmtp: the internal transport certificate will NOT be changed.')
        if ($advice.Broken) { Write-Warn (Get-ToolText "Hinweis: $($advice.Reason)" "Note: $($advice.Reason)") }
    }
    elseif ($RestoreSelfSignedDefault) {
        $defaultMode = if ($selfSigned) { 'selfsigned' } else { 'newselfsigned' }
    }
    elseif ($advice.Action -eq 'AlreadyDefault' -and -not $needDefault) {
        $defaultMode = 'keep'
    }
    else {
        $options = [ordered]@{}
        if (-not $advice.Broken) { $options['k'] = Get-ToolText 'Aktuellen Standard behalten' 'Keep the current default' }
        $options['t'] = Get-ToolText 'Das ZIEL-Zertifikat zum Standard machen' 'Make the TARGET certificate the default'
        if ($selfSigned) { $options['s'] = Get-ToolText "Das selbstsignierte $($selfSigned.Thumbprint) (bis $($selfSigned.NotAfter.ToString('yyyy-MM-dd'))) zum Standard machen" "Make the self-signed $($selfSigned.Thumbprint) (until $($selfSigned.NotAfter.ToString('yyyy-MM-dd'))) the default" }
        $options['n'] = Get-ToolText 'Ein NEUES selbstsigniertes Exchange-Zertifikat (5 Jahre) anlegen und zum Standard machen' 'Create a NEW self-signed Exchange certificate (5 years) and make it the default'

        $recommended = switch ($advice.Action) {
            'Keep'              { 'k' }
            'AlreadyDefault'    { 'k' }
            'Overwrite'         { 't' }
            'RestoreSelfSigned' { 's' }
            'CreateSelfSigned'  { 'n' }
            default             { if ($options.Contains('k')) { 'k' } else { 't' } }
        }

        Write-Host ''
        Write-Host (Get-ToolText 'Internes Transportzertifikat (Standard-SMTP):' 'Internal transport (default SMTP) certificate:') -ForegroundColor White
        Write-Host (Get-ToolText "  Empfehlung: [$recommended] - $($advice.Reason)" "  Recommendation: [$recommended] - $($advice.Reason)")
        Write-Host (Get-ToolText '  Es wird für TLS zwischen Exchange-Servern verwendet. Eingehendes STARTTLS aus dem Internet' '  It is used for TLS between Exchange servers. Inbound STARTTLS from the internet')
        Write-Host (Get-ToolText '  wählt sich über Connector-FQDN / TlsCertificateName und braucht es nicht.' '  is chosen by connector FQDN / TlsCertificateName and does not need it.')
        foreach ($k in $options.Keys) { Write-Host "  [$k] $($options[$k])" }
        do {
            $answer = Read-Host (Get-ToolText "Auswahl [$(@($options.Keys) -join '/')] (Enter = $recommended)" "Selection [$(@($options.Keys) -join '/')] (Enter = $recommended)")
            if ([string]::IsNullOrWhiteSpace($answer)) { $answer = $recommended }
        } while (-not $options.Contains($answer))
        $defaultMode = switch ($answer) { 'k' { 'keep' } 't' { 'target' } 's' { 'selfsigned' } 'n' { 'newselfsigned' } }
    }

    # Step A: SMTP on the target. -Force only if the target shall become the default;
    # for self-signed modes the default is moved explicitly in step B right after.
    if ($needEnable -and $services) {
        $useForce = ($defaultMode -ne 'keep')
        $cmd    = "Enable-ExchangeCertificate -Thumbprint $activeThumbprint -Services $services$(if ($useForce) { ' -Force' })"
        $impact = switch ($defaultMode) {
            'target' { Get-ToolText 'Das Ziel wird das interne Transportzertifikat (Standard-SMTP) (-Force beantwortet die Überschreiben-Frage mit Ja).' 'The target becomes the internal transport (default SMTP) certificate (-Force answers the overwrite question with Yes).' }
            'keep'   { Get-ToolText 'Das interne Transportzertifikat bleibt, wie es ist. Exchange fragt "Overwrite the existing default SMTP certificate?" - mit N antworten. SMTP und die NETWORK-SERVICE-Schlüssel-ACL werden ohnehin angewendet.' 'The internal transport certificate stays as it is. Exchange will ask "Overwrite the existing default SMTP certificate?" - answer N. SMTP and the NETWORK SERVICE key ACL are applied either way.' }
            default  { Get-ToolText 'Das Ziel wird kurz der Standard; der nächste Schritt verschiebt den Standard auf das selbstsignierte Zertifikat.' 'The target briefly becomes the default; the next step moves the default to the self-signed certificate.' }
        }
        if ($services -match 'IIS') { $impact += (Get-ToolText ' Die IIS-Bindung der Default Web Site wird ersetzt.' ' The IIS binding for the Default Web Site will be replaced.') }

        if (Confirm-Write -Action (Get-ToolText "Dienste '$services' am Zielzertifikat aktivieren" "Enable services '$services' on the target certificate") -Detail $cmd -Impact $impact) {
            try {
                if ($useForce) { Enable-ExchangeCertificate -Thumbprint $activeThumbprint -Services $services -Force -ErrorAction Stop }
                else           { Enable-ExchangeCertificate -Thumbprint $activeThumbprint -Services $services -ErrorAction Stop }
            }
            catch {
                # Measured: without -Force the overwrite question comes AFTER SMTP has been
                # applied. In a non-interactive host it throws; the result still counts.
                Write-Warn (Get-ToolText "Enable-ExchangeCertificate meldete: $($_.Exception.Message)" "Enable-ExchangeCertificate reported: $($_.Exception.Message)")
            }
            $check = $null
            $queryError = $null
            try { $check = Find-ExchangeCertificate -Thumbprint $activeThumbprint } catch { $queryError = $_.Exception.Message }
            if ($queryError) {
                Add-Unchecked (Get-ToolText "Behebung: SMTP an $activeThumbprint nach Enable-ExchangeCertificate" "Remediation: SMTP on $activeThumbprint after Enable-ExchangeCertificate") $queryError
                $restartRequired = $true
            }
            elseif ($check -and $check.Services -match 'SMTP') {
                Write-Ok (Get-ToolText "Dienste jetzt an $activeThumbprint : $($check.Services)" "Services now on $activeThumbprint : $($check.Services)")
                Add-ChangeLogEntry "Enabled services '$services' on $activeThumbprint (default mode: $defaultMode)"
                $restartRequired = $true
            }
            else {
                Write-Problem (Get-ToolText "SMTP ist an $activeThumbprint nach Enable-ExchangeCertificate nicht gesetzt." "SMTP is not set on $activeThumbprint after Enable-ExchangeCertificate.")
            }
        }
    }
    elseif ($defaultMode -eq 'target') {
        # SMTP already present - only move the default.
        if (Confirm-Write -Action (Get-ToolText 'Das Ziel zum internen Transportzertifikat machen' 'Make the target the internal transport certificate') `
                -Detail "Enable-ExchangeCertificate -Thumbprint $activeThumbprint -Services SMTP -Force" `
                -Impact (Get-ToolText 'Das Ziel wird das interne Transportzertifikat (Standard-SMTP).' 'The target becomes the internal transport (default SMTP) certificate.')) {
            try {
                Enable-ExchangeCertificate -Thumbprint $activeThumbprint -Services SMTP -Force -ErrorAction Stop
                Add-ChangeLogEntry "Made $activeThumbprint the internal transport certificate"
                $restartRequired = $true
            }
            catch { Write-Problem (Get-ToolText "Enable-ExchangeCertificate gescheitert: $($_.Exception.Message)" "Enable-ExchangeCertificate failed: $($_.Exception.Message)") }
        }
    }

    # Step B: self-signed certificate as default (existing or new).
    if ($defaultMode -eq 'newselfsigned') {
        if (Confirm-Write -Action (Get-ToolText 'Ein neues selbstsigniertes Exchange-Zertifikat anlegen' 'Create a new self-signed Exchange certificate') `
                -Detail "New-ExchangeCertificate -SubjectName CN=$env:COMPUTERNAME -DomainName <server>,<fqdn> -Services None -PrivateKeyExportable `$true" `
                -Impact (Get-ToolText 'Fügt ein 5 Jahre gültiges Zertifikat hinzu. -Services None: Es übernimmt von sich aus nichts (keine IIS-Front-End-Bindung).' 'Adds a certificate valid for 5 years. -Services None: it takes over nothing on its own (no IIS front end binding).')) {
            try {
                $selfSigned = New-SelfSignedExchangeCertificate
                Write-Ok (Get-ToolText "Selbstsigniertes Zertifikat $($selfSigned.Thumbprint) angelegt (bis $($selfSigned.NotAfter.ToString('yyyy-MM-dd')))." "Created self-signed certificate $($selfSigned.Thumbprint) (until $($selfSigned.NotAfter.ToString('yyyy-MM-dd'))).")
                Add-ChangeLogEntry "Created self-signed certificate $($selfSigned.Thumbprint)"
            }
            catch {
                Write-Problem (Get-ToolText "New-ExchangeCertificate gescheitert: $($_.Exception.Message)" "New-ExchangeCertificate failed: $($_.Exception.Message)")
                $selfSigned = $null
            }
        }
        else { $selfSigned = $null }
    }

    if ($defaultMode -in @('selfsigned', 'newselfsigned') -and $selfSigned) {
        if (Confirm-Write -Action (Get-ToolText 'Das selbstsignierte Zertifikat zum internen Transportzertifikat machen' 'Make the self-signed certificate the internal transport certificate') `
                -Detail "Enable-ExchangeCertificate -Thumbprint $($selfSigned.Thumbprint) -Services SMTP -Force" `
                -Impact (Get-ToolText 'TLS zwischen Exchange-Servern verwendet wieder das selbstsignierte Zertifikat. Connectors mit TlsCertificateName (Hybrid) sind nicht betroffen.' 'TLS between Exchange servers uses the self-signed certificate again. Connectors with TlsCertificateName (hybrid) are not affected.')) {
            try {
                Enable-ExchangeCertificate -Thumbprint $selfSigned.Thumbprint -Services SMTP -Force -ErrorAction Stop
            }
            catch { Write-Problem (Get-ToolText "Enable-ExchangeCertificate gescheitert: $($_.Exception.Message)" "Enable-ExchangeCertificate failed: $($_.Exception.Message)") }
            $nowDefault = Get-InternalTransportCertificate
            if ($nowDefault -and $nowDefault.Thumbprint -eq $selfSigned.Thumbprint) {
                Write-Ok (Get-ToolText "Internes Transportzertifikat ist jetzt $($selfSigned.Thumbprint) (aus dem AD zurückgelesen)." "Internal transport certificate is now $($selfSigned.Thumbprint) (read back from AD).")
                Add-ChangeLogEntry "Made self-signed $($selfSigned.Thumbprint) the internal transport certificate"
                $restartRequired = $true
            }
            else {
                Write-Problem (Get-ToolText "Das AD zeigt weiterhin $(if ($nowDefault) { $nowDefault.Thumbprint } else { '<keins>' }) als internes Transportzertifikat." "AD still shows $(if ($nowDefault) { $nowDefault.Thumbprint } else { '<none>' }) as internal transport certificate.")
            }
        }
    }
}

# --- Remediation 4b: Exchange Back End binding (port 444) -------------------
if ($issues -contains 'BackendCertBroken') {
    $queryError = $null
    if (-not $selfSigned) {
        try { $selfSigned = Get-SelfSignedCandidate } catch { $queryError = $_.Exception.Message }
    }
    if ($queryError) { Add-Unchecked (Get-ToolText 'Behebung: Exchange-Back-End-Bindung, NICHT geändert' 'Remediation: Exchange Back End binding, NOT changed') $queryError }
    elseif (-not $selfSigned) {
        Write-Warn (Get-ToolText 'Kein gültiges selbstsigniertes Exchange-Zertifikat, das an die Back-End-Website gebunden werden könnte.' 'No valid self-signed Exchange certificate to bind to the Back End site.')
        Write-Info (Get-ToolText 'Erneut mit -RestoreSelfSignedDefault ausführen, um eines anzulegen, dann wiederholen.' 'Run again with -RestoreSelfSignedDefault to create one, then repeat.')
    }
    else {
        foreach ($b in @(Get-BackendBinding | Where-Object { -not $_.InStore -or $_.NotAfter -lt (Get-Date) })) {
            $appId = if ($b.AppId) { $b.AppId } else { '{4dc3e181-e14b-4a21-b022-59fc669b0914}' }
            $cmd   = "netsh http update sslcert ipport=$($b.IpPort) certhash=$($selfSigned.Thumbprint) appid=$appId certstorename=MY"
            if (Confirm-Write -Action (Get-ToolText "Die Exchange-Back-End-Website ($($b.IpPort)) an das selbstsignierte Zertifikat binden" "Bind the Exchange Back End site ($($b.IpPort)) to the self-signed certificate") -Detail $cmd `
                    -Impact (Get-ToolText 'Das Proxying vom Front End zum Back End (OWA, ECP, EWS, ...) verwendet dieses Zertifikat. Nur Port 444 wird angefasst.' 'Front end to back end proxying (OWA, ECP, EWS, ...) uses this certificate. Only port 444 is touched.')) {
                $out = & netsh http update sslcert "ipport=$($b.IpPort)" "certhash=$($selfSigned.Thumbprint)" "appid=$appId" 'certstorename=MY' 2>&1 | Out-String
                $nb  = @(Get-BackendBinding | Where-Object { $_.IpPort -eq $b.IpPort })
                if ($nb.Count -gt 0 -and $nb[0].Thumbprint -eq $selfSigned.Thumbprint) {
                    Write-Ok (Get-ToolText "Back End $($b.IpPort) verwendet jetzt $($selfSigned.Thumbprint)." "Back End $($b.IpPort) now uses $($selfSigned.Thumbprint).")
                    Add-ChangeLogEntry "Bound Exchange Back End $($b.IpPort) to $($selfSigned.Thumbprint)"
                    Write-Info (Get-ToolText 'Danach empfohlen: iisreset /noforce' 'Recommended afterwards: iisreset /noforce')
                }
                else {
                    Write-Problem (Get-ToolText "Back-End-Bindung unverändert. netsh meldete: $($out.Trim())" "Back End binding unchanged. netsh said: $($out.Trim())")
                }
            }
        }
    }
}

# --- Remediation 5: Receive Connector TlsCertificateName ---------------------
$activeCert = $null
$connectorsToFix = @()
try {
    $activeCert = Find-ExchangeCertificate -Thumbprint $activeThumbprint
    if (-not $activeCert) { throw (Get-ToolText "Zertifikat $activeThumbprint nicht gefunden" "certificate $activeThumbprint not found") }
    $newTlsName = Get-TlsCertificateName -Certificate $activeCert
    $connectorsToFix = @(
        Get-ConnectorReport -Target $activeCert | Where-Object { $_.State -in 'Superseded', 'Stale' }
    )
}
catch {
    $activeCert = $null
    Add-Unchecked (Get-ToolText 'Behebung: Receive Connector TlsCertificateName, NICHT aktualisiert' 'Remediation: Receive Connector TlsCertificateName, NOT updated') $_.Exception.Message
}

if ($activeCert) {

    foreach ($rc in $connectorsToFix) {

        $ok = Confirm-Write `
            -Action (Get-ToolText 'TlsCertificateName an einem Receive Connector aktualisieren' 'Update TlsCertificateName on a Receive Connector') `
            -Detail ((Get-ToolText "Connector: {0}`n                 alt: {1}`n                 neu: {2}" "Connector: {0}`n                 old: {1}`n                 new: {2}") -f $rc.Identity, $rc.Current, $newTlsName) `
            -Impact (Get-ToolText 'Bindet diesen Connector ausdrücklich an das Zielzertifikat. Eine fest verdrahtete veraltete Bindung hier übergeht das Standard-SMTP-Zertifikat.' 'Binds this connector explicitly to the target certificate. A hard-coded stale binding here overrides the default SMTP certificate.')

        if ($ok) {
            try {
                Set-ReceiveConnector -Identity $rc.Identity `
                                     -TlsCertificateName $newTlsName `
                                     -ErrorAction Stop
                Write-Ok (Get-ToolText "TlsCertificateName an '$($rc.Identity)' aktualisiert." "TlsCertificateName updated on '$($rc.Identity)'.")
                Add-ChangeLogEntry "Set TlsCertificateName on Receive Connector '$($rc.Identity)'"
                $restartRequired = $true
            }
            catch {
                Write-Problem (Get-ToolText "Receive Connector konnte nicht aktualisiert werden: $($_.Exception.Message)" "Failed to update Receive Connector: $($_.Exception.Message)")
            }
        }
    }
}

# --- Remediation 6: transport service restart --------------------------------
if ($restartRequired) {
    Write-Host ''
    Write-Warn (Get-ToolText 'Die Transportdienste halten noch einen Zugriff auf das vorherige Zertifikat.' 'Transport services still hold a handle on the previous certificate.')
    Write-Warn (Get-ToolText 'Ohne Neustart wird das neue Zertifikat auf Port 25 nicht präsentiert.' 'Without a restart, the new certificate will not be presented on port 25.')

    $ok = Confirm-Write `
        -Action (Get-ToolText 'Exchange-Transportdienste neu starten' 'Restart Exchange transport services') `
        -Detail 'MSExchangeTransport, MSExchangeFrontEndTransport' `
        -Impact (Get-ToolText 'KURZE UNTERBRECHUNG DES MAILFLUSSES (typisch 10-60 Sekunden). Eingehende SMTP-Verbindungen werden während des Neustarts abgewiesen.' 'SHORT MAIL FLOW INTERRUPTION (typically 10-60 seconds). Inbound SMTP connections will be refused during the restart.')

    if ($ok) {
        foreach ($svc in @('MSExchangeTransport', 'MSExchangeFrontEndTransport')) {
            $service = Get-Service -Name $svc -ErrorAction SilentlyContinue
            if (-not $service) {
                Write-Info (Get-ToolText "Dienst '$svc' auf diesem Server nicht vorhanden - übersprungen." "Service '$svc' not present on this server - skipped.")
                continue
            }
            try {
                Write-Info (Get-ToolText "Starte $svc neu ..." "Restarting $svc ...")
                Restart-Service -Name $svc -Force -ErrorAction Stop
                Write-Ok (Get-ToolText "$svc neu gestartet." "$svc restarted.")
                Add-ChangeLogEntry "Restarted service $svc"
            }
            catch {
                Write-Problem (Get-ToolText "Neustart von ${svc} gescheitert: $($_.Exception.Message)" "Failed to restart ${svc}: $($_.Exception.Message)")
            }
        }

        Write-Info (Get-ToolText 'Warte 10 Sekunden, bis der Transport initialisiert ist...' 'Waiting 10 seconds for transport to initialize...')
        Start-Sleep -Seconds 10
    }
    else {
        Write-Warn (Get-ToolText 'Transport NICHT neu gestartet. Die Änderung wirkt erst nach einem manuellen Neustart:' 'Transport NOT restarted. The change will not take effect until you restart it manually:')
        Write-Host '        Restart-Service MSExchangeTransport' -ForegroundColor Gray
        Write-Host '        Restart-Service MSExchangeFrontEndTransport' -ForegroundColor Gray
    }
}

#endregion

#region ---------------------------------------------------------- AFTER snapshot

$after = Get-SmtpCertificateSnapshot
Show-SmtpCertificateSnapshot -Snapshot $after -Label (Get-ToolText 'NACHHER' 'AFTER')

Write-Section (Get-ToolText 'Änderungsprotokoll' 'Change log')
if ($script:ChangeLog.Count -eq 0) {
    Write-Info (Get-ToolText 'Es wurden keine Änderungen vorgenommen.' 'No changes were applied.')
}
else {
    foreach ($entry in $script:ChangeLog) {
        Write-Host "  * $entry" -ForegroundColor Green
    }
}

Write-Section (Get-ToolText 'Vergleich' 'Comparison')

$beforeThumbs = @($before.SmtpCertificates | ForEach-Object { $_.Thumbprint })
$afterThumbs  = @($after.SmtpCertificates  | ForEach-Object { $_.Thumbprint })

$added   = @($afterThumbs  | Where-Object { $beforeThumbs -notcontains $_ })
$removed = @($beforeThumbs | Where-Object { $afterThumbs  -notcontains $_ })

if ($before.SmtpError -or $after.SmtpError) {
    Write-Warn (Get-ToolText 'Die SMTP-Zertifikatzuordnung lässt sich nicht vergleichen: Einer der beiden Stände ist nicht lesbar.' 'SMTP certificate assignment cannot be compared: one of the two states is not readable.')
}
elseif ($added.Count -eq 0 -and $removed.Count -eq 0) {
    Write-Info (Get-ToolText 'SMTP-Zertifikatzuordnung unverändert.' 'SMTP certificate assignment unchanged.')
}
else {
    foreach ($t in $added)   { Write-Host (Get-ToolText "  + SMTP-Kennzeichen HINZUGEFÜGT : $t" "  + SMTP flag ADDED   : $t") -ForegroundColor Green }
    foreach ($t in $removed) { Write-Host (Get-ToolText "  - SMTP-Kennzeichen ENTFERNT    : $t" "  - SMTP flag REMOVED : $t") -ForegroundColor Yellow }
}

if ($script:Unchecked.Count -gt 0) {
    Write-Section (Get-ToolText 'Nicht geprüft oder nicht erledigt' 'Not checked or not done')
    foreach ($u in $script:Unchecked) { Write-Host "  - $u" -ForegroundColor Yellow }
}

Write-Section (Get-ToolText 'Überprüfung' 'Verification')
Write-Info (Get-ToolText 'Von einem entfernten Host prüfen, welches Zertifikat auf Port 25 wirklich präsentiert wird:' 'Verify the certificate actually presented on port 25 from a remote host:')
Write-Host '  openssl s_client -connect mail.example.com:25 -starttls smtp -servername mail.example.com' -ForegroundColor Gray
Write-Host ''
Write-Info (Get-ToolText 'Oder das Exchange-Transportprotokoll auf die TLS-Aushandlung ansehen:' 'Or check the Exchange transport log for TLS negotiation:')
Write-Host '  Get-Content "$env:ExchangeInstallPath\TransportRoles\Logs\FrontEnd\ProtocolLog\SmtpReceive\*.log" -Tail 50' -ForegroundColor Gray
Write-Host ''
Wait-ToolWindow

#endregion
