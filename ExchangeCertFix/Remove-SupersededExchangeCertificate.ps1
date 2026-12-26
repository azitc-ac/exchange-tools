#Requires -Version 5.1

<#
.SYNOPSIS
    Removes superseded Exchange certificates that Remove-ExchangeCertificate refuses to delete
    because a connector references the (identical) issuer/subject name via TlsCertificateName.

.DESCRIPTION
    Intended for same-name renewals (same issuer, same subject). The script:
      1. asks for the NEW certificate (suggestion: the one that expires last) and offers only
         older certificates of the same name that are not in use for IIS as OLD ones,
      2. runs safety checks (same name, expiry order, internal transport cert, IIS/SMTP binding)
         and asks before it changes anything,
      3. clears TlsCertificateName on all referencing Send/Receive connectors,
      4. removes the old certificate(s),
      5. restores the original TlsCertificateName values (always, via finally).
    No other certificate is enabled for SMTP, so the internal transport certificate is not touched.

.PARAMETER NewThumbprint
    Thumbprint of the new certificate. If omitted, the script asks.

.PARAMETER OldThumbprint
    Thumbprint(s) of the certificates to remove. If omitted, the script asks.

.EXAMPLE
    .\Remove-SupersededExchangeCertificate.ps1

.NOTES
    Exchange 2013/2016/2019/SE, Windows PowerShell 5.1, run on the Exchange server.
    Relaunches itself elevated in a new powershell.exe console if started without admin rights.
    Send connector changes are organization-wide (AD) and affect all source servers.
    Run during a quiet period: while TlsCertificateName is cleared, outbound TLS may present
    a different certificate than the one Exchange Online expects.
#>
[CmdletBinding()]
param(
    [string]$NewThumbprint,
    [string[]]$OldThumbprint
)

$ErrorActionPreference = 'Stop'

# --- Self-elevation ------------------------------------------------------------------
$principal = New-Object Security.Principal.WindowsPrincipal([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $principal.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    if (-not $PSCommandPath) {
        throw 'Not running elevated and the script path is unknown (unsaved/selection run). Save the script or start an elevated session.'
    }
    Write-Host 'Not running elevated. Restarting with administrative rights...'
    try {
        # Run in a new elevated console; -NoExit keeps the window open to review the output
        Start-Process -FilePath powershell.exe -Verb RunAs -ArgumentList @(
            '-NoProfile', '-NoExit', '-ExecutionPolicy', 'Bypass', '-File', ('"{0}"' -f $PSCommandPath)
            if ($NewThumbprint) { '-NewThumbprint', $NewThumbprint }
            if ($OldThumbprint) { '-OldThumbprint', ($OldThumbprint -join ',') })
    }
    catch {
        Write-Warning "Elevation was cancelled or failed: $($_.Exception.Message)"
    }
    exit
}

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-ExchangeCertificate', 'Remove-ExchangeCertificate', 'Get-ReceiveConnector', 'Set-ReceiveConnector', 'Get-SendConnector', 'Set-SendConnector', 'Get-TransportService')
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

function Get-NormalizedTlsName {
    param([string]$Value)
    # SmtpX509Identifier format: <I>issuer<S>subject - compare case- and whitespace-insensitive
    return ($Value -replace '\s', '').ToUpperInvariant()
}

function Get-OldCertificateProblem {
    # Why $Old must not be removed as the predecessor of $New. Nothing is returned if all is well.
    param($New, $Old)
    if ((Get-NormalizedTlsName ('<I>{0}<S>{1}' -f $Old.Issuer, $Old.Subject)) -ne (Get-NormalizedTlsName ('<I>{0}<S>{1}' -f $New.Issuer, $New.Subject))) {
        return (Get-ToolText "Zertifikat $($Old.Thumbprint) hat einen anderen Aussteller/Subject als das neue Zertifikat. Dieses Skript behandelt nur Erneuerungen gleichen Namens." "Certificate $($Old.Thumbprint) has a different issuer/subject than the new certificate. This script only handles same-name renewals.")
    }
    if ($New.NotAfter -le $Old.NotAfter) {
        return (Get-ToolText "Das als NEU gewählte Zertifikat ($($New.Thumbprint)) läuft nicht später ab als $($Old.Thumbprint). Sind alt und neu vertauscht?" "The certificate chosen as NEW ($($New.Thumbprint)) does not expire later than $($Old.Thumbprint). Are old and new swapped?")
    }
    if ($Old.Services.ToString() -match 'IIS') {
        return (Get-ToolText "Zertifikat $($Old.Thumbprint) ist noch für IIS aktiviert. Zuerst das neue Zertifikat für IIS aktivieren." "Certificate $($Old.Thumbprint) is still enabled for IIS. Enable the new certificate for IIS first.")
    }
}

function Format-CertificateLine($Cert) {
    '{0}  until {1:yyyy-MM-dd}  {2}  [{3}]' -f $Cert.Thumbprint, $Cert.NotAfter, $Cert.Subject, $Cert.Services
}

# Show the reason before the window closes. The error itself stays the same for the caller.
trap { Write-Host "`n$($_.Exception.Message)" -ForegroundColor Red; if (Get-Command Wait-ToolWindow -ErrorAction SilentlyContinue) { Wait-ToolWindow }; break }

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Abgelöste Zertifikate entfernen' 'Remove superseded certificates') + "  -  $script:BlogUrl" } catch { }

$server = $env:COMPUTERNAME
# -ErrorAction Stop on every call: imported cmdlets (Exchange Management Shell, remote session) ignore
# $ErrorActionPreference of this script. A failed query would otherwise look like "no references".
$certs  = @(Get-ExchangeCertificate -Server $server -ErrorAction Stop | Sort-Object NotAfter -Descending)

# --- Select certificates -------------------------------------------------------------
$asked = $false
if (-not $NewThumbprint) {
    $candidates = @($certs | Where-Object { $_.Issuer -ne $_.Subject })
    if (-not $candidates) { throw (Get-ToolText 'Auf diesem Server gibt es kein CA-ausgestelltes Zertifikat, also keine Erneuerung zum Aufräumen.' 'There is no CA-issued certificate on this server, so there is no renewal to clean up.') }
    $pick = Read-ToolChoice -Prompt (Get-ToolText 'Welches ist das NEUE Zertifikat? (nach Ablauf sortiert, das späteste zuerst)' 'Which one is the NEW certificate? (sorted by expiry, latest first)') -ParameterName '-NewThumbprint' `
                            -Options @($candidates | ForEach-Object { Format-CertificateLine $_ })
    $NewThumbprint = $candidates[$pick].Thumbprint
    $asked = $true
}
$newCert = $certs | Where-Object { $_.Thumbprint -eq $NewThumbprint.Trim() }
if (-not $newCert) { throw (Get-ToolText "Zertifikat $NewThumbprint wurde auf $server nicht gefunden." "Certificate $NewThumbprint was not found on $server.") }

# --- Safety checks -------------------------------------------------------------------
if ($newCert.NotAfter -lt (Get-Date)) { throw (Get-ToolText "Das als NEU gewählte Zertifikat ($($newCert.Thumbprint)) ist abgelaufen. Sind alt und neu vertauscht?" "The certificate chosen as NEW ($($newCert.Thumbprint)) has expired. Are old and new swapped?") }
if ($newCert.PSObject.Properties['HasPrivateKey'] -and -not $newCert.HasPrivateKey) { throw (Get-ToolText "Das neue Zertifikat $($newCert.Thumbprint) hat keinen privaten Schlüssel." "The new certificate $($newCert.Thumbprint) has no private key.") }
if ($newCert.Services.ToString() -notmatch 'SMTP') {
    throw (Get-ToolText "Das neue Zertifikat $($newCert.Thumbprint) ist nicht für SMTP aktiviert. Zuerst aktivieren." "The new certificate $($newCert.Thumbprint) is not enabled for SMTP. Enable it first.")
}

try { $internalThumb = (Get-TransportService -Identity $server -ErrorAction Stop).InternalTransportCertificateThumbprint }
catch { throw (Get-ToolText "Das interne Transportzertifikat von $server ließ sich nicht ermitteln, nichts wurde geändert: $($_.Exception.Message)" "The internal transport certificate of $server could not be determined, nothing was changed: $($_.Exception.Message)") }
if (-not $internalThumb) { throw (Get-ToolText "Das interne Transportzertifikat von $server ließ sich nicht ermitteln, nichts wurde geändert." "The internal transport certificate of $server could not be determined, nothing was changed.") }

if (-not $OldThumbprint) {
    $sameName = @($certs | Where-Object { $_.Thumbprint -ne $newCert.Thumbprint -and $_.Issuer -eq $newCert.Issuer -and $_.Subject -eq $newCert.Subject })
    $removable = @()
    foreach ($c in $sameName) {
        $why = Get-OldCertificateProblem -New $newCert -Old $c
        if (-not $why -and $c.Thumbprint -eq $internalThumb) { $why = Get-ToolText "Zertifikat $($c.Thumbprint) ist das interne Transportzertifikat von $server. Repair-ExchangeSmtpCertificate.ps1 kann ein anderes zuweisen." "Certificate $($c.Thumbprint) is the internal transport certificate of $server. Repair-ExchangeSmtpCertificate.ps1 can assign a different one." }
        if ($why) { Write-Host (Get-ToolText "  Nicht angeboten: $why" "  Not offered: $why") -ForegroundColor Yellow } else { $removable += $c }
    }
    if (-not $removable) { Write-Host (Get-ToolText 'Kein abgelöstes Zertifikat dieses Namens kann entfernt werden. Nichts wurde geändert.' 'No superseded certificate of this name can be removed. Nothing was changed.'); Wait-ToolWindow; return }
    Write-Host (Get-ToolText "`nAbgelöste Zertifikate gleichen Namens:" "`nSuperseded certificates of the same name:") -ForegroundColor Cyan
    for ($i = 0; $i -lt $removable.Count; $i++) { Write-Host ('  {0}  {1}' -f ($i + 1), (Format-CertificateLine $removable[$i])) }
    $answer = Read-ToolValue -Prompt (Get-ToolText 'Welche entfernen? (Nummern, durch Komma getrennt)' 'Which ones to remove? (numbers, comma separated)') -Default 'all' -Check {
        param($v)
        if ($v -ne 'all' -and @($v -split ',' | Where-Object { $_.Trim() -notmatch '^[1-9]\d{0,2}$' -or [int]$_ -gt $removable.Count }).Count) { Get-ToolText "Bitte 'all' oder Nummern von 1 bis $($removable.Count) eingeben." "Please enter 'all' or numbers from 1 to $($removable.Count)." }
    }
    $OldThumbprint = if ($answer -eq 'all') { $removable.Thumbprint } else { @($answer -split ',' | ForEach-Object { $removable[[int]$_ - 1].Thumbprint } | Select-Object -Unique) }
    $asked = $true
}

$oldSel = @(foreach ($t in @($OldThumbprint -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)) {
    $hit = $certs | Where-Object { $_.Thumbprint -eq $t }
    if (-not $hit) { throw (Get-ToolText "Zertifikat $t wurde auf $server nicht gefunden." "Certificate $t was not found on $server.") }
    $hit
})
if (-not $oldSel) { throw (Get-ToolText 'Es wurde kein zu entfernendes Zertifikat angegeben.' 'No certificate to remove was given.') }
foreach ($o in $oldSel) {
    $why = Get-OldCertificateProblem -New $newCert -Old $o
    if ($why) { throw $why }
}
if ($oldSel.Thumbprint -contains $internalThumb) {
    throw (Get-ToolText "Zertifikat $internalThumb ist das interne Transportzertifikat von $server. Zuerst ein anderes internes Transportzertifikat zuweisen." "Certificate $internalThumb is the internal transport certificate of $server. Assign a different internal transport certificate first.")
}
$tlsNorm = Get-NormalizedTlsName ('<I>{0}<S>{1}' -f $newCert.Issuer, $newCert.Subject)

# --- Find referencing connectors -----------------------------------------------------
try {
    $sendRefs = @(Get-SendConnector -ErrorAction Stop | Where-Object {
        $_.TlsCertificateName -and (Get-NormalizedTlsName $_.TlsCertificateName.ToString()) -eq $tlsNorm })
    $recvRefs = @(Get-ReceiveConnector -Server $server -ErrorAction Stop | Where-Object {
        $_.TlsCertificateName -and (Get-NormalizedTlsName $_.TlsCertificateName.ToString()) -eq $tlsNorm })
}
catch { throw (Get-ToolText "Die Connectors ließen sich nicht auf Verweise prüfen, nichts wurde geändert: $($_.Exception.Message)" "The connectors could not be checked for references, nothing was changed: $($_.Exception.Message)") }

Write-Host ''
Write-Host (Get-ToolText "Server:             $server" "Server:            $server")
Write-Host (Get-ToolText "Neues Zertifikat:   $($newCert.Thumbprint)  (NotAfter $($newCert.NotAfter))" "New certificate:   $($newCert.Thumbprint)  (NotAfter $($newCert.NotAfter))")
Write-Host (Get-ToolText "Internes TLS-Zert.: $internalThumb" "Internal TLS cert: $internalThumb")
Write-Host (Get-ToolText 'Zu entfernende(s) alte(s) Zertifikat(e):' 'Old certificate(s) to remove:')
$oldSel | ForEach-Object { Write-Host "  $($_.Thumbprint)  (NotAfter $($_.NotAfter))" }
Write-Host (Get-ToolText 'Send Connectors, die den Namen nennen:' 'Send connectors referencing the name:')
$sendRefs | ForEach-Object { Write-Host "  $($_.Identity)" }
Write-Host (Get-ToolText 'Receive Connectors auf diesem Server, die den Namen nennen:' 'Receive connectors on this server referencing the name:')
$recvRefs | ForEach-Object { Write-Host "  $($_.Identity)" }
Write-Host ''

if ($asked) {
    Write-Host ((Get-ToolText 'Nächstes Mal direkt: .\{0} -NewThumbprint {1} -OldThumbprint {2}' 'Next time directly: .\{0} -NewThumbprint {1} -OldThumbprint {2}') -f (Split-Path $PSCommandPath -Leaf), $newCert.Thumbprint, ($oldSel.Thumbprint -join ','))
}
if (-not (Test-ToolInteractive)) { throw (Get-ToolText 'Das Entfernen von Zertifikaten braucht eine Bestätigung an der Tastatur. Nichts wurde geändert.' 'Removing certificates needs a confirmation at the keyboard. Nothing was changed.') }
if (-not (Read-ToolYesNo -Prompt (Get-ToolText 'Die alten Zertifikate jetzt entfernen?' 'Remove the old certificate(s) now?'))) { Write-Host (Get-ToolText 'Abgebrochen. Nichts wurde geändert.' 'Aborted. Nothing was changed.'); Wait-ToolWindow; return }

# --- Clear, remove, restore ----------------------------------------------------------
try {
    foreach ($c in $sendRefs) { Set-SendConnector    -Identity $c.Identity -TlsCertificateName $null -ErrorAction Stop }
    foreach ($c in $recvRefs) { Set-ReceiveConnector -Identity $c.Identity -TlsCertificateName $null -ErrorAction Stop }

    foreach ($o in $oldSel) {
        Remove-ExchangeCertificate -Server $server -Thumbprint $o.Thumbprint -Confirm:$false -ErrorAction Stop
        Write-Host (Get-ToolText "Entfernt $($o.Thumbprint)" "Removed $($o.Thumbprint)") -ForegroundColor Green
    }
}
finally {
    # One connector that cannot be restored must not keep the others from being restored.
    foreach ($c in $sendRefs) {
        $name = $c.TlsCertificateName.ToString()
        try {
            Set-SendConnector -Identity $c.Identity -TlsCertificateName $name -ErrorAction Stop
            Write-Host (Get-ToolText "TlsCertificateName am Send Connector $($c.Identity) wiederhergestellt" "Restored TlsCertificateName on send connector $($c.Identity)")
        }
        catch { Write-Warning (Get-ToolText "NICHT wiederhergestellt: Send Connector $($c.Identity). TlsCertificateName von Hand auf '$name' setzen. $($_.Exception.Message)" "NOT restored: send connector $($c.Identity). Set TlsCertificateName to '$name' by hand. $($_.Exception.Message)") }
    }
    foreach ($c in $recvRefs) {
        $name = $c.TlsCertificateName.ToString()
        try {
            Set-ReceiveConnector -Identity $c.Identity -TlsCertificateName $name -ErrorAction Stop
            Write-Host (Get-ToolText "TlsCertificateName am Receive Connector $($c.Identity) wiederhergestellt" "Restored TlsCertificateName on receive connector $($c.Identity)")
        }
        catch { Write-Warning (Get-ToolText "NICHT wiederhergestellt: Receive Connector $($c.Identity). TlsCertificateName von Hand auf '$name' setzen. $($_.Exception.Message)" "NOT restored: receive connector $($c.Identity). Set TlsCertificateName to '$name' by hand. $($_.Exception.Message)") }
    }
}

Write-Host ''
Get-SendConnector -ErrorAction Stop | Where-Object { $_.TlsCertificateName } | Format-Table Name, TlsCertificateName -AutoSize
Wait-ToolWindow
