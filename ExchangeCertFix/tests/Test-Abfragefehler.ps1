<#
.SYNOPSIS
    Prüft, dass Repair-ExchangeSmtpCertificate gescheiterte Abfragen nicht als OK wertet.

.DESCRIPTION
    Das Skript läuft als Kopie im Temp-Ordner. Exchange-Cmdlets, Dienste und Zertifikatzugriffe sind
    nachgebildet, die Bestätigung ist durch eine Liste ersetzt: Zugestimmt wird nur der Änderung am
    Receive Connector, und auch die trifft nur die Attrappe.

.PARAMETER Quelle
    Anderer Ordner mit den Skripten, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$ziel = Join-Path ([IO.Path]::GetTempPath()) ("certfix-{0}.ps1" -f [guid]::NewGuid())
$text = [IO.File]::ReadAllText((Join-Path $Quelle 'Repair-ExchangeSmtpCertificate.ps1'))
$marke = '#region ---------------------------------------------------------- Preflight'
if (-not $text.Contains($marke)) { Write-Output '  FEHL Abschnitt Preflight fehlt'; exit 1 }
$ersatz = @'
# Die Ausgabe ist jetzt zweisprachig und richtet sich sonst nach der Anzeigesprache des Testrechners.
# Die Prüftexte unten sind englisch, darum hier fest auf Englisch - sonst schlüge der Test auf
# deutschem Windows fehl, ohne dass am Werkzeug etwas falsch wäre.
$script:ToolLanguage = 'en'
function Clear-Host { }
function Test-ExchangeShell { $true }
function Test-Elevation { $true }
function Test-ToolInteractive { -not $global:Cf.OhneBediener }
function Wait-ToolWindow { }
function Get-CertificateProviderName { param($Thumbprint) [pscustomobject]@{ HasPrivateKey = $true; IsCng = $false; ProviderName = 'x'; KeyContainer = '' } }
function Get-PrivateKeyFilePath { param($Thumbprint) }
function Get-InternalTransportCertificate { param($Server) [pscustomobject]@{ Thumbprint = $global:Cf.Selbst; Subject = 'CN=x'; NotAfter = (Get-Date).AddYears(1); IsSelfSigned = $true; InStore = $true; Error = $null } }
function Get-BackendBinding { [pscustomobject]@{ IpPort = '0.0.0.0:444'; Thumbprint = $global:Cf.Selbst; InStore = $true; NotAfter = (Get-Date).AddYears(1); Subject = 'CN=x' } }
function Confirm-Write { param($Action, $Detail, $Impact) if ($DiagnoseOnly) { return $false }; $global:Cf.Gefragt += $Action; $Action -like 'Update TlsCertificateName*' }

'@
[IO.File]::WriteAllText($ziel, $text.Replace($marke, $ersatz + $marke), (New-Object Text.UTF8Encoding $true))

$modul = New-Module -Name CfAttrappe {
    function Get-ExchangeCertificate {
        [CmdletBinding()] param($Thumbprint)
        $global:Cf.Z++
        if ($global:Cf.Z -ge $global:Cf.ZertAb) { Write-Error 'RPC-Fehler'; return }
        $alle = @(
            [pscustomobject]@{ Thumbprint = $global:Cf.Ziel; Subject = 'CN=mail'; Issuer = 'CN=CA'; NotBefore = (Get-Date).AddDays(-9); NotAfter = (Get-Date).AddYears(1); IsSelfSigned = $false; HasPrivateKey = $true; Services = $global:Cf.Dienste }
            [pscustomobject]@{ Thumbprint = $global:Cf.Selbst; Subject = "CN=$env:COMPUTERNAME"; Issuer = 'CN=x'; NotBefore = (Get-Date).AddDays(-9); NotAfter = (Get-Date).AddYears(1); IsSelfSigned = $true; HasPrivateKey = $true; Services = 'IIS' })
        if (-not $Thumbprint) { return $alle }
        $t = @($alle | Where-Object Thumbprint -eq $Thumbprint); if ($t) { $t } else { Write-Error 'unbekannt' }
    }
    function Get-ReceiveConnector {
        [CmdletBinding()] param()
        $global:Cf.C++
        if ($global:Cf.C -ge $global:Cf.ConnAb) { Write-Error 'RPC-Fehler'; return }
        [pscustomobject]@{ Identity = "$env:COMPUTERNAME\Default"; TlsCertificateName = $global:Cf.Tls }
    }
    function Set-ReceiveConnector { [CmdletBinding()] param($Identity, $TlsCertificateName) $global:Cf.Gesetzt += $Identity }
    function Enable-ExchangeCertificate { throw 'darf nicht laufen' }
    function New-ExchangeCertificate { throw 'darf nicht laufen' }
    function Restart-Service { throw 'darf nicht laufen' }
    function Start-Sleep { }
    function Read-Host { param($Prompt) if ($Prompt -like '*1-4*') { '1' } else { '' } }
    Export-ModuleMember -Function *
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
function Lauf([hashtable]$Welt = @{}, [hashtable]$P = @{}) {
    $global:Cf = @{ Ziel = 'A' * 40; Selbst = 'B' * 40; Dienste = 'SMTP'; Tls = ''; Z = 0; C = 0; ZertAb = 999; ConnAb = 999; Gefragt = @(); Gesetzt = @() }
    foreach ($k in $Welt.Keys) { $global:Cf[$k] = $Welt[$k] }
    if (-not $P.ContainsKey('Thumbprint')) { $P.Thumbprint = 'A' * 40 }
    $script:aus = (& $ziel @P 2>$null 3>&1 6>&1 | Out-String -Width 400)
}
try {
    Lauf @{} @{ DiagnoseOnly = $true }
    Check 'alles lesbar: keine Befunde, nichts offen' ($aus -match 'No issues detected\. The certificate' -and $aus -notmatch 'Not checked' -and $aus -match 'No Receive Connector has' -and $aus -match 'No competing certificates')
    Lauf @{ ConnAb = 1 } @{ DiagnoseOnly = $true }
    Check 'Connector-Abfrage scheitert: nicht als OK gemeldet' ($aus -notmatch 'No Receive Connector has' -and $aus -match 'TlsCertificateName - could not be checked: RPC-Fehler')
    Check 'Zusammenfassung nennt die Lücke' ($aus -match 'diagnosis is incomplete' -and $aus -match 'Not checked: 1' -and $aus -notmatch 'should be usable for SMTP')
    Check 'Bestandsaufnahme: Connectoren nicht lesbar' ($aus -match '<not readable: RPC-Fehler>')
    Lauf @{ ZertAb = 3 } @{ DiagnoseOnly = $true }
    Check 'Zertifikatliste scheitert: konkurrierende Zertifikate nicht als OK gemeldet' ($aus -notmatch 'No competing certificates' -and $aus -match 'Competing certificates.*could not be checked')
    Lauf @{ ConnAb = 1 }
    Check 'ohne Befund, aber mit Lücke: nicht "Nothing to remediate"' ($aus -notmatch 'Nothing to remediate' -and $aus -match 'run again')
    Lauf @{ Tls = '<I>CN=CA<S>CN=alt' }
    Check 'veraltete Bindung wird umgestellt' (($global:Cf.Gesetzt -join ',') -eq "$env:COMPUTERNAME\Default")
    Lauf @{ Tls = '<I>CN=CA<S>CN=alt'; ConnAb = 3 }
    Check 'Connector-Abfrage scheitert beim Beheben: Meldung statt Stille' ($global:Cf.Gesetzt.Count -eq 0 -and $aus -match 'NOT updated.*RPC-Fehler' -and $aus -match 'Not checked or not done')
    Lauf @{ Dienste = 'IIS' }
    Check 'fehlender SMTP-Dienst wird angeboten' (@($global:Cf.Gefragt | Where-Object { $_ -match 'service|Enable|SMTP' }).Count -ge 1)
    Lauf @{ Dienste = 'IIS'; ZertAb = 7 }
    Check 'Zertifikatliste scheitert beim Beheben: nichts angeboten, Meldung' ($global:Cf.Gefragt.Count -eq 0 -and $aus -match 'default certificate, NOT changed.*RPC-Fehler')
    Check 'Vergleich nur mit zwei lesbaren Ständen' ($aus -match 'cannot be compared' -and $aus -notmatch 'REMOVED')
    Lauf @{ ZertAb = 1 }
    Check 'Zielzertifikat nicht lesbar ist nicht "nicht gefunden"' ($aus -match 'cannot be read: RPC-Fehler' -and $aus -notmatch "not found")
    Lauf @{ Tls = '<I>CN=CA<S>CN=alt'; OhneBediener = $true }
    Check 'ohne Bediener: nur Diagnose, keine Änderung' ($global:Cf.Gesetzt.Count -eq 0 -and $aus -match 'Running as -DiagnoseOnly')
    Lauf @{} @{ Thumbprint = 'C' * 40 }
    Check 'unbekannter Fingerabdruck: nicht gefunden' ($aus -match "'C{40}' not found")
} finally { Remove-Module CfAttrappe; Remove-Item $ziel -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
