<#
.SYNOPSIS
    Prüft, dass Repair-ExchangeSmtpCertificate nur veraltete Connector-Bindungen zur Umstellung anbietet.

.DESCRIPTION
    Die reinen Funktionen werden aus dem Skript gelöst und mit nachgebildeten Cmdlets aufgerufen.
    Ein Connector, der absichtlich ein anderes gültiges Zertifikat nennt, bleibt unberührt, ebenso
    die Connectoren anderer Server. Dazu der Abbruch mit "a" und der Vorschlag in der Auswahlliste.

.PARAMETER Quelle
    Anderer Ordner mit dem Skript, für die Gegenprobe mit zurückgebautem Schutz.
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
$baum = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle 'Repair-ExchangeSmtpCertificate.ps1'), [ref]$null, [ref]$null)
$code = foreach ($fn in 'Get-TlsCertificateName', 'Get-ConnectorBindingState', 'Get-ConnectorReport', 'Select-ExchangeCertificate', 'Stop-ByUser') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    # Die Skriptdatei darf den Test nicht beenden.
    $def.Extent.Text -replace '(?m)^\s*exit 1\s*$', "    throw 'Ende'"
}
. ([scriptblock]::Create($code -join "`n"))

# Select-ExchangeCertificate und Stop-ByUser sind jetzt zweisprachig und rufen Get-ToolText; der Prolog
# wird hier nicht geladen, darum die gleiche Attrappe. Die Prüfungen unten treffen auf sprachunabhängige
# Werte (Thumbprint, Änderungseinträge, Befehlsnamen).
function Get-ToolText([string]$De, [string]$En) { $En }

function Zert($T, $S, $Tage, $I = 'CN=CA', $Selbst = $false) {
    [pscustomobject]@{ Thumbprint = $T; Subject = $S; Issuer = $I; NotBefore = (Get-Date).AddDays(-100); NotAfter = (Get-Date).AddDays($Tage); Services = 'SMTP'; IsSelfSigned = $Selbst }
}
$ziel = Zert 'ZIEL' 'CN=mail.contoso.example' 90 'CN=CA Neu'
$alle = @($ziel, (Zert 'HYB' 'CN=hybrid.contoso.example' 60), (Zert 'WEG' 'CN=weg.contoso.example' -3), (Zert 'ALT' 'CN=mail.contoso.example' 20 'CN=CA Alt'))

foreach ($f in @(
    @('<I>CN=CA Neu<S>CN=mail.contoso.example', 'Match', 'das Zielzertifikat'),
    @('<I>CN=CA NEU<S>cn=mail.contoso.example', 'Match', 'das Zielzertifikat in anderer Schreibweise'),
    @('<I>CN=CA Alt<S>CN=mail.contoso.example', 'Superseded', 'gleicher Name, früherer Aussteller, noch gültig'),
    @('<I>CN=CA<S>CN=hybrid.contoso.example', 'Other', 'ein anderes gültiges Zertifikat'),
    @('<I>CN=CA<S>CN=weg.contoso.example', 'Stale', 'ein abgelaufenes Zertifikat'),
    @('<I>CN=CA<S>CN=fehlt.contoso.example', 'Stale', 'ein Zertifikat, das es nicht gibt'))) {
    $ist = Get-ConnectorBindingState -TlsName $f[0] -Target $ziel -Certificates $alle
    Check "Connector nennt $($f[2]): $ist" ($ist -eq $f[1])
}

function Get-ExchangeCertificate { [CmdletBinding()] param() $alle }
function Get-ReceiveConnector { [CmdletBinding()] param()
    [pscustomobject]@{ Identity = "$env:COMPUTERNAME\Ohne"; TlsCertificateName = $null }
    [pscustomobject]@{ Identity = "$env:COMPUTERNAME\Alt"; TlsCertificateName = '<I>CN=CA<S>CN=weg.contoso.example' }
    [pscustomobject]@{ Identity = 'ANDERER\Alt'; TlsCertificateName = '<I>CN=CA<S>CN=weg.contoso.example' } }
$bericht = @(Get-ConnectorReport -Target $ziel)
Check 'ohne TlsCertificateName: nicht im Bericht' ($bericht.Count -eq 2)
Check 'Connector eines anderen Servers gilt nicht als veraltet' (($bericht.State -join ',') -eq 'Stale,Remote')

# Auswahl: Enter nimmt das neueste gültige Zertifikat einer Zertifizierungsstelle
function Write-Section { param($Text) }
function Write-Problem { param($m) $script:zeilen += $m }
function Write-Info { param($m) $script:zeilen += $m }
function Write-Warn { param($m) $script:zeilen += $m }
function Write-Host { param($Object, $ForegroundColor) $script:zeilen += "$Object" }
function Wait-ToolWindow { $script:gewartet = $true }
function Read-Host { param($Prompt) $script:frage = $Prompt; $script:antwort }
$script:zeilen = @(); $script:ChangeLog = New-Object System.Collections.ArrayList; $restartRequired = $false
$alle = @((Zert 'SELBST' 'CN=EX01' 900 'CN=EX01' $true), $ziel, (Zert 'WEG' 'CN=weg.contoso.example' -3))
$script:antwort = ''
Check 'Enter wählt das neueste gültige, nicht das selbstsignierte' ((Select-ExchangeCertificate).Thumbprint -eq 'ZIEL')

# Abbruch mit "a" nennt, was schon geändert ist
[void]$script:ChangeLog.Add('Set TlsCertificateName on X'); $restartRequired = $true; $script:antwort = 'a'; $script:zeilen = @(); $script:gewartet = $false
$ende = try { $null = Select-ExchangeCertificate; '' } catch { $_.Exception.Message }
Check 'Abbruch nennt Änderungen und den fehlenden Neustart' ($ende -eq 'Ende' -and "$zeilen" -match 'Set TlsCertificateName on X' -and "$zeilen" -match 'Restart-Service MSExchangeTransport' -and $gewartet)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
