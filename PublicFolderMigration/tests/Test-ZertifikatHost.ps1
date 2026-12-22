<#
.SYNOPSIS
    Prüft die Zertifikatsausnahme von -SkipCertificateCheck am echten Rückruf.

.DESCRIPTION
    Enable-HostCertificateBypass setzt einen prozessweiten Rückruf, der ungültige
    Zertifikate NUR für die angegebenen Exchange-Hosts annimmt. Geprüft wird:
      - der Exchange-Host wird trotz Zertifikatsfehler angenommen (Groß-/Kleinschreibung egal),
      - jeder andere Host (z. B. login.microsoftonline.com) wird bei Fehlern abgelehnt,
      - fehlerfreie Zertifikate werden für jeden Host angenommen,
      - ein später ergänzter Host (Autodiscover) gilt, ohne den Rückruf neu zu setzen,
      - Restore-CertificateValidation stellt den vorherigen Rückruf exakt wieder her,
      - Test-CertificateFailure erkennt einen Vertrauensfehler in der Ausnahmekette.

.PARAMETER Rueckbau
    Baut den Fehler zurück (Rückruf nimmt wieder jedes Zertifikat an) und erwartet,
    dass die Prüfung FEHLSCHLÄGT. Ohne diese Gegenprobe wäre der Test wertlos.
#>
[CmdletBinding()]
param([switch]$Rueckbau)

$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot }
        elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
        else { (Get-Location).Path }
$quelle = Join-Path (Split-Path $hier -Parent) 'PFmig-Functions.ps1'
$text = [IO.File]::ReadAllText($quelle, [Text.Encoding]::UTF8)
if ($Rueckbau) {
    $vorher = $text
    $text = $text.Replace('return ($null -ne $request -and $allowed.Contains($request.RequestUri.Host))', 'return $true')
    if ($text -eq $vorher) { throw 'Rückbau-Stelle nicht gefunden - Test an den Code anpassen.' }
}
. ([scriptblock]::Create($text))

$pass = 0; $fail = 0
function T($name, $ist, $soll) {
    if ("$ist" -eq "$soll") { $script:pass++; Write-Output "  OK   $name" }
    else { $script:fail++; Write-Output "  FEHL $name : ist '$ist', soll '$soll'" }
}
function Anfrage($url) { [System.Net.WebRequest]::Create($url) }
$kette = [System.Net.Security.SslPolicyErrors]::RemoteCertificateChainErrors
$keine = [System.Net.Security.SslPolicyErrors]::None

$spm = [System.Net.ServicePointManager]
$vorhanden = [System.Net.Security.RemoteCertificateValidationCallback] { param($a, $b, $c, $d) $false }
$spm::ServerCertificateValidationCallback = $vorhanden
try {
    Enable-HostCertificateBypass -HostName 'ex01.example.test'
    $cb = $spm::ServerCertificateValidationCallback
    T 'Rückruf gesetzt'                          (-not [object]::ReferenceEquals($cb, $vorhanden)) $true
    T 'Exchange-Host mit Fehler angenommen'      $cb.Invoke((Anfrage 'https://ex01.example.test/EWS/Exchange.asmx'), $null, $null, $kette) $true
    T 'Exchange-Host Groß/klein egal'            $cb.Invoke((Anfrage 'https://EX01.Example.Test/EWS/Exchange.asmx'), $null, $null, $kette) $true
    T 'Anmeldedienst mit Fehler abgelehnt'       $cb.Invoke((Anfrage 'https://login.microsoftonline.com/'), $null, $null, $kette) $false
    T 'fremder Host ohne Fehler angenommen'      $cb.Invoke((Anfrage 'https://login.microsoftonline.com/'), $null, $null, $keine) $true
    T 'Absender ohne Anfrage abgelehnt'          $cb.Invoke('kein Request', $null, $null, $kette) $false

    Enable-HostCertificateBypass -HostName 'mail.example.test'
    T 'zweiter Aufruf setzt keinen neuen Rückruf' ([object]::ReferenceEquals($spm::ServerCertificateValidationCallback, $cb)) $true
    T 'ergänzter Host angenommen'                $cb.Invoke((Anfrage 'https://mail.example.test/EWS/Exchange.asmx'), $null, $null, $kette) $true

    Restore-CertificateValidation
    T 'vorheriger Rückruf wiederhergestellt'     ([object]::ReferenceEquals($spm::ServerCertificateValidationCallback, $vorhanden)) $true
    Restore-CertificateValidation
    T 'zweites Zurücksetzen ändert nichts'       ([object]::ReferenceEquals($spm::ServerCertificateValidationCallback, $vorhanden)) $true

    $vertrauen = New-Object System.Net.WebException('Vertrauensstellung', $null, [System.Net.WebExceptionStatus]::TrustFailure, $null)
    $verpackt  = New-Object System.Management.Automation.MethodInvocationException('Aufruf', (New-Object System.Exception('EWS', $vertrauen)))
    T 'Vertrauensfehler in der Kette erkannt'    (Test-CertificateFailure $verpackt) $true
    T 'Authentifizierungsfehler erkannt'         (Test-CertificateFailure (New-Object System.Security.Authentication.AuthenticationException('x'))) $true
    T 'anderer Fehler nicht als Zertifikat'      (Test-CertificateFailure (New-Object System.Net.WebException('401'))) $false
}
finally {
    $spm::ServerCertificateValidationCallback = $null
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $pass, $fail)
if ($Rueckbau) {
    if ($fail -gt 0) { Write-Output '  Gegenprobe: Prüfung schlägt beim Rückbau an - gut.'; exit 0 }
    Write-Output '  Gegenprobe FEHL: Prüfung bleibt beim Rückbau grün.'; exit 1
}
if ($fail -gt 0) { exit 1 }
