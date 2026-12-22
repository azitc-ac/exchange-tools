<#
.SYNOPSIS
    Prüft den Zertifikats-Rückruf von -SkipCertificateCheck am echten Skript.

.DESCRIPTION
    Der Rückruf steht inline im EWS-Zweig von Populate-TestMailbox.ps1. Er wird aus dem
    Syntaxbaum des Skripts gelesen (nicht nachgebaut) und mit einer Hostliste aufgerufen:
      - der Exchange-Host wird trotz Zertifikatsfehler angenommen,
      - jeder andere Host wird bei Fehlern abgelehnt, fehlerfreie Zertifikate gelten immer,
      - ein später ergänzter Host (Autodiscover) gilt ohne neuen Rückruf.
    Dass das Skript den Rückruf im finally zurücksetzt, erzwingt build\Test-CertBypass.ps1.

.PARAMETER Rueckbau
    Baut den Fehler zurück (Rückruf nimmt jedes Zertifikat an) und erwartet, dass die
    Prüfung FEHLSCHLÄGT. Ohne diese Gegenprobe wäre der Test wertlos.
#>
[CmdletBinding()]
param([switch]$Rueckbau)

$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot }
        elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
        else { (Get-Location).Path }
$skript = Join-Path (Split-Path $hier -Parent) 'Populate-TestMailbox.ps1'

$fehler = $null
$baum = [System.Management.Automation.Language.Parser]::ParseFile($skript, [ref]$null, [ref]$fehler)
$setzen = @($baum.FindAll({ param($a)
    $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and
    $a.Left.Extent.Text -match 'ServicePointManager\]::ServerCertificateValidationCallback$' -and
    $a.Right.Extent.Text.TrimStart().StartsWith('{')
}, $true))
if ($setzen.Count -ne 1) { throw "Erwartet genau eine Stelle, die den Rückruf setzt, gefunden: $($setzen.Count)" }

$sbAst = $setzen[0].Right.Find({ param($a) $a -is [System.Management.Automation.Language.ScriptBlockExpressionAst] }, $true)
$code = $sbAst.ScriptBlock.Extent.Text
if ($Rueckbau) {
    $vorher = $code
    $code = $code.Replace('$zertErlaubt.Contains($request.RequestUri.Host)', '$true')
    if ($code -eq $vorher) { throw 'Rückbau-Stelle nicht gefunden - Test an den Code anpassen.' }
}

# Dieselbe Variable, die das Skript in die Closure gibt.
$zertErlaubt = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
[void]$zertErlaubt.Add('ex01.example.test')
$cb = [System.Net.Security.RemoteCertificateValidationCallback]([scriptblock]::Create($code.Substring(1, $code.Length - 2)).GetNewClosure())

$pass = 0; $fail = 0
function T($name, $ist, $soll) {
    if ("$ist" -eq "$soll") { $script:pass++; Write-Output "  OK   $name" }
    else { $script:fail++; Write-Output "  FEHL $name : ist '$ist', soll '$soll'" }
}
function Anfrage($url) { [System.Net.WebRequest]::Create($url) }
$kette = [System.Net.Security.SslPolicyErrors]::RemoteCertificateChainErrors
$keine = [System.Net.Security.SslPolicyErrors]::None

T 'Exchange-Host mit Fehler angenommen'  $cb.Invoke((Anfrage 'https://EX01.example.test/EWS/Exchange.asmx'), $null, $null, $kette) $true
T 'Anmeldedienst mit Fehler abgelehnt'   $cb.Invoke((Anfrage 'https://login.microsoftonline.com/'), $null, $null, $kette) $false
T 'fremder Host ohne Fehler angenommen'  $cb.Invoke((Anfrage 'https://login.microsoftonline.com/'), $null, $null, $keine) $true
T 'Absender ohne Anfrage abgelehnt'      $cb.Invoke('kein Request', $null, $null, $kette) $false
[void]$zertErlaubt.Add('mail.example.test')
T 'ergänzter Host angenommen'            $cb.Invoke((Anfrage 'https://mail.example.test/EWS/Exchange.asmx'), $null, $null, $kette) $true

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $pass, $fail)
if ($Rueckbau) {
    if ($fail -gt 0) { Write-Output '  Gegenprobe: Prüfung schlägt beim Rückbau an - gut.'; exit 0 }
    Write-Output '  Gegenprobe FEHL: Prüfung bleibt beim Rückbau grün.'; exit 1
}
if ($fail -gt 0) { exit 1 }
