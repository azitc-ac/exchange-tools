<#
.SYNOPSIS
    Prüft die Suche nach dem EWS-Endpunkt und das Beschaffen der EWS Managed API.

.DESCRIPTION
    Es gibt keine Verbindung und keinen Download: EWS-Klassen, Webabruf und Signaturprüfung sind
    nachgebildet. Geprüft wird:
      - ein Zertifikatsfehler beendet das Warten auf das Postfach sofort und bleibt als solcher erkennbar,
      - "vorübergehend nicht verfügbar" wird auf Deutsch, in Umschrift und auf Englisch erkannt,
      - die Suche nimmt die erste Adresse, die antwortet; eine EWS-Fehlerantwort zählt als Antwort,
      - die DLL aus dem NuGet-Paket landet nur mit gültiger Signatur von Microsoft im Ordner lib,
      - ohne Bediener oder bei "Nein" wird nichts geladen,
      - der ausgegebene Befehl ist richtig maskiert.

.PARAMETER Quelle
    Andere PFmig-Functions.ps1, für die Gegenprobe.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Join-Path (Split-Path $hier -Parent) 'PFmig-Functions.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
function Fehler([scriptblock]$Block) { $script:letzter = $null; try { $script:wert = & $Block 6>$null; '' } catch { $script:letzter = $_; $_.Exception.Message } }

# Nachbau der EWS-Klassen: $script:Netz nennt je Host den Fehler, der beim Zugriff kommt
enum EwsWellKnownFolderName { MsgFolderRoot }
class ServiceResponseException : Exception { ServiceResponseException([string]$m) : base($m) { } }
class EwsExchangeService { [Uri]$Url }
class EwsFolderId { EwsFolderId([object]$a, [object]$b) { } }
class EwsFolder {
    static [object] Bind([object]$s, [object]$id) {
        $global:EwsVersuche += $s.Url.Host
        $f = $global:EwsNetz[$s.Url.Host]
        if ($f) { throw $f }
        return 'Ordner'
    }
}
$text = [IO.File]::ReadAllText($Quelle, [Text.Encoding]::UTF8).Replace('Microsoft.Exchange.WebServices.Data.', 'Ews')
. ([scriptblock]::Create($text))
function Get-ToolText($De, $En) { $En }
function Test-ToolInteractive { $script:bediener }
function Read-ToolYesNo { param($Prompt, [switch]$DefaultYes) $script:gefragt++; $script:ja }
function Start-Sleep { $script:gewartet++ }
function Connect-Exchange { param($MailboxName, $Url, [switch]$SkipCertificateCheck) [EwsExchangeService]@{ Url = $Url } }
function Get-WebServicesVirtualDirectory { param([switch]$ADPropertiesOnly) [pscustomobject]@{ Server = 'EX02'; InternalUrl = 'https://mail.example.test/EWS/Exchange.asmx' } }

$vertrauen = New-Object System.Net.WebException('Vertrauensstellung', $null, [System.Net.WebExceptionStatus]::TrustFailure, $null)
$eigen = $env:COMPUTERNAME; $fqdn = [System.Net.Dns]::GetHostEntry($eigen).HostName

# Warten auf das Postfach
$global:EwsVersuche = @(); $global:EwsNetz = @{ 'ex01.example.test' = $vertrauen }; $script:gewartet = 0
$dienst = [EwsExchangeService]@{ Url = 'https://ex01.example.test/EWS/Exchange.asmx' }
$m = Fehler { Test-EwsMailboxAccess -Service $dienst -MailboxSmtp 'pf@example.test' -MaxAttempts 3 }
Check 'Zertifikatsfehler: sofort beendet, nicht gewartet' ($m -and $script:gewartet -eq 0 -and $global:EwsVersuche.Count -eq 1)
Check 'Zertifikatsfehler bleibt als solcher erkennbar' (Test-CertificateFailure $script:letzter)
$global:EwsNetz = @{ 'ex01.example.test' = (New-Object Exception 'noch nicht bereit') }
$null = Fehler { Test-EwsMailboxAccess -Service $dienst -MailboxSmtp 'pf@example.test' -MaxAttempts 3 }
Check 'anderer Fehler: es wird gewartet' ($script:gewartet -eq 3)
foreach ($meldung in 'Der Informationsspeicher ist vorübergehend nicht verfügbar.', 'Der Informationsspeicher ist voruebergehend nicht verfuegbar.', 'The mailbox database is temporarily unavailable.') {
    $global:EwsNetz = @{ 'ex01.example.test' = (New-Object Exception $meldung) }
    $m = Fehler { Test-EwsMailboxAccess -Service $dienst -MailboxSmtp 'pf@example.test' -MaxAttempts 2 }
    Check "Datenbank nicht verfügbar wird erkannt: $meldung" ($m -match 'NOT a permission' -and $m.Contains($meldung))
}
$global:EwsNetz = @{ 'ex01.example.test' = (New-Object Exception 'noch nicht bereit') }
$m = Fehler { Test-EwsMailboxAccess -Service $dienst -MailboxSmtp 'pf@example.test' -MaxAttempts 2 }
Check 'anderer Fehler wird nicht der Datenbank zugeschrieben' ($m -and $m -notmatch 'NOT a permission')

# Suche nach dem Endpunkt
$global:EwsNetz = @{}; $global:EwsVersuche = @()
$null = Fehler { Find-EwsUrl -MailboxSmtp 'a@example.test' }
Check 'eigener Server antwortet: er wird genommen' ($script:wert -eq "https://$eigen/EWS/Exchange.asmx" -and $global:EwsVersuche.Count -eq 1)
# Ohne Domäne sind Kurzname und FQDN gleich.
$global:EwsNetz = @{}; foreach ($name in $eigen, $fqdn) { $global:EwsNetz[$name] = $vertrauen }
$null = Fehler { Find-EwsUrl -MailboxSmtp 'a@example.test' }
Check 'sonst die interne Adresse aus Exchange' ($script:wert -eq 'https://mail.example.test/EWS/Exchange.asmx')
$global:EwsNetz['mail.example.test'] = New-Object Exception '401'
$null = Fehler { Find-EwsUrl -MailboxSmtp 'a@example.test' }
Check 'keine antwortet: der Zertifikatsfehler wird gemeldet' ($script:letzter -and (Test-CertificateFailure $script:letzter))
$global:EwsNetz = @{ 'ex09.example.test' = (New-Object Exception 'Namensauflösung') }; $global:EwsVersuche = @()
$m = Fehler { Find-EwsUrl -MailboxSmtp 'a@example.test' -Url 'https://ex09.example.test/EWS/Exchange.asmx' }
Check 'mit -Url nur diese, Fehler nennt Adresse und Parameter' ($m -match 'ex09' -and $m -match '-Url' -and $global:EwsVersuche.Count -eq 1)
$global:EwsNetz = @{ 'ex09.example.test' = [ServiceResponseException]::new('kein Postfach') }
$m = Fehler { Find-EwsUrl -MailboxSmtp 'a@example.test' -Url 'https://ex09.example.test/EWS/Exchange.asmx' }
Check 'EWS-Fehlerantwort: der Endpunkt gilt als erreichbar' ($m -eq '' -and $script:wert -match 'ex09')

# DLL aus dem Paket
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('pfmig-dll-{0}' -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ordner
try {
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $paket = Join-Path $ordner 'paket.zip'
    $zip = [IO.Compression.ZipFile]::Open($paket, 'Create')
    $s = $zip.CreateEntry('lib/40/Microsoft.Exchange.WebServices.dll').Open(); $s.WriteByte(1); $s.Dispose(); $zip.Dispose()
    $lib = Join-Path $ordner 'lib'; $dll = Join-Path $lib 'Microsoft.Exchange.WebServices.dll'
    $script:abrufe = @()
    function Invoke-WebRequest { param($Uri, $OutFile, [switch]$UseBasicParsing) $script:abrufe += "$Uri"; Copy-Item $script:paket $OutFile }

    $script:bediener = $false; $script:gefragt = 0; $null = Fehler { Install-EwsManagedApi -Folder $lib }
    Check 'ohne Bediener: keine Frage, kein Abruf' ($script:gefragt -eq 0 -and $script:abrufe.Count -eq 0 -and -not (Test-Path $lib))
    $script:bediener = $true; $script:ja = $false; $null = Fehler { Install-EwsManagedApi -Folder $lib }
    Check 'Nein: kein Abruf' ($script:gefragt -eq 1 -and $script:abrufe.Count -eq 0)
    $script:ja = $true; $m = Fehler { Install-EwsManagedApi -Folder $lib }
    Check 'Datei ohne Signatur (echte Prüfung): abgelehnt, nichts abgelegt' ($m -match 'no valid Microsoft signature' -and -not (Test-Path $dll))
    Check 'geladen wird nur von nuget.org' ($script:abrufe.Count -eq 1 -and $script:abrufe[0] -like 'https://api.nuget.org/*')
    function Get-AuthenticodeSignature { param($LiteralPath) [pscustomobject]@{ Status = $script:status; SignerCertificate = [pscustomobject]@{ Subject = $script:inhaber } } }
    $script:status = 'Valid'; $script:inhaber = 'CN=Fabrikam, O=Fabrikam, C=US'; $m = Fehler { Install-EwsManagedApi -Folder $lib }
    Check 'gültige Signatur eines anderen Herausgebers: abgelehnt' ($m -match 'no valid Microsoft signature' -and -not (Test-Path $dll))
    $script:status = 'HashMismatch'; $script:inhaber = 'CN=Microsoft Corporation, O=Microsoft Corporation, C=US'; $m = Fehler { Install-EwsManagedApi -Folder $lib }
    Check 'veränderte Datei mit Microsoft-Signatur: abgelehnt' ($m -match 'no valid Microsoft signature' -and -not (Test-Path $dll))
    $script:status = 'Valid'; $m = Fehler { Install-EwsManagedApi -Folder $lib }
    Check "gültige Signatur von Microsoft: liegt in lib ($m)" ($m -eq '' -and $script:wert -eq $dll -and (Test-Path $dll))
} finally { Remove-Item $ordner -Recurse -Force }

$befehl = Format-ToolCommand -Script 'x.ps1' -Arguments ([ordered]@{ Pfad = "\Pers'onal A"; WhatIf = [switch]$true; Aus = $false; Zahl = [long]5; Liste = [string[]]('\A', '\B') })
Check "Befehl ist maskiert: $befehl" ($befehl -ceq ".\x.ps1 -Pfad '\Pers''onal A' -WhatIf -Zahl 5 -Liste '\A','\B'")

# Jede Erwaehnung von New-ManagementRoleAssignment nennt -Name - sonst vergibt Exchange einen
# Zufallsnamen und die Zuweisung ist spaeter schwer zu finden/entfernen. Statischer Repo-Check.
$pfmigDir = Split-Path $hier -Parent
$ohneName = @(Get-ChildItem -LiteralPath $pfmigDir -Filter *.ps1 | ForEach-Object {
    Select-String -LiteralPath $_.FullName -Pattern 'New-ManagementRoleAssignment' |
        Where-Object { $_.Line -notmatch '-Name' }
})
Check "New-ManagementRoleAssignment nennt ueberall -Name ($($ohneName.Count) ohne)" ($ohneName.Count -eq 0)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
