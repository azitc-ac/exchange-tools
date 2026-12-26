<#
.SYNOPSIS
    Prüft den Ablauf von Test-HybridFreeBusy.ps1 mit Attrappen: Rückfragen, Schlusszeile und ein
    nicht lesbares EWS-Log.
.DESCRIPTION
    Der Prolog mit dem Exchange-Snap-in wird aus einer Kopie herausgeschnitten, alle Exchange-Cmdlets
    sind Funktionen dieses Skripts. Es entsteht keine Verbindung zu Exchange oder ins Netz.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit eingebautem Fehler).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Source) { $Source = Join-Path (Split-Path $hier -Parent) 'Test-HybridFreeBusy.ps1' }

$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, [bool]$Bedingung) {
    if ($Bedingung) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}

$text = [IO.File]::ReadAllText($Source)
$i = $text.IndexOf('# <prolog:onprem '); $j = $text.IndexOf('# </prolog:onprem>')
if ($i -lt 0 -or $j -lt 0) { throw 'Prolog nicht gefunden' }
$text = $text.Substring(0, $i) + $text.Substring($j)
# Netz und Zertifikatspeicher bleiben außen vor
foreach ($t in @(
        @('function Test-ToolInteractive {', "`n    return `$global:Bediener"),
        @('function Test-Tcp443 {', "`n    param([string]`$HostName); return [pscustomobject]@{ Host = `$HostName; Ok = `$true; Error = '' } }`nfunction Test-Unbenutzt {"))) {
    if (-not $text.Contains($t[0])) { throw "Nicht gefunden: $($t[0])" }
    $text = $text.Replace($t[0], $t[0] + $t[1])
}
$text = $text.Replace('Get-ChildItem Cert:\LocalMachine\My -ErrorAction SilentlyContinue', '$global:Zertifikate')
$text = $text.Replace('| Out-Host', '| Out-String -Width 300 | Write-Host')
# Die Sprache haengt sonst an der Windows-Anzeigesprache - fuer feste Erwartungen umschaltbar machen.
$sprachZeile = '$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq ''de'') { ''de'' } else { ''en'' })'
if (-not $text.Contains($sprachZeile)) { throw 'Sprachzeile nicht gefunden' }
$text = $text.Replace($sprachZeile, '$script:ToolLanguage = $(if ($global:TestSprache) { $global:TestSprache } else { ''en'' })')
$global:TestSprache = 'en'
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('hfb-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
[void](New-Item -ItemType Directory (Join-Path $ordner 'Logging\Ews'))
$kopie = Join-Path $ordner 'kopie.ps1'
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

function Read-Host($Prompt) { $global:Fragen += "$Prompt"; if ($global:Antworten.Count) { $a = $global:Antworten[0]; $global:Antworten = @($global:Antworten | Select-Object -Skip 1); $a } else { throw "unerwartete Frage: $Prompt" } }
$app = 'a1b2c3d4-0000-4000-8000-000000000001'
function Get-ExchangeServer { [CmdletBinding()] param() [pscustomobject]@{ Name = 'EX1'; ServerRole = 'Mailbox'; AdminDisplayVersion = 'Version 15.2 (Build 2562.41)'; InternetWebProxy = '' } }
function Get-RemoteMailbox { [CmdletBinding()] param($Identity) [pscustomobject]@{ PrimarySmtpAddress = 'ben@contoso.com'; RemoteRoutingAddress = 'SMTP:ben@contoso.mail.onmicrosoft.com' } }
function Get-IntraOrganizationConnector { [CmdletBinding()] param() [pscustomobject]@{ Name = 'IOC'; Enabled = $true; TargetAddressDomains = @('contoso.mail.onmicrosoft.com'); DiscoveryEndpoint = 'x' } }
function Get-SettingOverride { [CmdletBinding()] param() if ($global:OhneOverride) { return }
    [pscustomobject]@{ Name = 'App'; SectionName = 'ExchangeOnpremAsThirdPartyAppId'; Parameters = @('Enabled=true'); Server = @(); WhenChanged = [datetime]'2026-01-01' } }
function Get-AuthServer { [CmdletBinding()] param() [pscustomobject]@{ Name = 'EvoSts'; Enabled = $true; ApplicationIdentifier = $app } }
function Get-AuthConfig { [CmdletBinding()] param() [pscustomobject]@{ CurrentCertificateThumbprint = 'AB'; NextCertificateThumbprint = '' } }
function Test-OAuthConnectivity { [CmdletBinding()] param($Service, $TargetUri, $Mailbox) $global:TokenFuer = $Mailbox; [pscustomobject]@{ ResultType = 'Success'; Detail = "L:$app-AS:" } }
function Get-Mailbox { [CmdletBinding()] param($Identity)
    if ($Identity -match '\\' -and -not $global:EigenesPostfach) { throw 'not found' }
    if ($Identity -match 'fehlt') { throw "The object 'fehlt' was not found" }
    [pscustomobject]@{ PrimarySmtpAddress = 'admin@contoso.com' } }
$global:Zertifikate = @([pscustomobject]@{ Thumbprint = 'AB'; NotAfter = (Get-Date).AddYears(1) })

function Lauf([string[]]$Antworten = @(), [bool]$Bediener = $true, [hashtable]$Parameter = @{}) {
    $global:Antworten = $Antworten; $global:Bediener = $Bediener; $global:Fragen = @(); $global:TokenFuer = ''; $global:LASTEXITCODE = -1
    $aus = try { & $kopie @Parameter *>&1 | Out-String -Width 300 } catch { "ABBRUCH $($_.Exception.Message)" }
    [pscustomobject]@{ Text = $aus; Code = $global:LASTEXITCODE; Fragen = @($global:Fragen) }
}

$alt = $env:ExchangeInstallPath
$env:ExchangeInstallPath = $ordner
try {
    '--- Rückfragen ---'
    $global:EigenesPostfach = $true
    $r = Lauf @('', 'ben@contoso.com')
    Pruefe 'eigenes Postfach vorgeschlagen und mit Enter übernommen' ($r.Fragen[0] -match '\[admin@contoso\.com\]' -and $global:TokenFuer -eq 'admin@contoso.com')
    Pruefe 'fertiger Befehl für das nächste Mal'            ($r.Text -match "Next time directly: \.\\Test-HybridFreeBusy\.ps1 -OnPremMailbox 'admin@contoso\.com' -ExoMailbox 'ben@contoso\.com'")
    Pruefe 'Schritt 2 läuft mit dem Postfach'               ($r.Text -match '2 OK\s+Target is a remote mailbox')
    $global:EigenesPostfach = $false
    $r = Lauf @('fehlt@contoso.com', 'anna@contoso.com', 'ohne-at', '')
    Pruefe 'unbekanntes Postfach und falsches Format fragen erneut' ($r.Fragen.Count -eq 4 -and $r.Text -match 'No on-premises mailbox' -and $r.Text -match 'Please enter an e-mail address' -and $global:TokenFuer -eq 'anna@contoso.com')
    $r = Lauf @() $false
    Pruefe 'ohne Bediener keine Frage, Lauf geht durch'     ($r.Fragen.Count -eq 0 -and $r.Code -eq 0)
    $r = Lauf @() $true @{ OnPremMailbox = 'anna@contoso.com' }
    Pruefe 'mit Parameter keine Frage'                      ($r.Fragen.Count -eq 0 -and $r.Code -eq 0)

    '--- Schlusszeile ---'
    $r = Lauf @() $false
    Pruefe 'ohne Postfach: Token-Test als nicht geprüft genannt' ($r.Text -match 'RESULT: no failure.*NOT CHECKED:.*Token for the dedicated app \(step 7\)')
    $global:OhneOverride = $true
    $r = Lauf @() $false
    Pruefe 'erste gebrochene Stufe genannt'                 ($r.Code -eq 1 -and $r.Text -match 'RESULT: first broken step is 5 \(Dedicated hybrid app enabled\)')
    $global:OhneOverride = $false
    $r = Lauf @() $true @{ SkipNetwork = $true }
    Pruefe 'weggelassene Netztests genannt'                 ($r.Text -match 'NOT CHECKED:.*TCP 443 tests')

    '--- EWS-Log nicht lesbar ---'
    $log = Join-Path $ordner 'Logging\Ews\Ews_2026122302-1.LOG'
    [IO.File]::WriteAllText($log, 'x')
    $sperre = [IO.File]::Open($log, 'Open', 'ReadWrite', 'None')
    try { $r = Lauf @() $false } finally { $sperre.Dispose() }
    Pruefe 'übrige Ergebnisse bleiben, Log als SKIP'        ($r.Code -eq 0 -and $r.Text -match '6 OK\s+EvoSts' -and $r.Text -match '8 SKIP\s+EWS log errors' -and $r.Text -match 'run the shell as administrator')
    $r = Lauf @() $false
    Pruefe 'lesbares Log wird ausgewertet'                  ($r.Text -match '8 OK\s+EWS log errors')

    '--- Zweisprachigkeit ---'
    # Die Pruefpunkte oben liefen unter 'en'. Hier belegt 'de', dass Ausgabe und Ergebniszeile
    # mitwechseln: deutscher Text da, englischer weg. Bei Rueckbau (Texte nicht in Get-ToolText)
    # bliebe unter 'de' das Englische stehen -> der deutsche -match schlaegt fehl.
    $global:TestSprache = 'de'
    $r = Lauf @() $false
    Pruefe 'Deutsch: Ergebniszeile und Beschriftung wechseln mit' (
        $r.Text -match 'ERGEBNIS: kein Fehlschlag' -and $r.Text -notmatch 'RESULT: no failure' -and
        $r.Text -match 'Hybrid-Frei/Gebucht-Prüfung' -and $r.Text -match 'Ziel ist ein Remote-Postfach')
    $global:TestSprache = 'en'
} finally {
    $env:ExchangeInstallPath = $alt
    Remove-Item -LiteralPath $ordner -Recurse -Force
}

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 } else { exit 0 }
