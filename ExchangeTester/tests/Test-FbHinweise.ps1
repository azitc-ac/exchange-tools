<#
.SYNOPSIS
    Prueft die Deutung im Free/Busy-Test: Richtung A (On-Prem -> EXO) verweist auf
    die Dedicated Hybrid App, Richtung B behaelt die Hinweise zu Partner-App/LinkedAccount.
.DESCRIPTION
    Hinweise zu LinkedAccount und Partner-App gehoeren zur Richtung B und duerfen in
    Richtung A nicht erscheinen: On-Prem -> EXO holt das Token seit 31.10.2025 nur noch
    ueber die Dedicated Hybrid App (HCW legt sie an, schaltet sie aber nicht ein).
    Laedt ExchangeTester.ps1 ohne Launcher-Schleife wie Test-FbLogTab.ps1.
.PARAMETER Source
    Anderes Skript pruefen (fuer Gegenproben mit eingebautem Fehler).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$src  = if ($Source) { $Source } else { Join-Path (Split-Path $root -Parent) 'ExchangeTester.ps1' }
$t = [IO.File]::ReadAllText($src)
$i = $t.IndexOf('while ($true) {')
if ($i -lt 0) { throw 'Launcher-Schleife nicht gefunden' }
$t = $t.Substring(0, $i) + "# Launcher im Test deaktiviert`r`n"
$tmp = Join-Path $env:TEMP ('et-hinweise-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.ps1')
[IO.File]::WriteAllText($tmp, $t, (New-Object Text.UTF8Encoding $true))
. $tmp

$fehler = 0; $ok = 0
function Pruefe([string]$Name, [bool]$Bedingung) {
    if ($Bedingung) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}
function Log-Von([scriptblock]$sb) { $fbRtbLog.Clear(); & $sb; $fbRtbLog.Text }

$err   = @{ Http = 200; ResponseCode = 'ErrorProxyRequestProcessingFailed'; Message = 'The OAuth token request failed.'; Fault = ''; ViewType = '' }
$nf    = @{ Http = 200; ResponseCode = 'ErrorMailRecipientNotFound'; Message = 'Recipient not found.'; Fault = ''; ViewType = '' }
$empty = @{ Http = 200; ResponseCode = 'NoError'; ViewType = 'None'; SlotsTotal = 0; EventCount = 0 }
$full  = @{ Http = 200; ResponseCode = 'NoError'; ViewType = 'DetailedMerged'; SlotsTotal = 168; SlotsBusy = 11; EventCount = 3 }

'--- Ablauf, Richtung A ---'
$l = Log-Von { Add-FbExplain 'A' }
Pruefe 'A: nennt die Dedicated Hybrid App'              ($l -match 'dedicated hybrid app')
Pruefe 'A: nennt Graph-Weg mit Override'                ($l -match 'EnableRouteThroughMSGraphFeature')
Pruefe 'A: DAuth fuehrt nicht mehr zu EXO'              ($l -match 'no longer reaches Exchange Online')
Pruefe 'A: kein Partner-App-Token mehr'                 ($l -notmatch 'partner application')

'--- Fehler, Richtung A ---'
$l = Log-Von { Add-FbWhereToLook 'A' $err }
Pruefe 'A-Fehler: Override-Section genannt'             ($l -match 'ExchangeOnpremAsThirdPartyAppId')
Pruefe 'A-Fehler: HCW schaltet nicht ein, 60 min'       ($l -match 'does not enable it' -and $l -match '60 min')
Pruefe 'A-Fehler: AuthServer mit App-ID'                ($l -match 'Get-AuthServer' -and $l -match 'EvoSts')
Pruefe 'A-Fehler: Test-OAuthConnectivity mit FullId'    ($l -match 'outlook\.office365\.com -Mailbox' -and $l -match 'L:<app ID>-AS:')
Pruefe 'A-Fehler: EWS-Log nach EXNL-Graph'              ($l -match 'EXNL-GraphWebRequestProcessingException')
Pruefe 'A-Fehler: ausgehend login + graph'              ($l -match 'login\.microsoftonline\.com' -and $l -match 'graph\.microsoft\.com')
Pruefe 'A-Fehler: KEIN LinkedAccount-Hinweis'           ($l -notmatch 'LinkedAccount')

$l = Log-Von { Add-FbWhereToLook 'A' $nf }
Pruefe 'A-unbekanntes Ziel: Empfaenger-Hinweis'         ($l -match 'target address is unknown')
Pruefe 'A-unbekanntes Ziel: keine App-Checkliste'       ($l -notmatch 'ExchangeOnpremAsThirdPartyAppId')

'--- Fehler, Richtung B bleibt ---'
$l = Log-Von { Add-FbWhereToLook 'B' $err }
Pruefe 'B-Fehler: LinkedAccount-Hinweis bleibt'         ($l -match 'LinkedAccount')
Pruefe 'B-Fehler: keine Dedicated-App-Checkliste'       ($l -notmatch 'ExchangeOnpremAsThirdPartyAppId')

'--- leer und OK, Richtung A ---'
$l = Log-Von { Add-FbWhereToLook 'A' $empty }
Pruefe 'A-leer: Kalenderrecht Default'                  ($l -match 'Default entry')
Pruefe 'A-leer: FreeBusyAccessLevel nur fuer EWS belegt' ($l -match 'EWS route' -and $l -match 'not verified')
$l = Log-Von { Add-FbWhereToLook 'A' $full }
Pruefe 'A-OK: Zeiten gegen den Kalender (KB 5125804)'    ($l -match 'KB 5125804')
$l = Log-Von { Add-FbWhereToLook 'B' $full }
Pruefe 'B-OK: kein Graph-Zeithinweis'                   ($l -notmatch 'KB 5125804')

'--- Ergebniszeile ---'
$fbLvw.Items.Clear()
Add-FbRow 'On-Prem → EXO' $err 'ctx' -Direction A
Add-FbRow 'EXO → On-Prem' $err 'ctx' -Direction B
Add-FbRow 'On-Prem → EXO' $full 'ctx' -Direction A
$dA = $fbLvw.Items[0].SubItems[2].Text; $dB = $fbLvw.Items[1].SubItems[2].Text; $dOk = $fbLvw.Items[2].SubItems[2].Text
Pruefe 'Zeile A FAIL'                                   ($fbLvw.Items[0].SubItems[1].Text -eq 'FAIL')
Pruefe 'Zeile A: Hinweis auf Dedicated App'             ($dA -match 'ExchangeOnpremAsThirdPartyAppId')
Pruefe 'Zeile A: kein LinkedAccount'                    ($dA -notmatch 'LinkedAccount')
Pruefe 'Zeile B: LinkedAccount bleibt'                  ($dB -match 'LinkedAccount')
Pruefe 'Zeile A OK: Zeiten pruefen'                     ($fbLvw.Items[2].SubItems[1].Text -eq 'OK' -and $dOk -match 'Compare the times')

'--- Richtung B über Graph ---'
function Lies([int]$Http, [string]$Json) { $r = @{ Route = 'Graph'; Http = $Http; ResponseCode = ''; ViewType = ''; Message = ''; Fault = ''; Raw = $Json; Merged = ''; SlotsTotal = 0; SlotsBusy = 0; EventCount = 0; Events = '' }; Read-GraphSchedule $r; $r }
function Zeile($r) { $fbLvw.Items.Clear(); Add-FbRow 'EXO → On-Prem' $r 'ctx' -Direction B; $fbLvw.Items[0].SubItems[1].Text + '|' + $fbLvw.Items[0].SubItems[2].Text }
$utc = [datetime]::new(2027, 1, 12, 9, 0, 0, [DateTimeKind]::Utc); $ort = $utc.ToLocalTime()
$g = Lies 200 '{"value":[{"scheduleId":"a@contoso.com","availabilityView":"0020","scheduleItems":[{"status":"busy","start":{"dateTime":"2027-01-12T09:00:00.0000000","timeZone":"UTC"},"end":{"dateTime":"2027-01-12T10:00:00.0000000","timeZone":"UTC"}},{"status":"oof","start":{"dateTime":"2027-01-13T14:00:00.0000000","timeZone":"W. Europe Standard Time"},"end":{"dateTime":"2027-01-13T15:30:00.0000000","timeZone":"W. Europe Standard Time"}}]}]}'
Pruefe 'Graph: Antwort gelesen'                         ($g.ResponseCode -eq 'NoError' -and $g.SlotsTotal -eq 4 -and $g.SlotsBusy -eq 1 -and $g.EventCount -eq 2)
Pruefe 'Graph: UTC wird Ortszeit, Ortszeit bleibt'      ($g.Events -match $ort.ToString('yyyy-MM-dd HH:mm') -and $g.Events -match '2027-01-13 14:00–15:30  oof')
Pruefe 'Graph: Zeile OK'                                ((Zeile $g) -match '^OK\|')
$frei = Lies 200 '{"value":[{"availabilityView":"0000","scheduleItems":[]}]}'
Pruefe 'Graph: ganz frei ist OK mit Hinweis im Log'     ((Zeile $frei) -match '^OK\|' -and $frei.EventCount -eq 0 -and (Log-Von { Add-FbWhereToLook 'B' $frei }) -match 'free for the whole week')
$weg = Lies 200 '{"value":[{"availabilityView":"","error":{"message":"The OAuth token request failed.","responseCode":"ErrorProxyRequestProcessingFailed"}}]}'
Pruefe 'Graph: Fehler des Postfachs trotz HTTP 200'     ((Zeile $weg) -match '^FAIL\|.*LinkedAccount' -and (Log-Von { Add-FbWhereToLook 'B' $weg }) -match 'LinkedAccount')
$unb = Lies 200 '{"value":[{"availabilityView":"","error":{"message":"Autodiscover failed: AutoDiscoverInvalidUserException. Error message: InvalidUser.","responseCode":"5039"}}]}'
Pruefe 'Graph: unbekannte Adresse wird erkannt'         ((Zeile $unb) -match '^FAIL\|5039' -and (Log-Von { Add-FbWhereToLook 'B' $unb }) -match 'target address is unknown')
$zu = Lies 403 '{"error":{"code":"ErrorAccessDenied","message":"Access is denied."}}'
Pruefe 'Graph: Ablehnung ist kein On-Prem-Fehler'       ((Zeile $zu) -match '^FAIL\|.*not tested' -and (Zeile $zu) -notmatch 'LinkedAccount' -and (Log-Von { Add-FbWhereToLook 'B' $zu }) -match 'refused the request itself')
Pruefe 'Graph: leere und fremde Antwort nie OK'         ((Zeile (Lies 200 '{"value":[]}')) -match '^FAIL' -and (Zeile (Lies 200 '<html>')) -match '^FAIL' -and (Zeile (Lies 200 '{"value":[{"availabilityView":""}]}')) -match '^WARN')
Pruefe 'Free/Busy fragt EWS in Exchange Online nicht'   ($t -notmatch "EwsUrl 'https://outlook\.office365" -and $t -match 'Invoke-GraphFreeBusyProbe -Target \$onpMbx')
$tok = [regex]::Match($t, "(?s)function Invoke-GraphFreeBusyProbe \{.*?\n\}").Value
Pruefe 'Graph: Token nur an die feste Adresse'          ($tok -match "\`$url  = 'https://graph\.microsoft\.com/" -and [regex]::Matches($tok, '\$url\s*=').Count -eq 1 -and $tok -notmatch '13056')

Remove-Item $tmp -Force
''
"Bestanden: $ok   Fehlgeschlagen: $fehler"
if ($fehler -eq 0) { exit 0 } else { exit 1 }
