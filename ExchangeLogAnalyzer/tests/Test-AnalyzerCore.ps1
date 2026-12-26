<#
.SYNOPSIS
    Prueft den Parsing-Kern und den Zwischenspeicher des Log Analyzers.

.DESCRIPTION
    Legt kleine Protokolldateien mit von Hand nachgerechneten Erwartungswerten an und laesst
    den echten Code darauf laufen (geladen ohne Fenster). Geprueft werden:

      * Message Tracking - alle vier Sichten aus EINEM Lauf, samt der beiden Tuecken des
        Formats: ein Betreff mit Komma verschiebt jedes Feld dahinter, und ein Eintrag kann
        mehrere Empfaenger mit ';' tragen
      * SMTP Receive     - EHLO/HELO je Gegenstelle, Connector-Filter, IP aus remote-endpoint
      * IIS              - Treffer je Adresse und je Konto mit Statusklassen
      * Zeitraumfilter
      * Zwischenspeicher - zweite Abfrage ohne neues Lesen; nach Aenderung einer Datei wird
        wieder gelesen

.EXAMPLE
    powershell.exe -STA -ExecutionPolicy Bypass -File .\tests\Test-AnalyzerCore.ps1
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Anzeigesprache deterministisch (das Skript waehlt die Sprache beim Laden nach der Anzeigesprache).
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'en-US'

$root   = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$script = if ($Skript) { $Skript } else { Join-Path (Split-Path $root -Parent) 'Exchange Log Analyzer.ps1' }
if (-not (Test-Path $script)) { throw "Skript nicht gefunden: $script" }

# ohne Fenster laden
$text = [IO.File]::ReadAllText($script).Replace('[void]$form.ShowDialog()', '# im Test kein Fenster')
$tmp  = Join-Path $env:TEMP ('analyzer-test-' + [Guid]::NewGuid().ToString('N') + '.ps1')
[IO.File]::WriteAllText($tmp, $text, (New-Object Text.UTF8Encoding $true))
. $tmp

$dir = Join-Path $env:TEMP ('analyzer-test-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $dir -Force

$script:Fehler = 0
function Test-Wert {
    param([string]$Name, $Erwartet, $Erhalten)
    $ok = ("$Erwartet" -eq "$Erhalten")
    '{0} {1,-46} erwartet {2,-12} erhalten {3}' -f $(if ($ok) { '[OK]  ' } else { '[FEHL]' }), $Name, $Erwartet, $Erhalten
    if (-not $ok) { $script:Fehler++ }
}

# ── Testdaten: Message Tracking ──────────────────────────────────────────────────
#  Feldnummern: 0 date-time, 4 server-hostname, 8 event-id, 12 recipient-address,
#               14 total-bytes, 18 message-subject, 19 sender-address, 30 Felder gesamt
function New-TrackLine {
    param($Date, $Server, $Event, $Rcpt, $Bytes, $Subject, $Sender)
    @(
        $Date, '192.0.2.1', 'client.corp.example.com', '192.0.2.5', $Server, 'SMTP', "Default $Server",
        'SMTP', $Event, '1', '<m@corp.example.com>', 'net1', $Rcpt, '250 2.1.5', $Bytes, '1', '', '',
        $Subject, $Sender, $Sender, '', 'Originating', '', '192.0.2.9', '192.0.2.5', '', 'Email', '1', '15'
    ) -join ','
}
$trackFile = Join-Path $dir 'MSGTRK20260901-1.LOG'
$trackLines = @(
    '#Software: Microsoft Exchange Server'
    '#Fields: date-time,client-ip,client-hostname,server-ip,server-hostname,source-context,connector-id,source,event-id,internal-message-id,message-id,network-message-id,recipient-address,recipient-status,total-bytes,recipient-count,related-recipient-address,reference,message-subject,sender-address,return-path,message-info,directionality,tenant-id,original-client-ip,original-server-ip,custom-data,transport-traffic-type,log-id,schema-version'
    # Betreff MIT Komma -> alle Felder dahinter verschieben sich um eins
    (New-TrackLine '2026-09-01T08:00:00.000Z' 'EX01' 'RECEIVE' '"a@x.test;b@x.test"' 1000 '"Hallo, Welt"'          's1@x.test')
    (New-TrackLine '2026-09-01T09:00:00.000Z' 'EX01' 'SEND'    'c@x.test'             2000 'Ohne Komma'             's1@x.test')
    (New-TrackLine '2026-09-02T08:00:00.000Z' 'EX02' 'DELIVER' 'd@x.test'              500 'Auch ohne'              's2@x.test')
    (New-TrackLine '2026-09-02T09:00:00.000Z' 'EX02' 'RECEIVE' 'a@x.test'             3000 '"Re: Angebot, dringend"' 's2@x.test')
)
[IO.File]::WriteAllLines($trackFile, $trackLines, (New-Object Text.UTF8Encoding $false))

# Kommas VOR dem Betreff: im source-context (Feld 5) und im recipient-status (Feld 13)
$kommaFile = Join-Path $dir 'MSGTRK20260903-1.LOG'
$vorBetreff = (New-TrackLine '2026-09-03T08:00:00.000Z' 'EX01' 'RECEIVE' 'e@x.test' 4000 '"Betreff, mit ""Zitat"""' 's3@x.test').
    Replace(',SMTP,Default', ',"08DD;2026-09-03T08:00:00.000Z;0, ClientSubmitTime:",Default').Replace('250 2.1.5', '"250 2.1.5, queued"')
$ohneZeichen = New-TrackLine '2026-09-04T08:00:00.000Z' 'EX01' 'RECEIVE' 'f@x.test' 700 'Alt, ohne Zeichen' 's4@x.test'
[IO.File]::WriteAllLines($kommaFile, @($trackLines[0], $trackLines[1], $vorBetreff, $ohneZeichen), (New-Object Text.UTF8Encoding $false))
$smtpKomma = Join-Path $dir 'RECV20260903-1.LOG'
[IO.File]::WriteAllLines($smtpKomma, @(
    '#Fields: date-time,connector-id,session-id,sequence-number,local-endpoint,remote-endpoint,event,data,context'
    '2026-09-03T08:00:00.000Z,"EX01\Relay, intern",08DD,1,192.0.2.5:25,198.51.100.77:51000,<,EHLO mail.partner.test,'
), (New-Object Text.UTF8Encoding $false))

# ── Testdaten: SMTP Receive ──────────────────────────────────────────────────────
$smtpFile = Join-Path $dir 'RECV20260901-1.LOG'
$smtpLines = @(
    '#Software: Microsoft Exchange Server'
    '#Fields: date-time,connector-id,session-id,sequence-number,local-endpoint,remote-endpoint,event,data,context'
    '2026-09-01T08:00:00.000Z,EX01\Default Frontend,08DD,1,192.0.2.5:25,198.51.100.10:51000,>,"EHLO mail.partner.test",'
    '2026-09-01T08:00:01.000Z,EX01\Default Frontend,08DD,2,192.0.2.5:25,198.51.100.10:51001,>,"EHLO mail.partner.test",'
    '2026-09-01T08:00:02.000Z,EX01\Relay Connector,08DE,1,192.0.2.5:25,198.51.100.20:52000,>,"HELO altsystem",'
    '2026-09-02T08:00:03.000Z,EX01\Relay Connector,08DF,1,192.0.2.5:25,[2001:db8::5]:53000,>,"EHLO v6host",'
    '2026-09-01T08:00:04.000Z,EX01\Default Frontend,08E0,3,192.0.2.5:25,198.51.100.10:51002,>,"MAIL FROM:<a@x.test>",'
)
[IO.File]::WriteAllLines($smtpFile, $smtpLines, (New-Object Text.UTF8Encoding $false))

# ── Testdaten: IIS ───────────────────────────────────────────────────────────────
$iisFile = Join-Path $dir 'u_ex260901.log'
$iisLines = @(
    '#Software: Microsoft Internet Information Services 10.0'
    '#Fields: date time s-ip cs-method cs-uri-stem cs-uri-query s-port cs-username c-ip cs(User-Agent) cs(Referer) sc-status sc-substatus sc-win32-status time-taken'
    '2026-09-01 08:00:00 192.0.2.5 GET /owa - 443 EXAMPLE\anna 198.51.100.10 Mozilla/5.0 - 200 0 0 15'
    '2026-09-01 08:00:01 192.0.2.5 GET /owa - 443 EXAMPLE\anna 198.51.100.10 Mozilla/5.0 - 302 0 0 5'
    '2026-09-01 08:00:02 192.0.2.5 GET /ews - 443 EXAMPLE\bernd 198.51.100.11 Mozilla/5.0 - 401 0 0 2'
    '2026-09-02 08:00:03 192.0.2.5 GET /ews - 443 EXAMPLE\bernd 198.51.100.11 Mozilla/5.0 - 500 0 0 9'
)
[IO.File]::WriteAllLines($iisFile, $iisLines, (New-Object Text.UTF8Encoding $false))

# ══ Message Tracking ═════════════════════════════════════════════════════════════
'--- Kommas innerhalb eines Feldes ---'
$k = [AnalyzerCore]::ParseTrackFile($kommaFile, '', '')
Test-Wert 'Komma vor dem Betreff: Empfaenger'       'e@x.test,f@x.test' ((@($k.Recipient.Keys) | Sort-Object) -join ',')
Test-Wert 'Komma vor dem Betreff: Absender'         's3@x.test,s4@x.test' ((@($k.Sender.Keys) | Sort-Object) -join ',')
Test-Wert 'Komma vor dem Betreff: Groesse'          4000 $k.Day['2026-09-03'][3]
Test-Wert 'Komma ohne Anfuehrungszeichen: Groesse'  700  $k.Day['2026-09-04'][3]
$conn = [AnalyzerCore]::ParseSmtpFile($smtpKomma, 'Relay, intern', '', '')
Test-Wert 'SMTP: Connectorname mit Komma'           '198.51.100.77' (@($conn.Hits.Keys) -join ',')

'--- Message Tracking: alle vier Sichten aus einem Lauf ---'
$srv = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Server' -DateFrom '' -DateTo '')
$EX01 = $srv | Where-Object { $_.Servername -eq 'EX01' }
$EX02 = $srv | Where-Object { $_.Servername -eq 'EX02' }
Test-Wert 'Server EX01: gesendet'                   1    $EX01.SendCount
Test-Wert 'Server EX01: empfangen'                  1    $EX01.RecvCount
Test-Wert 'Server EX02: empfangen (DELIVER zaehlt nicht)' 1 $EX02.RecvCount
Test-Wert 'Server EX02: gesendet'                   0    $EX02.SendCount

$day = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Day' -DateFrom '' -DateTo '')
Test-Wert 'aus dem Zwischenspeicher (2. Abfrage)'   $true $script:LastFromCache
$d1 = $day | Where-Object { $_.Date -eq '2026-09-01' }
$d2 = $day | Where-Object { $_.Date -eq '2026-09-02' }
Test-Wert 'Tag 2026-09-01: gesendet/empfangen'      '1/1' "$($d1.SendCount)/$($d1.RecvCount)"
Test-Wert 'Tag 2026-09-02: gesendet/empfangen'      '0/1' "$($d2.SendCount)/$($d2.RecvCount)"

$rcp = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Recipient' -DateFrom '' -DateTo '')
$a = $rcp | Where-Object { $_.Recipient -eq 'a@x.test' }
$b = $rcp | Where-Object { $_.Recipient -eq 'b@x.test' }
$c = $rcp | Where-Object { $_.Recipient -eq 'c@x.test' }
$d = $rcp | Where-Object { $_.Recipient -eq 'd@x.test' }
Test-Wert 'Empfaenger a@x.test (RECEIVE 2x)'        2 $a.Count
Test-Wert 'Empfaenger b@x.test (aus Liste mit ;)'   1 $b.Count
Test-Wert 'Empfaenger c@x.test (SEND zaehlt nicht)' 0 ([int]$c.Count)
Test-Wert 'Empfaenger d@x.test (DELIVER zaehlt)'    1 $d.Count

# Der Absender steht HINTER dem Betreff - stimmt der Versatz nicht, faellt das hier auf
$snd = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Sender' -DateFrom '' -DateTo '')
$s1 = $snd | Where-Object { $_.Sender -eq 's1@x.test' }
$s2 = $snd | Where-Object { $_.Sender -eq 's2@x.test' }
Test-Wert 'Absender s1@x.test (Betreff mit Komma)'  1 $s1.Count
Test-Wert 'Absender s2@x.test (Betreff mit Komma)'  1 $s2.Count
Test-Wert 'keine unbekannten Absender'              2 $snd.Count

# ── Zeitraumfilter: anderer Schluessel, also frisch lesen ────────────────────────
''
'--- Zeitraumfilter ---'
$day2 = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Day' -DateFrom '2026-09-02' -DateTo '2026-09-02')
Test-Wert 'gefiltert: neu gelesen, nicht zwischengespeichert' $false $script:LastFromCache
Test-Wert 'gefiltert: nur ein Tag'                  1 $day2.Count
Test-Wert 'gefiltert: Tag ist 2026-09-02'           '2026-09-02' $day2[0].Date

# ── Zwischenspeicher faellt um, wenn die Datei waechst ──────────────────────────
''
'--- Zwischenspeicher nach Dateiaenderung ---'
$null = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Day' -DateFrom '' -DateTo '')
Test-Wert 'vor der Aenderung: aus dem Zwischenspeicher' $true $script:LastFromCache
Add-Content -LiteralPath $trackFile -Value (New-TrackLine '2026-09-03T08:00:00.000Z' 'EX01' 'RECEIVE' 'e@x.test' 4000 'Neu' 's3@x.test')
$day3 = @(Invoke-MessageTrackingQuery -Files @($trackFile) -UI $ui -Mode 'Day' -DateFrom '' -DateTo '')
Test-Wert 'nach der Aenderung: neu gelesen'         $false $script:LastFromCache
Test-Wert 'nach der Aenderung: drei Tage'           3 $day3.Count

# ── Fortschritt nach Bytes ──────────────────────────────────────────────────────
# Der Balken folgt den gelesenen Bytes. Am Ende eines Laufs muessen sich die gemeldeten
# Bytes genau auf die Summe der Dateigroessen addieren - sonst bleibt der Balken stehen
# oder schiesst ueber 100 hinaus.
''
'--- Fortschritt ---'
$soll = (Get-Item $trackFile).Length
Test-Wert 'TotalBytes = Groesse der Datei'        $soll ($script:CurrentRun.TotalBytes)
Test-Wert 'DoneBytes am Ende = TotalBytes'        ($script:CurrentRun.TotalBytes) ($script:CurrentRun.DoneBytes)

# ══ SMTP Receive ═════════════════════════════════════════════════════════════════
''
'--- SMTP Receive ---'
$smtp = @(Invoke-SmtpReceiveHits -Files @($smtpFile) -UI $ui -ConnectorFilter '' -DateFrom '' -DateTo '' -ResolveDns $false)
$ip10 = $smtp | Where-Object { $_.IP -eq '198.51.100.10' }
$ip20 = $smtp | Where-Object { $_.IP -eq '198.51.100.20' }
$ipv6 = $smtp | Where-Object { $_.IP -eq '2001:db8::5' }
Test-Wert '198.51.100.10: EHLO (MAIL FROM zaehlt nicht)' 2 $ip10.EHLO
Test-Wert '198.51.100.20: HELO'                      1 $ip20.HELO
Test-Wert '198.51.100.20: kein EHLO'                 0 $ip20.EHLO
Test-Wert 'IPv6 in Klammern richtig ausgelesen'     1 $ipv6.EHLO
Test-Wert 'drei Gegenstellen'                       3 $smtp.Count

$smtpF = @(Invoke-SmtpReceiveHits -Files @($smtpFile) -UI $ui -ConnectorFilter 'Relay' -DateFrom '' -DateTo '' -ResolveDns $false)
Test-Wert 'Connector-Filter "Relay": zwei Gegenstellen' 2 $smtpF.Count

# ══ IIS ══════════════════════════════════════════════════════════════════════════
''
'--- IIS ---'
$iisIp = @(Invoke-IisLogQuery -Files @($iisFile) -UI $ui -Mode 'IisIp' -DateFrom '' -DateTo '')
$i10 = $iisIp | Where-Object { $_.IP -eq '198.51.100.10' }
Test-Wert 'IIS 198.51.100.10: Treffer'               2 $i10.Hits
Test-Wert 'IIS 198.51.100.10: 2xx / 3xx'             '1/1' "$($i10.S2xx)/$($i10.S3xx)"

$iisUser = @(Invoke-IisLogQuery -Files @($iisFile) -UI $ui -Mode 'IisUser' -DateFrom '' -DateTo '')
Test-Wert 'IIS nach Konto: aus dem Zwischenspeicher' $true $script:LastFromCache
$bernd = $iisUser | Where-Object { $_.User -eq 'EXAMPLE\bernd' }
Test-Wert 'IIS EXAMPLE\bernd: Treffer'                 2 $bernd.Hits
Test-Wert 'IIS EXAMPLE\bernd: 4xx / 5xx'               '1/1' "$($bernd.S4xx)/$($bernd.S5xx)"

# ══ IIS je Protokoll ═════════════════════════════════════════════════════════════
''
'--- IIS je Protokoll (MAPI/HTTP, EAS, OWA) ---'
$protoFile = Join-Path $dir 'u_ex260902.log'
$protoLines = @(
    '#Fields: date time s-ip cs-method cs-uri-stem cs-uri-query s-port cs-username c-ip cs(User-Agent) cs(Referer) sc-status sc-substatus sc-win32-status time-taken'
    # MAPI: anna 2x am 01., 1x am 02.; bernd 1x am 02. mit 401 -> zaehlt als Treffer mit Konto
    '2026-09-01 08:00:00 192.0.2.5 POST /mapi/emsmdb/ - 443 EXAMPLE\anna 198.51.100.10 Microsoft+Office/16.0 - 200 0 0 5'
    '2026-09-01 08:00:01 192.0.2.5 POST /mapi/nspi/ - 443 EXAMPLE\anna 198.51.100.10 Microsoft+Office/16.0 - 200 0 0 5'
    '2026-09-02 08:00:00 192.0.2.5 POST /mapi/emsmdb/ - 443 example\ANNA 198.51.100.10 Microsoft+Office/16.0 - 200 0 0 5'
    '2026-09-02 08:00:01 192.0.2.5 POST /mapi/emsmdb/ - 443 EXAMPLE\bernd 198.51.100.11 Microsoft+Office/16.0 - 401 1 0 5'
    # anonym (Challenge) -> nur Spalte Anonymous
    '2026-09-02 08:00:02 192.0.2.5 POST /mapi/emsmdb/ - 443 - 198.51.100.11 Microsoft+Office/16.0 - 401 2 0 5'
    # Backend (444) -> gleiche Anfrage nochmals, darf NICHT zaehlen
    '2026-09-01 08:00:00 192.0.2.5 POST /mapi/emsmdb/ - 444 EXAMPLE\anna 192.0.2.5 Microsoft+Office/16.0 - 200 0 0 5'
    # Monitoring -> darf NICHT zaehlen
    '2026-09-01 08:00:03 192.0.2.5 POST /mapi/emsmdb/ - 443 EXAMPLE\HealthMailbox0a1b2c 192.0.2.5 MapiHttpClient - 200 0 0 5'
    '2026-09-01 08:00:04 192.0.2.5 GET /owa/ - 443 EXAMPLE\anna 192.0.2.5 AMProbe/Local/ClientAccess - 200 0 0 5'
    # EAS: carla 1x
    '2026-09-01 09:00:00 192.0.2.5 POST /Microsoft-Server-ActiveSync/default.eas - 443 carla@example.com 198.51.100.12 Outlook-iOS-Android/1.0 - 200 0 0 5'
    # OWA: anna 1x mit 302; /owaxyz gehoert nicht dazu
    '2026-09-01 10:00:00 192.0.2.5 GET /owa/ - 443 EXAMPLE\anna 198.51.100.10 Mozilla/5.0 - 302 0 0 5'
    '2026-09-01 10:00:01 192.0.2.5 GET /owaxyz - 443 EXAMPLE\anna 198.51.100.10 Mozilla/5.0 - 200 0 0 5'
)
[IO.File]::WriteAllLines($protoFile, $protoLines, (New-Object Text.UTF8Encoding $false))

$mDay = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'MapiDay' -DateFrom '' -DateTo '')
$m1 = $mDay | Where-Object { $_.Date -eq '2026-09-01' }
$m2 = $mDay | Where-Object { $_.Date -eq '2026-09-02' }
Test-Wert 'MAPI je Tag: zwei Tage'                     2 $mDay.Count
Test-Wert 'MAPI 01.: Treffer (ohne 444, ohne Health)'  2 $m1.Hits
Test-Wert 'MAPI 01.: Konten'                           1 $m1.Users
Test-Wert 'MAPI 02.: Treffer / Konten / anonym'        '2/2/1' "$($m2.Hits)/$($m2.Users)/$($m2.Anon)"
Test-Wert 'MAPI 02.: 2xx / 4xx'                        '1/1' "$($m2.S2xx)/$($m2.S4xx)"

$mUser = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'MapiUser' -DateFrom '' -DateTo '')
Test-Wert 'MAPI je Konto: aus dem Zwischenspeicher'    $true $script:LastFromCache
$anna = $mUser | Where-Object { $_.User -eq 'EXAMPLE\anna' }
Test-Wert 'MAPI je Konto: zwei Konten (Gross/Klein egal)' 2 $mUser.Count
Test-Wert 'MAPI anna: Treffer / Tage / zuletzt'        '3/2/2026-09-02' "$($anna.Hits)/$($anna.Days)/$($anna.LastSeen)"

$eUser = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'EasUser' -DateFrom '' -DateTo '')
Test-Wert 'EAS je Konto: nur carla'                    'carla@example.com:1' "$($eUser[0].User):$($eUser[0].Hits)"
$eDay = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'EasDay' -DateFrom '' -DateTo '')
Test-Wert 'EAS je Tag: ein Tag, ein Treffer'           '1:1' "$($eDay.Count):$($eDay[0].Hits)"

$oUser = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'OwaUser' -DateFrom '' -DateTo '')
Test-Wert 'OWA anna: 1 Treffer (ohne AMProbe, ohne /owaxyz)' 1 $oUser[0].Hits
Test-Wert 'OWA anna: 3xx'                              1 $oUser[0].S3xx

$mDayF = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode 'MapiDay' -DateFrom '2026-09-02' -DateTo '2026-09-02')
Test-Wert 'MAPI je Tag mit Zeitraum: nur der 02.'      '2026-09-02' "$($mDayF.Date)"

# Abfrageliste: jede Abfrage hat Spalten, und jede Spalte kommt im Ergebnis vor
foreach ($q in $script:Queries | Where-Object { $null -ne $_.Proto }) {
    Set-GridColumns $ui.Grid $q.Mode
    $cols = @($ui.Grid.Columns | ForEach-Object { $_.Name })
    $res  = @(Invoke-IisLogQuery -Files @($protoFile) -UI $ui -Mode $q.Mode -DateFrom '' -DateTo '')
    $fehlt = @($cols | Where-Object { $res.Count -and -not ($res[0].PSObject.Properties.Name -contains $_) })
    Test-Wert "Spalten passen: $($q.Name)" '0 fehlen' "$($fehlt.Count) fehlen"
}
Test-Wert 'Auswahlfeld = Abfrageliste' $script:Queries.Count $ui.QueryBox.Items.Count

# SID statt Name (Outlook Mobile ueber die Cloud): bekannte SID wird uebersetzt, Namen bleiben
Test-Wert 'SID wird zu Name (SID)'      'NT AUTHORITY\SYSTEM (S-1-5-18)' (Resolve-LogUser 'S-1-5-18')
Test-Wert 'unbekannte SID bleibt stehen' 'S-1-5-21-1-2-3-99999' (Resolve-LogUser 'S-1-5-21-1-2-3-99999')
Test-Wert 'Name bleibt Name'            'EXAMPLE\anna' (Resolve-LogUser 'EXAMPLE\anna')

# Fortschritt bei Protokollen ueber 2 GB (Int32-Falle in [Math]::Max)
Test-Wert 'Balken bei 18 GB, Haelfte gelesen' 50 (Get-ReadPercent 9201859514 18403719029 100)
Test-Wert 'Balken bei 0 Bytes gesamt'         0  (Get-ReadPercent 0 0 100)
Test-Wert 'Balken ueber Gesamtgroesse gedeckelt' 80 (Get-ReadPercent 30000000000 18403719029 80)

# ══ Zwei Laeufe nebeneinander, Abbruch ═══════════════════════════════════════════
# Ein frueherer Lauf (abgestuerzt, Fenster geschlossen) liest noch, waehrend ein neuer beginnt.
# Der neue darf nur seine eigenen Dateien und Bytes zaehlen; ein neuer Lauf ueber die Oberflaeche
# bricht den alten ab, und ein abgebrochener Lauf landet nicht im Zwischenspeicher.
''
'--- Zwei Laeufe, Abbruch ---'
$gross = Join-Path $dir 'gross'
$null = New-Item -ItemType Directory -Path $gross -Force
$zeile = '2026-09-01 08:00:00 192.0.2.5 POST /mapi/emsmdb/ - 443 EXAMPLE\anna 198.51.100.10 Microsoft+Office/16.0 - 200 0 0 5'
$sb = New-Object Text.StringBuilder
[void]$sb.AppendLine($protoLines[0])
for ($i = 0; $i -lt 200000; $i++) { [void]$sb.AppendLine($zeile) }
$inhalt = $sb.ToString()
$grossFiles = foreach ($n in 1..6) { $p = Join-Path $gross "u_ex2609$('{0:d2}' -f $n).log"; [IO.File]::WriteAllText($p, $inhalt); $p }

$alt     = New-Object ParseRun (, [string[]]$grossFiles)
$altTask = [AnalyzerCore]::ParseIisAsync([string[]]$grossFiles, '', '', 1, $alt)   # laeuft weiter, gehoert keinem Fenster
$null = @(Invoke-IisLogQuery -Files @($iisFile, $protoFile) -UI $ui -Mode 'IisIp' -DateFrom '2026-09-01' -DateTo '2026-09-30')
$neu  = $script:CurrentRun
Test-Wert 'alter Lauf lief waehrenddessen noch'   $false $altTask.IsCompleted
Test-Wert 'neuer Lauf: Dateien = eigene Anzahl'   '2 / 2' "$($neu.Done) / $($neu.Total)"
Test-Wert 'neuer Lauf: Bytes = eigene Groesse'    ((Get-Item $iisFile).Length + (Get-Item $protoFile).Length) $neu.DoneBytes
Test-Wert 'neuer Lauf: Bytes nicht ueber Gesamt'  $true ($neu.DoneBytes -le $neu.TotalBytes)

# neuer Lauf ueber die Oberflaeche bricht den vorherigen ab
$script:CurrentRun = $alt
$null = @(Invoke-IisLogQuery -Files @($iisFile) -UI $ui -Mode 'IisIp' -DateFrom '2026-09-02' -DateTo '2026-09-30')
$sw = [Diagnostics.Stopwatch]::StartNew()
try { [void]$altTask.Wait(10000) } catch { }
Test-Wert 'alter Lauf abgebrochen'                $true $altTask.IsCanceled
Test-Wert 'Abbruch binnen 5 s'                    $true ($sw.Elapsed.TotalSeconds -lt 5)

# abgebrochener Lauf: Ausnahme, kein Eintrag im Zwischenspeicher
$script:ViewCache.Remove('IisAbbruch')
$abbruch = $null
try {
    $null = Get-CachedViews -Family 'IisAbbruch' -Files ([string[]]$grossFiles) -UI $ui -Extra 'x' `
        -Starter { param($f, $r) $t = [AnalyzerCore]::ParseIisAsync($f, '', '', 1, $r); $r.Cancel(); $t }
} catch [System.OperationCanceledException] { $abbruch = 'abgebrochen' }
Test-Wert 'abgebrochener Lauf meldet Abbruch'     'abgebrochen' $abbruch
Test-Wert 'abgebrochener Lauf nicht gespeichert'  0 @($script:ViewCache['IisAbbruch'] | Where-Object { $_ }).Count

# ══ Datumsspanne der Logdateien (dauerhaft sichtbare Zeile) ══════════════════════
# Datum je Datei aus dem Namen: Track/Smtp vierstelliges Jahr, IIS u_ex zweistellig -> 2000+YY.
# Ein Name ohne erkennbares Datum faellt auf die Datei-Schreibzeit zurueck.
''
'--- Datumsspanne der Logdateien ---'
$rangeDir = Join-Path $env:TEMP ('analyzer-range-' + [Guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $rangeDir -Force
foreach ($n in 'MSGTRK20260105-1.LOG', 'MSGTRK20260102-1.LOG') { [IO.File]::WriteAllText((Join-Path $rangeDir $n), 'x') }
# IIS zweistellig: u_ex260110 muss 2026-01-10 ergeben (nicht Jahr 26, nicht die Schreibzeit).
# Schreibzeit bewusst weit weg, damit ein Rueckbau (Name ignoriert / vierstellig) hier auffaellt.
$iisName = Join-Path $rangeDir 'u_ex260110.log'
[IO.File]::WriteAllText($iisName, 'x'); (Get-Item $iisName).LastWriteTime = [datetime]'2030-06-15'
$range = Get-LogDateRange ([string[]]@(Get-ChildItem $rangeDir -Filter *.log | ForEach-Object { $_.FullName }))
Test-Wert 'Spanne: aeltestes Datum (Track vierstellig)'  '2026-01-02' ($range.Min.ToString('yyyy-MM-dd'))
Test-Wert 'Spanne: neuestes Datum (IIS zweistellig->20YY)' '2026-01-10' ($range.Max.ToString('yyyy-MM-dd'))

# Fallback: Name ohne erkennbares Datum -> Datei-Schreibzeit
$fbFile = Join-Path $rangeDir 'connectorlog.log'
[IO.File]::WriteAllText($fbFile, 'x'); (Get-Item $fbFile).LastWriteTime = [datetime]'2026-03-20'
$rangeFb = Get-LogDateRange ([string[]]@($fbFile))
Test-Wert 'Spanne: Fallback auf Schreibzeit (Name ohne Datum)' '2026-03-20' ($rangeFb.Min.ToString('yyyy-MM-dd'))
Test-Wert 'Spanne: leere Liste ergibt nichts'  $true ($null -eq (Get-LogDateRange ([string[]]@())))
Remove-Item $rangeDir -Recurse -Force

# ── Aufraeumen ──────────────────────────────────────────────────────────────────
Remove-Item $dir -Recurse -Force
Remove-Item $tmp -Force
''
if ($script:Fehler -eq 0) { 'ERGEBNIS: alle Pruefungen bestanden'; exit 0 }
else { "ERGEBNIS: $script:Fehler Pruefung(en) fehlgeschlagen"; exit 1 }
