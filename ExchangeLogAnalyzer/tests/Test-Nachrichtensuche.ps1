<#
.SYNOPSIS
    Prüft die Nachrichtensuche des Log Analyzers an erfundenen Protokollen zweier Server.

.DESCRIPTION
    Legt Protokolle für EX01 und EX02 an (contoso/fabrikam) und bedient das Fenster, ohne es
    anzuzeigen. Geprüft werden Treffer, Ergebnis im Klartext, Reihenfolge des Verlaufs,
    Folgesuche, Zurück und Vor, Kopieren, CSV, Spaltenwahl und die Meldungen.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Anzeigesprache fest auf Englisch, damit die geprueften Meldungen unabhaengig von der
# Windows-Sprache gelten (das Skript waehlt die Sprache beim Laden nach der Anzeigesprache).
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'en-US'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Log Analyzer.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ist, $Soll = $true) {
    if ("$Ist" -ceq "$Soll") { $script:pass++; Write-Output "  OK   $Name" }
    else { $script:fail++; Write-Output "  FEHL $Name`n         erwartet: $Soll`n         erhalten: $Ist" }
}

$temp = Join-Path ([IO.Path]::GetTempPath()) ("ela-suche-{0}" -f [guid]::NewGuid())
foreach ($s in 'EX01', 'EX02') { [void](New-Item -ItemType Directory -Path "$temp\$s" -Force) }
[IO.File]::WriteAllText("$temp\ela.ps1", [IO.File]::ReadAllText($Skript).Replace('[void]$form.ShowDialog()', '# im Test kein Fenster'), (New-Object Text.UTF8Encoding $true))
. "$temp\ela.ps1"

# ── Protokolle ────────────────────────────────────────────────────────────────────
$felder = 'date-time,client-ip,client-hostname,server-ip,server-hostname,source-context,connector-id,source,event-id,internal-message-id,message-id,network-message-id,recipient-address,recipient-status,total-bytes,recipient-count,related-recipient-address,reference,message-subject,sender-address,return-path,message-info,directionality,tenant-id,original-client-ip,original-server-ip,custom-data,transport-traffic-type,log-id,schema-version'
$dateien = @{}
function Zeile([string]$Datei, [string]$Zeit, [string]$Ereignis, [string]$Id, [string]$An, $Mehr = @{}) {
    $quelle, $art = $Ereignis -split ' '
    $server = $Datei.Substring(0, 4)
    $w = @{ 'date-time' = "2026-09-$Zeit" + 'Z'; source = $quelle; 'event-id' = $art; 'recipient-address' = $An
            'message-id' = $(if ($Id) { "<$Id@contoso.com>" }); 'total-bytes' = '2048'; 'sender-address' = 'anna@contoso.com'
            'message-subject' = "Betreff $Id"; 'server-hostname' = $server; 'original-client-ip' = '192.0.2.50' }
    if ($art -in 'SEND', 'SENDEXTERNAL', 'SUBMIT', 'AGENTINFO') { $w['client-hostname'] = $server; $w['server-hostname'] = '' }
    foreach ($k in $Mehr.Keys) { $w[$k] = $Mehr[$k] }
    if (-not $dateien.ContainsKey($Datei)) { $dateien[$Datei] = New-Object 'Collections.Generic.List[string]'; $dateien[$Datei].Add("#Fields: $felder") }
    $dateien[$Datei].Add((@($felder.Split(',') | ForEach-Object { "$($w[$_])" }) -join ','))
}
$intern = 'Intra-Organization SMTP Send Connector'
$vonEx01 = @{ 'client-hostname' = 'EX01.contoso.com'; 'connector-id' = 'EX02\Default EX02' }
$nachEx02 = @{ 'server-hostname' = 'EX02.contoso.com'; 'connector-id' = $intern; 'recipient-status' = '250 2.1.5 Recipient OK' }
$vier = 'ben@contoso.com;cem@contoso.com;dora@contoso.com;weg@contoso.com'

# mehrere: vier Empfänger, drei zugestellt, einer abgewiesen; SEND steht nach RECEIVE und DELIVER
Zeile 'EX01\MSGTRKMS2026090108-1' '01T08:00:00.100' 'STOREDRIVER NOTIFYMAPI' '' ''
Zeile 'EX01\MSGTRKMS2026090108-1' '01T08:00:00.200' 'STOREDRIVER RECEIVE' 'mehrere' $vier @{ 'recipient-status' = 'To;To;Cc;Cc' }
Zeile 'EX01\MSGTRKMS2026090108-1' '01T08:00:00.500' 'STOREDRIVER SUBMIT' 'mehrere' $vier @{ 'server-hostname' = 'EX02.contoso.com' }
Zeile 'EX02\MSGTRK2026090108-1' '01T08:00:00.300' 'SMTP HAREDIRECTFAIL' 'mehrere' $vier
Zeile 'EX02\MSGTRK2026090108-1' '01T08:00:00.400' 'SMTP RECEIVE' 'mehrere' $vier $vonEx01
Zeile 'EX02\MSGTRKMD2026090108-1' '01T08:00:01.000' 'STOREDRIVER DELIVER' 'mehrere' 'ben@contoso.com;cem@contoso.com;dora@contoso.com'
Zeile 'EX02\MSGTRK2026090108-1' '01T08:00:01.200' 'SMTP SEND' 'mehrere' 'ben@contoso.com;cem@contoso.com;dora@contoso.com' $nachEx02
Zeile 'EX02\MSGTRK2026090108-1' '01T08:00:01.300' 'ROUTING FAIL' 'mehrere' 'weg@contoso.com' @{ 'recipient-status' = '550 5.1.10 RecipientNotFound' }
# gruppe: EXPAND auf zwei interne und einen externen Empfänger
Zeile 'EX01\MSGTRK2026090109-1' '01T09:00:00.000' 'SMTP RECEIVE' 'gruppe' 'team@contoso.com'
Zeile 'EX01\MSGTRK2026090109-1' '01T09:00:00.010' 'ROUTING EXPAND' 'gruppe' 'ben@contoso.com;cem@contoso.com;gast@fabrikam.com' @{ 'related-recipient-address' = 'team@contoso.com' }
Zeile 'EX01\MSGTRKMD2026090109-1' '01T09:00:00.500' 'STOREDRIVER DELIVER' 'gruppe' 'ben@contoso.com;cem@contoso.com'
Zeile 'EX01\MSGTRK2026090109-1' '01T09:00:02.000' 'SMTP SENDEXTERNAL' 'gruppe' 'gast@fabrikam.com' @{ 'server-hostname' = 'mx.fabrikam.com'; 'connector-id' = 'Internet' }
# spaet: verzögert, erst zwei Tage später zugestellt
Zeile 'EX01\MSGTRK2026090110-1' '01T10:00:00.000' 'SMTP RECEIVE' 'spaet' 'ben@contoso.com'
Zeile 'EX01\MSGTRK2026090110-1' '01T10:00:01.000' 'SMTP DEFER' 'spaet' 'ben@contoso.com' @{ 'recipient-status' = '432 4.3.2 Busy' }
Zeile 'EX01\MSGTRKMD2026090310-1' '03T10:00:00.000' 'STOREDRIVER DELIVER' 'spaet' 'ben@contoso.com'
# uhr: EX02 geht fünf Sekunden nach
Zeile 'EX01\MSGTRK2026090111-1' '01T11:00:05.000' 'SMTP RECEIVE' 'uhr' 'ben@contoso.com' @{ 'client-hostname' = 'app01.contoso.com' }
Zeile 'EX02\MSGTRK2026090111-1' '01T11:00:00.300' 'SMTP RECEIVE' 'uhr' 'ben@contoso.com' $vonEx01
Zeile 'EX01\MSGTRK2026090111-1' '01T11:00:05.400' 'SMTP SEND' 'uhr' 'ben@contoso.com' $nachEx02
Zeile 'EX02\MSGTRKMD2026090111-1' '01T11:00:00.900' 'STOREDRIVER DELIVER' 'uhr' 'ben@contoso.com'
# gleich: dieselbe Millisekunde, über zwei Dateien; -2 kommt vor -10
Zeile 'EX01\MSGTRK2026090112-10' '01T12:00:00.000' 'AGENT AGENTINFO' 'gleich' 'ben@contoso.com' @{ 'source-context' = 'Z' }
Zeile 'EX01\MSGTRK2026090112-2' '01T12:00:00.000' 'SMTP RECEIVE' 'gleich' 'ben@contoso.com'
Zeile 'EX01\MSGTRK2026090112-2' '01T12:00:00.000' 'ROUTING RESOLVE' 'gleich' 'ben@contoso.com' @{ 'related-recipient-address' = 'b.alt@contoso.com' }
Zeile 'EX01\MSGTRK2026090112-2' '01T12:00:00.000' 'AGENT AGENTINFO' 'gleich' 'ben@contoso.com' @{ 'source-context' = 'A' }
# komma: Betreff mit Komma ohne Anführungszeichen
Zeile 'EX01\MSGTRK2026090113-1' '01T13:00:00.000' 'SMTP RECEIVE' 'komma' 'ben@contoso.com' @{ 'message-subject' = 'Angebot, neu, final'; 'sender-address' = 'vertrieb@fabrikam.com' }
# intern: übergeben, aber keine Zustellung im Protokoll; joanna darf die Suche nach anna nicht treffen
Zeile 'EX01\MSGTRK2026090114-1' '01T14:00:00.000' 'SMTP RECEIVE' 'intern' 'ben@contoso.com' @{ 'sender-address' = 'joanna@contoso.com' }
Zeile 'EX01\MSGTRK2026090114-1' '01T14:00:01.000' 'SMTP SEND' 'intern' 'ben@contoso.com' @{ 'server-hostname' = 'EX03.contoso.com'; 'connector-id' = $intern; 'sender-address' = 'joanna@contoso.com' }
foreach ($d in $dateien.Keys) { [IO.File]::WriteAllLines("$temp\$d.LOG", $dateien[$d]) }

# ── Bedienung ─────────────────────────────────────────────────────────────────────
function Suche($Kriterien, [string]$Zeitraum = 'Any time') {
    foreach ($t in $su.TxtSender, $su.TxtRecipient, $su.TxtSubject, $su.TxtMessageId, $su.TxtIp) { $t.Text = '' }
    foreach ($k in $Kriterien.Keys) { $su."Txt$k".Text = $Kriterien[$k] }
    if ($Zeitraum) { $su.Period.SelectedItem = $Zeitraum }
    Start-MailSearch $su
}
function Ids { (@($su.Hits.Rows | ForEach-Object { $_.Cells['MessageId'].Value -replace '^<|@.*' }) -join ' ') }
function Spalte($Grid, $Name) { @($Grid.Rows | ForEach-Object { $_.Cells[$Name].Value }) }
function Ergebnis([string]$Id) { Suche @{ MessageId = "<$Id@contoso.com>" }; (Spalte $su.Hits 'Result') -join '|' }
function Verlauf { (Spalte $su.Trace 'Raw' | ForEach-Object { ($_ -split ' ')[1] }) -join ' ' }
function Lokal([string]$Utc) { [datetime]::SpecifyKind([datetime]::ParseExact($Utc, 'yyyy-MM-dd HH:mm', $null), 'Utc').ToLocalTime() }

try {
    $form.CreateControl(); $ui.Tabs.SelectedTab = $ui.SearchPage; [void]$form.Handle
    foreach ($c in $su.Hits, $su.Trace, $su.Fields) { $c.BindingContext = New-Object Windows.Forms.BindingContext; $c.CreateControl() }
    $su.DirList.Items.Clear(); 'EX01', 'EX02' | ForEach-Object { [void]$su.DirList.Items.Add("$temp\$_") }

    Suche @{}
    Check 'ohne Kriterium: alle Mails, neueste zuerst' (Ids) 'intern komma gleich uhr spaet gruppe mehrere'
    Suche @{ Sender = 'anna@contoso.com' }
    Check 'vollständige Absenderadresse trifft genau' (Ids) 'gleich uhr spaet gruppe mehrere'
    Suche @{ Sender = 'ANNA@' }
    Check 'Teil der Adresse, Groß-/Kleinschreibung egal' (Ids) 'intern gleich uhr spaet gruppe mehrere'
    Suche @{ Recipient = 'team@contoso.com' }
    Check 'Suche nach der Gruppe' (Ids) 'gruppe'
    Suche @{ Recipient = 'b.alt@contoso.com' }
    Check 'Suche nach related-recipient-address' (Ids) 'gleich'
    Suche @{ Subject = 'angebot, neu' }
    Check 'Betreff mit Komma gefunden und vollständig' ((Spalte $su.Hits 'Subject') -join '|') 'Angebot, neu, final'
    Check 'Felder nach dem Komma-Betreff richtig' ((Spalte $su.Hits 'Sender') -join '|') 'vertrieb@fabrikam.com'
    Suche @{ Ip = '192.0.2.5' }
    Check 'IP gilt ganz, nicht als Teil' (Ids) ''
    Check 'keine Treffer: Beginn der Protokolle genannt' ($su.Status.Text -match '^No mail matches\..*logs start on 2026-09-01') $true
    Suche @{ Ip = '192.0.2.' }
    Check 'IP mit Punkt am Ende gilt als Netz' $su.Hits.Rows.Count 7

    Check 'Ergebnis: teils gescheitert' (Ergebnis 'mehrere') 'Delivered 3 of 4, 1 failed'
    Check 'Ergebnis: Gruppe' (Ergebnis 'gruppe') 'Delivered 2 of 3, 1 sent'
    Check 'Empfänger: Gruppe und Mitglieder' ((Spalte $su.Hits 'Recipients') -join '|') 'team@contoso.com (group): ben@contoso.com; cem@contoso.com; gast@fabrikam.com'
    Check 'Ergebnis: verzögert, dann zugestellt' (Ergebnis 'spaet') 'Delivered'
    Check 'Dauer bis zur Zustellung in Sekunden' ((Spalte $su.Hits 'Duration') -join '|') '172800'
    Check 'Ergebnis: interne Übergabe ist nicht zugestellt' (Ergebnis 'intern') 'Handed to EX03.contoso.com, no delivery in these logs'
    Check 'Ergebnis: nur Empfang' (Ergebnis 'komma') 'No result in these logs'

    [void](Ergebnis 'mehrere')
    Check 'Verlauf: Übergabe vor Empfang, SEND vor DELIVER' (Verlauf) 'RECEIVE SUBMIT HAREDIRECTFAIL RECEIVE SEND DELIVER FAIL'
    Check 'nachgetragene Übergaben sind gekennzeichnet' ((Spalte $su.Trace 'Note') -join '|') '|logged after the receiver confirmed|||logged after the receiver confirmed||'
    Check 'Grund des Fehlers in den Einzelheiten' (Spalte $su.Trace 'Details')[-1] '550 5.1.10 RecipientNotFound'
    $su.Trace.Sort($su.Trace.Columns['Time'], [ComponentModel.ListSortDirection]::Ascending)
    Check 'Klick auf Time sortiert strikt nach Zeit' (Verlauf) 'RECEIVE HAREDIRECTFAIL RECEIVE SUBMIT DELIVER SEND FAIL'
    Check 'Millisekunden in Ortszeit' (Get-CellText $su.Hits.Rows[0].Cells['Time']) ((Lokal '2026-09-01 08:00').AddMilliseconds(200).ToString('yyyy-MM-dd HH:mm:ss.fff'))
    [void](Ergebnis 'uhr')
    Check 'Uhrenversatz: Verlauf bleibt richtig' ((Spalte $su.Trace 'Event') -join '|') 'Received from app01.contoso.com|Handed to EX02|Received from EX01.contoso.com|Delivered to the mailbox'
    Check 'Uhrenversatz wird benannt' (Spalte $su.Trace 'Note')[2] 'clock differs by at least 4.700 s'
    [void](Ergebnis 'gleich')
    Check 'gleiche Millisekunde: Reihenfolge der Dateien und Zeilen' ((Verlauf) + ' ' + ((Spalte $su.Trace 'Details') -join '|')) 'RECEIVE RESOLVE AGENTINFO AGENTINFO |was: b.alt@contoso.com|A|Z'

    $su.DtpFrom.Value = Lokal '2026-09-01 10:00'; $su.DtpTo.Value = Lokal '2026-09-01 11:00'
    Check 'eigenes Datum stellt auf Custom' $su.Period.SelectedItem 'Custom'
    Suche @{} ''
    Check 'Zeitfenster in Ortszeit, letzte Minute zählt mit' (Ids) 'uhr spaet'
    Check 'Zustellung nach dem Zeitfenster ist dabei' ((Spalte $su.Hits 'Result') -join '|') 'Delivered|Delivered'

    # Folgesuche, Zurück und Vor
    Suche @{ Recipient = 'weg@contoso.com' } 'Any time'
    $su.DtpFrom.Value = Lokal '2026-09-01 07:00'; $su.DtpTo.Value = Lokal '2026-09-01 09:30'
    Suche @{ Subject = 'Betreff' } ''
    Check 'Ausgangssuche' (Ids) 'gruppe mehrere'
    $su.Hits.CurrentCell = $su.Hits.Rows[1].Cells['MessageId']
    Check 'Klick auf eine andere Mail zeigt deren Verlauf' "$($script:Trace.MessageId)|$($su.Trace.Rows.Count)" '<mehrere@contoso.com>|7'
    Invoke-CellFollow $su $su.Hits $su.Hits.CurrentCell
    Check 'Folgesuche nach Message-ID: nur dieses Feld, ohne Zeitfenster' "$($su.TxtMessageId.Text)|$($su.TxtSubject.Text)|$($su.Period.SelectedItem)|$(Ids)" '<mehrere@contoso.com>||Any time|mehrere'
    Invoke-CellFollow $su $su.Hits $su.Hits.Rows[0].Cells['Sender']
    Check 'Folgesuche nach Absender: wieder im gewählten Zeitraum' "$($su.TxtSender.Text)|$($su.Period.SelectedItem)|$(Ids)" 'anna@contoso.com|Custom|gruppe mehrere'
    $ziele = Get-FollowTargets $su.Hits $su.Hits.Rows[0].Cells['Recipients']
    Check 'mehrere Empfänger stehen einzeln zur Wahl' ($ziele.Values -join '|') 'ben@contoso.com|cem@contoso.com|gast@fabrikam.com|team@contoso.com'
    Rename-Item "$temp\EX01" 'weg1'; Rename-Item "$temp\EX02" 'weg2'
    Move-SearchHistory $su -1; Move-SearchHistory $su -1
    Check 'Zurück ohne neues Lesen, Kriterien und Zeile wieder da' "$($su.TxtSubject.Text)|$(Ids)|$($script:Trace.MessageId)" 'Betreff|gruppe mehrere|<mehrere@contoso.com>'
    Move-SearchHistory $su 1
    Check 'Vor ohne neues Lesen' "$(Ids)|$($su.BtnForward.Enabled)" 'mehrere|True'
    Suche @{}
    Check 'fehlende Ordner werden genannt' ($su.Status.Text -match 'not readable: .*EX01, .*EX02') $true
    Rename-Item "$temp\weg1" 'EX01'; Rename-Item "$temp\weg2" 'EX02'

    # Obergrenze, gesperrte Datei, doppelter Ordner
    $script:MaxMails = 2; Suche @{}; $script:MaxMails = 5000
    Check 'Obergrenze: neueste zuerst und offen genannt' "$(Ids)|$($su.Status.Text -match 'newest 2 of 7 mails')" 'intern komma|True'
    $sperre = [IO.File]::Open("$temp\EX01\MSGTRK2026090113-1.LOG", 'Open', 'Read', 'None')
    try { Suche @{} } finally { $sperre.Dispose() }
    Check 'gesperrte Datei wird genannt' ($su.Status.Text -match 'Incomplete: 1 file\(s\) not readable \(MSGTRK2026090113-1\.LOG\)') $true
    Copy-Item "$temp\EX02" "$temp\EX02b" -Recurse; [void]$su.DirList.Items.Add("$temp\EX02b")
    [void](Ergebnis 'mehrere')
    Check 'derselbe Ordner doppelt: jeder Eintrag einmal' $su.Trace.Rows.Count 7

    # Alle Felder, Spalten, Kopieren, CSV
    $su.ChkFields.Checked = $true
    Check 'All fields zeigt jedes Feld des Eintrags' "$($su.Lower.Panel2Collapsed)|$($su.Fields.Rows.Count)|$($su.Fields.Rows[8].Cells['Value'].Value)" 'False|31|RECEIVE'
    $su.Trace.CurrentCell = $su.Trace.Rows[4].Cells['Event']
    Check 'All fields folgt dem markierten Eintrag' $su.Fields.Rows[8].Cells['Value'].Value 'SEND'
    Set-HeadMenu $su $su.Hits
    ($su.HeadMenu.Items | Where-Object { $_.Text -eq 'Servers' }).PerformClick()
    ($su.HeadMenu.Items | Where-Object { $_.Text -eq 'Subject' }).PerformClick()
    Check 'Spalten ein- und ausblenden' "$($su.Hits.Columns['Servers'].Visible)|$($su.Hits.Columns['Subject'].Visible)" 'True|False'
    function Copy-Text($UI, $Text) { $script:kopiert = $Text }
    $su.Hits.CurrentCell = $su.Hits.Rows[0].Cells['MessageId']
    $taste = New-Object Windows.Forms.KeyEventArgs ([Windows.Forms.Keys]'Control, C')
    [Windows.Forms.Control].GetMethod('OnKeyDown', [Reflection.BindingFlags]'Instance,NonPublic').Invoke($su.Hits, [object[]]@($taste.PSObject.BaseObject))
    Check 'Strg+C kopiert nur die Zelle' $script:kopiert '<mehrere@contoso.com>'
    Set-CellMenu $su $su.Hits
    ($su.CellMenu.Items | Where-Object { $_.Text -eq 'Copy row' }).PerformClick()
    Check 'Zeile kopieren: sichtbare Spalten' ($script:kopiert -split "`t").Count 9
    Export-GridCsv $su.Hits "$temp\aus.csv"
    $csv = @(Import-Csv "$temp\aus.csv")
    Check 'CSV: sichtbare Spalten und Werte' "$($csv.Count)|$($csv[0].Result)|$($csv[0].'Size (KB)')|$($csv[0].Servers)" '1|Delivered 3 of 4, 1 failed|2|EX01, EX02'

    # Exchange-Server aus dem AD
    function Get-ExchangeServerEntries {
        [pscustomobject]@{ Name = $env:COMPUTERNAME; InstallPath = "$temp\weg"; LogPath = "$temp\EX02" }
        [pscustomobject]@{ Name = 'EX09'; InstallPath = ''; LogPath = '' }
    }
    $su.DirList.Items.Clear(); Add-AllServerDirs $su
    Check 'Server aus dem AD: vorhandener Ordner in der Liste' (@($su.DirList.Items) -join '|') "$temp\EX02"
    Check 'Server aus dem AD: Unerreichbares genannt' $su.Status.Text '1 of 2 Exchange servers available. Not reachable or no access: EX09.'
    Check 'Pfad über die Verwaltungsfreigabe' (Get-TrackingShare ([pscustomobject]@{ Name = 'EX08'; InstallPath = 'D:\Exchange\'; LogPath = '' })) '\\EX08\D$\Exchange\TransportRoles\Logs\MessageTracking'
    Check 'Reiter Statistics ist unverändert da' "$($ui.Tabs.TabPages[0].Text)|$($ui.QueryBox.Items.Count -gt 5)" 'Statistics|True'
} catch { Check "Ablauf ohne Ausnahme: $($_.Exception.Message) $($_.InvocationInfo.PositionMessage)" $false }
finally { $ui.Form.Dispose(); Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
