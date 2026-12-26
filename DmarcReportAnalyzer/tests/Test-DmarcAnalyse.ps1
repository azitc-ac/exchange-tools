# Prüft DmarcReportAnalyzer ohne Postfach und ohne Netz: künstliche Reports (Beispieldomains,
# Dokumentations-IP-Adressen nach RFC 5737) als .xml, .gz und .zip. Keine echten Report-Daten.
# Die Funktionen werden per AST herausgelöst; am Ende läuft das Skript einmal ganz gegen einen Ordner.
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot }
        elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
        else { (Get-Location).Path }
$skript = Join-Path (Split-Path $hier -Parent) 'Invoke-DmarcReportAnalyzer.ps1'
Add-Type -AssemblyName System.IO.Compression

$ast = [System.Management.Automation.Language.Parser]::ParseFile($skript, [ref]$null, [ref]$null)
foreach ($fn in 'Get-ToolText', 'Format-ServiceName', 'Format-Level', 'Format-Place',
                'ConvertFrom-DmarcAttachment', 'ConvertFrom-DmarcXml', 'Get-DmarcRows', 'Get-SenderService',
                'Test-DomainRelated', 'Get-DmarcRowFinding', 'Get-FindingLabel', 'Format-DayList',
                'Get-DmarcSources', 'Get-DmarcDomainSummary', 'Format-MailCount', 'Get-DmarcCauses', 'Get-DmarcRecommendation', 'Get-DmarcRuaFinding', 'New-DmarcHtmlReport',
                'Get-GraphPages', 'Get-GraphAccessToken', 'ConvertTo-Base64Url', 'New-PkceVerifier',
                'Get-PkceChallenge', 'ConvertFrom-AuthRedirect', 'Get-GraphTokenBrowser',
                'Test-IpInCidr', 'Test-Microsoft365Ip', 'Get-ReporterTargets', 'Select-TraceCandidates',
                'Get-TraceCandidates', 'Set-TraceStatus', 'Get-TraceVerdict', 'Show-Progress', 'Get-MailboxReportAttachments', 'Get-GroupReportAttachments', 'Resolve-PtrBatch') {
    $def = $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq $fn }, $false)
    if (-not $def) { throw "Funktion nicht gefunden: $fn" }
    Invoke-Expression $def[0].Extent.Text
}
$script:Version = 'test'
$script:ProgressTimer = [Diagnostics.Stopwatch]::StartNew()
# Sprache deterministisch auf 'de' pinnen, damit die deutschen Erwartungen unabhängig von der
# Anzeigesprache greifen (ein EN-Prüfpunkt unten schaltet kurz auf 'en' und wieder zurück).
$script:ToolLanguage = 'de'

$pass = 0; $fail = 0
function T($name, $ist, $soll) {
    if ("$ist" -eq "$soll") { $script:pass++; Write-Output "  OK   $name" }
    else { $script:fail++; Write-Output "  FEHL $name : ist '$ist', soll '$soll'" }
}
function Werfen([scriptblock]$sb) { try { & $sb | Out-Null; $false } catch { $true } }

# --- Bausteine ---------------------------------------------------------------------------
# $auth: $null = eine Signatur der Absenderdomain mit Ergebnis $dkim; sonst Liste 'domain=ergebnis' (leer = keine Signatur).
function Rec($ip, $count, $dkim, $spf, $disp = 'none', $from = 'contoso.com', $auth = $null) {
    $dk = if ($null -eq $auth) { "<dkim><domain>$from</domain><result>$dkim</result></dkim>" }
          else { (@($auth) | ForEach-Object { $d, $r = $_ -split '='; "<dkim><domain>$d</domain><result>$r</result></dkim>" }) -join '' }
@"
  <record><row><source_ip>$ip</source_ip><count>$count</count>
    <policy_evaluated><disposition>$disp</disposition><dkim>$dkim</dkim><spf>$spf</spf></policy_evaluated></row>
    <identifiers><header_from>$from</header_from><envelope_from>$from</envelope_from></identifiers>
    <auth_results>$dk<spf><domain>$from</domain><result>$spf</result></spf></auth_results>
  </record>
"@
}
function Rep($org, $id, $begin, $end, $records, $p = 'none', $pct = '100', $ns = '') {
    $b = [DateTimeOffset]::new([datetime]$begin, [TimeSpan]::Zero).ToUnixTimeSeconds()
    $e = [DateTimeOffset]::new([datetime]$end, [TimeSpan]::Zero).ToUnixTimeSeconds()
@"
<?xml version="1.0" encoding="UTF-8"?>
<feedback$ns>
  <report_metadata><org_name>$org</org_name><email>noreply@example.net</email><report_id>$id</report_id>
    <date_range><begin>$b</begin><end>$e</end></date_range></report_metadata>
  <policy_published><domain>contoso.com</domain><adkim>r</adkim><aspf>r</aspf><p>$p</p><sp>$p</sp><pct>$pct</pct></policy_published>
$($records -join "`n")
</feedback>
"@
}
function GzBytes([string]$s) {
    $ms = New-Object IO.MemoryStream
    $gz = New-Object IO.Compression.GZipStream($ms, [IO.Compression.CompressionMode]::Compress)
    $b = [Text.Encoding]::UTF8.GetBytes($s); $gz.Write($b, 0, $b.Length); $gz.Dispose(); $ms.ToArray()
}
function ZipBytes([hashtable]$files) {
    $ms = New-Object IO.MemoryStream
    $z = New-Object IO.Compression.ZipArchive($ms, [IO.Compression.ZipArchiveMode]::Create, $true)
    foreach ($k in $files.Keys) { $e = $z.CreateEntry($k); $s = $e.Open(); $b = [Text.Encoding]::UTF8.GetBytes($files[$k]); $s.Write($b, 0, $b.Length); $s.Dispose() }
    $z.Dispose(); $ms.ToArray()
}

$r1 = Rep 'Example Mail' 'r-1' '2026-11-01' '2026-11-02' @(
    (Rec '192.0.2.10' 100 'pass' 'pass'),
    (Rec '198.51.100.7' 5 'fail' 'fail' 'quarantine'),
    (Rec '203.0.113.5' 20 'fail' 'pass'))

Write-Output "`n######## Einlesen ########"
$x = ConvertFrom-DmarcXml -Xml $r1
T 'Reporter'                    $x.Reporter 'Example Mail'
T 'Beginn aus Unixzeit'         $x.Begin.ToString('yyyy-MM-dd HH:mm') '2026-11-01 00:00'
T 'Policy'                      $x.Policy 'none'
T 'drei Datensätze'             $x.Records.Count 3
T 'DMARC-Pass nur mit Alignment' (($x.Records | Where-Object DmarcPass).Count) 2
T 'SPF-only gilt als Pass'      ($x.Records | Where-Object SourceIp -eq '203.0.113.5').DmarcPass $true
T 'Auth-Ergebnis DKIM'          ($x.Records[0].DkimAuth) 'contoso.com=pass'

$ns = Rep 'NS Org' 'r-ns' '2026-11-01' '2026-11-02' @((Rec '192.0.2.10' 3 'pass' 'pass')) 'none' '100' ' xmlns="urn:ietf:params:xml:ns:dmarc-2.0"'
T 'mit Namespace lesbar'        (ConvertFrom-DmarcXml -Xml $ns).Records[0].Count 3
T 'kein feedback -> wirft'      (Werfen { ConvertFrom-DmarcXml -Xml '<?xml version="1.0"?><other/>' }) $true
$xxe = '<?xml version="1.0"?><!DOCTYPE feedback [<!ENTITY x SYSTEM "file:///c:/windows/win.ini">]><feedback><report_metadata><org_name>&x;</org_name></report_metadata></feedback>'
T 'DTD/externe Entität -> wirft' (Werfen { ConvertFrom-DmarcXml -Xml $xxe }) $true

Write-Output "`n######## Anhänge erkennen ########"
T 'xml roh'                     @(ConvertFrom-DmarcAttachment -Bytes ([Text.Encoding]::UTF8.GetBytes($r1))).Count 1
T 'gzip'                        @(ConvertFrom-DmarcAttachment -Bytes (GzBytes $r1)).Count 1
T 'zip mit zwei Reports'        @(ConvertFrom-DmarcAttachment -Bytes (ZipBytes @{ 'a.xml' = $r1; 'b.xml' = $ns })).Count 2
T 'xml mit BOM'                 @(ConvertFrom-DmarcAttachment -Bytes ([byte[]](0xEF,0xBB,0xBF) + [Text.Encoding]::UTF8.GetBytes($r1))).Count 1
T 'PNG ist kein Report'         @(ConvertFrom-DmarcAttachment -Bytes ([byte[]](0x89,0x50,0x4E,0x47,0x0D,0x0A,0x1A,0x0A))).Count 0
T 'fremdes XML ist kein Report' @(ConvertFrom-DmarcAttachment -Bytes ([Text.Encoding]::UTF8.GetBytes('<?xml version="1.0"?><note>x</note>'))).Count 0

Write-Output "`n######## Zusammenfassen ########"
$rows = @(Get-DmarcRows -Reports @($x, $x))
T 'doppelter Report zählt einmal' $rows.Count 3
$src = @(Get-DmarcSources -Rows $rows)
T 'drei Quellen'                $src.Count 3
T 'größte Quelle zuerst'        $src[0].SourceIp '192.0.2.10'
T 'Quarantäne gezählt'          ($src | Where-Object SourceIp -eq '198.51.100.7').Quarantined 5
$dom = @(Get-DmarcDomainSummary -Rows $rows)
T 'Pass-Anteil'                 $dom[0].PassPct 96
T 'Mails gesamt'                $dom[0].Count 125

Write-Output "`n######## Dienste ########"
T 'Microsoft 365'               (Get-SenderService 'mail-am6eur05on2070.outbound.protection.outlook.com') 'Microsoft 365'
T 'Google'                      (Get-SenderService 'mail-wr1-f41.google.com') 'Google'
T 'SendGrid'                    (Get-SenderService 'o1.ptr1234.sendgrid.net') 'SendGrid'
T 'Google-Weiterleitung'        (Get-SenderService 'x08-01.v6.unverified-forwarding.1e100.net') 'Weiterleitung (Google)'
T 'GMX-Weiterleitung'           (Get-SenderService 'mout-bounce.gmx.net') 'Weiterleitung (GMX/WEB.DE)'
T 'GMX-Versand ist keine Weiterleitung' (Get-SenderService 'mout.gmx.net') ''
T 'unbekannt bleibt leer'      (Get-SenderService 'mx.example.org') ''
T 'Endung muss passen'          (Get-SenderService 'google.com.attacker.example') ''

Write-Output "`n######## Befunde je Zeile und Quelle ########"
$bf = Rep 'Example Mail' 'r-bf' '2026-11-16' '2026-11-17' @(
    (Rec '192.0.2.20' 4 'fail' 'pass' 'none' 'contoso.com' @()),
    (Rec '192.0.2.21' 2 'fail' 'pass' 'none' 'contoso.com' @('contoso.com=fail')),
    (Rec '192.0.2.22' 3 'pass' 'pass' 'none' 'contoso.com' @('contoso.com=pass', 'contoso.com=fail')),
    (Rec '192.0.2.23' 5 'pass' 'fail' 'none' 'contoso.com' @('sub.contoso.com=fail', 'contoso.com=pass')),
    (Rec '192.0.2.24' 7 'pass' 'pass'),
    (Rec '198.51.100.9' 1 'fail' 'fail'))
$bfr = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml $bf))
$fd = @{}; foreach ($r in $bfr) { $fd[$r.SourceIp] = Get-DmarcRowFinding $r }
T 'keine Signatur -> NurSpf'     $fd['192.0.2.20'] 'NurSpf'
T 'gebrochen -> DkimGebrochen'   $fd['192.0.2.21'] 'DkimGebrochen'
T 'pass+fail -> ZweitSignatur'   $fd['192.0.2.22'] 'ZweitSignatur'
T 'Subdomain-Signatur zählt mit' $fd['192.0.2.23'] 'ZweitSignatur'
T 'sauber -> leer'               $fd['192.0.2.24'] ''
T 'nicht bestanden -> Fail'      $fd['198.51.100.9'] 'Fail'
T 'fremde Signatur bricht nichts' (Get-DmarcRowFinding ([pscustomobject]@{ DmarcPass = $true; DkimAligned = $true; HeaderFrom = 'contoso.com'; DkimAuth = 'contoso.com=pass; mailer.example=fail' })) ''
T 'Weiterleiter vor Fail'        (Get-DmarcRowFinding ([pscustomobject]@{ Service = 'Weiterleitung (GMX/WEB.DE)'; DmarcPass = $false })) 'Weiterleitung'
T 'contoso.com.evil ist nicht verwandt' (Test-DomainRelated 'contoso.com.evil.example' 'contoso.com') $false
$bfs = @(Get-DmarcSources -Rows $bfr)
$q = $bfs | Where-Object SourceIp -eq '192.0.2.20'
T 'Quelle zählt Befund'          $q.Findings['NurSpf'] 4
T 'Quelle kennt Befund-Tag'      (@($q.FindingDays['NurSpf']) -join ',') '2026-11-16'
T 'Quelle hat Zeitraum'          $q.FirstDay.ToString('yyyy-MM-dd') '2026-11-16'
T 'rohes DKIM-Ergebnis'          ($bfs | Where-Object SourceIp -eq '192.0.2.22').DkimResults 'contoso.com=pass; contoso.com=fail'
T 'keine Signatur sichtbar'      $q.DkimResults '(keine Signatur)'
T 'jede Quelle hat eine Id'      (@($bfs | Where-Object { $_.Id -match '^src-\d+$' }).Count) $bfs.Count
T 'Tage-Liste kurz'              (Format-DayList @('2026-11-17', '2026-11-16', '2026-11-16')) '16.11., 17.11.'

Write-Output "`n######## Empfehlungen ########"
function D($pctPass, $policy, $tage, $pct = '100') { [pscustomobject]@{ Domain = 'contoso.com'; PassPct = $pctPass; Policy = $policy; Pct = $pct; From = [datetime]'2026-11-01'; To = ([datetime]'2026-11-01').AddDays($tage) } }
# Zeilen einer Quelle: die Befunde aus $f, der Rest nicht bestanden ($count - $pass) bzw. sauber.
function Z($count, $dkim = $true, $spf = $true, $auth = 'contoso.com=pass', $an = '', $tag = '2026-11-16', $ip = '198.51.100.7', $svc = '', $ptr = '') {
    [pscustomobject]@{ Domain = 'contoso.com'; HeaderFrom = 'contoso.com'; SourceIp = $ip; Ptr = $ptr; Service = $svc; Count = $count; DkimAligned = $dkim; SpfAligned = $spf
        DmarcPass = ($dkim -or $spf); DkimAuth = $auth; EnvelopeTo = $an; Begin = [datetime]$tag; End = ([datetime]$tag).AddDays(1); Reporter = 'Example Mail'; ReportId = 'r'; Disposition = 'none'; Reason = '' } }
function S($count, $pass, $dkim, $svc = '', $ptr = '', $f = @{}, $days = '2026-11-16') {
    $x = @{ tag = $days; svc = $svc; ptr = $ptr }
    if ($f['NurSpf']) { Z $f['NurSpf'] $false $true '' @x }
    if ($f['DkimGebrochen']) { Z $f['DkimGebrochen'] $false $true 'contoso.com=fail' @x }
    if ($count - $pass) { Z ($count - $pass) $false $false '' @x }
    if ($dkim) { Z $dkim @x } }
function Empf($d, $s) { @(Get-DmarcRecommendation -Domains @($d) -Rows @($s) -Sources @(if ($s) { Get-DmarcSources -Rows @($s) })) }
$r = Empf (D 99 'reject' 30) (S 50 0 0)
T 'unbekannte Fehlquelle: Hoch'  ((($r | Where-Object Stufe -eq 'Hoch').Text) -match 'keinem bekannten Dienst') $true
$r = Empf (D 99 'reject' 30) (S 50 0 0 'SendGrid')
T 'bekannter Dienst: DKIM-Hinweis' ((($r | Where-Object Stufe -eq 'Hoch').Text) -match 'DKIM mit der eigenen Domain') $true
$r = Empf (D 99 'reject' 30) (S 50 50 10 '' '' @{ NurSpf = 40 })
T 'nur über SPF: Mittel'         @($r | Where-Object Stufe -eq 'Mittel').Count 1
T '... mit Tag'                  ($r[0].Text -match 'am 16\.11\.') $true
T '... mit Sprungziel'           $r[0].Anchor 'src-1'
$r = Empf (D 99 'reject' 30) (S 50 50 10 'Microsoft 365' '' @{ DkimGebrochen = 40 })
T 'gebrochen: Veränderung statt einrichten' ((($r | Where-Object Stufe -eq 'Mittel').Text) -match 'nach dem Signieren verändert') $true
T 'gebrochen ohne Empfänger: unklar' $r[0].Ort 'unklar'

# Ursachen: eine Meldung je Ursache, "beim Empfänger" nur mit Beleg
$gut = @(Z 5 -an 'a.example'; Z 5 -an 'b.example'; Z 5 -an 'c.example')
function Kaputt($n, $an, $tag, $ip) { Z $n $false $true 'contoso.com=fail' $an $tag $ip 'Microsoft 365' }
$paar = @(Kaputt 2 'kunde.example' '2026-11-16' '192.0.2.1'; Kaputt 1 'kunde.example' '2026-11-17' '192.0.2.2'; Z 2 -an 'kunde.example' -tag '2026-11-16'; Z 1 -an 'kunde.example' -tag '2026-11-17')
$r = Empf (D 99.5 'quarantine' 20) ($paar + $gut)
$u = @($r | Where-Object Key -eq 'DkimGebrochen')
T 'Paar: eine Meldung für zwei Adressen' "$($u.Count) $($u[0].Count) $($u[0].Anchors.Count)" '1 3 2'
T 'Paar: beim Empfänger, nichts zu tun' "$($u[0].Ort)|$($u[0].Stufe)" 'beim Empfänger|Info'
T 'Paar: Text nennt Empfänger und Grund' ($u[0].Text -match '3 Mails an kunde\.example.*genauso viele Mails mit gültiger.*Bei 3 anderen') $true
T 'Paar: hält die Policy nicht zurück' (($r | Where-Object { $_.Text -match 'Policy ist' }).Text -match 'Nächster Schritt: p=reject') $true
$u = @(Empf (D 99 'reject' 30) @($paar | Select-Object -First 3) | Where-Object Key -eq 'DkimGebrochen')
T 'ungleiche Zahl, sonst niemand: unklar' "$($u.Count) $($u[0].Ort) $($u[0].Stufe)" '1 unklar Mittel'
$u = @(Empf (D 99 'reject' 30) @((Kaputt 1 'kunde.example' '2026-11-16' '192.0.2.1'), (Z 1 -an 'kunde.example')) | Where-Object Key -eq 'DkimGebrochen')
T 'ein einzelnes Paar kann Zufall sein: unklar' $u[0].Ort 'unklar'
$u = @(Empf (D 99 'reject' 30) @('192.0.2.1', '192.0.2.2' | ForEach-Object { Z 1 $false $true '' -ip $_ -svc 'Microsoft 365' }))
T 'ein Dienst, zwei Adressen: eine Meldung' "$($u.Count) $($u[0].Count)" '1 2'
$u = @(Empf (D 99 'reject' 30) (@(Kaputt 1 'kunde.example' '2026-11-16' '192.0.2.1') + $gut) | Where-Object Key -eq 'DkimGebrochen')
T 'einziger Betroffener unter vieren: beim Empfänger' "$($u[0].Ort) $($u[0].Text -match 'Nur dieser Empfänger')" 'beim Empfänger True'
$u = @(Empf (D 99 'reject' 30) (@('x', 'y', 'z' | ForEach-Object { Kaputt 1 "$_.example" '2026-11-16' '192.0.2.1' }) + $gut) | Where-Object Key -eq 'DkimGebrochen')
T 'drei Empfänger betroffen: bei dir' "$($u.Count) $($u[0].Ort) $($u[0].Stufe)" '1 bei dir Mittel'
$u = @(Empf (D 99 'reject' 30) @(Z 1 $false $false 'contoso.com=fail' 'kunde.example'))
T 'Fail mit eigener Signatur: eher Weiterleitung' "$($u[0].Ort) $($u[0].Stufe) $($u[0].Text -match 'an kunde\.example.*eher nicht für Missbrauch')" 'unklar Mittel True'
$u = @(Empf (D 99 'reject' 30) @(Z 1 $false $false 'fremd.example=pass'))
T 'Fail mit fremder Signatur: Hoch' "$($u[0].Ort) $($u[0].Stufe)" 'unklar Hoch'
$u = @(Empf (D 99 'reject' 30) @(Z 1 $false $false '' -svc 'SendGrid'; Z 9 -svc 'SendGrid'))
T 'einzelner Fail eines guten Dienstes wird gemeldet' "$($u[0].Stufe) $($u[0].Count)" 'Mittel 1'
$u = @(Empf (D 99 'reject' 30) @(Z 3 -auth 'contoso.com=pass; contoso.com=fail'))
T 'zwei Signaturen: nur Info'    "$($u.Count) $($u[0].Stufe) $($u[0].Key)" '1 Info ZweitSignatur'
$r = Empf (D 99 'reject' 30) (S 6 6 6 'Weiterleitung (Google)' '' @{ Weiterleitung = 6 })
T 'Weiterleitung mit Pass: still' $r.Count 0
$r = Empf (D 99 'reject' 30) (S 6 0 0 'Weiterleitung (Google)' '' @{ Weiterleitung = 6 })
T 'Weiterleitung mit Fail: nur Info' (($r | ForEach-Object Stufe) -join ',') 'Info'
$r = Empf (D 99 'reject' 30) (S 50 50 50)
T 'alles sauber: keine Empfehlung' $r.Count 0
T 'none + 99 % + 20 Tage -> quarantine' ((Empf (D 99 'none' 20) $null).Text -match 'p=quarantine') $true
T 'none + 80 % -> noch nicht'    ((Empf (D 80 'none' 20) $null).Text -match 'mindestens 98') $true
T 'none + 99 % + 5 Tage -> noch nicht' ((Empf (D 99 'none' 5) $null).Text -match 'mindestens 98') $true
T 'quarantine + 99,5 % -> reject' ((Empf (D 99.5 'quarantine' 20) $null).Text -match 'p=reject') $true
$r = Empf (D 99.5 'quarantine' 20) (S 50 50 10 '' '' @{ NurSpf = 40 } '2026-11-17')
$p = ($r | Where-Object { $_.Text -match 'Policy ist' }).Text
T 'SPF-only hält reject zurück'  ($p -match 'Nächster Schritt') $false
T '... und sagt warum, mit Datum' ($p -match 'Vor dem nächsten Schritt.*17\.11\.2026') $true
$r = Empf (D 99.5 'none' 20) (S 50 50 10 '' '' @{ DkimGebrochen = 40 })
T 'gilt auch vor quarantine'     ((($r | Where-Object { $_.Text -match 'Policy ist' }).Text) -match 'Nächster Schritt') $false
T 'pct=50 -> historisch'        (@((Empf (D 99.5 'quarantine' 20 '50') $null) | Where-Object { $_.Text -match 'pct=50 ist nach RFC 9989 historisch' }).Count) 1
T 'pct=25 auch bei none'         (@((Empf (D 99 'none' 20 '25') $null) | Where-Object { $_.Text -match 'pct=25' }).Count) 1
T 'kein Teilrollout mehr empfohlen' (@((Empf (D 99 'none' 20) $null) | Where-Object { $_.Text -match 'pct=' }).Count) 0
function DT($pctPass, $policy, $tage) { $x = D $pctPass $policy $tage; $x | Add-Member Testing 'y'; $x }
T 'none -> quarantine; t=y'      ((Empf (D 99 'none' 20) $null).Text -match 'Nächster Schritt: p=quarantine; t=y') $true
T 'quarantine; t=y -> t entfernen' ((Empf (DT 98.5 'quarantine' 20) $null).Text -match 'Nächster Schritt: t=y entfernen, dann gilt p=quarantine') $true
T 'quarantine -> reject; t=y'    ((Empf (D 99.5 'quarantine' 20) $null).Text -match 'Nächster Schritt: p=reject; t=y') $true
T 'reject; t=y -> t entfernen'   ((Empf (DT 99.5 'reject' 20) $null).Text -match 'Nächster Schritt: t=y entfernen, dann gilt p=reject') $true
T 'reject ohne t: still'         (Empf (D 99.5 'reject' 20) $null).Count 0

Write-Output "`n######## rua-Ziele (RFC 9990) ########"
$dns = @{
    '_dmarc.contoso.com' = @('v=DMARC1; p=none; rua=mailto:dmarc@contoso.com,mailto:r@contoso.onmicrosoft.com,mailto:x@reports.example.net!10m')
    'contoso.com._report._dmarc.reports.example.net' = @('v=DMARC1;')
    '_dmarc.fabrikam.com' = @('v=spf1 -all', 'v=DMARC1; p=reject; rua=mailto:d@mail.fabrikam.com')
}
$res = { param($n) $dns[$n] }
$rf = @(Get-DmarcRuaFinding -Domains 'contoso.com', 'fabrikam.com', 'ohne.example' -Resolver $res)
T 'rua: nur das fehlende Ziel'   $rf.Count 1
T 'rua: Befund nennt Ziel und Eintrag' ($rf[0].Text -match 'fremde Domain \(contoso\.onmicrosoft\.com\).*Mailversand ist nicht betroffen.*contoso\.com\._report\._dmarc\.contoso\.onmicrosoft\.com') $true
T 'rua: Mittel, bei dir'         "$($rf[0].Stufe) $($rf[0].Ort)" 'Mittel bei dir'
$dns['contoso.com._report._dmarc.contoso.onmicrosoft.com'] = @('v=DMARC1')
T 'rua: mit Freigabe still'      @(Get-DmarcRuaFinding -Domains 'contoso.com' -Resolver $res).Count 0
$dns['contoso.com._report._dmarc.contoso.onmicrosoft.com'] = @('irgendwas')
T 'rua: Freigabe ohne v=DMARC1 zählt nicht' @(Get-DmarcRuaFinding -Domains 'contoso.com' -Resolver $res).Count 1

Write-Output "`n######## Felder RFC 9990 ########"
$x9990 = (Rep 'Example Mail' 'r-9990' '2026-11-01' '2026-11-02' @((Rec '192.0.2.1' 1 'pass' 'pass')) 'quarantine' '' ' xmlns="urn:ietf:params:xml:ns:dmarc-2.0"') -replace '<pct></pct>', '<np>reject</np><testing>y</testing><discovery_method>treewalk</discovery_method>'
$r9 = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml $x9990))
$d9 = @(Get-DmarcDomainSummary -Rows $r9)
T '9990: testing gelesen'        $d9[0].Testing 'y'
T '9990: np gelesen'             $d9[0].Np 'reject'
$h9 = New-DmarcHtmlReport -Domains $d9 -Sources @(Get-DmarcSources -Rows $r9) -Recommendations @() -Rows $r9 -Title 'T' -Origin 'T'
T '9990: Karte zeigt t=y und np' ($h9 -match 'p=quarantine; t=y \(Test\); np=reject') $true

Write-Output "`n######## HTML ########"
# Im XML maskiert, damit beim Leser wirklich der TEXT "<script>..." ankommt (roh wäre es ein Element).
$evil = Rep '&lt;script&gt;alert(1)&lt;/script&gt;' 'r-x' '2026-11-01' '2026-11-02' @((Rec '192.0.2.99' 1 'fail' 'fail'))
$er = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml $evil))
T 'Testeingabe: Script-Text kam an' $er[0].Reporter '<script>alert(1)</script>'
$html = New-DmarcHtmlReport -Domains @(Get-DmarcDomainSummary -Rows $er) -Sources @(Get-DmarcSources -Rows $er) -Recommendations @() -Rows $er -Title 'Test' -Origin 'Test'
T 'Fremddaten werden kodiert'    ($html -match '<script>alert') $false
T '... und stehen kodiert drin'  ($html -match '&lt;script&gt;alert') $true
T 'Domain-Karte vorhanden'       ($html -match 'contoso\.com') $true
$bd = @(Get-DmarcDomainSummary -Rows $bfr)
$bh = New-DmarcHtmlReport -Domains $bd -Sources $bfs -Recommendations @(Get-DmarcRecommendation -Domains $bd -Rows $bfr -Sources $bfs) -Rows $bfr -Title 'T' -Origin 'T'
$zid = ($bfs | Where-Object SourceIp -eq '192.0.2.20').Id
T 'auffällige Zeile hervorgehoben' ($bh -match "<tr id='$zid' class='hl'>") $true
T 'saubere Zeile nicht'          ($bh -match "<tr id='$(($bfs | Where-Object SourceIp -eq '192.0.2.24').Id)' class='hl'>") $false
T 'Empfehlung verlinkt Zeile'    ($bh -match "href='#$zid'") $true
T 'DKIM-Zelle: Signaturen mit +' ($bh -match "class='small dkim'>contoso\.com=pass \+ contoso\.com=fail<") $true
T 'Befund mit Anzahl im HTML'    ($bh -match 'kein DKIM, nur SPF: 4') $true
T 'Fazit steht vor den Zahlen'   (($bh.IndexOf('<h2>Fazit</h2>') -gt 0) -and ($bh.IndexOf('<h2>Fazit</h2>') -lt $bh.IndexOf('So liest du')) -and ($bh.IndexOf('So liest du') -lt $bh.IndexOf('<h2>Übersicht'))) $true
T 'Fazit: Zahl und beide Listen' ($bh -match "<b>contoso\.com</b> 1 von 22 Mails nicht bestanden\..*Bei dir zu tun:.*192\.0\.2\.20: 4 Mails ohne DKIM.*Zu klären:.*Nichts zu tun:</div><ul><li>8 Mails mit einer zus") $true
$sh = New-DmarcHtmlReport -Domains @(Get-DmarcDomainSummary -Rows $gut) -Sources @(Get-DmarcSources -Rows $gut) -Recommendations @() -Rows $gut -Title 'T' -Origin 'T'
T 'Fazit: alles gut'             ($sh -match 'Alle 15 gemeldeten Mails haben DMARC bestanden\..*Für dich ist nichts zu tun') $true
$ph = New-DmarcHtmlReport -Domains @(Get-DmarcDomainSummary -Rows ($paar + $gut)) -Sources @(Get-DmarcSources -Rows ($paar + $gut)) -Recommendations @(Empf (D 99 'reject' 30) ($paar + $gut)) -Rows ($paar + $gut) -Title 'T' -Origin 'T'
T 'mehrere Quellen aufklappbar verlinkt' ($ph -match "2 Quellen</summary><a class='small' href='#src-\d+'>192\.<wbr>0\.<wbr>2\.<wbr>\d</a><br>") $true
T 'Hinweis bricht lange Namen um' (($ph -match 'td\.hin\{overflow-wrap:anywhere\}') -and ($ph -match "<td class='hin'>")) $true
T 'Spalte Wo'                    ($ph -match "<td class='wo'>beim Empf") $true
T 'Lesehilfe vorhanden\'          ($bh -match 'So liest du den Bericht') $true
T 'keine externen Quellen'      ($html -match '(src|href)\s*=\s*["'']https?://') $false

Write-Output "`n######## Zweisprachig: Englisch ########"
# Kurz auf Englisch schalten: der englische Text muss da sein, der deutsche weg. Danach zurueck auf 'de'.
$script:ToolLanguage = 'en'
$enh = New-DmarcHtmlReport -Domains $bd -Sources $bfs -Recommendations @(Get-DmarcRecommendation -Domains $bd -Rows $bfr -Sources $bfs) -Rows $bfr -Title 'T' -Origin 'T'
T 'EN: Summary statt Fazit'      (($enh -match '<h2>Summary</h2>') -and ($enh -notmatch '<h2>Fazit</h2>')) $true
T 'EN: Legende englisch'         (($enh -match 'no DKIM, SPF only') -and ($enh -notmatch 'kein DKIM, nur SPF')) $true
T 'EN: Empfehlungen englisch'    (($enh -match '<h2>Recommendations</h2>') -and ($enh -notmatch '<h2>Empfehlungen</h2>')) $true
T 'EN: lang-Attribut en'         (($enh -match '<html lang="en">') -and ($enh -notmatch '<html lang="de">')) $true
$script:ToolLanguage = 'de'

Write-Output "`n######## Darstellung: Karte, Verlauf, Tabelle ########"
# Zwei Quellen mit verschiedenen DKIM-Kombinationen, Tage 11., 13. und 16.11. (12., 14., 15. ohne Report), eine Quarantäne.
$v1 = Rep 'Example Mail' 'r-v1' '2026-11-11' '2026-11-12' @((Rec '192.0.2.30' 5 'pass' 'pass' 'none' 'contoso.com' @('contoso.com=pass')))
$v2 = Rep 'Example Mail' 'r-v2' '2026-11-13' '2026-11-14' @((Rec '192.0.2.30' 2 'pass' 'pass' 'none' 'contoso.com' @('contoso.com=pass', 'contoso.com=fail')), (Rec '198.51.100.40' 3 'fail' 'fail' 'quarantine')) 'quarantine'
$v3 = Rep 'Example Mail' 'r-v3' '2026-11-16' '2026-11-17' @((Rec '192.0.2.30' 4 'pass' 'pass')) 'quarantine'
$vr = @(Get-DmarcRows -Reports @(@($v1, $v2, $v3) | ForEach-Object { ConvertFrom-DmarcXml -Xml $_ }))
$vd = @(Get-DmarcDomainSummary -Rows $vr)
$vh = New-DmarcHtmlReport -Domains $vd -Sources @(Get-DmarcSources -Rows $vr) -Recommendations @() -Rows $vr -Title 'T' -Origin 'T'
T 'Summe Quarantäne je Domain'   $vd[0].Quarantined 3
T 'Karte: ausgewertet, nicht "Mails · p="' (($vh -match '14 Mails ausgewertet') -and ($vh -notmatch 'Mails · p=')) $true
T 'Karte: Quarantäne hervorgehoben' ($vh -match "<span class='bad'>davon 3 in Quarantäne/abgewiesen</span>") $true
T 'Karte: Policy abgesetzt'      ($vh -match 'Policy: p=quarantine') $true
T 'Verlauf: Lücken je leerem Tag' ([regex]::Matches($vh, "class='leer'").Count) 3
T 'Verlauf: 6 Tage durchgehend'  ([regex]::Matches($vh, '<title>\d\d\.11\. ').Count) 9
T 'Verlauf: Beschriftung jeder 2. Tag' (([regex]::Matches($vh, "<span style='left:[\d.]+%'>(\d\d\.\d\d\.)<") | ForEach-Object { $_.Groups[1].Value }) -join ',') '11.11.,13.11.,15.11.'
T 'Verlauf: Maximum an der Achse, nicht in der Legende' (($vh -match "<span style='top:0'>5<") -and ($vh -notmatch 'Fail · Maximum')) $true
# Der ganze Zeitraum passt in die Breite: keine feste Breite, kein Rollen, letzter Tag im Bild,
# und bei 600 px Seitenbreite (mindestens 520 px für die Balken) stoßen die Daten nicht aneinander.
foreach ($n in 7, 30, 120, 400) {
    $ende = [datetime]'2026-12-12'
    $tage = @(0..($n - 1) | ForEach-Object { [pscustomobject]@{ Begin = $ende.AddDays(-$_); Count = 10; DmarcPass = $true } })
    $zh = New-DmarcHtmlReport -Domains $vd -Sources @() -Recommendations @() -Rows $tage -Title 'T' -Origin 'T'
    $teil = [regex]::Match($zh, "<h2>Verlauf je Tag</h2>.*?DMARC-Pass").Value
    $breite = [int][regex]::Match($teil, "viewBox='0 0 (\d+) 140'").Groups[1].Value
    $balken = @([regex]::Matches($teil, "<rect[^>]* x='([\d.]+)' y='[\d.]+' width='([\d.]+)'") | ForEach-Object { [double]$_.Groups[1].Value + [double]$_.Groups[2].Value })
    T "Verlauf $n Tage: ohne feste Breite, ohne Rollen" "$($teil -match '<svg[^>]* width=')/$($teil -match "class='wrap'")/$($teil -match "preserveAspectRatio='none'")" 'False/False/True'
    T "Verlauf $n Tage: alle Tage im Bild" "$(@([regex]::Matches($teil, '<title>[^<]* Pass<')).Count)/$($breite -gt 0 -and ($balken | Measure-Object -Maximum).Maximum -le $breite)/$($teil -match "<title>12\.12\.\d* 10 Pass")" "$n/True/True"
    $m = @([regex]::Matches($teil, "<span style='left:([\d.]+)%'>([^<]+)<"))
    $platz = if ($n * 22 -lt 520) { $n * 22 } else { 520 }
    $abstand = ([double]$m[1].Groups[1].Value - [double]$m[0].Groups[1].Value) / 100 * $platz
    T "Verlauf $n Tage: Daten stoßen nicht aneinander" "$($m.Count -ge 4)/$($abstand -ge $m[0].Groups[2].Value.Length * 6 + 4)" 'True/True'
    T "Verlauf $n Tage: Zeitraum ausgeschrieben" ($zh -match "$($ende.AddDays(1 - $n).ToString('dd.MM.yyyy')) bis 12\.12\.2026") $true
}
T 'DKIM: Kombinationen je Zeile' ($vh -match "class='small dkim'>contoso\.com=pass<br>contoso\.com=pass \+ contoso\.com=fail<") $true
T 'Auffällig vor Zeitraum'       ($vh -match '<th>Auffällig</th><th>Zeitraum</th>') $true
T 'Einzelheiten: Signaturen mit + wie in der Tabelle' (($vh -match '<li>[^<]*DKIM contoso\.com=pass \+ contoso\.com=fail') -and ($vh -notmatch '<li>[^<]*=pass; ')) $true
T 'Einzelheiten brechen um, statt die Tabelle zu verbreitern' ($vh -match 'tr\.det li,tr\.det p\{white-space:normal;overflow-wrap:anywhere\}') $true
T 'Einzelheiten-Kasten an sichtbare Breite gebunden' ($vh -match 'tr\.det details\{[^}]*max-width:min\(100%,calc\(100vw - 56px\)\);position:sticky;left:0\}') $true
# Ein langer Rückwärtsname (Exchange Online) darf die Tabelle nicht rechts über den Rand schieben.
$vs = @(Get-DmarcSources -Rows $vr); $vs[0].Ptr = 'mail-norwayeastazlp170130007.outbound.protection.outlook.com'
$vh2 = New-DmarcHtmlReport -Domains $vd -Sources $vs -Recommendations @() -Rows $vr -Title 'T' -Origin 'T'
T 'Quelle: Hostname bricht nach Punkten um' ($vh2 -match "<span class='mut'>mail-norwayeastazlp170130007\.<wbr>outbound\.<wbr>protection\.<wbr>outlook\.<wbr>com</span>") $true
T 'Quelle: IP bricht nach Punkten um' ($vh2 -match '<td>192\.<wbr>0\.<wbr>2\.<wbr>30<br>') $true
T 'Tabelle: schmaler unter 1100 px' ($vh -match '@media \(max-width:1100px\)\{table\{font-size:13px\}') $true

Write-Output "`n######## Einzelheiten: wohin, Grund, Selektor ########"
function RecVoll($ip, $count, $dkim, $spf, $to = '', $reason = '', $sel = 'selector1', $auth = $true) {
    $dk = if ($auth) { "<dkim><domain>contoso.com</domain><selector>$sel</selector><result>$dkim</result></dkim>" } else { '' }
    $id = '<header_from>contoso.com</header_from>' + $(if ($to) { "<envelope_to>$to</envelope_to>" })
    $rs = if ($reason) { "<reason><type>$reason</type><comment>per Liste</comment></reason>" } else { '' }
@"
  <record><row><source_ip>$ip</source_ip><count>$count</count>
    <policy_evaluated><disposition>none</disposition><dkim>$dkim</dkim><spf>$spf</spf>$rs</policy_evaluated></row>
    <identifiers>$id</identifiers>
    <auth_results>$dk<spf><domain>contoso.com</domain><result>$spf</result></spf></auth_results>
  </record>
"@
}
$ev = Rep 'google.com' 'r-ev' '2026-11-16' '2026-11-17' @(
    (RecVoll '192.0.2.30' 3 'fail' 'pass' 'fabrikam.com' '' 'selector1' $false),
    (RecVoll '192.0.2.31' 2 'fail' 'fail' '' 'mailing_list'),
    (RecVoll '192.0.2.32' 4 'pass' 'pass' '' '' 's2'))
$evr = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml $ev))
$z30 = $evr | Where-Object SourceIp -eq '192.0.2.30'
T 'envelope_to gelesen'          $z30.EnvelopeTo 'fabrikam.com'
T 'Grund gelesen'                ($evr | Where-Object SourceIp -eq '192.0.2.31').Reason 'mailing_list: per Liste'
T 'Selektor gelesen'             ($evr | Where-Object SourceIp -eq '192.0.2.32').DkimSelector 'contoso.com:s2'
T 'Grund mailing_list -> Weiterleitung' (Get-DmarcRowFinding ($evr | Where-Object SourceIp -eq '192.0.2.31')) 'Weiterleitung'
T 'ohne Grund bleibt es NurSpf'  (Get-DmarcRowFinding $z30) 'NurSpf'
$evs = @(Get-DmarcSources -Rows $evr)
$eh = New-DmarcHtmlReport -Domains @(Get-DmarcDomainSummary -Rows $evr) -Sources $evs -Recommendations @() -Rows $evr -Title 'T' -Origin 'T'
T 'Einzelheiten unter der Quelle' ($eh -match "Einzelheiten \(1 Datens") $true
T 'Einzelheiten nennen Ziel'     ($eh -match '16\.11\.2026 &#183; google\.com &#183; 3 Mails &#183; kein DKIM, nur SPF &#183; an fabrikam\.com') $true
T 'ohne Signatur benannt'        ($eh -match 'DKIM: keine Signatur') $true
T 'saubere Quelle ohne Einzelheiten' (($eh -split "<tr id='").Where({ $_ -like "$(($evs | Where-Object SourceIp -eq '192.0.2.32').Id)'*" })[0] -match "class='det'") $false

Write-Output "`n######## Microsoft 365 über Adressbereiche ########"
T 'IPv4 im Netz'                 (Test-IpInCidr '40.92.17.3' '40.92.0.0/15') $true
T 'IPv4 knapp daneben'           (Test-IpInCidr '40.94.0.1' '40.92.0.0/15') $false
T 'IPv6 im Netz'                 (Test-IpInCidr '2a01:111:f403:c201::6' '2a01:111:f400::/48') $false
T 'IPv6 im /40'                  (Test-IpInCidr '2a01:111:f403:c201::6' '2a01:111:f400::/40') $true
T 'Familie gemischt'             (Test-IpInCidr '40.92.1.1' '2a01:111:f400::/48') $false
T 'Unsinn wirft nicht'           (Test-IpInCidr 'kaputt' '40.92.0.0/15') $false
T 'ganze Liste'                  (Test-Microsoft365Ip '52.101.65.132' @('40.92.0.0/15', '52.100.0.0/14')) $true

Write-Output "`n######## Message Trace: Kandidaten ########"
# Die Postfach-Domains eines Anbieters stehen nur in der Zuordnung des Skripts.
$google = @(Get-ReporterTargets 'google.com')
T 'Melder Google: Postfach-Domains statt der eigenen' "$($google.Count -gt 0)/$($google -contains 'google.com')/$(@($google | Where-Object { $_ -notmatch '^[a-z0-9-]+(\.[a-z0-9-]+)+$' }).Count)" 'True/False/0'
T 'Enterprise Outlook offen'     ($null -eq (Get-ReporterTargets 'Enterprise Outlook')) $true
T 'Domain als Melder'            ((Get-ReporterTargets 'mail.example') -join ',') 'mail.example'
$tr = @(
    [pscustomobject]@{ Received = [datetime]'2026-11-16T10:00:00'; SenderAddress = 'a@contoso.com'; RecipientAddress = 'x@kunde.example'; Subject = 'alt'; Status = 'Delivered' },
    [pscustomobject]@{ Received = [datetime]'2026-11-16T09:00:00'; SenderAddress = 'b@contoso.com'; RecipientAddress = 'y@fabrikam.com'; Subject = 'passt'; Status = 'Delivered' },
    [pscustomobject]@{ Received = [datetime]'2026-11-16T11:00:00'; SenderAddress = 'c@contoso.com'; RecipientAddress = 'z@sub.fabrikam.com.evil.example'; Subject = 'falle'; Status = 'Delivered' })
$k = @(Select-TraceCandidates -Trace $tr -Targets @('fabrikam.com'))
T 'passende zuerst'              $k[0].Subject 'passt'
T 'fabrikam.com.evil passt nicht'   ($k | Where-Object Subject -eq 'falle').Passt $false
T 'Grenze greift'                @(Select-TraceCandidates -Trace $tr -Targets @() -Max 2).Count 2
$nie = [pscustomobject]@{ Received = [datetime]'2026-11-16T12:00:00'; SenderAddress = 'd@contoso.com'; RecipientAddress = 'w@fabrikam.com'; Subject = 'abgelehnt'; Status = 'Failed' }
T 'nie zugestellt passt nicht'   (@(Select-TraceCandidates -Trace @($nie) -Targets @('fabrikam.com'))[0].Passt) $false
# HtmlEncode schreibt · als &#183; (Zeichen 160-255 werden kodiert).
# Abfrage ohne Exchange: Get-MessageTraceV2 als Attrappe, die mitschreibt.
$script:abgefragt = @()
function Get-MessageTraceV2 { param($SenderAddress, $StartDate, $EndDate, $ResultSize, $ErrorAction)
    $script:abgefragt += "$SenderAddress|$($StartDate.ToString('yyyy-MM-dd'))|$($EndDate.ToString('yyyy-MM-dd'))"; $tr }
$tc = Get-TraceCandidates -Sources $evs -Rows $evr -Now ([datetime]'2026-11-20')
$id30 = ($evs | Where-Object SourceIp -eq '192.0.2.30').Id
T 'Abfrage Absender und Tag'     ($script:abgefragt -join ';') '*@contoso.com|2026-11-16|2026-11-17'
T 'Kandidaten je Quelle'         $tc[$id30].Mails[0].Subject 'passt'
T 'eingrenzbar über envelope_to' $tc[$id30].Eingrenzbar $true
T 'Weiterleitung ohne Abfrage'   $tc.ContainsKey(($evs | Where-Object SourceIp -eq '192.0.2.31').Id) $false
T 'saubere Quelle ohne Abfrage'  $tc.ContainsKey(($evs | Where-Object SourceIp -eq '192.0.2.32').Id) $false
$th = New-DmarcHtmlReport -Domains @(Get-DmarcDomainSummary -Rows $evr) -Sources $evs -Recommendations @() -Rows $evr -Title 'T' -Origin 'T' -Trace $tc
T 'Trace im HTML'                ($th -match 'Message Trace an diesen Tagen: 3 Mails von @contoso\.com, davon 1 an') $true
T 'Trace-Zeile mit Betreff'      ($th -match 'b@contoso\.com → y@fabrikam\.com &#183; Betreff: passt') $true

Write-Output "`n######## Message Trace: Abgleich je Ursache ########"
$heute = [datetime]'2026-11-20'
function Ab($r, $mails = @(), $max = 40) {
    $script:abgefragt = @(); $script:antwort = $mails
    $q = @(Get-DmarcSources -Rows @($r))
    $null = Get-TraceCandidates -Sources $q -Rows @($r) -Now $heute -MaxAbfragen $max 3>$null
    @(Get-DmarcCauses -Rows @($r) -Sources $q) }
function Get-MessageTraceV2 { param($SenderAddress, $StartDate, $EndDate, $ResultSize, $ErrorAction)
    $script:abgefragt += "$SenderAddress|$($StartDate.ToString('yyyy-MM-dd'))"
    if ($script:antwort -is [string]) { throw $script:antwort }
    $script:antwort }
$treffer = [pscustomobject]@{ Received = [datetime]'2026-11-16T09:00:00'; SenderAddress = 'b@contoso.com'; RecipientAddress = 'y@fabrikam.com'; Subject = 's'; Status = 'Delivered' }
$intern = [pscustomobject]@{ Received = [datetime]'2026-11-16T09:00:00'; SenderAddress = 'b@contoso.com'; RecipientAddress = 'chef@contoso.com'; Subject = 's'; Status = 'Delivered' }
function St($u) { @($u | ForEach-Object { Get-TraceVerdict $_.Rows }) }
$u = Ab (Z 3 $false $false '' 'fabrikam.com') @($treffer)
$x = Z 3 $false $false ''; $x.Reporter = 'google.com'
$an = [pscustomobject]@{ Received = [datetime]'2026-11-16T09:00:00'; SenderAddress = 'b@contoso.com'; RecipientAddress = "y@$($google[0])"; Subject = 's'; Status = 'Delivered' }
T 'Melder Google ohne Empfängerdomain: über die Zuordnung gefunden' ((St (Ab $x @($an))).Status) 'Gefunden'
T 'im Trace: gefunden'           ((St $u).Titel) 'Passende Mail im eigenen Message Trace (3 gemeldete Mails)'
$u = Ab (Z 3 $false $false '' 'fabrikam.com') @()
T 'nicht im Trace: nicht gefunden' ((St $u).Status) 'NichtGefunden'
T 'nicht gefunden ist kein Beweis' ((St $u).Text -match 'kein Beweis für eine Fälschung') $true
$html = New-DmarcHtmlReport -Domains @(D 0 'reject' 30) -Sources @() -Recommendations $u -Rows @(Z 3 $false $false '' 'fabrikam.com') -Title 'T' -Origin 'T'
T 'Abgleich steht im Bericht'    ($html -match "class='small trace'><b>Nicht im eigenen Message Trace gefunden \(3 gemeldete Mails\):") $true
$frage = 'Ging an diesem Tag eine Mail dorthin'
$ohne = @(Get-DmarcCauses -Rows @(Z 1 $false $false 'contoso.com=fail' 'fabrikam.com') -Sources @()); $mit = Ab (Z 1 $false $false 'contoso.com=fail' 'fabrikam.com') @($treffer)
$h = @($ohne, $mit | ForEach-Object { New-DmarcHtmlReport -Domains @(D 0 'reject' 30) -Sources @() -Recommendations $_ -Rows @(Z 1 $false $false '' 'fabrikam.com') -Title 'T' -Origin 'T' })
T 'Frage nach der Mail nur ohne Abgleich' "$($h[0] -match $frage)/$($h[1] -match $frage)" 'True/False'
$u = Ab (Z 3 $false $false '' 'fabrikam.com' '2026-08-01') @($treffer)
T 'älter als 90 Tage: nicht prüfbar, keine Abfrage' "$((St $u).Status)/$((St $u).Text -match '90 Tage')/$($script:abgefragt.Count)" 'NichtPruefbar/True/0'
$u = Ab (Z 3 $false $false '' 'fabrikam.com') 'Drosselung'
T 'Abfrage gescheitert: nicht prüfbar' ((St $u).Status) 'NichtPruefbar'
$u = Ab (Z 3 $false $false '' 'fabrikam.com') @(1..5000 | ForEach-Object { $intern })
T 'unvollständige Abfrage: nicht prüfbar' ((St $u).Status) 'NichtPruefbar'
$u = Ab (Z 3 $false $false '' 'contoso.com') @($intern)
T 'eigene Domain als Empfänger: nicht prüfbar' ((St $u).Status) 'NichtPruefbar'
$x = Z 3 $false $false ''; $x.Reporter = 'Enterprise Outlook'
$u = Ab $x @($treffer)
T 'Empfänger unbekannt: nicht prüfbar' "$((St $u).Status)/$((St $u).Text -match 'keine Empfängerdomain')" 'NichtPruefbar/True'
$x = Z 3 $false $false '' 'fabrikam.com'; $x.Begin = [datetime]'2026-11-16T08:00:00'; $x.End = [datetime]'2026-11-17T08:00:00'; $x.HeaderFrom = 'news.contoso.com'
$u = Ab $x @()
T 'fragt alle Tage des Reports und die Absenderdomain' ($script:abgefragt -join ';') '*@news.contoso.com|2026-11-16;*@news.contoso.com|2026-11-17'
$u = Ab $x @() 1
T 'Grenze erreicht: nicht prüfbar' ((St $u).Status) 'NichtPruefbar'
T 'ohne Abgleich keine Aussage'  @(St @(Get-DmarcCauses -Rows @(Z 3 $false $false '') -Sources @())).Count 0
Remove-Item Function:\Get-MessageTraceV2

Write-Output "`n######## Subdomain-Policy ########"
function Sub($p, $sp, $dom = 'contoso.com', $np = '') { $x = D 99.5 $p 20; $x.Domain = $dom; $x | Add-Member SubPolicy $sp; if ($np) { $x | Add-Member Np $np }; $x }
function Lu($d) { @(Get-DmarcRecommendation -Domains @($d) -Rows @() -Sources @() | Where-Object { $_.Kurz -match 'aber sp=' }) }
function LuNp($d) { @(Get-DmarcRecommendation -Domains @($d) -Rows @() -Sources @() | Where-Object { $_.Kurz -match 'aber np' }) }
T 'reject mit sp=none: Lücke'    (Lu (Sub 'reject' 'none')).Stufe 'Mittel'
T 'reject mit sp=quarantine: Lücke' (Lu (Sub 'reject' 'quarantine')).Kurz 'Lücke bei Subdomains: p=reject, aber sp=quarantine'
T 'sp-Lücke nennt konkreten DNS-Schritt' (($r0 = (Lu (Sub 'reject' 'quarantine')).Schritt) -match '_dmarc\.contoso\.com' -and $r0 -match 'sp=quarantine entfernen') $true
T 'ohne sp gilt p: keine Lücke'  (Lu (Sub 'reject' '')).Count 0
T 'sp=reject: keine Lücke'       (Lu (Sub 'reject' 'reject')).Count 0
T 'sp strenger als p: keine Lücke' (Lu (Sub 'none' 'reject')).Count 0
T 'sp einer Subdomain ist wirkungslos' ((Lu @((Sub 'reject' 'reject'), (Sub 'reject' 'none' 'news.contoso.com'))).Count) 0
T 'np=none trotz sp=reject: np-Lücke' ((LuNp (Sub 'reject' 'reject' 'contoso.com' 'none')).Text -match 'np=none') $true
T 'np-Lücke nennt konkreten DNS-Schritt' ((LuNp (Sub 'reject' 'reject' 'contoso.com' 'none')).Schritt -match 'np=reject ergänzen') $true
T 'np fehlt erbt sp=none: np-Lücke' ((LuNp (Sub 'reject' 'none')).Text -match 'np fehlt, erbt sp=none') $true
T 'np=reject: keine np-Lücke'    (LuNp (Sub 'reject' 'none' 'contoso.com' 'reject')).Count 0
T 'np+sp fehlen, erbt p: keine np-Lücke' (LuNp (Sub 'reject' '')).Count 0
T 'np-Lücke auch unter schwachem p nicht erzwungen' (LuNp (Sub 'none' 'reject')).Count 0
$spx = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml ((Rep 'google.com' 'r-sp' '2026-11-16' '2026-11-17' @((Rec '192.0.2.40' 1 'pass' 'pass'))) -replace '<sp>[^<]*</sp>', '' -replace '</p>', '</p><sp>none</sp>')))
T 'sp kommt aus dem Report an'   (Get-DmarcDomainSummary -Rows $spx).SubPolicy 'none'
$akx = @(Get-DmarcRows -Reports @(ConvertFrom-DmarcXml -Xml ((Rep 'google.com' 'r-ak' '2026-11-16' '2026-11-17' @((Rec '192.0.2.41' 1 'pass' 'pass'))) -replace '<adkim>r</adkim>', '<adkim>s</adkim>')))
T 'adkim kommt aus dem Report an (Alignment)' (Get-DmarcDomainSummary -Rows $akx).Adkim 's'

Write-Output "`n######## Graph-Seiten: unsortiert, ältere nur überspringen ########"
# Attrappe für Invoke-Graph: zwei Seiten, die Daten NICHT absteigend sortiert (Gruppen-Unterhaltungen
# kommen von Graph nicht verlässlich nach Datum sortiert).
$script:Seiten = @{
    'p1' = [pscustomobject]@{ value = @([pscustomobject]@{ id = 'a'; d = '2026-11-19T10:00:00Z' }, [pscustomobject]@{ id = 'alt'; d = '2026-09-01T10:00:00Z' }); '@odata.nextLink' = 'p2' }
    'p2' = [pscustomobject]@{ value = @([pscustomobject]@{ id = 'b'; d = '2026-11-18T10:00:00Z' }) }
}
function Invoke-Graph { param($Uri, $Token) $script:Seiten[$Uri] }
$ids = @(Get-GraphPages -Uri 'p1' -Token 'x' -SkipBefore ([datetime]'2026-10-20') -DateField 'd' | ForEach-Object id)
T 'nach älterem Eintrag weiterlesen' ($ids -join ',') 'a,b'

Write-Output "`n######## Anmeldung: PKCE ########"
# Testvektor aus RFC 7636, Anhang B
T 'S256-Challenge nach RFC 7636' (Get-PkceChallenge 'dBjftJeZ4CVP-mB92K27uhbUJU1p1r_wW1gFWFOEjXk') 'E9Melhoa2OwvFrEMTJguCHaoeK1t8URWbuGJSstw-cM'
$v1 = New-PkceVerifier; $v2 = New-PkceVerifier
T 'Verifier: 43 Zeichen base64url' ($v1 -cmatch '^[A-Za-z0-9_-]{43}$') $true
T 'Verifier: jedes Mal neu'        ($v1 -ne $v2) $true

Write-Output "`n######## Anmeldung: Rückkehr auf den lokalen Port ########"
T 'Code wird gelesen (URL-kodiert)' (ConvertFrom-AuthRedirect 'GET /?code=0.Ab%2Bc%3D&state=s1&session_state=x HTTP/1.1' -ExpectedState 's1') '0.Ab+c='
T 'favicon wird übergangen'         ($null -eq (ConvertFrom-AuthRedirect 'GET /favicon.ico HTTP/1.1' -ExpectedState 's1')) $true
T 'leere Verbindung wird übergangen' ($null -eq (ConvertFrom-AuthRedirect $null -ExpectedState 's1')) $true
T 'falscher state wirft'            (Werfen { ConvertFrom-AuthRedirect 'GET /?code=abc&state=fremd HTTP/1.1' -ExpectedState 's1' }) $true
T 'fehlender state wirft'           (Werfen { ConvertFrom-AuthRedirect 'GET /?code=abc HTTP/1.1' -ExpectedState 's1' }) $true
$m = try { ConvertFrom-AuthRedirect 'GET /?error=access_denied&error_description=AADSTS65004%3A+User+declined&state=s1 HTTP/1.1' -ExpectedState 's1'; 'kein Fehler' } catch { "$_" }
T 'access_denied: verständliche Meldung' ($m -match '^Anmeldung abgelehnt oder abgebrochen \(access_denied\): AADSTS65004: User declined') $true

Write-Output "`n######## Anmeldung: Weg zum Token ########"
function Get-GraphTokenBrowser    { param($Scope, $Tenant) "browser:$Scope@$Tenant" }
function Get-GraphTokenDeviceCode { param($Scope, $Tenant) "device:$Scope@$Tenant" }
T 'Standard: Browser'          (Get-GraphAccessToken -Scope 'Group.Read.All' -Tenant 't') 'browser:Group.Read.All@t'
T '-UseDeviceCode: Gerätecode' (Get-GraphAccessToken -Scope 'Mail.Read.Shared' -Tenant 't' -UseDeviceCode) 'device:Mail.Read.Shared@t'
T '-AccessToken gewinnt'       (Get-GraphAccessToken -Scope 'x' -AccessToken 'tok' -UseDeviceCode) 'tok'
# Den echten Browser-Weg wiederherstellen - er wird unten selbst geprüft.
Invoke-Expression $ast.FindAll({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq 'Get-GraphTokenBrowser' }, $false)[0].Extent.Text
$pAst = $ast.ParamBlock.Parameters | Where-Object { $_.Name.VariablePath.UserPath -eq 'UseDeviceCode' }
$sets = @($pAst.Attributes | ForEach-Object { $_.NamedArguments | Where-Object ArgumentName -eq 'ParameterSetName' | ForEach-Object { $_.Argument.Value } }) | Sort-Object
T '-UseDeviceCode bei Gruppe und Postfach' ($sets -join ',') 'Group,Mailbox'
function Umgebende-Funktion($a) {
    for ($p = $a.Parent; $p; $p = $p.Parent) { if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $p.Name } }
    ''
}
$wege = @($ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -match '^Get-GraphToken(Browser|DeviceCode)$' }, $true))
T 'Anmeldewege nur aus Get-GraphAccessToken aufgerufen' (@($wege | Where-Object { (Umgebende-Funktion $_) -ne 'Get-GraphAccessToken' }).Count) 0
T 'beide Anmeldewege angeschlossen' $wege.Count 2
$ablauf = @($ast.FindAll({ $args[0] -is [System.Management.Automation.Language.CommandAst] -and $args[0].GetCommandName() -eq 'Get-GraphAccessToken' }, $true) |
            Where-Object { $_.Extent.Text -match '-UseDeviceCode:\$UseDeviceCode' -and $_.Extent.Text -match '-AccessToken \$AccessToken' })
T 'Gruppe und Postfach reichen Token/-UseDeviceCode durch' $ablauf.Count 2

Write-Output "`n######## Anmeldung: lokaler Port, ohne echten Browser ########"
# Start-Process wird ersetzt: statt eines Browsers schickt ein Hintergrund-Runspace erst eine fremde
# Anfrage, dann die Rückkehr mit Code und state an die redirect_uri aus der Anmelde-URL.
$script:gesehen = $null; $script:tokenBody = $null
function Start-Process {
    param($FilePath)
    $script:gesehen = $FilePath
    $qs = @{}; foreach ($p in ($FilePath -split '\?', 2)[1] -split '&') { $k, $v = $p -split '=', 2; $qs[$k] = [uri]::UnescapeDataString($v) }
    $ps = [powershell]::Create()
    [void]$ps.AddScript({
        param($port, $state)
        foreach ($pfad in '/favicon.ico', "/?code=testcode&state=$state") {
            $c = New-Object Net.Sockets.TcpClient('127.0.0.1', $port)
            $s = $c.GetStream(); $b = [Text.Encoding]::ASCII.GetBytes("GET $pfad HTTP/1.1`r`nHost: localhost`r`n`r`n")
            $s.Write($b, 0, $b.Length); (New-Object IO.StreamReader($s)).ReadToEnd() | Out-Null; $c.Close()
        }
    }).AddArgument(([uri]$qs['redirect_uri']).Port).AddArgument($qs['state'])
    $script:rs = $ps; $script:rsHandle = $ps.BeginInvoke()
}
function Invoke-RestMethod { param($Method, $Uri, $Body) $script:tokenBody = $Body; [pscustomobject]@{ access_token = "at:$($Body.code)" } }
$tok = Get-GraphTokenBrowser -Scope 'Group.Read.All' -Tenant 'contoso.com' -TimeoutSeconds 20 6>$null
if ($script:rs) { $script:rs.EndInvoke($script:rsHandle) | Out-Null; $script:rs.Dispose() }
T 'Token aus dem Code'                $tok 'at:testcode'
T 'redirect_uri ist localhost:Port'   ($script:tokenBody.redirect_uri -match '^http://localhost:\d+/$') $true
T 'Anmelde-URL: S256'                 ($script:gesehen -match 'code_challenge_method=S256') $true
$ch = [regex]::Match($script:gesehen, 'code_challenge=([^&]+)').Groups[1].Value
T 'Verifier passt zur Challenge'      (Get-PkceChallenge $script:tokenBody.code_verifier) $ch
T 'Tenant in der URL'                 ($script:gesehen -match '^https://login\.microsoftonline\.com/contoso\.com/oauth2/v2\.0/authorize\?') $true
$port = ([uri]$script:tokenBody.redirect_uri).Port
$frei = $true; try { $c = New-Object Net.Sockets.TcpClient('127.0.0.1', $port); $c.Close(); $frei = $false } catch { }
T 'Port danach wieder geschlossen'    $frei $true
function Start-Process { param($FilePath) }   # niemand kommt zurück
$m = try { Get-GraphTokenBrowser -Scope 'x' -TimeoutSeconds 1 6>$null; 'kein Fehler' } catch { "$_" }
T 'Frist: Hinweis auf -UseDeviceCode' ($m -match 'Keine Anmeldung im Browser.*-UseDeviceCode') $true
Remove-Item Function:\Start-Process, Function:\Invoke-RestMethod

Write-Output "`n######## Fortschrittsanzeige ########"
& {
    $script:prog = New-Object Collections.ArrayList
    function Write-Progress { param($Activity, $Status, $PercentComplete, [switch]$Completed) [void]$script:prog.Add([pscustomobject]@{ A = $Activity; S = $Status; C = [bool]$Completed }) }
    Show-Progress -Activity 'x' -Status 'a' -Force
    Show-Progress -Activity 'x' -Status 'b'            # sofort danach: gedrosselt
    Show-Progress -Activity 'x' -Completed
    T 'Force zeigt, Drossel schluckt, Completed schließt' (($script:prog | ForEach-Object { "$($_.S)$(if ($_.C) { '|fertig' })" }) -join ',') 'a,|fertig'
    function Write-Progress { throw 'kein Host' }
    T 'Host ohne Write-Progress bricht nicht ab' (Werfen { Show-Progress -Activity 'x' -Force }) $false

    $script:prog.Clear()
    function Write-Progress { param($Activity, $Status, $PercentComplete, [switch]$Completed) [void]$script:prog.Add([pscustomobject]@{ A = $Activity; S = $Status; C = [bool]$Completed }) }
    function Write-Host { }
    function Get-GraphPages { param($Uri, $Token) @{ id = 'm1' }, @{ id = 'm2' } }
    function Invoke-Graph { param($Uri, $Token) @{ value = @(@{ name = 'r.xml'; contentBytes = 'eA==' }) } }
    $mb = @(Get-MailboxReportAttachments -Mailbox 'dmarc@contoso.com' -Token 't' -Since (Get-Date))
    T 'Postfach: Anhänge trotz Fortschritt'     $mb.Count 2
    T 'Postfach: Fortschritt beginnt und endet' ((@($script:prog | Where-Object A -eq 'Postfach lesen').Count -ge 2) -and $script:prog[-1].C) $true

    $script:prog.Clear()
    function Invoke-Graph { param($Uri, $Token)
        if ($Uri -match 'groups\?') { @{ value = @(@{ id = 'g1'; displayName = 'Admin' }) } }
        else { @{ value = @(@{ name = 'r.xml'; contentBytes = 'eA==' }) } } }
    function Get-GraphPages { param($Uri, $Token)
        if ($Uri -match '/threads\?') { @{ id = 't1' }, @{ id = 't2' } } else { @{ id = 'p1'; hasAttachments = $true } } }
    $gr = @(Get-GroupReportAttachments -Group 'dmarc@contoso.com' -Token 't' -Since (Get-Date).AddDays(-1))
    T 'Gruppe: Anhänge trotz Fortschritt'     $gr.Count 2
    T 'Gruppe: Fortschritt beginnt und endet' ((@($script:prog | Where-Object A -eq 'Gruppenpostfach lesen').Count -ge 2) -and $script:prog[-1].C) $true

    # Datumsfilter beim Server über /conversations (Learn: $filter unterstützt); abgelehnt oder leer -> alle Threads.
    $script:uris = New-Object Collections.ArrayList
    $voll = '/groups/[^/]+/threads\?'
    function Get-GraphPages { param($Uri, $Token) [void]$script:uris.Add($Uri)
        if ($Uri -match '/conversations\?') { @{ id = 'c1' } }
        elseif ($Uri -match '/threads\?') { @{ id = 't1' }, @{ id = 't2' } } else { @{ id = 'p1'; hasAttachments = $true } } }
    $gr = @(Get-GroupReportAttachments -Group 'dmarc@contoso.com' -Token 't' -Since (Get-Date).AddDays(-1))
    $cu = @($script:uris | Where-Object { $_ -match '/conversations\?' })
    T 'Gruppe: Filter auf conversations' ($cu.Count -eq 1 -and $cu[0] -match 'filter=lastDeliveredDateTime ge \d{4}-\d\d-\d\dT\d\d:\d\d:\d\dZ') $true
    T 'Gruppe: Threads je Unterhaltung, keine Gesamtliste' "$($gr.Count) $(@($script:uris | Where-Object { $_ -match '/conversations/c1/threads\?' }).Count) $(@($script:uris | Where-Object { $_ -match $voll }).Count)" '2 1 0'
    $script:uris.Clear()
    function Get-GraphPages { param($Uri, $Token) [void]$script:uris.Add($Uri)
        if ($Uri -match 'filter=') { throw 'Invalid filter clause' }
        if ($Uri -match '/threads\?') { @{ id = 't1' }, @{ id = 't2' } } else { @{ id = 'p1'; hasAttachments = $true } } }
    $gr = @(Get-GroupReportAttachments -Group 'dmarc@contoso.com' -Token 't' -Since (Get-Date).AddDays(-1))
    T 'Gruppe: Filter abgelehnt -> alle holen' "$($gr.Count) $(@($script:uris | Where-Object { $_ -match $voll }).Count)" '2 1'
    $script:uris.Clear()
    function Get-GraphPages { param($Uri, $Token) [void]$script:uris.Add($Uri)
        if ($Uri -match 'filter=') { return }
        if ($Uri -match '/threads\?') { @{ id = 't1' }, @{ id = 't2' } } else { @{ id = 'p1'; hasAttachments = $true } } }
    $gr = @(Get-GroupReportAttachments -Group 'dmarc@contoso.com' -Token 't' -Since (Get-Date).AddDays(-1))
    T 'Gruppe: Filter leer -> zur Sicherheit alle holen' "$($gr.Count) $(@($script:uris | Where-Object { $_ -match $voll }).Count)" '2 1'
}

Write-Output "`n######## Rückwärtsnamen parallel ########"
$script:PtrCache = @{ '192.0.2.1' = 'schon.da.example' }
$ips = @('192.0.2.1') + @(2..9 | ForEach-Object { "192.0.2.$_" })
$sw = [Diagnostics.Stopwatch]::StartNew()
Resolve-PtrBatch -Ips $ips -Resolver { param($ip) Start-Sleep -Milliseconds 800; if ($ip -eq '192.0.2.9') { throw 'kaputt' }; "h-$ip.example" }
$dauer = $sw.Elapsed.TotalSeconds
T 'PTR: jede IP im Cache'          (@($ips | Where-Object { $script:PtrCache.ContainsKey($_) }).Count) 9
T 'PTR: Ergebnis zur richtigen IP' $script:PtrCache['192.0.2.5'] 'h-192.0.2.5.example'
T 'PTR: Cache wird nicht neu gefragt' $script:PtrCache['192.0.2.1'] 'schon.da.example'
T 'PTR: Fehler ergibt leeren Namen' $script:PtrCache['192.0.2.9'] ''
T 'PTR: parallel (8 x 0,8 s in unter 3 s)' ($dauer -lt 3) $true

Write-Output "`n######## Ganzer Lauf gegen einen Ordner ########"
$tmp = Join-Path $env:TEMP ('dmarc-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $tmp | Out-Null
# Fuer die deutschen Erwartungen unten eine auf 'de' gepinnte Kopie des Skripts erzeugen, damit sie
# unabhaengig von der Anzeigesprache greifen (mit Guard: die Sprachzeile muss da sein).
$quelltext = [IO.File]::ReadAllText($skript)
$marke = "`$script:ToolLanguage = `$(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })"
if (-not $quelltext.Contains($marke)) { throw 'Sprachzeile zum Pinnen nicht gefunden - Test anpassen.' }
$skriptDe = Join-Path $tmp 'kopie-de.ps1'
[IO.File]::WriteAllText($skriptDe, $quelltext.Replace($marke, "`$script:ToolLanguage = 'de'"), (New-Object Text.UTF8Encoding $true))
try {
    $heute = (Get-Date).ToUniversalTime().Date
    $neu = Rep 'Example Mail' 'r-neu' $heute.AddDays(-2).ToString('s') $heute.AddDays(-1).ToString('s') @((Rec '192.0.2.10' 10 'pass' 'pass'), (Rec '198.51.100.7' 2 'fail' 'fail'))
    $alt = Rep 'Example Mail' 'r-alt' $heute.AddDays(-90).ToString('s') $heute.AddDays(-89).ToString('s') @((Rec '192.0.2.10' 1000 'pass' 'pass'))
    [IO.File]::WriteAllBytes((Join-Path $tmp 'neu.xml.gz'), (GzBytes $neu))
    [IO.File]::WriteAllText((Join-Path $tmp 'alt.xml'), $alt)
    [IO.File]::WriteAllBytes((Join-Path $tmp 'kaputt.zip'), [byte[]](0x50, 0x4B, 0x03, 0x04, 0x00))
    $out = Join-Path $tmp 'neu\unter\bericht.html'   # Zielordner gibt es noch nicht
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $skriptDe -Path $tmp -Days 30 -OutputPath $out -NoReverseDns -NoMicrosoftRanges -NoRuaCheck *> $null
    T 'Exitcode 0'                 $LASTEXITCODE 0
    T 'HTML geschrieben'           (Test-Path $out) $true
    $csv = @(Import-Csv ([IO.Path]::ChangeExtension($out, '.csv')) -Delimiter ';')
    T 'nur Reports im Zeitraum (2 Zeilen, nicht 3)' $csv.Count 2
    T 'CSV hat Befund je Zeile'    (($csv | Where-Object SourceIp -eq '198.51.100.7').Auffaellig) 'DMARC fail'
    T 'CSV hat neue Spalten'       (@('EnvelopeTo', 'Reason', 'DkimSelector' | Where-Object { $csv[0].PSObject.Properties.Name -contains $_ }).Count) 3
    T 'kaputte Datei bricht nichts ab' ((Get-Content $out -Raw) -match 'Pass') $true

    $leer = Join-Path $tmp 'leer'; New-Item -ItemType Directory $leer | Out-Null
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $skriptDe -Path $leer -OutputPath (Join-Path $tmp 'x.html') -NoReverseDns -NoMicrosoftRanges -NoRuaCheck *> $null
    T 'keine Daten -> Exitcode 2'  $LASTEXITCODE 2

    # -OutputPath auf einen vorhandenen Ordner: frueh und klar abbrechen, nicht erst beim Schreiben.
    # Kind-stderr in SilentlyContinue kapseln: 2>&1 wuerde sonst mit ErrorActionPreference=Stop
    # einen NativeCommandError im Test werfen.
    $ordnerMsg = & {
        $ErrorActionPreference = 'SilentlyContinue'
        (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $skriptDe -Path $tmp -Days 30 -OutputPath $tmp -NoReverseDns -NoMicrosoftRanges -NoRuaCheck 2>&1) | Out-String
    }
    $ordnerCode = $LASTEXITCODE
    T '-OutputPath als Ordner: bricht ab'       ($ordnerCode -ne 0) $true
    T '-OutputPath als Ordner: Meldung nennt Ordner' ($ordnerMsg -match 'Ordner') $true

    # Alte .trace.csv aus frueherem Lauf wird entfernt, wenn dieser Lauf keinen Trace hat
    $trOut = Join-Path $tmp 'tr\bericht.html'; New-Item -ItemType Directory (Split-Path $trOut) | Out-Null
    Set-Content -LiteralPath ([IO.Path]::ChangeExtension($trOut, '.trace.csv')) -Value 'alt'
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $skriptDe -Path $tmp -Days 30 -OutputPath $trOut -NoReverseDns -NoMicrosoftRanges -NoRuaCheck *> $null
    T 'alte .trace.csv ohne neuen Trace entfernt' (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($trOut, '.trace.csv'))) $false
}
finally { Remove-Item $tmp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output "`n================ Bestanden: $pass   Fehlgeschlagen: $fail ================"
if ($fail -gt 0) { exit 1 }
