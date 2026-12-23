<#
.SYNOPSIS
    Prüft im ExchangeTester, was als Erfolg gilt, wie Umleitungen verfolgt werden und die Zeitzone
    der Free/Busy-Anfrage.
.DESCRIPTION
    Holt die Bausteine aus dem Syntaxbaum. Die Anfrage selbst ist nachgebildet, es entsteht keine
    Netzverbindung nach außen. Nur der Location-Kopf wird mit einem Server auf localhost geprüft.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit zurückgebautem Schutz).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$src  = if ($Source) { $Source } else { Join-Path (Split-Path $root -Parent) 'ExchangeTester.ps1' }
$ast  = [System.Management.Automation.Language.Parser]::ParseFile($src, [ref]$null, [ref]$null)

$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, $Bedingung) {
    if ($Bedingung) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}
function Hole-Block([string]$Name) {
    $a = $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq $Name }, $true) | Select-Object -First 1
    if ($a) { $a.Right.Extent.Text } else { '{ }' }
}
foreach ($n in 'Test-ExoTokenUrl', 'Test-HostInDomain', 'Get-AutodiscoverAnswer', 'Get-EwsTimeZoneXml', 'ConvertTo-XmlText', 'New-FreeBusySoap') {
    $d = $ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
    if ($d) { Invoke-Expression $d.Extent.Text }
}

$huelle = '<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/responseschema/2006"><Response xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a">{0}</Response></Autodiscover>'
$gut   = $huelle -f '<Account><AccountType>email</AccountType><Action>settings</Action><Protocol><Type>EXCH</Type><EwsUrl>https://mail.contoso.com/EWS/Exchange.asmx</EwsUrl></Protocol></Account>'
$fehlerXml = $huelle -f '<Error Time="1" Id="2"><ErrorCode>600</ErrorCode><Message>Invalid Request</Message></Error>'
$adresse   = $huelle -f '<Account><Action>redirectAddr</Action><RedirectAddr>eva@contoso.mail.onmicrosoft.com</RedirectAddr></Account>'
function Weiter($Url) { $huelle -f "<Account><Action>redirectUrl</Action><RedirectUrl>$Url</RedirectUrl></Account>" }

$sync = @{ Cancel = $false; RedirectAddr = $null }
$zeilen = New-Object System.Collections.ArrayList
$logLine = { param($m) [void]$zeilen.Add($m) }
$domain = 'contoso.com'; $tryModernAuth = $false; $useWinAuth = $true; $netCred = $null
$getToken = { param($w) 'Bearer PROBE' }
$welt = @{}
$anfragen = New-Object System.Collections.ArrayList
$doPost = { param([string]$url, [string]$authHeader = '', [bool]$anonymous = $false)
    [void]$anfragen.Add([pscustomobject]@{ Url = $url; Token = $authHeader; Anonym = $anonymous })
    $a = $welt[$url]
    if (-not $a) { $a = @{ Code = 404 } }
    @{ Code = $a.Code; Body = $a.Body; Location = $a.Location; WwwAuth = $a.WwwAuth; Error = $a.Error } }
$doGet = { param([string]$url) @{ Code = 404; Location = $null; Error = $null } }
$trustedHosts = @{}
Invoke-Expression ('$mayAuthenticate = ' + (Hole-Block '$mayAuthenticate'))
Invoke-Expression ('$tryUrl = ' + (Hole-Block '$tryUrl'))
$script:gefragt = 0; $script:antwort = $false
$askRedirect = { param($h) $script:gefragt++; $script:antwort }
function Lauf($Url, $Antworten, $Ja = $false, $Fremd = $false) {
    $welt.Clear(); foreach ($k in $Antworten.Keys) { $welt[$k] = $Antworten[$k] }
    $zeilen.Clear(); $anfragen.Clear(); $trustedHosts.Clear(); $sync.RedirectAddr = $null
    $script:gefragt = 0; $script:antwort = $Ja
    $script:xml = & $tryUrl $Url $Fremd
    $script:log = $zeilen -join "`n"
}
$u = 'https://contoso.com/autodiscover/autodiscover.xml'
$m = 'https://mail.contoso.com/autodiscover/autodiscover.xml'
$x = 'https://autodiscover.hoster.example/autodiscover/autodiscover.xml'

'--- Was als Erfolg gilt ---'
Lauf $u @{ $u = @{ Code = 200; Body = $gut } }
Pruefe 'Einstellungen: Erfolg' ($xml -eq $gut -and $log -match 'succeeded')
Lauf $u @{ $u = @{ Code = 200; Body = '<!DOCTYPE html><html><body>Willkommen<br></body></html>' } }
Pruefe 'Webseite mit 200: kein Erfolg, Grund im Log' (-not $xml -and $log -match 'not an AutoDiscover response')
Lauf $u @{ $u = @{ Code = 200; Body = '' } }
Pruefe 'leere Antwort mit 200: kein Erfolg' (-not $xml -and $log -notmatch 'succeeded')
Lauf $u @{ $u = @{ Code = 200; Body = $fehlerXml } }
Pruefe 'AutoDiscover-Fehler mit 200: kein Erfolg, Fehlernummer im Log' (-not $xml -and $log -match '600 Invalid Request')
Lauf $u @{ $u = @{ Code = 200; Body = $adresse } }
Pruefe 'andere Adresse: gemeldet, nicht als Erfolg' ($sync.RedirectAddr -eq 'eva@contoso.mail.onmicrosoft.com' -and $log -notmatch 'succeeded')
Lauf $u @{ $u = @{ Code = -1; Error = 'Zeitüberschreitung' } }
Pruefe 'Verbindungsfehler: Grund im Log' (-not $xml -and $log -match 'Zeitüberschreitung')

'--- Umleitungen ---'
Lauf $u @{ $u = @{ Code = 302; Location = $m }; $m = @{ Code = 200; Body = $gut } }
Pruefe '302 in der eigenen Domäne: verfolgt, mit Anmeldung, ohne Frage' ($xml -eq $gut -and $gefragt -eq 0 -and $anfragen[1].Anonym -eq $false)
Lauf $u @{ $u = @{ Code = 200; Body = (Weiter $m) }; $m = @{ Code = 200; Body = $gut } }
Pruefe 'redirectUrl: verfolgt' ($xml -eq $gut)
Lauf $u @{ $u = @{ Code = 301; Location = '/anders/autodiscover.xml' }; 'https://contoso.com/anders/autodiscover.xml' = @{ Code = 200; Body = $gut } }
Pruefe 'relatives Ziel: verfolgt' ($xml -eq $gut)
Lauf $u @{ $u = @{ Code = 302; Location = $x }; $x = @{ Code = 200; Body = $gut } }
Pruefe 'fremder Host, Antwort Nein: ohne Anmeldung' ($gefragt -eq 1 -and $anfragen[1].Url -eq $x -and $anfragen[1].Anonym -eq $true)
Lauf $u @{ $u = @{ Code = 302; Location = $x }; $x = @{ Code = 200; Body = $gut } } $true
Pruefe 'fremder Host, Antwort Ja: mit Anmeldung' ($gefragt -eq 1 -and $anfragen[1].Anonym -eq $false -and $xml -eq $gut)
Lauf $x @{ $x = @{ Code = 200; Body = $gut } } $false $true
Pruefe 'Ziel aus HTTP-Umleitung oder DNS: ebenfalls erst fragen' ($gefragt -eq 1 -and $anfragen[0].Anonym -eq $true)
$exo = 'https://autodiscover-s.outlook.com/autodiscover/autodiscover.xml'
Lauf $u @{ $u = @{ Code = 302; Location = $exo }; $exo = @{ Code = 200; Body = $gut } }
Pruefe 'Exchange Online als Ziel: ohne Frage' ($gefragt -eq 0 -and $anfragen[1].Anonym -eq $false -and $xml -eq $gut)
Lauf $u @{ $u = @{ Code = 302; Location = 'http://mail.contoso.com/a.xml' } }
Pruefe 'Ziel ohne HTTPS: nicht verfolgt' (-not $xml -and $anfragen.Count -eq 1 -and $log -match 'only HTTPS')
Lauf $u @{ $u = @{ Code = 302; Location = $m }; $m = @{ Code = 302; Location = $u } }
Pruefe 'Schleife: Abbruch' (-not $xml -and $anfragen.Count -eq 2 -and $log -match 'loop')
$tryModernAuth = $true; $useWinAuth = $false
$o = 'https://outlook.office365.com/autodiscover/autodiscover.xml'
Lauf $o @{ $o = @{ Code = 302; Location = $x }; $x = @{ Code = 401; WwwAuth = 'Bearer' } }
Pruefe 'Umleitung von Exchange Online weg: Token geht nicht mit' (-not ($anfragen | Where-Object Token))

$hinweis = '401 is expected here with Modern Auth'
Lauf $m @{ $m = @{ Code = 401; WwwAuth = 'Negotiate' } }
Pruefe '401 vor Ort mit Modern Auth: Log erklärt es' (-not $xml -and $log -match $hinweis -and $log -match 'Windows Integrated Auth')
Lauf $o @{ $o = @{ Code = 401; WwwAuth = 'Bearer' } }
Pruefe '401 von Exchange Online: kein Hinweis, Anmeldung läuft' ($log -notmatch $hinweis -and @($anfragen | Where-Object Token).Count -eq 1)
$tryModernAuth = $false; $useWinAuth = $true
Lauf $m @{ $m = @{ Code = 401; WwwAuth = 'Negotiate' } }
Pruefe '401 mit Windows-Anmeldung: kein Hinweis' ($log -match 'httpStatus=401' -and $log -notmatch $hinweis)

'--- Schritte nutzen den gemeinsamen Weg ---'
$text = $ast.Extent.Text
Pruefe 'SCP, HTTP-Umleitung und DNS SRV' ($text -match '& \$tryUrl \$scpUrl' -and $text -match '& \$tryUrl \$res\.Location \$true' -and $text -match '& \$tryUrl \$srvUrl \$true')

'--- Location-Kopf ---'
$frei = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0); $frei.Start(); $port = $frei.LocalEndpoint.Port; $frei.Stop()
$hl = New-Object System.Net.HttpListener; $hl.Prefixes.Add("http://localhost:$port/"); $hl.Start()
$ps = [System.Management.Automation.PowerShell]::Create()
[void]$ps.AddScript({ param($hl) 1..2 | ForEach-Object { $c = $hl.GetContext(); $c.Response.StatusCode = 302; $c.Response.RedirectLocation = 'https://mail.contoso.com/ziel'; $c.Response.Close() } }).AddArgument($hl)
$lauf = $ps.BeginInvoke()
$bodyBytes = [Text.Encoding]::UTF8.GetBytes('<x/>'); $ignoreCert = $false; $useWinAuth = $false
Invoke-Expression ('$echtPost = ' + (Hole-Block '$doPost'))
Invoke-Expression ('$mrsGet = ' + (Hole-Block '$mrsGet'))
$r = & $echtPost "http://localhost:$port/a"
Pruefe 'AutoDiscover-Anfrage liefert das Ziel einer 302' ($r.Code -eq 302 -and $r.Location -eq 'https://mail.contoso.com/ziel')
$r = & $mrsGet "http://localhost:$port/b" $null
Pruefe 'MRS-Anfrage liefert das Ziel einer 302' ($r.Code -eq 302 -and $r.Location -eq 'https://mail.contoso.com/ziel')
$hl.Stop(); $ps.Dispose()

'--- Zeitzone ---'
if (Get-Command Get-EwsTimeZoneXml -ErrorAction SilentlyContinue) {
    $tag = [datetime]'2026-12-23'
    $de = Get-EwsTimeZoneXml ([TimeZoneInfo]::FindSystemTimeZoneById('W. Europe Standard Time')) $tag
    Pruefe 'Deutschland: UTC+1, Sommerzeit letzter Sonntag März bis Oktober' ($de -match '^<t:TimeZone><t:Bias>-60</t:Bias><t:StandardTime><t:Bias>0</t:Bias><t:Time>03:00:00</t:Time><t:DayOrder>5</t:DayOrder><t:Month>10</t:Month><t:DayOfWeek>Sunday</t:DayOfWeek></t:StandardTime><t:DaylightTime><t:Bias>-60</t:Bias><t:Time>02:00:00</t:Time><t:DayOrder>5</t:DayOrder><t:Month>3</t:Month>')
    $us = Get-EwsTimeZoneXml ([TimeZoneInfo]::FindSystemTimeZoneById('Eastern Standard Time')) $tag
    Pruefe 'New York: UTC-5, zweiter Sonntag März bis erster Sonntag November' ($us -match '<t:TimeZone><t:Bias>300<' -and $us -match '<t:DayOrder>1</t:DayOrder><t:Month>11<' -and $us -match '<t:DayOrder>2</t:DayOrder><t:Month>3<')
    $in = Get-EwsTimeZoneXml ([TimeZoneInfo]::FindSystemTimeZoneById('India Standard Time')) $tag
    Pruefe 'Indien: UTC+5:30, keine Sommerzeit' ($in -match '<t:TimeZone><t:Bias>-330<' -and ([regex]::Matches($in, '<t:Bias>0</t:Bias>').Count -eq 2))
} else { Pruefe 'Zeitzone wird aus Windows übernommen' $false }
$soap = New-FreeBusySoap -Target 'eva@contoso.com'
Pruefe 'die Anfrage nennt die Zeitzone dieses Rechners' ($soap -match ('<t:TimeZone><t:Bias>{0}</t:Bias>' -f (-[int][TimeZoneInfo]::Local.BaseUtcOffset.TotalMinutes)) -and $soap -match '<t:StandardTime>.+<t:DaylightTime>')
Pruefe 'die Anfrage ist gültiges XML' ($(try { [void][xml]$soap; $true } catch { $false }))

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 }
