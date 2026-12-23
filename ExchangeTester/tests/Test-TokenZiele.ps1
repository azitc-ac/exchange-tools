<#
.SYNOPSIS
    Prüft, dass das Token für Exchange Online nur an die erlaubten Microsoft-Adressen geht.
.DESCRIPTION
    Holt die Bausteine aus dem Syntaxbaum von ExchangeTester.ps1 und ersetzt nur die Anfrage selbst.
    Es entsteht keine Netzverbindung.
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
    if (-not $a) { throw "nicht gefunden: $Name" }
    $a.Right.Extent.Text
}
$fn = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'Test-ExoTokenUrl' }, $true)
if ($fn) { Invoke-Expression $fn.Extent.Text }

'--- Erlaubte Adressen ---'
$erlaubt = 'https://outlook.office365.com/autodiscover/autodiscover.xml', 'https://OUTLOOK.office365.com/EWS/Exchange.asmx', 'https://autodiscover-s.outlook.com/x'
$fremd = 'https://contoso.com/autodiscover/autodiscover.xml', 'https://mail.contoso.com/EWS/Exchange.asmx', 'http://outlook.office365.com/x',
    'https://outlook.office365.com.contoso.com/x', 'https://outlook.office365.com@contoso.com/x', 'https://contoso.com/outlook.office365.com',
    'https://outlook.office365.com:8443/x', '', 'kein-url'
foreach ($u in $erlaubt) { Pruefe "erlaubt: $u" ($fn -and (Test-ExoTokenUrl $u)) }
foreach ($u in $fremd)   { Pruefe "gesperrt: '$u'" ($fn -and -not (Test-ExoTokenUrl $u)) }

'--- AutoDiscover ---'
$zeilen  = New-Object System.Collections.ArrayList
$logLine = { param($m) [void]$zeilen.Add($m) }
$sync = @{ Cancel = $false }
$domain = 'contoso.com'; $useWinAuth = $false; $netCred = $null
$tryModernAuth = $true
$anfragen = New-Object System.Collections.ArrayList
$doPost = { param([string]$url, [string]$authHeader = '')
    [void]$anfragen.Add("$url|$authHeader")
    @{ Code = 401; Body = $null; Location = $null; WwwAuth = 'Bearer realm="x"'; Error = $null } }
$doGet = { param([string]$url) @{ Code = 404; Location = $null; Error = $null } }
$getToken = { param($w) 'Bearer PROBE' }
Invoke-Expression ('$tryUrl = ' + (Hole-Block '$tryUrl'))
[void](& $tryUrl 'https://contoso.com/autodiscover/autodiscover.xml')
Pruefe 'fremder Host mit Bearer-Angebot bekommt kein Token' (-not ($anfragen -match 'PROBE'))
Pruefe 'das Log sagt, warum' (($zeilen -join "`n") -match 'not an Exchange Online host')
$anfragen.Clear()
[void](& $tryUrl 'https://outlook.office365.com/autodiscover/autodiscover.xml')
Pruefe 'Exchange Online bekommt das Token' ($anfragen -match 'office365.*PROBE')

'--- Anfrage selbst ---'
Invoke-Expression ('$echtPost = ' + (Hole-Block '$doPost'))
$bodyBytes = [Text.Encoding]::UTF8.GetBytes('<x/>'); $ignoreCert = $true
$r = & $echtPost 'https://contoso.invalid/autodiscover/autodiscover.xml' 'Bearer PROBE'
Pruefe 'die Anfrage lehnt Token an fremde Hosts ab' ($r.Error -match 'not sent to this host')

'--- Hintergrundläufe ---'
$text = $ast.Extent.Text
Pruefe 'Additional Tests: Token nur nach Prüfung der Adresse' ($text -match '\$sendToken = \$authHeader -and \(Test-ExoTokenUrl \$url\)' -and $text -match 'if \(\$sendToken\) \{\s+\$req\.Headers\["Authorization"\] = \$authHeader')
$setzt = @([regex]::Matches($text, 'Headers\["Authorization"\]\s*=\s*\$(authHeader|exoToken)'))
Pruefe 'keine weitere Stelle, die das Token mitschickt' ($setzt.Count -eq 3)
$shared = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$script:SharedFunctions' }, $true)
$neu = $ast.Find({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $n.Name -eq 'New-TestRunspace' }, $true)
if ($shared -and $neu) {
    Invoke-Expression $shared.Extent.Text
    foreach ($n in $script:SharedFunctions) {
        $d = $ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
        Invoke-Expression $d.Extent.Text
    }
    Invoke-Expression $neu.Extent.Text
    $rs = New-TestRunspace; $rs.Open()
    $ps = [System.Management.Automation.PowerShell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddScript("Test-ExoTokenUrl 'https://outlook.office365.com/x'; Test-ExoTokenUrl 'https://contoso.com/x'")
    $aus = @($ps.Invoke())
    $ps.Dispose(); $rs.Dispose()
    Pruefe 'die Prüfung ist im Hintergrundlauf vorhanden' ($aus.Count -eq 2 -and $aus[0] -eq $true -and $aus[1] -eq $false)
} else { Pruefe 'die Prüfung ist im Hintergrundlauf vorhanden' $false }

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 }
