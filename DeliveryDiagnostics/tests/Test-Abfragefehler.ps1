<#
.SYNOPSIS
    Prüft, dass die Zustelldiagnose gescheiterte Abfragen von "nichts gefunden" unterscheidet.

.DESCRIPTION
    Die Abschnitte Port 475, Zertifikat, Back Pressure und Ereignisse werden aus den Skripten geholt und
    gegen nachgebildete Cmdlets ausgeführt. "Kein Treffer" melden sie wie Windows als Fehler der
    Kategorie ObjectNotFound, eine gescheiterte Abfrage mit einer anderen Kategorie.

.PARAMETER Quelle
    Anderer Ordner mit den Skripten, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Das Werkzeug ist jetzt zweisprachig: Attrappe und feste Sprache, damit die deutschen Erwartungen tragen.
$script:ToolLanguage = 'de'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }

function Hole-Baum([string]$Name) { [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle $Name), [ref]$null, [ref]$null) }
$baum = Hole-Baum 'Test-MailboxDelivery.ps1'
foreach ($fn in 'Line', 'Invoke-OnServer', 'Get-TextLevel', 'Out-Both') {
    $d = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    . ([scriptblock]::Create($d.Extent.Text))
}
function Hole-Schleife([string]$Muster) {
    $t = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and $a.Condition.Extent.Text -eq '$servers' -and $a.Extent.Text -match $Muster }, $true)
    if (-not $t) { throw "Abschnitt fehlt: $Muster" }
    $t.Extent.Text
}
$sichern = [IO.File]::ReadAllText((Join-Path $Quelle 'Save-DeliveryEvidence.ps1')).Replace("`r`n", "`n")
function Hole-Abschnitt([string]$Von, [string]$Bis) {
    $i = $sichern.IndexOf($Von); if ($i -lt 0) { throw "Abschnitt fehlt: $Von" }
    $j = $sichern.IndexOf($Bis, $i + 5); if ($j -lt 0) { $j = $sichern.Length }
    $sichern.Substring($i, $j - $i)
}

$script:Lage = ''
$script:Buffer = New-Object Text.StringBuilder
$ereignis = [pscustomobject]@{ TimeCreated = Get-Date; ProviderName = 'Schannel'; Id = 36874; LevelDisplayName = 'Fehler'; Message = 'TLS-Fehler'; EventID = 15004 }
function Get-WinEvent { [CmdletBinding()] param($FilterHashtable) switch ($script:Lage) {
    'leer' { Write-Error 'keine Treffer' -Category ObjectNotFound } 'kaputt' { Write-Error 'Zugriff verweigert' -Category PermissionDenied }
    'abbruch' { throw 'Protokoll fehlt' } 'teil' { $ereignis; Write-Error 'Zugriff verweigert' -Category PermissionDenied } default { $ereignis } } }
function Get-EventLog { [CmdletBinding()] param($LogName, $Source, $Newest) switch ($script:Lage) {
    'leer' { Write-Error 'keine Treffer' -Category ObjectNotFound } 'kaputt' { Write-Error 'Zugriff verweigert' -Category PermissionDenied } default { $ereignis } } }
function Get-NetTCPConnection { [CmdletBinding()] param($LocalPort, $State) switch ($script:Lage) {
    'leer' { Write-Error 'keine Treffer' -Category ObjectNotFound } 'kaputt' { Write-Error 'Zugriff verweigert' -Category PermissionDenied }
    default { [pscustomobject]@{ LocalAddress = '::'; LocalPort = 475; State = 'Listen'; OwningProcess = 4 } } } }
function Get-ExchangeCertificate { [CmdletBinding()] param($Server, $Thumbprint) switch ($script:Lage) {
    'kaputt' { Write-Error 'RPC-Fehler' }
    'leer'   { if ($Thumbprint) { Write-Error 'unbekannt' } else { [pscustomobject]@{ Thumbprint = 'FREMD' } } }
    default  { [pscustomobject]@{ Thumbprint = 'AA'; Status = 'Valid'; Services = 'SMTP'; HasPrivateKey = $true } } } }
function Get-CimInstance { param($ClassName, $Filter) }
function Get-Process { [CmdletBinding()] param($Name, $Id) }
function Get-ExchangeServer { [pscustomobject]@{ Fqdn = 'ex01.example.test' } }
function Test-DeliveryPort { [pscustomobject]@{ Reachable = $false; Error = 'Attrappe' } }

function Lauf([string]$Lage, [string]$Text, [string]$Vor = '') {
    $script:Lage = $Lage
    $script:Findings = New-Object System.Collections.Generic.List[string]
    $servers = @($env:COMPUTERNAME); $EventHours = 1; $SkipRemote = $false; $local = $true; $Server = 'EX01'
    $ErrorActionPreference = 'Continue'
    (& ([scriptblock]::Create($Vor + $Text)) 6>&1 2>$null | Out-String -Width 300)
}

$t = Hole-Schleife 'Get-WinEvent'
Check 'Ereignisse: kein Treffer ist OK' ((Lauf 'leer' $t) -match 'keine passenden Ereignisse' -and $script:Findings.Count -eq 0)
foreach ($l in 'kaputt', 'abbruch') {
    $aus = Lauf $l $t
    Check "Ereignisse: Abfrage scheitert ($l), nicht als OK gemeldet" ($aus -match 'prüfbar: (Zugriff verweigert|Protokoll fehlt)' -and $aus -notmatch 'keine passenden' -and $script:Findings.Count -eq 1)
}
$aus = Lauf 'teil' $t
Check 'Ereignisse: Teilergebnis mit Hinweis' ($aus -match 'nicht vollständig prüfbar' -and $aus -match 'TLS-Fehler')
Check 'Ereignisse: Treffer ohne Hinweis' (($aus = Lauf '' $t) -match 'TLS-Fehler' -and $aus -notmatch 'prüfbar')
Check 'Ereignisse: Schannel ist eine Warnung, kein Befund' ("$($script:Findings)" -match 'WARN.*Schannel' -and "$($script:Findings)" -notmatch 'BAD')
$tls = $ereignis
$ereignis = [pscustomobject]@{ TimeCreated = Get-Date; ProviderName = 'MSExchangeTransport'; Id = 9999; LevelDisplayName = 'Fehler'; Message = 'Transportfehler' }
$null = Lauf '' $t
Check 'Ereignisse: Transportfehler bleibt ein Befund' ("$($script:Findings)" -match 'BAD.*Transportfehler')
$ereignis = [pscustomobject]@{ TimeCreated = Get-Date; ProviderName = 'MSExchange Common'; Id = 14000; LevelDisplayName = 'Fehler'; Message = 'Überwachung' }
Check 'Ereignisse: Überwachungsprotokoll 14000 zählt nicht' ((Lauf '' $t) -match 'keine passenden Ereignisse' -and $script:Findings.Count -eq 0)
$ereignis = $tls

$t = Hole-Schleife 'Get-EventLog'
Check 'Back Pressure: kein Treffer ist OK' ((Lauf 'leer' $t) -match 'keine Back-Pressure-Ereignisse')
$aus = Lauf 'kaputt' $t
Check 'Back Pressure: Abfrage scheitert, nicht als OK gemeldet' ($aus -match 'nicht prüfbar: Zugriff verweigert' -and $aus -notmatch 'keine Back-Pressure')
Check 'Back Pressure: Treffer' ((Lauf '' $t) -match 'Back-Pressure-Ereignis 15004')
# Über WinRM kommt "kein Treffer" als leeres Objekt zurück, nicht als $null.
$fern = 'function Invoke-OnServer { [pscustomobject]@{ Events = (New-Object psobject); EventError = $null; Disks = @() } }' + "`n"
$aus = Lauf 'leer' $t $fern
Check 'Back Pressure: leeres Objekt von einem entfernten Server ist kein Befund' ($aus -match 'keine Back-Pressure-Ereignisse' -and $script:Findings.Count -eq 0)

# .NET gibt das Zertifikat aus dem Rückruf nach dem Handshake frei. Nur eine Kopie bleibt lesbar.
$rueckruf = (Hole-Baum 'Get-SmtpTlsCertificate.ps1').Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$script:capturedCert' }, $true)
Check 'SMTP-Zertifikat: im Rückruf wird eine Kopie angelegt' ($rueckruf -and $rueckruf.Right.Extent.Text -match '^New-Object .*X509Certificate2\(\$certificate\)$')

$t = Hole-Schleife 'Get-NetTCPConnection'
Check 'Port 475: niemand lauscht' ((Lauf 'leer' $t) -match 'NIEMAND lauscht')
$aus = Lauf 'kaputt' $t
Check 'Port 475: Abfrage scheitert, kein "NIEMAND lauscht"' ($aus -match 'Port 475 nicht prüfbar: Zugriff' -and $aus -notmatch 'NIEMAND')
Check 'Port 475: lauscht' ((Lauf '' $t) -match 'lauscht auf ::')

$zert = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(\$thumb\)' }, $true)
$t = 'foreach ($s in $servers) { $thumb = "AA"; ' + $zert.Extent.Text + "`n}"
Check 'Zertifikat: fehlt im Speicher' ((Lauf 'leer' $t) -match 'liegt NICHT im Speicher')
$aus = Lauf 'kaputt' $t
Check 'Zertifikat: Abfrage scheitert, nicht "liegt NICHT im Speicher"' ($aus -match 'nicht prüfbar: RPC-Fehler' -and $aus -notmatch 'liegt NICHT')
Check 'Zertifikat: vorhanden' ((Lauf '' $t) -match 'im Speicher: Status=Valid')

$vor = 'function Out-Both($T, $F) { Write-Host $T }; function Section($T) { }; function Dump($O) { $O | Out-String | Write-Host }; function Remote([scriptblock]$S, [object[]]$A = @()) { & $S @A }' + "`n"
$t = Hole-Abschnitt '$ev = Remote' "`n#------"
Check 'Beweissicherung, Ereignisse: kein Treffer' ((Lauf 'leer' $t $vor) -match 'keine passenden Ereignisse')
$aus = Lauf 'kaputt' $t $vor
Check 'Beweissicherung, Ereignisse: Abfrage scheitert' ($aus -match 'nicht vollständig prüfbar: Zugriff verweigert' -and $aus -notmatch 'keine passenden')
$t = Hole-Abschnitt '$tcp = Remote' "`n`$ports"
$aus = Lauf 'kaputt' $t $vor
Check 'Beweissicherung, TCP: Abfrage scheitert, keine Null-Zählung' ($aus -match 'nicht prüfbar: Zugriff' -and $aus -notmatch 'gesamt: 0')
$t = Hole-Abschnitt '$conn = Remote' "`n#------"
Check 'Beweissicherung, Port 475: Abfrage scheitert' ((Lauf 'kaputt' $t $vor) -match 'nicht prüfbar: Zugriff')
Check 'Beweissicherung, Port 475: Treffer' ((Lauf '' $t $vor) -match 'Listen')

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
