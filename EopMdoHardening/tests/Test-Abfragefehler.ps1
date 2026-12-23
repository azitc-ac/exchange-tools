<#
.SYNOPSIS
    Prüft, dass Invoke-EopAudit eine gescheiterte Abfrage nie als Ergebnis ausgibt.

.DESCRIPTION
    Das ganze Skript läuft gegen nachgebildete Cmdlets (ohne Verbindung, Bericht im Temp-Ordner):
      - leere Antwort: gültige Auskunft, Bewertung wie bisher,
      - Fehler ohne Abbruch, abbrechender Fehler: "Nicht pruefbar" mit Grund und Prüfpunkten,
      - Cmdlet fehlt: n.a. statt OK,
      - Regelabfrage gescheitert: Befunde der Policy werden nicht zu Info herabgestuft,
      - DNS: "gibt es nicht" bleibt ein Befund, eine Zeitüberschreitung nicht.
    Dazu der Abschnitt Impersonation aus Invoke-EopHardening: Lesefehler ist keine fehlende Lizenz.

.PARAMETER Skript
.PARAMETER Hardening
    Andere Prüfobjekte, für die Gegenprobe mit zurückgebautem Schutz.
.PARAMETER Bericht
    Legt den HTML-Bericht des Fehlerlaufs zusätzlich hier ab (für die Sichtprüfung).
#>
[CmdletBinding()]
param([string]$Skript, [string]$Hardening, [string]$Bericht)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$ordner = Split-Path $hier -Parent
if (-not $Skript) { $Skript = Join-Path $ordner 'Invoke-EopAudit.ps1' }
if (-not $Hardening) { $Hardening = Join-Path $ordner 'Invoke-EopHardening.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

# Alle Abfragen des Skripts nachbilden: leer, außer es ist eine Antwort oder ein Fehler hinterlegt.
$global:EopAntwort = @{}; $global:EopFehler = @{}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$aufrufe = $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Invoke-SafeCommand' }, $true)
$cmdlets = @(foreach ($a in $aufrufe) {
    $a.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and $x.GetCommandName() -like 'Get-*' }, $true) | ForEach-Object { $_.GetCommandName() }
}) | Where-Object { $_ -ne 'Get-SafeProperty' } | Sort-Object -Unique
$fehlend = 'Get-PhishSimOverridePolicy'
foreach ($c in $cmdlets | Where-Object { $_ -ne $fehlend }) {
    Set-Item "function:global:$c" ([scriptblock]::Create("[CmdletBinding()] param(`$Identity, `$ListType, [switch]`$Allow, [switch]`$Block, `$ResultSize, `$QuarantinePolicyType)
        if (`$global:EopFehler['$c'] -eq 'abbruch') { throw 'Verbindung getrennt' }
        if (`$global:EopFehler['$c']) { Write-Error 'Zeit überschritten' }
        `$global:EopAntwort['$c']"))
}
function global:Get-ConnectionInformation { }
function global:Resolve-DnsName {
    [CmdletBinding()] param($Name, $Type)
    if ($global:EopFehler['DNS']) { throw (New-Object System.ComponentModel.Win32Exception $global:EopFehler['DNS']) }
}
$ziel = Join-Path ([IO.Path]::GetTempPath()) ("eop-test-{0}" -f [guid]::NewGuid())
function Invoke-Audit { @(& $Skript -SkipConnect -OutputFolder $ziel -CustomerName Test 3>$null 6>$null) }
function Get-Befund($Liste, $Id) { @($Liste | Where-Object { $_.ID -eq $Id }) }

$policy = [pscustomobject]@{ Name = 'Eigene'; Identity = 'Eigene'; PhishSpamAction = 'MoveToJmf' }
$regel = [pscustomobject]@{ Name = 'Eigene'; HostedContentFilterPolicy = 'Eigene'; State = 'Enabled'; Priority = 0 }
$global:EopAntwort['Get-AcceptedDomain'] = [pscustomobject]@{ DomainName = 'example.test'; DomainType = 'Authoritative' }
$global:EopAntwort['Get-HostedContentFilterPolicy'] = $policy
try {
    # 1. Alles beantwortet
    $global:EopAntwort['Get-HostedContentFilterRule'] = $regel
    $global:EopFehler = @{ DNS = 9003 }
    $r = Invoke-Audit
    Check 'leere Antwort: SecOps nicht konfiguriert ist OK' ((Get-Befund $r 'ADV-01').Bewertung -eq 'OK')
    Check 'leere Antwort: nichts als nicht prüfbar' (@($r | Where-Object Bewertung -eq 'Nicht pruefbar').Count -eq 0)
    Check 'fehlendes Cmdlet: n.a. mit Prüfpunkt' (@(Get-Befund $r 'QRY' | Where-Object { $_.Bewertung -eq 'n.a.' -and $_.Hinweis -match 'ADV-02' }).Count -eq 1)
    Check 'fehlendes Cmdlet: keine Aussage zu ADV-02' ((Get-Befund $r 'ADV-02').Count -eq 0)
    Check 'DNS-Name gibt es nicht: SPF und DMARC kritisch' ((Get-Befund $r 'AUTH-01').Bewertung -eq 'Kritisch' -and (Get-Befund $r 'AUTH-06').Bewertung -eq 'Kritisch')
    Check 'wirksame Policy: ASI-04 kritisch' ((Get-Befund $r 'ASI-04').Bewertung -eq 'Kritisch')
    $global:EopAntwort.Remove('Get-HostedContentFilterRule'); $r = Invoke-Audit
    Check 'Policy ohne Regel: ASI-04 nur Info' ((Get-Befund $r 'ASI-04').Bewertung -eq 'Info')

    # 2. Abfragen scheitern
    foreach ($c in $cmdlets | Where-Object { $_ -notin $fehlend, 'Get-AcceptedDomain', 'Get-HostedContentFilterPolicy' }) { $global:EopFehler[$c] = 'fehler' }
    $global:EopFehler['Get-SecOpsOverridePolicy'] = 'abbruch'; $global:EopFehler['DNS'] = 1460
    $r = Invoke-Audit; $offen = @($r | Where-Object Bewertung -eq 'Nicht pruefbar')
    Check 'Abbruch: ADV-01 nicht OK, sondern nicht prüfbar' ((Get-Befund $r 'ADV-01').Count -eq 0 -and @($offen | Where-Object { $_.Hinweis -match 'ADV-01' -and $_.IstWert -match 'getrennt' }).Count -eq 1)
    Check 'Fehler ohne Abbruch: Transportregeln nicht prüfbar' ((Get-Befund $r 'ADV-03').Count -eq 0 -and @($offen | Where-Object { $_.Hinweis -match 'ADV-03' }).Count -eq 1)
    foreach ($id in 'PRE-01', 'PRE-01b', 'AUTH-08', 'SA-00', 'SL-00', 'TEAMS-01', 'TABL-Sender', 'INV-APH') {
        Check "keine Aussage zu $id" ((Get-Befund $r $id).Count -eq 0)
    }
    Check 'Regelabfrage gescheitert: ASI-04 bleibt kritisch' ((Get-Befund $r 'ASI-04').Bewertung -eq 'Kritisch')
    Check 'DNS-Zeitüberschreitung: kein Befund zu SPF und DMARC' ((Get-Befund $r 'AUTH-01').Count -eq 0 -and (Get-Befund $r 'AUTH-06').Count -eq 0)
    $ok = @($r | Where-Object Bewertung -eq 'OK' | ForEach-Object ID | Sort-Object -Unique)
    Check "OK nur aus beantworteten Abfragen ($($ok -join ', '))" (@($ok | Where-Object { $_ -notmatch '^(ASI|ASF|HYB-10)' }).Count -eq 0)
    $html = Get-ChildItem $ziel -Filter *.html | Sort-Object LastWriteTime | Select-Object -Last 1
    Check 'Bericht zeigt die Zahl der offenen Abfragen' ([IO.File]::ReadAllText($html.FullName) -match "Nicht pr&uuml;fbar: $($offen.Count)<")
    if ($Bericht) { Copy-Item $html.FullName $Bericht }

    # 3. Jede Abfrage des Skripts hat eine Zuordnung zu Prüfpunkten
    $tabelle = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$script:QueryChecks' }, $true)
    $namen = @($aufrufe | ForEach-Object { $_.CommandElements[1] } | Where-Object { $_ -is [System.Management.Automation.Language.StringConstantExpressionAst] } | ForEach-Object { $_.Value })
    $bekannt = if ($tabelle) { $tabelle.Right.Expression.SafeGetValue().Keys } else { @() }
    $ohne = @($namen | Where-Object { $bekannt -notcontains $_ })
    Check "jede Abfrage nennt ihre Prüfpunkte ($($namen.Count) Abfragen; ohne: $($ohne -join ', '))" ($namen.Count -ge 30 -and $ohne.Count -eq 0)
} finally { if (Test-Path $ziel) { Remove-Item $ziel -Recurse -Force } }

# Hardening, Abschnitt Impersonation
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Hardening, [ref]$null, [ref]$null)
$abschnitt = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Clauses[0].Item1.Extent.Text -match "Test-SectionSkipped 'Impersonation'" }, $true)
function Test-SectionSkipped { $false }
function Test-CommandAvailable { $true }
function Write-Section { }
function Write-Log { param($Text, $Color) $script:log += "$Text`n" }
function Invoke-Change { $script:geplant++ }
$B = @{ PhishThresholdLevel = 3 }; $AntiPhishPolicy = 'Eigene'
$block = [scriptblock]::Create($abschnitt.Extent.Text)
function Start-Abschnitt { $script:log = ''; $script:geplant = 0; $script:Failed = 0; . $block }
$global:EopFehler = @{ 'Get-AntiPhishPolicy' = 'abbruch' }; Start-Abschnitt
Check 'Hardening: Lesefehler zählt als Fehler und nennt den Grund' ($script:Failed -eq 1 -and $script:log -match 'getrennt' -and $script:geplant -eq 0)
Check 'Hardening: Lesefehler ist keine fehlende Lizenz' ($script:log -notmatch 'Defender')
$global:EopFehler = @{}; $global:EopAntwort['Get-AntiPhishPolicy'] = $policy; Start-Abschnitt
Check 'Hardening: Policy ohne Defender-Eigenschaften: Hinweis auf Lizenz, kein Fehler' ($script:Failed -eq 0 -and $script:log -match 'erfordern Defender' -and $script:geplant -eq 0)
$global:EopAntwort['Get-AntiPhishPolicy'] = [pscustomobject]@{ Name = 'Eigene'; PhishThresholdLevel = 1 }; Start-Abschnitt
Check 'Hardening: mit Defender wird geplant' ($script:geplant -gt 0 -and $script:Failed -eq 0)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
