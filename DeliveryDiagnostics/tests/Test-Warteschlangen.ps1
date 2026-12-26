<#
.SYNOPSIS
    Prüft, dass Test-MailboxDelivery eine gescheiterte Queue-Abfrage nicht als OK wertet.

.DESCRIPTION
    Der Abschnitt "Warteschlangen" wird aus dem Skript geholt und gegen ein nachgebildetes Get-Queue
    ausgeführt, das seinen Fehler wie das echte Cmdlet ohne Abbruch meldet.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Test-MailboxDelivery.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Das Werkzeug ist jetzt zweisprachig: Attrappe und feste Sprache, damit die deutschen Erwartungen tragen.
$script:ToolLanguage = 'de'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$line = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Line' }, $true)
$teil = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and $a.Condition.Extent.Text -eq '$servers' -and $a.Extent.Text -match 'Get-Queue' }, $true)
if (-not $line -or -not $teil) { Write-Output '  FEHL Line oder Abschnitt Warteschlangen fehlt'; exit 1 }
. ([scriptblock]::Create($line.Extent.Text))
$script:Buffer = New-Object Text.StringBuilder
$both = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Out-Both' }, $true)
. ([scriptblock]::Create($both.Extent.Text))

function Get-Queue {
    [CmdletBinding()] param($Server)
    switch ($Server) {
        'KAPUTT' { Write-Error 'RPC nicht erreichbar' }
        'LEER'   { [pscustomobject]@{ Identity = 'LEER\Submission'; Status = 'Ready'; MessageCount = 0; NextHopDomain = ''; LastError = '' } }
        'STAU'   { [pscustomobject]@{ Identity = 'STAU\7'; Status = 'Retry'; MessageCount = 3; NextHopDomain = 'db01'; LastError = '451 4.4.0' } }
    }
}
function Lauf([string[]]$Server) {
    $script:Findings = New-Object System.Collections.Generic.List[string]
    $servers = $Server
    $ErrorActionPreference = 'Continue'
    (& ([scriptblock]::Create($teil.Extent.Text)) 6>&1 2>$null) -join "`n"
}

$aus = Lauf 'KAPUTT'
Check 'gescheiterte Abfrage: nicht prüfbar, mit Grund' ($aus -match 'nicht prüfbar: .*RPC nicht erreichbar' -and $aus -notmatch 'keine auffälligen')
Check 'gescheiterte Abfrage steht in der Zusammenfassung' (@($script:Findings).Count -eq 1)
$aus = Lauf 'KAPUTT', 'STAU'
Check 'der nächste Server wird trotzdem geprüft' ($aus -match 'STAU\\7' -and $aus -match '451 4\.4\.0')
$aus = Lauf 'LEER'
Check 'leere Warteschlange: OK, keine Auffälligkeit' ($aus -match 'keine auffälligen Warteschlangen' -and @($script:Findings).Count -eq 0)

# Sprachwechsel: auf Englisch erscheint der englische Text, der deutsche nicht mehr.
$script:ToolLanguage = 'en'
$ausEn = Lauf 'LEER'
Check 'Sprachwechsel auf Englisch: no notable queues' ($ausEn -match 'no notable queues' -and $ausEn -notmatch 'keine auffälligen')
$script:ToolLanguage = 'de'

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
