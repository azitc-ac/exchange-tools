<#
.SYNOPSIS
    Prüft, dass Save-DeliveryEvidence das neueste Protokoll am Namen erkennt.

.DESCRIPTION
    Bei offenen Protokollen steht im Verzeichnis eine alte Zeit. Maßgeblich sind deshalb Tag, Stunde
    und laufende Nummer im Dateinamen, erst danach die Zeit.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Save-DeliveryEvidence.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Get-NewestLog' }, $true)
if (-not $def) { Write-Output '  FEHL Get-NewestLog fehlt'; exit 1 }
. ([scriptblock]::Create($def.Extent.Text))
function Datei($n, $z) { [pscustomobject]@{ Name = $n; LastWriteTime = [datetime]$z } }

$tage = @((Datei 'CONNECTLOG20261222-1.LOG' '2026-12-21T20:16'), (Datei 'CONNECTLOG20261218-1.LOG' '2026-12-22T17:54'))
Check 'jüngerer Tag trotz älterer Zeit' ((Get-NewestLog $tage).Name -eq 'CONNECTLOG20261222-1.LOG')
$nr = @((Datei 'SEND2026122201-10.LOG' '2026-12-22T01:05'), (Datei 'SEND2026122201-9.LOG' '2026-12-22T01:50'))
Check 'Nummer 10 ist jünger als 9' ((Get-NewestLog $nr).Name -eq 'SEND2026122201-10.LOG')
$fremd = @((Datei 'a.log' '2026-12-22T01:05'), (Datei 'b.log' '2026-12-21T01:05'))
Check 'ohne Datum im Namen zählt die Zeit' ((Get-NewestLog $fremd).Name -eq 'a.log')
Check 'leerer Ordner: nichts' ($null -eq (Get-NewestLog @()))
$rest = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.Extent.Text -match '^Sort-Object LastWriteTime' }, $true))
Check 'keine Auswahl nur nach Zeit im Skript' ($rest.Count -eq 0)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
