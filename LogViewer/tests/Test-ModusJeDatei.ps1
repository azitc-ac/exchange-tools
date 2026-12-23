<#
.SYNOPSIS
    Prüft, dass der LogViewer das Format bei jeder Datei neu erkennt.

.DESCRIPTION
      - ein Klick auf einen Modus gilt für die geöffnete Datei, die nächste wird neu erkannt,
      - dieselbe Datei behält den gewählten Modus, wenn sie erneut geöffnet wird,
      - -Mode auf der Befehlszeile gilt nur für die damit geöffnete Datei.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'LogViewer.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
foreach ($fn in 'Open-File', 'Switch-To') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    . ([scriptblock]::Create($def.Extent.Text))
}

# Die Erkennung ist durch die Dateiendung ersetzt, das Laden durch einen Merker.
function Get-AutoMode([string]$path) { if ($path -like '*.csv') { 'CSV' } else { 'W3C' } }
function Set-ModeButtons([string]$active) { $script:knopf = $active }
function Invoke-FullLoad { $script:geladen = $s.Mode }
function Test-Path { param($LiteralPath) $true }
$script:T = @{ WindowTitle = 'Log Viewer' }
$form = [pscustomobject]@{ Text = '' }
$timer = New-Object psobject | Add-Member -MemberType ScriptMethod -Name Start -Value { } -PassThru
function Neu { $script:s = @{ FilePath = ''; Mode = 'CSV'; ManualMode = $false; LastWriteTime = $null; LastLength = 0L } }

Neu; Open-File 'C:\Logs\a.csv'; Switch-To 'Text'
Check 'Klick gilt für die geöffnete Datei' ($script:geladen -eq 'Text')
Open-File 'C:\Logs\A.csv'
Check 'dieselbe Datei behält den Modus' ($script:geladen -eq 'Text' -and $script:knopf -eq 'Text')
Open-File 'C:\Logs\b.log'
Check 'die nächste Datei wird neu erkannt' ($script:geladen -eq 'W3C' -and $script:knopf -eq 'W3C')

# Startzeile mit -Mode, aus dem Skript geholt
$zeile = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(\$resolved\)' }, $true).Clauses[0].Item2.Extent.Text
$start = [scriptblock]::Create($zeile.Substring(1, $zeile.Length - 2))
Neu; $resolved = 'C:\Logs\a.csv'; $Mode = 'DateTime'; . $start
Check '-Mode gilt für die damit geöffnete Datei' ($script:geladen -eq 'DateTime' -and $script:knopf -eq 'DateTime')
Open-File 'C:\Logs\c.csv'
Check '-Mode gilt nicht für die nächste' ($script:geladen -eq 'CSV')
Neu; $Mode = 'Auto'; . $start
Check 'ohne -Mode wird erkannt' ($script:geladen -eq 'CSV')

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
