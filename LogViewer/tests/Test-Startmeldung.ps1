<#
.SYNOPSIS
    Prüft die Meldungen des LogViewers beim Start mit falschem Pfad und ohne geladene Datei.

.DESCRIPTION
      - ein Pfad, den es nicht gibt, wird gemeldet statt ein leeres Fenster zu zeigen,
      - ohne Datei bleibt der Hinweis in der Statuszeile stehen, auch nach dem SMTP-Dialog.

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
function Hole-Funktion($Baum, [string]$Name) {
    $d = $Baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $Name }, $true)
    if ($d) { $d.Extent.Text } else { "function $Name { throw '$Name fehlt' }" }
}

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$tabelle = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$script:TextTable' }, $true)
. ([scriptblock]::Create($tabelle.Extent.Text)); $script:T = $script:TextTable.de
. ([scriptblock]::Create((Hole-Funktion $baum 'Update-Status')))
$statusLabel = [pscustomobject]@{ Text = '' }
$s = @{ FilePath = ''; Mode = 'CSV'; Delimiter = ','; FilterActive = $false; VirtualRows = @(); FilteredRows = @() }
Update-Status
Check 'ohne Datei bleibt der Hinweis stehen' ($statusLabel.Text -eq $script:T.NoFile)
$s.FilePath = 'C:\Logs\app.csv'; Update-Status
Check 'mit Datei Name und Zeilenzahl' ($statusLabel.Text -match '^app\.csv  \|  0 Zeilen')

# Startblock: Pfadprüfung und Meldung, das Fenster ist durch einen Merker ersetzt.
$pruefung = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(\$Path -and' }, $true).Extent.Text
$start = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(\$resolved\)' }, $true).Extent.Text
$start = $start -replace '\[void\]\[System\.Windows\.Forms\.MessageBox\]::Show\(\$form, (\(.*?\)), .*?\)(\r?\n)', '$script:meldung = $1$2'
$block = [scriptblock]::Create("param(`$Path)`n`$resolved = `$null; `$Mode = 'Auto'`n$pruefung`n$start")
function Open-File($fp) { $script:geoeffnet = $fp }
foreach ($fall in @(@('X:\gibt\es\nicht.log', $true, 'fehlende Datei'), @($hier, $true, 'Ordner statt Datei'), @('', $false, 'kein Pfad'))) {
    $script:meldung = ''; $script:geoeffnet = ''; & $block $fall[0]
    Check "$($fall[2]): Meldung $(if ($fall[1]) { 'mit Pfad' } else { 'entfällt' })" (-not $script:geoeffnet -and $(if ($fall[1]) { $script:meldung -like "Datei nicht gefunden*$($fall[0])" } else { -not $script:meldung }))
}
$script:meldung = ''; & $block $Skript
Check 'vorhandene Datei wird geöffnet' ($script:geoeffnet -and -not $script:meldung)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
