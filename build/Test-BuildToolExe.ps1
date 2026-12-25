<#
.SYNOPSIS
    Prüft, dass der EXE-Bau nur die EXE beendet, die er gleich überschreibt.

.DESCRIPTION
    Stop-RunningInstance wird aus dem Syntaxbaum von Build-ToolExe.ps1 gelesen und gegen
    nachgebildete Prozesse ausgeführt - es wird kein echter Prozess gestartet oder beendet:
      - gleicher Pfad (Schreibweise egal, auch relativ angegeben): beendet,
      - gleicher Name an anderem Ort: bleibt laufen,
      - Pfad nicht lesbar: bleibt laufen.
    Außerdem darf Build-ToolExe.ps1 an keiner anderen Stelle Prozesse suchen oder beenden.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path $hier 'Build-ToolExe.ps1' }
# New-ExePackage ruft den gemeinsamen Helfer - der muss geladen sein, bevor die aus dem
# Syntaxbaum geholte Funktion unten aufgerufen wird.
. (Join-Path $hier 'New-RelativeZip.ps1')

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Stop-RunningInstance' }, $true)
if (-not $def) { Write-Output '  FEHL Stop-RunningInstance fehlt'; exit 1 }
. ([scriptblock]::Create($def.Extent.Text))

$script:beendet = @()
function New-Prozess([int]$Id, $Path) {
    $p = [pscustomobject]@{ Id = $Id; Path = $Path }
    $p | Add-Member ScriptMethod Kill { $script:beendet += $this.Id }
    $p | Add-Member ScriptMethod WaitForExit { param($ms) $true } -PassThru
}
function Get-Process { param($Name, $ErrorAction) $script:gesucht = $Name; $script:prozesse }

$ordner = Join-Path ([IO.Path]::GetTempPath()) 'build-exe-test'
$ziel = [IO.Path]::GetFullPath((Join-Path $ordner 'Setup.exe'))
$script:prozesse = @((New-Prozess 1 $ziel), (New-Prozess 2 'E:\Setup.exe'), (New-Prozess 3 $null), (New-Prozess 4 $ziel.ToUpper()))

$null = Stop-RunningInstance -ExePath $ziel
Check 'sucht nach dem Namen der EXE' ($script:gesucht -eq 'Setup')
Check 'eigene EXE wird beendet, Schreibweise egal' (($script:beendet -contains 1) -and ($script:beendet -contains 4))
Check 'gleicher Name an anderem Ort bleibt laufen' ($script:beendet -notcontains 2)
Check 'ohne lesbaren Pfad bleibt er laufen' ($script:beendet -notcontains 3)

$script:beendet = @()
[void](New-Item -ItemType Directory -Force -Path $ordner)
Push-Location $ordner
try { $null = Stop-RunningInstance -ExePath '.\Setup.exe' } finally { Pop-Location; Remove-Item $ordner }
Check 'relativ angegebener Pfad wird aufgelöst' (($script:beendet -join ',') -eq '1,4')

$aussen = @($baum.FindAll({ param($a)
    ($a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -in 'Get-Process', 'Stop-Process', 'taskkill', 'taskkill.exe') -or
    ($a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and "$($a.Member)" -eq 'Kill') }, $true) |
    Where-Object { $_.Extent.StartOffset -lt $def.Extent.StartOffset -or $_.Extent.EndOffset -gt $def.Extent.EndOffset })
Check 'keine weitere Stelle sucht oder beendet Prozesse' ($aussen.Count -eq 0)
$aufrufe = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Stop-RunningInstance' }, $true))
Check 'der Bau ruft die Funktion auf' ($aufrufe.Count -eq 1)

# --- Paket in der EXE
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'New-ExePackage' }, $true)
. ([scriptblock]::Create($def.Extent.Text))
$ordner = Join-Path ([IO.Path]::GetTempPath()) "build-paket-$([guid]::NewGuid())"
$null = New-Item -ItemType Directory "$ordner\quelle\lib\tief"
try {
    'a' | Set-Content "$ordner\quelle\a.ps1"; 'b' | Set-Content "$ordner\quelle\lib\tief\b.txt"; 'c' | Set-Content "$ordner\quelle\nicht.txt"
    New-ExePackage -Source "$ordner\quelle" -Files 'lib', 'a.ps1' -Path "$ordner\x.pkg"
    $zip = [IO.Compression.ZipFile]::OpenRead("$ordner\x.pkg"); try { $namen = @($zip.Entries.FullName) -join ',' } finally { $zip.Dispose() }
    Check "das Paket enthält genau die genannten Dateien ($namen)" ($namen -eq 'a.ps1,lib/tief/b.txt')
    $meldung = try { New-ExePackage -Source "$ordner\quelle" -Files 'fehlt.txt' -Path "$ordner\y.pkg"; '' } catch { $_.Exception.Message }
    Check 'eine fehlende Datei bricht den Bau ab' ($meldung -match 'fehlt\.txt')
} finally { Remove-Item $ordner -Recurse -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
