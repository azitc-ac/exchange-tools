<#
.SYNOPSIS
    Prüft, dass Get-Help zu jedem Werkzeugskript eine Kurzbeschreibung findet.

.DESCRIPTION
    Steht #Requires ohne Leerzeile über dem Hilfeblock, zählt PowerShell beides als einen Kommentar
    und findet keine Hilfe.

.PARAMETER Wurzel
    Anderer Ordner statt des Repos, für die Gegenprobe.
#>
[CmdletBinding()]
param([string]$Wurzel)
$ErrorActionPreference = 'Stop'
if (-not $Wurzel) { $Wurzel = Split-Path $PSScriptRoot -Parent }

function Get-FehlendeHilfe([string]$Ordner) {
    foreach ($werkzeug in Get-ChildItem -LiteralPath $Ordner -Directory | Where-Object Name -notin 'build', '.git', '.github') {
        foreach ($skript in Get-ChildItem -LiteralPath $werkzeug.FullName -Filter *.ps1) {
            $hilfe = [Management.Automation.Language.Parser]::ParseFile($skript.FullName, [ref]$null, [ref]$null).GetHelpContent()
            if (-not $hilfe -or -not "$($hilfe.Synopsis)".Trim()) { "$($werkzeug.Name)\$($skript.Name)" }
        }
    }
}

# Gegenprobe: Der Fehler selbst muss auffallen, das richtige Skript nicht.
$probe = Join-Path ([IO.Path]::GetTempPath()) ('hilfe-' + [guid]::NewGuid().ToString('N'))
try {
    $null = New-Item -ItemType Directory -Path (Join-Path $probe 'W') -Force
    $block = "<#`n.SYNOPSIS`n    Text`n#>`nparam()`n"
    [IO.File]::WriteAllText((Join-Path $probe 'W\direkt.ps1'), "#Requires -Version 5.1`n$block")
    [IO.File]::WriteAllText((Join-Path $probe 'W\abstand.ps1'), "#Requires -Version 5.1`n`n$block")
    $gefunden = @(Get-FehlendeHilfe $probe) -join ','
    if ($gefunden -ne 'W\direkt.ps1') { Write-Output "  FEHL Gegenprobe meldet '$gefunden'"; exit 1 }
} finally { Remove-Item -LiteralPath $probe -Recurse -Force -ErrorAction SilentlyContinue }

$fehlt = @(Get-FehlendeHilfe $Wurzel)
if ($fehlt) { $fehlt | ForEach-Object { Write-Output "  FEHL $_ : Get-Help findet keine .SYNOPSIS" }; exit 1 }
Write-Output '  OK   Get-Help findet zu jedem Skript eine Kurzbeschreibung.'
