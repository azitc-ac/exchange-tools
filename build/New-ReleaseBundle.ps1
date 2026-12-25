<#
.SYNOPSIS
    Packs a tool folder into <Tool>-<Version>.zip for its release.

.DESCRIPTION
    Single implementation for the release workflow and build/Test-ReleaseBundle.ps1,
    so the test checks exactly what ships.

    Left out of the ZIP:
    - release.psd1 and .gitignore (build metadata)
    - every file listed in Artifacts: it is attached to the release on its own,
      e.g. the EXE. A file that is only named in Exe but not in Artifacts stays in
      the ZIP.

.OUTPUTS
    Full path of the ZIP.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$Tool,
    [Parameter(Mandatory)][string]$Version,
    [string]$OutDir = 'dist',
    [string]$Repo = (Get-Location).Path,
    [string]$StageRoot = $(if ($env:RUNNER_TEMP) { $env:RUNNER_TEMP } else { $env:TEMP })
)
$ErrorActionPreference = 'Stop'

$src = Join-Path $Repo $Tool
$meta = Import-PowerShellDataFile (Join-Path $src 'release.psd1')

$stage = Join-Path $StageRoot "bundle/$Tool"
if (Test-Path $stage) { Remove-Item $stage -Recurse -Force }
New-Item -ItemType Directory -Force -Path $stage | Out-Null
Copy-Item (Join-Path $src '*') $stage -Recurse -Force

$exclude = @('release.psd1', '.gitignore') + @($meta.Artifacts | Where-Object { $_ })
# -Include only works with a wildcard in the path; -Force also catches hidden files.
Get-ChildItem "$stage\*" -Include $exclude -Recurse -Force | Remove-Item -Force

if (-not (Test-Path $OutDir)) { New-Item -ItemType Directory -Force -Path $OutDir | Out-Null }
$zip = Join-Path (Resolve-Path $OutDir) "$Tool-$Version.zip"
if (Test-Path -LiteralPath $zip) { Remove-Item -LiteralPath $zip -Force }
# Nicht Compress-Archive: das schreibt unter Windows '\' als Trenner in die ZIP-Eintraege.
# Das ist nicht ZIP-konform (die Spec verlangt '/') und laesst Entpacker unter Linux/macOS
# die Pfade als flache Namen mit Backslash lesen. Darum derselbe Weg wie build/Build-ToolExe.ps1.
Add-Type -AssemblyName System.IO.Compression.FileSystem
# Eintragsnamen relativ zum Stage ueber -Name holen, NICHT per Substring auf $d.FullName:
# Resolve-Path und FullName koennen 8.3-Kurznamen unterschiedlich darstellen (auf GitHub-
# Runnern steckt im TEMP-Pfad ein Kurzname wie RUNNER~1), dann schneidet Substring falsch ab.
# -Name liefert den Pfad relativ zum Stage und ist davon unabhaengig.
$archive = [IO.Compression.ZipFile]::Open($zip, 'Create')
try {
    foreach ($rel in @(Get-ChildItem -LiteralPath $stage -Recurse -File -Force -Name | Sort-Object)) {
        $full  = Join-Path $stage $rel
        $entry = $rel.Replace('\', '/')
        $null  = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($archive, $full, $entry, 'Optimal')
    }
} finally { $archive.Dispose() }
$zip
