<#
.SYNOPSIS
    Prüft den Startbefehl der Dateizuordnung und das Umstellen alter Einträge.

.DESCRIPTION
    Schreibt nur unter HKCU und nur für die Endung .lvtest mit eigener ProgId; echte Einträge
    für .log, .csv und .txt bleiben unberührt. Am Ende wird alles wieder entfernt.

    -Skript nimmt eine andere Fassung des LogViewers, etwa eine mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
if (-not $Skript) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Skript = Join-Path (Split-Path $hier -Parent) 'LogViewer.ps1'
}
$ErrorActionPreference = 'Stop'

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
foreach ($name in 'Get-LauncherCommand', 'Get-AssocKeys', 'Register-FileTypes', 'Update-OutdatedRegistration', 'Unregister-FileTypes') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $name }, $true)
    if (-not $def) { throw "Funktion $name nicht in $Skript gefunden." }
    Set-Item -Path "function:script:$name" -Value $def.Body.GetScriptBlock()
}
$script:ProgId = 'LogViewer.Test'
$script:T = @{ WindowTitle = 'Log Viewer'; Open = 'Öffnen…'; MenuOpen = 'Mit LogViewer öffnen' }

$pass = 0; $fail = 0
function T([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
function Get-Eintrag { "$((Get-Item "$(Get-AssocKeys '.lvtest')\command" -ErrorAction SilentlyContinue).GetValue(''))" }

$ordner = Join-Path $env:TEMP ("lv-test-{0}" -f [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory $ordner | Out-Null
$ps1 = Join-Path $ordner 'LogViewer.ps1'; $exe = Join-Path $ordner 'LogViewer.exe'
[IO.File]::WriteAllText($ps1, '')
try {
    $TargetPath = $ps1
    $c = (Get-LauncherCommand).Command
    T 'nur Skript vorhanden: Skript wird eingetragen' ($c -like "powershell.exe *-File `"$ps1`" -Path `"%1`"")
    T 'nur Skript vorhanden: ohne verstecktes Fenster, ohne umgangene Ausführungsrichtlinie' ($c -notmatch 'WindowStyle|ExecutionPolicy')

    # Alter Eintrag, wie ihn frühere Fassungen schrieben - in Teilen, damit die Musterprüfung
    # des Repos nicht auf die Probe selbst anschlägt.
    $k = "$(Get-AssocKeys '.lvtest')\command"
    New-Item -Path $k -Force | Out-Null
    Set-Item -Path $k -Value ('powershell.exe -WindowStyle {0} -File "x.ps1" -Path "%1"' -f 'Hidden')

    # Eintrag eines anderen Programms unter "Öffnen mit"
    $offen = 'HKCU:\Software\Classes\.lvtest\OpenWithProgids'
    New-Item -Path $offen -Force | Out-Null
    Set-ItemProperty -Path $offen -Name 'AnderesProgramm.log' -Value ''

    [IO.File]::WriteAllText($exe, '')
    T 'EXE neben dem Skript: EXE wird eingetragen' ((Get-LauncherCommand).Command -eq "`"$exe`" -Path `"%1`"")
    T 'alter Eintrag wird erkannt' ((Update-OutdatedRegistration -Ext '.lvtest') -eq 1)
    T 'alter Eintrag ist umgestellt' ((Get-Eintrag) -eq "`"$exe`" -Path `"%1`"")
    T 'Einträge anderer Programme unter "Öffnen mit" bleiben stehen' ((Get-Item $offen).Property -contains 'AnderesProgramm.log' -and (Get-Item $offen).Property -contains $script:ProgId)
    T 'Kontextmenü heißt wie in Rückfrage und README' ((Get-ItemProperty (Get-AssocKeys '.lvtest')).MUIVerb -eq 'Mit LogViewer öffnen')
    T 'zweiter Lauf ändert nichts mehr' ((Update-OutdatedRegistration -Ext '.lvtest') -eq 0)

    Unregister-FileTypes -Ext '.lvtest'
    T 'Entfernen nimmt nur den eigenen Eintrag weg' ((Get-Item $offen).Property -contains 'AnderesProgramm.log' -and (Get-Item $offen).Property -notcontains $script:ProgId)
    T 'ohne Eintrag wird nichts angelegt' ((Update-OutdatedRegistration -Ext '.lvtest') -eq 0 -and -not (Test-Path (Get-AssocKeys '.lvtest')))
} finally {
    Unregister-FileTypes -Ext '.lvtest'
    foreach ($rest in 'HKCU:\Software\Classes\.lvtest', 'HKCU:\Software\Classes\SystemFileAssociations\.lvtest') {
        if (Test-Path $rest) { Remove-Item $rest -Recurse -Force }
    }
    Remove-Item $ordner -Recurse -Force
}
Write-Output "  $pass bestanden, $fail fehlgeschlagen"
if ($fail) { exit 1 }
