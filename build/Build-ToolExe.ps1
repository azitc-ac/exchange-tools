<#
.SYNOPSIS
    Baut die EXE eines Werkzeugs aus seinem Hauptskript - für alle Werkzeuge derselbe Weg.

.DESCRIPTION
    Alle Werkzeuge mit EXE werden über dieses eine Skript gebaut, damit kein Werkzeug
    einen eigenen, abweichenden Bauweg hat. Was ein Werkzeug unterscheidet, steht in
    seiner release.psd1:

        Exe          Dateiname der EXE (fehlt er, wird keine gebaut)
        Title        Fenster-/Dateititel
        Description  Beschreibung in den Dateieigenschaften
        RequireAdmin $true, wenn die EXE erhöhte Rechte anfordern soll
        Icon         optionale .ico neben dem Hauptskript
        Package      optional: Dateien, die in der EXE stecken. Name = Dateiname des Pakets,
                     Folder = Ordner, in den ps2exe es beim Start schreibt, Files = Inhalt.
                     Das Hauptskript liest das Paket aus der EXE selbst, nicht aus dem Ordner.

    Die Version kommt immer aus $script:Version im Hauptskript - eine Quelle, kein
    zweiter Ort, an dem sie driften könnte.

    Ohne -Tool werden ALLE Werkzeuge gebaut, die eine Exe ausliefern. Das ist der Weg nach
    einem git pull: ein Aufruf, danach liegt neben jedem Hauptskript die passende EXE. Die
    EXE-Dateien stehen in .gitignore und kommen deshalb nie per git mit.

.EXAMPLE
    .\build\Build-ToolExe.ps1
    Baut alle Werkzeuge mit EXE. Ein Fehler bricht den Lauf nicht ab; am Ende steht eine Bilanz.

.EXAMPLE
    .\build\Build-ToolExe.ps1 -Tool LogViewer
    .\build\Build-ToolExe.ps1 -Tool LogViewer,ExchangeTester
    .\build\Build-ToolExe.ps1 -Tool LogViewer -Version 3.0.2
#>
[CmdletBinding()]
param(
    # Leer gelassen: alle Werkzeuge mit Exe-Eintrag in ihrer release.psd1.
    [string[]]$Tool,
    [string]$Repo,
    [string]$Version
)
$ErrorActionPreference = 'Stop'

function Stop-RunningInstance {
    # Eine laufende EXE lässt sich nicht überschreiben - vorher beenden. Aber nur genau die
    # Datei, die gebaut wird: Der Name allein reicht nicht, "Setup" heißt auch das Setup von
    # Exchange. Prozesse ohne lesbaren Pfad (fremde Rechte) bleiben ebenfalls unberührt.
    param([Parameter(Mandatory)][string]$ExePath)
    $ziel = [IO.Path]::GetFullPath($ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($ExePath))
    foreach ($p in @(Get-Process -Name ([IO.Path]::GetFileNameWithoutExtension($ziel)) -ErrorAction SilentlyContinue)) {
        if ($p.Path -ine $ziel) {
            Write-Output "Nicht beendet: PID $($p.Id), anderer Pfad ($($p.Path))"
            continue
        }
        Write-Output "Beende laufende Instanz (PID $($p.Id)) ..."
        $p.Kill(); [void]$p.WaitForExit(5000)
    }
}

function New-ExePackage {
    # Packt die Dateien für die EXE in ein ZIP. Feste Reihenfolge und '/' als Trenner. Eine fehlende
    # Datei bricht den Bau ab, sonst fällt sie erst beim Anwender auf.
    param([Parameter(Mandatory)][string]$Source, [Parameter(Mandatory)][string[]]$Files, [Parameter(Mandatory)][string]$Path)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $root = (Resolve-Path -LiteralPath $Source).ProviderPath.TrimEnd('\') + '\'
    $liste = foreach ($f in $Files) {
        $voll = Join-Path $root $f
        if (-not (Test-Path -LiteralPath $voll)) { throw "Für das Paket fehlt: $voll" }
        Get-ChildItem -LiteralPath $voll -Recurse -File -Force
    }
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($d in @($liste | Sort-Object FullName)) {
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $d.FullName, $d.FullName.Substring($root.Length).Replace('\', '/'), 'Optimal')
        }
    } finally { $zip.Dispose() }
}

# $PSScriptRoot kommt beim Start ueber -File in manchen Shells leer an; dann den
# eigenen Pfad anders ermitteln, sonst scheitert schon die Parameterbindung.
if (-not $Repo) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Repo = Split-Path $hier -Parent
}

# ------------------------------------------------------------------ Sammelbau
# Ohne -Tool ruft sich das Skript je Werkzeug selbst auf. Ein Fehler darf den Lauf nicht
# beenden: wer alles baut, will wissen WAS fehlschlug, nicht beim ersten Stolpern stehen.
if (-not $Tool) {
    $alle = @(Get-ChildItem $Repo -Directory |
              Where-Object { $_.Name -notmatch '^\.|^build$|^dist$' } |
              Where-Object { Test-Path (Join-Path $_.FullName 'release.psd1') } |
              Where-Object { (Import-PowerShellDataFile (Join-Path $_.FullName 'release.psd1')).Exe } |
              Sort-Object Name | Select-Object -ExpandProperty Name)

    if (-not $alle) { Write-Output 'Kein Werkzeug mit Exe-Eintrag gefunden.'; return }

    if (-not (Get-Module ps2exe -ListAvailable)) {
        throw "Das Modul ps2exe fehlt. Einmalig installieren mit: Install-Module ps2exe -Scope CurrentUser"
    }

    Write-Output ("Baue {0} Werkzeuge: {1}`n" -f $alle.Count, ($alle -join ', '))
    $ok = @(); $fehler = @()
    foreach ($t in $alle) {
        Write-Output "---- $t ----"
        try {
            & $MyInvocation.MyCommand.Path -Tool $t -Repo $Repo
            $ok += $t
        }
        catch {
            $fehler += [pscustomobject]@{ Tool = $t; Grund = $_.Exception.Message }
            Write-Output "  FEHL $t : $($_.Exception.Message)"
        }
    }

    Write-Output "`n==================== Bilanz ===================="
    Write-Output ("  gebaut:        {0}" -f ($ok.Count))
    if ($fehler) {
        Write-Output ("  fehlgeschlagen: {0}" -f $fehler.Count)
        $fehler | ForEach-Object { Write-Output ("    {0,-22} {1}" -f $_.Tool, $_.Grund) }
        exit 1
    }
    Write-Output '  alle Werkzeuge gebaut.'
    return
}

# Mehrere Werkzeuge ausdruecklich benannt: derselbe Weg, nur ohne Suchlauf.
if ($Tool.Count -gt 1) {
    if ($Version) { throw '-Version gilt nur fuer ein einzelnes Werkzeug.' }
    foreach ($t in $Tool) {
        Write-Output "---- $t ----"
        & $MyInvocation.MyCommand.Path -Tool $t -Repo $Repo
    }
    return
}
# Eigene Variable statt $Tool = $Tool[0]: die Zuweisung an einen als [string[]] deklarierten
# Parameter macht PowerShell sofort wieder zum Array, und Join-Path scheitert daran.
$Werkzeug = $Tool[0]

$ordner = Join-Path $Repo $Werkzeug
$metaPfad = Join-Path $ordner 'release.psd1'
if (-not (Test-Path $metaPfad)) { throw "Es gibt keine release.psd1 für '$Werkzeug': $metaPfad" }
$meta = Import-PowerShellDataFile $metaPfad

if (-not $meta.Exe) {
    Write-Output "$Werkzeug liefert keine EXE aus (kein Exe-Eintrag in release.psd1) - nichts zu bauen."
    return
}

Import-Module ps2exe -ErrorAction Stop
. (Join-Path $Repo 'build\Get-ToolVersion.ps1')

$in  = Join-Path $ordner $meta.Main
$out = Join-Path $ordner $meta.Exe
if (-not (Test-Path $in)) { throw "Hauptskript nicht gefunden: $in" }

if (-not $Version) {
    $Version = Get-ToolVersion -Path $in
    Write-Output "Version aus $($meta.Main): $Version"
}
else {
    # Eine ausdrücklich übergebene Version muss zum Skript passen, sonst lügt die Dateiversion.
    $null = Assert-ToolVersion -Path $in -Expected $Version
}

Stop-RunningInstance -ExePath $out

$p2e = @{
    inputFile   = $in
    outputFile  = $out
    noConsole   = $true     # alle EXE-Werkzeuge hier haben eine Oberfläche
    STA         = $true     # WinForms und WPF verlangen das
    title       = $(if ($meta.Title) { $meta.Title } else { $Werkzeug })
    description = $(if ($meta.Description) { $meta.Description } else { $Werkzeug })
    company     = 'azitc'
    product     = $Werkzeug
    version     = $Version
}
if ($meta.RequireAdmin) { $p2e.requireAdmin = $true }

$ico = Join-Path $ordner $(if ($meta.Icon) { $meta.Icon } else { "$Werkzeug.ico" })
if (Test-Path $ico) { $p2e.iconFile = $ico }

$paketOrdner = $null
if ($meta.Package) {
    $paketOrdner = Join-Path ([IO.Path]::GetTempPath()) "exe-paket-$([guid]::NewGuid().ToString('N').Substring(0, 8))"
    $null = New-Item -ItemType Directory -Path $paketOrdner
    $paket = Join-Path $paketOrdner $meta.Package.Name
    New-ExePackage -Source $ordner -Files $meta.Package.Files -Path $paket
    $p2e.embedFiles = @{ (Join-Path $meta.Package.Folder $meta.Package.Name) = $paket }
}
try { Invoke-ps2exe @p2e }
finally { if ($paketOrdner) { Remove-Item -LiteralPath $paketOrdner -Recurse -Force -ErrorAction SilentlyContinue } }

if (-not (Test-Path $out)) { throw "Build fehlgeschlagen: $($meta.Exe) wurde nicht erzeugt." }
Write-Output ("Gebaut: {0} ({1} KB)" -f $out, [math]::Round((Get-Item $out).Length / 1KB, 1))
