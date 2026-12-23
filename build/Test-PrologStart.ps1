<#
.SYNOPSIS
    Prüft den Start-Prolog: Rückfragen, Verhalten ohne Bediener und das Nachinstallieren fehlender Module.

.DESCRIPTION
    Read-Host, Get-Module und die Installationsbefehle sind Attrappen, es wird nichts installiert.
    Mit -Rueckbau wird jede geprüfte Eigenschaft einmal ausgebaut; jeder Umbau muss auffallen.
#>
[CmdletBinding()]
param([string]$Repo, [switch]$Rueckbau, [string]$Quelle)
if (-not $Repo) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
    $Repo = Split-Path $hier -Parent
}
$ErrorActionPreference = 'Stop'
$original = Join-Path $Repo 'build\Prolog.Start.ps1'
if (-not $Quelle) { $Quelle = $original }

if ($Rueckbau) {
    $umbauten = @(
        @{ Name = 'Prüfung der Eingabe';      Alt = 'if ($Check) { & $Check $value }'; Neu = '$null' }
        @{ Name = 'Vorschlagswert';           Alt = 'if (-not $value) { $value = $Default }'; Neu = '' }
        @{ Name = 'Anführungszeichen';        Alt = ".Trim().Trim('`"')"; Neu = '.Trim()' }
        @{ Name = 'Abbruch ohne Bediener';    Alt = 'if (-not [Environment]::UserInteractive) { return $false }'; Neu = 'return $true' }
        @{ Name = 'Obergrenze der Auswahl';   Alt = ' -and $number -le $Options.Count'; Neu = '' }
        @{ Name = 'Vorgabe Nein';             Alt = 'if (-not $value) { return [bool]$DefaultYes }'; Neu = 'if (-not $value) { return $true }' }
        @{ Name = 'Mindestversion';           Alt = '$_.Version -ge [Version]$MinimumVersion'; Neu = '$true' }
        @{ Name = 'Installieren';             Alt = 'Install-Module -Name'; Neu = '$null = Write-Output -InputObject' }
        @{ Name = 'Nur für den Benutzer';     Alt = '-Scope CurrentUser -Repository'; Neu = '-Scope AllUsers -Repository' }
        @{ Name = 'Nachsehen nach dem Installieren'; Alt = "    if (-not `$module) {`n        throw"; Neu = "    if (`$false) {`n        throw" }
    )
    $offen = 0
    $text = [IO.File]::ReadAllText($original, [Text.Encoding]::UTF8)
    foreach ($u in $umbauten) {
        if (-not $text.Contains($u.Alt)) { Write-Output "  FEHL $($u.Name): Stelle nicht gefunden"; $offen++; continue }
        $tmp = Join-Path $env:TEMP ("prolog-start-{0}.ps1" -f [guid]::NewGuid().ToString('N'))
        try {
            [IO.File]::WriteAllText($tmp, $text.Replace($u.Alt, $u.Neu), (New-Object Text.UTF8Encoding $true))
            $null = & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Repo $Repo -Quelle $tmp
            if ($LASTEXITCODE -eq 0) { Write-Output "  FEHL $($u.Name): Umbau nicht bemerkt"; $offen++ } else { Write-Output "  OK   $($u.Name): Umbau bemerkt" }
        } finally { Remove-Item $tmp -ErrorAction SilentlyContinue }
    }
    if ($offen) { exit 1 }
    exit 0
}

. $Quelle
$script:ToolLanguage = 'de'; $script:ToolIsGui = $false
$script:pass = 0; $script:fail = 0
function Pruefe([string]$Name, [bool]$Gut) { if ($Gut) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" } }
function Fehler([scriptblock]$Block) { try { $null = & $Block; '' } catch { "$($_.Exception.Message)" } }

# --- ohne Bediener: dieser Prozess hat mit -NonInteractive keinen
$kopf = ". '$Quelle'; `$script:ToolLanguage='de';"
$ohne = & powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command "$kopf Test-ToolInteractive"
Pruefe 'NonInteractive gilt als ohne Bediener' ("$ohne" -eq 'False')

# --- Rückfragen, Eingaben aus einer Liste
$script:antworten = New-Object Collections.Queue
$script:gefragt = 0
function Read-Host { param($Prompt, [switch]$AsSecureString) $script:gefragt++; if ($script:gefragt -gt 50) { throw 'Endlosschleife' }; if ($script:antworten.Count) { $script:antworten.Dequeue() } else { '' } }
function Write-Host { param($Object, $ForegroundColor) }
function Setze { $script:gefragt = 0; $script:antworten.Clear(); foreach ($a in $args) { $script:antworten.Enqueue($a) } }
$echt = ${function:Test-ToolInteractive}
function Test-ToolInteractive { $true }

Setze 'abc'; Pruefe 'Eingabe wird übernommen' ((Read-ToolValue -Prompt P) -eq 'abc')
Setze ''; Pruefe 'Enter nimmt den Vorschlag' ((Fehler { $script:w = Read-ToolValue -Prompt P -Default 'x1' }) -eq '' -and $script:w -eq 'x1')
Setze '' '' 'spät'; Pruefe 'Pflichtangabe fragt weiter' ((Read-ToolValue -Prompt P) -eq 'spät' -and $script:gefragt -eq 3)
Setze ''; Pruefe 'freiwillige Angabe darf leer bleiben' ((Read-ToolValue -Prompt P -Optional) -eq '' -and $script:gefragt -eq 1)
Setze '"C:\Mit Leer\a"'; Pruefe 'Anführungszeichen um einen Pfad fallen weg' ((Read-ToolValue -Prompt P) -eq 'C:\Mit Leer\a')
Setze 'schlecht' 'gut'; Pruefe 'ungültige Eingabe fragt erneut' ((Read-ToolValue -Prompt P -Check { param($v) if ($v -ne 'gut') { 'nein' } }) -eq 'gut' -and $script:gefragt -eq 2)
Setze '2'; Pruefe 'Auswahl liefert den Index' ((Read-ToolChoice -Prompt P -Options a, b, c) -eq 1)
Setze ''; Pruefe 'Auswahl: Enter nimmt die Vorgabe' ((Read-ToolChoice -Prompt P -Options a, b, c -Default 2) -eq 2)
Setze '0' '4' 'x' '3'; Pruefe 'Auswahl: nur gültige Nummern' ((Read-ToolChoice -Prompt P -Options a, b, c) -eq 2 -and $script:gefragt -eq 4)

Setze 'x' 'ja'; Pruefe 'Ja/Nein: nur gültige Antworten' ((Read-ToolYesNo -Prompt P) -and $script:gefragt -eq 2)
Setze ''; Pruefe 'Ja/Nein: Enter ist ohne -DefaultYes ein Nein' (-not (Read-ToolYesNo -Prompt P))
function Test-ToolInteractive { $false }
Setze
Pruefe 'ohne Bediener: Ja/Nein nimmt die Vorgabe' (-not (Read-ToolYesNo -Prompt P) -and (Read-ToolYesNo -Prompt P -DefaultYes) -and $script:gefragt -eq 0)
$m = Fehler { Read-ToolValue -Prompt 'Postfach' -ParameterName Mailbox }
Pruefe 'ohne Bediener: Abbruch nennt den Parameter' ($m -match '-Mailbox' -and $script:gefragt -eq 0)
Pruefe 'ohne Bediener: Vorschlag gilt' ((Read-ToolValue -Prompt P -Default 'v') -eq 'v' -and $script:gefragt -eq 0)
Pruefe 'ohne Bediener: Auswahl bricht ab' ((Fehler { Read-ToolChoice -Prompt P -Options a, b -ParameterName '-A oder -B' }) -match '-A oder -B')
$script:ToolLanguage = 'en'
Pruefe 'englische Texte' ((Fehler { Read-ToolValue -Prompt 'Mailbox' -ParameterName Mailbox }) -match 'passed as parameter -Mailbox\. Missing: Mailbox')
$script:ToolLanguage = 'de'

# --- Nachinstallieren
$script:da = @(); $script:install = $null; $script:installWirkt = $true; $script:installFehler = $false
function Get-Module { param([switch]$ListAvailable, [Parameter(Position = 0)]$Name) $script:da }
function Get-PackageProvider { param([switch]$ListAvailable, $Name) }
function Install-PackageProvider { param($Name, $MinimumVersion, $Scope, [switch]$Force) $script:nuget = $Scope }
function Install-Module {
    param($Name, $MinimumVersion, $Scope, $Repository, [switch]$Force, [switch]$AllowClobber)
    if ($script:installFehler) { throw 'kein Netz' }
    $script:install = [pscustomobject]@{ Name = $Name; Scope = $Scope; Force = [bool]$Force }
    if ($script:installWirkt) { $script:da = @([pscustomobject]@{ Name = $Name; Version = [Version]'3.9.0' }) }
}
function Write-Progress { }

$script:da = @([pscustomobject]@{ Name = 'M'; Version = [Version]'3.7.0' })
$r = Install-ToolModule -Name M -MinimumVersion 3.6.0
Pruefe 'vorhandenes Modul: nichts installiert' ($null -eq $script:install -and $r.Version -eq [Version]'3.7.0')
$script:da = @([pscustomobject]@{ Name = 'M'; Version = [Version]'2.0.5' })
$r = Install-ToolModule -Name M -MinimumVersion 3.6.0
Pruefe 'zu altes Modul wird erneuert' ($script:install.Name -eq 'M' -and $r.Version -eq [Version]'3.9.0')
$script:da = @(); $script:install = $null
$null = Fehler { Install-ToolModule -Name M -MinimumVersion 3.6.0 }
Pruefe 'fehlendes Modul: nur für den Benutzer, ohne Rückfrage' ($script:install.Scope -eq 'CurrentUser' -and $script:install.Force -and $script:nuget -eq 'CurrentUser')
$script:da = @(); $script:installWirkt = $false
Pruefe 'installiert, aber nicht auffindbar: Abbruch mit Rat' ((Fehler { Install-ToolModule -Name M -MinimumVersion 3.6.0 }) -match 'neues PowerShell-Fenster')
$script:installFehler = $true
Pruefe 'kein Internet: Grund und Ausweg genannt' ((Fehler { Install-ToolModule -Name M -MinimumVersion 3.6.0 }) -match 'kein Netz[\s\S]*Save-Module')

Write-Output "`n================ Bestanden: $($script:pass)   Fehlgeschlagen: $($script:fail) ================"
if ($script:fail) { exit 1 }
if ($Quelle -eq $original) {
    Write-Output "`nGegenproben:"
    & powershell.exe -NoProfile -ExecutionPolicy Bypass -File $PSCommandPath -Repo $Repo -Rueckbau
    exit $LASTEXITCODE
}
