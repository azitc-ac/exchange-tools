<#
.SYNOPSIS
    Prüft den EML-Export des Queue Viewers mit Attrappen - ohne Exchange, ohne Netzwerk.

.DESCRIPTION
    Geprüft wird vor allem, was still schiefgehen kann:
      - eine vorher angehaltene Nachricht bleibt angehalten (sonst würde der Export sie zustellen),
      - eine selbst angehaltene wird wieder fortgesetzt, auch wenn der Export scheitert,
      - eine vorhandene Datei wird ersetzt, nicht verlängert,
      - für einen anderen Server laufen alle Befehle in dessen Sitzung, und die wird geschlossen.

    -Skript nimmt eine andere Fassung des Werkzeugs, etwa eine mit zurückgebautem Schutz:
    damit lässt sich zeigen, dass die Prüfungen wirklich anschlagen.
#>
[CmdletBinding()]
param([string]$Skript)
if (-not $Skript) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Queue Viewer replacement.ps1'
}
$ErrorActionPreference = 'Stop'

# Get-ToolText lebt im Prolog, der hier nicht mitläuft; Sprache festnageln (Englisch hält die
# bisherigen englischen Erwartungen grün).
$script:ToolLanguage = 'en'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
foreach ($name in 'Invoke-QueueCommand', 'Export-QueueMessage') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $name }, $true)
    if (-not $def) { throw "Funktion $name nicht in $Skript gefunden." }
    Set-Item -Path "function:script:$name" -Value $def.Body.GetScriptBlock()
}

$pass = 0; $fail = 0
function T([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

# Attrappen. $global, weil die Sitzungs-Attrappe aus einem zweiten Runspace dieselbe Tabelle nutzt.
$z = [hashtable]::Synchronized(@{ Status = 'Ready'; Teile = @(); ExportFehler = $false; ResumeFehler = $false; Rufe = (New-Object System.Collections.ArrayList) })
$attrappen = @{
    'Get-Message'     = { [CmdletBinding()] param($Identity) [void]$z.Rufe.Add("Get@$wo"); if ($z.Status -ne 'weg') { [pscustomobject]@{ Identity = $Identity; Status = $z.Status } } }
    'Suspend-Message' = { [CmdletBinding()] param($Identity, [bool]$Confirm) [void]$z.Rufe.Add("Suspend@$wo"); $z.Status = 'Suspended' }
    'Resume-Message'  = { [CmdletBinding()] param($Identity, [bool]$Confirm) [void]$z.Rufe.Add("Resume@$wo"); if ($z.ResumeFehler) { Write-Error 'Resume kaputt' } else { $z.Status = 'Ready' } }
    'Export-Message'  = { [CmdletBinding()] param($Identity) [void]$z.Rufe.Add("Export@$wo"); if ($z.ExportFehler) { Write-Error 'Export kaputt'; return }; foreach ($t in $z.Teile) { [pscustomobject]@{ FileData = [byte[]]$t } } }
}
$wo = 'hier'
foreach ($k in $attrappen.Keys) { Set-Item "function:script:$k" $attrappen[$k] }

# Zweiter Runspace als Ersatz für die Exchange-Sitzung des anderen Servers.
$rs = [runspacefactory]::CreateRunspace(); $rs.Open()
$rs.SessionStateProxy.SetVariable('z', $z); $rs.SessionStateProxy.SetVariable('wo', 'dort')
foreach ($k in $attrappen.Keys) {
    $ps = [PowerShell]::Create(); $ps.Runspace = $rs
    [void]$ps.AddCommand('Set-Item').AddParameter('Path', "function:global:$k").AddParameter('Value', $attrappen[$k].ToString()).Invoke()
    $ps.Dispose()
}
$script:auf = 0; $script:zu = 0; $script:uri = ''
function New-PSSessionOption { param($OpenTimeout, $OperationTimeout) }
function New-PSSession { [CmdletBinding()] param($ConfigurationName, $ConnectionUri, $Authentication, $SessionOption) $script:auf++; $script:uri = "$ConnectionUri"; [pscustomobject]@{ Runspace = $rs } }
function Remove-PSSession { param($s) $script:zu++ }

$datei = Join-Path $env:TEMP ("qv-test-{0}.eml" -f [guid]::NewGuid().ToString('N'))
$lokal = "$env:COMPUTERNAME\5\77"; $fern = 'ANDERER01\5\77'
function Neu([string]$Status) { $z.Status = $Status; $z.Teile = @(@(65, 66), @(67)); $z.ExportFehler = $false; $z.ResumeFehler = $false; $z.Rufe.Clear() }
function Lauf([string]$Id) { try { @{ Hinweis = "$(Export-QueueMessage -Identity $Id -Path $datei)"; Fehler = '' } } catch { @{ Hinweis = ''; Fehler = $_.Exception.Message } } }

try {
    Neu 'Ready'
    [IO.File]::WriteAllText($datei, 'alter Inhalt')
    $r = Lauf $lokal
    T 'lokal: Datei wird ersetzt und enthält alle Teile' ([IO.File]::ReadAllText($datei) -ceq 'ABC')
    T 'lokal: angehalten, exportiert, fortgesetzt' (($z.Rufe -join ',') -eq 'Get@hier,Suspend@hier,Export@hier,Resume@hier')
    T 'lokal: kein Hinweis, kein Fehler, keine Sitzung' (-not $r.Hinweis -and -not $r.Fehler -and $script:auf -eq 0)

    Neu 'Suspended'
    [void](Lauf $lokal)
    T 'vorher angehalten: bleibt angehalten' ($z.Status -eq 'Suspended' -and -not ($z.Rufe -like 'Resume*'))

    Neu 'Ready'; $z.ExportFehler = $true; Remove-Item $datei -Force
    $r = Lauf $lokal
    T 'Export scheitert: Fehler gemeldet' ($r.Fehler -match 'Export kaputt')
    T 'Export scheitert: Nachricht trotzdem fortgesetzt, keine Datei' ($z.Status -eq 'Ready' -and -not (Test-Path $datei))

    Neu 'Ready'; $z.Teile = @()
    $r = Lauf $lokal
    T 'leerer Export: Fehler statt leerer Datei' ($r.Fehler -and -not (Test-Path $datei))

    Neu 'Ready'; $z.ResumeFehler = $true
    $r = Lauf $lokal
    T 'Fortsetzen scheitert: Hinweis' ($r.Hinweis -match 'still suspended')
    Neu 'Ready'; $z.ResumeFehler = $true; $z.ExportFehler = $true
    $r = Lauf $lokal
    T 'Export und Fortsetzen scheitern: beides gemeldet' ($r.Fehler -match 'Export kaputt' -and $r.Fehler -match 'still suspended')

    Neu 'weg'
    $r = Lauf $lokal
    T 'Nachricht schon zugestellt: Fehler, nichts angehalten' ($r.Fehler -match 'not found' -and -not ($z.Rufe -like 'Suspend*'))

    Neu 'Ready'; $script:auf = 0; $script:zu = 0
    $r = Lauf $fern
    T 'anderer Server: alle Befehle in dessen Sitzung' (($z.Rufe -join ',') -eq 'Get@dort,Suspend@dort,Export@dort,Resume@dort')
    T 'anderer Server: Datei hier geschrieben' ((Test-Path $datei) -and [IO.File]::ReadAllText($datei) -ceq 'ABC')
    T 'anderer Server: Exchange-Endpunkt, Sitzung geschlossen' ($script:uri -eq 'http://ANDERER01/PowerShell/' -and $script:auf -eq 1 -and $script:zu -eq 1)
    Neu 'Ready'; $z.ExportFehler = $true; $script:zu = 0
    $r = Lauf $fern
    T 'anderer Server, Export scheitert: Fehler, fortgesetzt, Sitzung geschlossen' ($r.Fehler -match 'Export kaputt' -and $z.Status -eq 'Ready' -and $script:zu -eq 1)
} finally {
    $rs.Dispose()
    if (Test-Path $datei) { Remove-Item $datei -Force }
}
Write-Output "  $pass bestanden, $fail fehlgeschlagen"
if ($fail) { exit 1 }
