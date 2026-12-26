<#
.SYNOPSIS
    Prüft, dass -Remove nur die eigenen Testnachrichten löscht.

.DESCRIPTION
    Der -Remove-Zweig des Hauptlaufs wird aus dem Syntaxbaum gelesen und gegen ein
    nachgebildetes Postfach ausgeführt:
      - gelöscht werden genau die Nachrichten mit dem vollständigen eigenen Betreff,
      - Antworten und ähnlich benannte Nachrichten bleiben liegen, der Lauf endet trotzdem,
      - lässt sich etwas nicht löschen, gibt es einen Fehler statt "Fertig".
    Der Graph-Weg läuft mit nachgebildeter Schnittstelle über zwei Ergebnisseiten. Beim EWS-Weg
    wird geprüft, dass die Suche am Betreffanfang ansetzt und die Antwort auf das Löschen auswertet.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Populate-TestMailbox.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Der -Remove-Zweig wird aus dem Syntaxbaum gelöst, ohne den Prolog mit Get-ToolText. Darum die
# gleiche Zweisprachigkeits-Attrappe wie im Prolog, umschaltbar über $script:TestLang.
$script:TestLang = 'de'
function Get-ToolText([string]$De, [string]$En) { if ($script:TestLang -eq 'en') { $En } else { $De } }

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$funktionen = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true))
$praefix = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$betreffPraefix' }, $true)
$zweig = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Clauses[0].Item1.Extent.Text -eq '$Remove' }, $true)
$eigenerBetreff = $funktionen | Where-Object { $_.Name -eq 'Test-OwnSubject' }
if (-not ($praefix -and $zweig -and $eigenerBetreff)) { Write-Output '  FEHL Betreff, -Remove-Zweig oder Test-OwnSubject nicht gefunden'; exit 1 }
. ([scriptblock]::Create($praefix.Extent.Text))
. ([scriptblock]::Create($eigenerBetreff.Extent.Text))
$text = $zweig.Clauses[0].Item2.Extent.Text
$aufraeumen = [scriptblock]::Create($text.Substring(1, $text.Length - 2))

function Write-Host { param($Object) }
function Write-Progress { param($Activity, $Status, [switch]$Completed) }
$TargetMailbox = 'test@example.test'; $Folder = 'Inbox'

$fremd = @('RE: Date / Time Test Day #3 / 1', 'Date / Time Test Day #3 / 1 - bitte prüfen', 'Date / Time Test Day #abc', 'Rechnung')
$eigen = @(1..230 | ForEach-Object { 'Date / Time Test Day #{0} / {1}' -f $_, 2 })
function Reset-Postfach {
    $script:postfach = [ordered]@{}; $n = 0
    foreach ($b in $fremd + $eigen) { $n++; $script:postfach["id$n"] = $b }
    $script:unloeschbar = @()
}
function Find-TestMessages { foreach ($k in @($script:postfach.Keys)) { [pscustomobject]@{ Id = $k; Subject = $script:postfach[$k] } } }
function Remove-MessageBlock {
    param([object[]]$Ids)
    $n = 0
    foreach ($id in $Ids) { if ($script:unloeschbar -notcontains $id) { $script:postfach.Remove($id); $n++ } }
    $n
}

Reset-Postfach
$fehler = ''; try { & $aufraeumen } catch { $fehler = $_.Exception.Message }
Check 'nur fremde Nachrichten bleiben, und alle davon' ($fehler -eq '' -and (@($script:postfach.Values) -join '|') -eq ($fremd -join '|'))
Reset-Postfach; $script:unloeschbar = @('id10', 'id11')
$fehler = ''; try { & $aufraeumen } catch { $fehler = $_.Exception.Message }
Check 'nicht Löschbares wird als Fehler gemeldet' ($fehler -match '^2 von 230')

# Zweisprachigkeit: auf englischer Anzeigesprache wechselt der Fehlertext mit.
$script:TestLang = 'en'
Reset-Postfach; $script:unloeschbar = @('id10', 'id11')
$fehlerEn = ''; try { & $aufraeumen } catch { $fehlerEn = $_.Exception.Message }
Check 'Englisch: der Fehlertext wechselt mit der Anzeigesprache' ($fehlerEn -match '^2 of 230' -and $fehlerEn -notmatch 'von')
$script:TestLang = 'de'

Reset-Postfach; $script:postfach.Clear()
$fehler = ''; try { & $aufraeumen } catch { $fehler = $_.Exception.Message }
Check 'leeres Postfach: kein Fehler' ($fehler -eq '')

# Beide Graph-Wege: zwei Seiten, dann löschen
$suchen = @($funktionen | Where-Object { $_.Name -eq 'Find-TestMessages' })
$loeschen = @($funktionen | Where-Object { $_.Name -eq 'Remove-MessageBlock' })
Check 'drei Wege, je einmal Suchen und Löschen' ($suchen.Count -eq 3 -and $loeschen.Count -eq 3)
function Invoke-Graph($Method, $Uri) {
    if ($Method -eq 'Delete') { $script:geloescht += $Uri; return }
    if ($Uri -eq 'seite2') { return @{ value = @(@{ id = 'b'; subject = 'B' }) } }
    @{ value = @(@{ id = 'a'; subject = 'A' }); '@odata.nextLink' = 'seite2' }
}
function Invoke-MgGraphRequest { [CmdletBinding()] param($Method, $Uri) Invoke-Graph $Method $Uri }
function Invoke-RestMethod { [CmdletBinding()] param($Method, $Uri, $Headers) Invoke-Graph $Method $Uri }
$ziel = 'ziel'; $filterPraefix = 'x'; $kopf = @{}
for ($i = 0; $i -lt 2; $i++) {
    if ($suchen.Count -le $i) { break }
    . ([scriptblock]::Create($suchen[$i].Extent.Text)); . ([scriptblock]::Create($loeschen[$i].Extent.Text))
    $gefunden = @(Find-TestMessages); $script:geloescht = @()
    $n = Remove-MessageBlock -Ids @($gefunden | ForEach-Object { $_.Id })
    Check "Graph-Weg $($i + 1): alle Seiten mit Betreff, gelöscht" (($gefunden.Subject -join ',') -eq 'A,B' -and $n -eq 2 -and ($script:geloescht -join ',') -eq 'ziel/a,ziel/b')
}
if ($suchen.Count -eq 3) {
    Check 'EWS sucht am Betreffanfang' ($suchen[2].Extent.Text -match 'ContainmentMode\]::Prefixed')
    Check 'EWS wertet die Antwort auf das Löschen aus' ($loeschen[2].Extent.Text -match '\.Result\b')
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
