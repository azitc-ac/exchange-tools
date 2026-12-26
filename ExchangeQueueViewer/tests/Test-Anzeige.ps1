<#
.SYNOPSIS
    Prüft die Anzeige des Queue Viewers: Aktualisierung, Vorauswahl, Empfänger.

.DESCRIPTION
      - eine Aktualisierung behält Sortierung und Auswahl, auch wenn Zeilen verschwinden,
      - vorgewählt ist dieser Server,
      - die automatische Aktualisierung öffnet bei einem Fehler kein Fenster,
      - die Nachrichtenliste nennt die Empfänger.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Queue Viewer replacement.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Get-ToolText lebt im Prolog, der hier nicht mitläuft; Sprache für den Test festnageln.
# Englisch hält die bisherigen (englischen) Erwartungen grün.
$script:ToolLanguage = 'en'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }
function Hole-Funktion($Baum, [string]$Name) {
    $d = $Baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $Name }, $true)
    if ($d) { $d.Extent.Text } else { "function $Name { throw '$Name fehlt' }" }
}
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
foreach ($fn in 'Get-DefaultServerIndex', 'Get-RecipientText', 'Update-GridRows') { . ([scriptblock]::Create((Hole-Funktion $baum $fn))) }

function Zeile($Id, $Anzahl) { [pscustomobject]@{ Identity = "EX01\$Id"; MessageCount = $Anzahl } }
$grid = New-Object Windows.Controls.DataGrid
$grid.AutoGenerateColumns = $false; $grid.SelectionMode = 'Extended'
$spalte = New-Object Windows.Controls.DataGridTextColumn
$spalte.Header = 'MessageCount'; $spalte.Binding = New-Object Windows.Data.Binding 'MessageCount'
[void]$grid.Columns.Add($spalte)
$grid.ItemsSource = @((Zeile 1 5), (Zeile 2 100), (Zeile 3 9))
$grid.Items.SortDescriptions.Add((New-Object ComponentModel.SortDescription 'MessageCount', 'Descending'))
$spalte.SortDirection = 'Descending'
foreach ($z in @($grid.Items)) { if ($z.Identity -in 'EX01\2', 'EX01\3') { [void]$grid.SelectedItems.Add($z) } }
Update-GridRows -Grid $grid -Rows @((Zeile 1 7), (Zeile 3 12), (Zeile 4 300))
Check 'Sortierung bleibt' ((@($grid.Items | ForEach-Object { $_.Identity }) -join '|') -eq 'EX01\4|EX01\3|EX01\1' -and "$($spalte.SortDirection)" -eq 'Descending')
Check 'Auswahl bleibt, Verschwundenes entfällt' ((@($grid.SelectedItems | ForEach-Object { $_.Identity }) -join '|') -eq 'EX01\3')
Update-GridRows -Grid $grid -Rows @()
Check 'leere Liste: nichts ausgewählt' ($grid.Items.Count -eq 0 -and $grid.SelectedItems.Count -eq 0)

Check 'dieser Server ist vorgewählt' ((Get-DefaultServerIndex -Names 'AAA', 'EX02', 'EX03' -Local 'ex02') -eq 1)
Check 'steht er nicht in der Liste, der erste' ((Get-DefaultServerIndex -Names 'AAA', 'EX02' -Local 'PC1') -eq 0)
Check 'Empfänger als Objekt und als Text' ((Get-RecipientText @([pscustomobject]@{ Address = 'a@contoso.com' }, 'b@contoso.com;2;2;[{LRT=}]')) -eq 'a@contoso.com; b@contoso.com')
Check 'ohne Empfänger leer' ((Get-RecipientText $null) -eq '')

$zuweisungen = $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] }, $true)
$laden = @($zuweisungen | Where-Object { $_.Left.Extent.Text -eq '$loadQueues' })[0].Right.Extent.Text
$takt = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $a.Extent.Text -match '^\$timer\.Add_Tick' }, $true))[0].Extent.Text
Check 'der Takt lädt ohne Fehlerfenster' ($takt -match '\$loadQueues \$server -Quiet')
# Den Ladeblock gegen ein scheiterndes Get-Queue laufen lassen; das Fenster ist durch einen Zähler ersetzt.
$laden = $laden.Substring(1, $laden.Length - 2) -replace '(?s)\[System\.Windows\.MessageBox\]::Show\(.*?\n\s*\) \| Out-Null', '$script:fenster++'
$loadQueues = [scriptblock]::Create($laden)
function Get-Queue { [CmdletBinding()] param($Server, $ResultSize) throw 'RPC nicht erreichbar' }
function Get-WmiObject { [pscustomobject]@{ Domain = 'contoso.test' } }
$flushUI = { }; $createColumns = { }; $dataGrid = $grid
$window = [pscustomobject]@{ Cursor = $null }; $txtStatus = [pscustomobject]@{ Text = '' }
$script:fenster = 0
if ($laden -match 'Quiet') { & $loadQueues 'EX09' -Quiet } else { & $loadQueues 'EX09' }
Check 'automatisch: nur Statuszeile' ($script:fenster -eq 0 -and $txtStatus.Text -match 'RPC nicht erreichbar')
$script:fenster = 0; & $loadQueues 'EX09'
Check 'von Hand: Fenster' ($script:fenster -eq 1)

$abfragen = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.PipelineAst] -and $a.Extent.Text -match '^Get-Message -Queue \$queueId' }, $true))
Check 'Nachrichtenliste fragt die Empfänger ab, beim Öffnen und beim Neuladen' ($abfragen.Count -eq 2 -and -not @($abfragen | Where-Object { $_.Extent.Text -notmatch '-IncludeRecipientInfo' -or $_.Extent.Text -notmatch '\$messageColumns' }).Count)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
