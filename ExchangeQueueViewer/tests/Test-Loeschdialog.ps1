<#
.SYNOPSIS
    Prüft, dass "Delete All Messages" nur nach Klick auf "Delete" löscht.

.DESCRIPTION
    Dialog und Löschblock werden aus dem Syntaxbaum des Skripts gelesen:
      - Delete liefert die Wahl samt NDR-Häkchen, Cancel und Schließen liefern nichts,
      - Cancel ist der Vorgabeknopf (Enter und Esc löschen nicht),
      - der Löschblock löscht ohne Wahl nichts, sonst alle Nachrichten mit der gewählten NDR-Angabe.
    Kein Dialog mit Ja/Nein/Abbrechen im Skript: Dort ließe sich "Nein" als Löschen auslegen.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
.PARAMETER Bild
    Schreibt den Dialog zusätzlich als PNG in diese Datei (für die Sichtprüfung).
#>
[CmdletBinding()]
param([string]$Skript, [string]$Bild)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Queue Viewer replacement.ps1' }
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Get-ToolText lebt im Prolog, der hier nicht mitläuft; Sprache festnageln (Englisch hält die
# bisherigen englischen Erwartungen grün; der deutsche Prüfpunkt unten setzt sie bewusst auf 'de').
$script:ToolLanguage = 'en'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'New-DeleteAllDialog' }, $true)
if (-not $def) { Write-Output '  FEHL New-DeleteAllDialog fehlt'; exit 1 }
. ([scriptblock]::Create($def.Extent.Text))

function Get-Teile($Win) {
    $alle = @($Win.Content.Children) + @($Win.Content.Children | Where-Object { $_ -is [Windows.Controls.StackPanel] } | ForEach-Object { $_.Children })
    @{
        Loeschen  = $alle | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Content -eq 'Delete' }
        Abbrechen = $alle | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Content -eq 'Cancel' }
        Ndr       = $alle | Where-Object { $_ -is [Windows.Controls.CheckBox] }
        Text      = ($alle | Where-Object { $_ -is [Windows.Controls.TextBlock] } | ForEach-Object { $_.Text }) -join ' '
    }
}
function Invoke-Klick($Knopf) { $Knopf.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }

$win = New-DeleteAllDialog -Queue 'EX01\Submission' -Count 42; $t = Get-Teile $win
Check 'nennt Warteschlange und Anzahl' ($t.Text -match 'EX01\\Submission' -and $t.Text -match '\b42\b')
Check 'Cancel ist Vorgabe für Enter und Esc' ($t.Abbrechen.IsDefault -and $t.Abbrechen.IsCancel -and -not $t.Loeschen.IsDefault)
Invoke-Klick $t.Abbrechen
Check 'Cancel: keine Wahl' ($null -eq $win.Tag)
$win = New-DeleteAllDialog -Queue 'q' -Count 1; $win.Close()
Check 'Schließen: keine Wahl' ($null -eq $win.Tag)
$win = New-DeleteAllDialog -Queue 'q' -Count 1; $t = Get-Teile $win; Invoke-Klick $t.Loeschen
Check 'Delete mit Häkchen: mit NDR' ($win.Tag -and $win.Tag.WithNdr -eq $true)
$win = New-DeleteAllDialog -Queue 'q' -Count 1; $t = Get-Teile $win; $t.Ndr.IsChecked = $false; Invoke-Klick $t.Loeschen
Check 'Delete ohne Häkchen: ohne NDR' ($win.Tag -and $win.Tag.WithNdr -eq $false)

$t = Get-Teile (New-DeleteAllDialog -Queue (1..12 | ForEach-Object { "EX01\$_" }) -Count 99)
Check 'mehrere Warteschlangen: Anzahl, zehn Namen und Rest' ($t.Text -match 'these 12 queues' -and $t.Text -match 'EX01\\10' -and $t.Text -notmatch 'EX01\\11' -and $t.Text -match '2 more')

# Zweisprachig: unter deutscher Anzeigesprache erscheinen deutsche Beschriftungen, die englischen weg.
$script:ToolLanguage = 'de'
$winDe = New-DeleteAllDialog -Queue 'EX01\Submission' -Count 42
$alleDe = @($winDe.Content.Children) + @($winDe.Content.Children | Where-Object { $_ -is [Windows.Controls.StackPanel] } | ForEach-Object { $_.Children })
$textDe = ($alleDe | Where-Object { $_ -is [Windows.Controls.TextBlock] } | ForEach-Object { $_.Text }) -join ' '
$knoepfeDe = @($alleDe | Where-Object { $_ -is [Windows.Controls.Button] } | ForEach-Object { "$($_.Content)" }) -join '|'
Check 'Deutsch: Text und Knöpfe wechseln mit der Anzeigesprache' (
    $textDe -match 'Alle Nachrichten in' -and $textDe -notmatch 'Delete all messages in' -and
    $knoepfeDe -match 'Löschen' -and $knoepfeDe -match 'Abbrechen' -and $knoepfeDe -notmatch 'Delete' -and $knoepfeDe -notmatch 'Cancel')
$script:ToolLanguage = 'en'

# Löschblock mit nachgebildeten Cmdlets
foreach ($f in 'Invoke-ForEachItem') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $f }, $true)
    . ([scriptblock]::Create($def.Extent.Text))
}
function Show-ItemError { param($Verb, $Total, $Failed, $Kind) $script:gemeldet = @($Failed) }
$lauf = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$runOnQueues' }, $true).Right.Extent.Text
$runOnQueues = [scriptblock]::Create($lauf.Substring(1, $lauf.Length - 2))
$zuweisung = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$doDeleteAllMessages' }, $true)
$text = $zuweisung.Right.Extent.Text
$block = [scriptblock]::Create($text.Substring(1, $text.Length - 2))
# Während der Dialog offen ist, ändert die automatische Aktualisierung die Auswahl.
function Show-DeleteAllDialog { param($Queue, $Count, $Owner) $script:gefragt = "$($Queue -join '|') $Count"; $dataGrid.SelectedItems = @([pscustomobject]@{ Identity = 'EX01\fremd'; MessageCount = 1 }); $script:wahl }
function Get-Message { [CmdletBinding()] param($Queue, $ResultSize) $script:queues += $Queue; $n = if ("$ResultSize" -eq 'Unlimited') { 1500 } else { 1000 }; 1..$n }
function Remove-Message {
    [CmdletBinding()] param([Parameter(ValueFromPipeline)]$Nachricht, $WithNDR, [switch]$Confirm)
    process { if ($Nachricht -eq $script:klemmt) { Write-Error 'nicht gefunden'; return }; $script:geloescht++; $script:ndr = $WithNDR }
}
$auswahl = @([pscustomobject]@{ Identity = 'EX01\7'; MessageCount = 1500 }, [pscustomobject]@{ Identity = 'EX01\8'; MessageCount = 20 })
$dataGrid = [pscustomobject]@{ SelectedItems = $auswahl }
$selectedQueues = { $dataGrid.SelectedItems | ForEach-Object { $_.Identity } }
$combo = [pscustomobject]@{ SelectedItem = 'EX01'; Text = '' }
$txtStatus = [pscustomobject]@{ Text = '' }
$window = $null
$loadQueues = { }

$script:queues = @(); $script:klemmt = 0
$script:geloescht = 0; $script:wahl = $null; & $block
Check 'ohne Wahl wird nichts gelöscht' ($script:geloescht -eq 0)
$dataGrid.SelectedItems = $auswahl; $script:geloescht = 0; $script:wahl = @{ WithNdr = $false }; & $block
Check 'Dialog nennt alle markierten Warteschlangen und die Summe' ($script:gefragt -eq 'EX01\7|EX01\8 1520')
Check 'geleert wird, was im Dialog stand' (($script:queues -join '|') -eq 'EX01\7|EX01\8')
Check 'alle Nachrichten, auch über 1000' ($script:geloescht -eq 3000)
Check 'NDR-Angabe kommt an' ($script:ndr -eq $false)

$dataGrid.SelectedItems = $auswahl; $script:klemmt = 5; $script:geloescht = 0; & $block
Check 'eine klemmt: übrige gelöscht, Fehler je Warteschlange gemeldet' ($script:geloescht -eq 2998 -and $script:gemeldet.Count -eq 2 -and $script:gemeldet[0] -match 'EX01\\7.*1 message.*nicht gefunden')

$jaNein = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $a.Value -eq 'YesNoCancel' }, $true))
Check 'kein Dialog mit Ja/Nein/Abbrechen' ($jaNein.Count -eq 0)

if ($Bild) {
    $win = New-DeleteAllDialog -Queue 'EX01\Submission', 'EX01\7', 'EX02\Unreachable' -Count 42
    $win.WindowStartupLocation = 'Manual'; $win.Left = -5000; $win.Show(); $win.UpdateLayout()
    $flaeche = $win.Content
    $breite = [int]($flaeche.ActualWidth + 32); $hoehe = [int]($flaeche.ActualHeight + 32)
    $ziel = New-Object Windows.Media.Imaging.RenderTargetBitmap $breite, $hoehe, 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
    $grund = New-Object Windows.Media.DrawingVisual
    $dc = $grund.RenderOpen(); $dc.DrawRectangle([Windows.Media.Brushes]::White, $null, (New-Object Windows.Rect 0, 0, $breite, $hoehe)); $dc.Close()
    $ziel.Render($grund); $ziel.Render($flaeche)
    $png = New-Object Windows.Media.Imaging.PngBitmapEncoder
    $png.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($ziel))
    $datei = [IO.File]::Create($Bild); try { $png.Save($datei) } finally { $datei.Dispose() }
    $win.Close()
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
