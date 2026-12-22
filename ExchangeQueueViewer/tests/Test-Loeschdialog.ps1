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

# Löschblock mit nachgebildeten Cmdlets
$zuweisung = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$doDeleteAllMessages' }, $true)
$text = $zuweisung.Right.Extent.Text
$block = [scriptblock]::Create($text.Substring(1, $text.Length - 2))
function Show-DeleteAllDialog { param($Queue, $Count, $Owner) $script:wahl }
function Get-Message { param($Queue, $ResultSize) $n = if ("$ResultSize" -eq 'Unlimited') { 1500 } else { 1000 }; 1..$n }
function Remove-Message {
    param([Parameter(ValueFromPipeline)]$Nachricht, $WithNDR, [switch]$Confirm)
    process { $script:geloescht++; $script:ndr = $WithNDR }
}
$dataGrid = [pscustomobject]@{ SelectedItem = [pscustomobject]@{ Identity = 'EX01\7'; MessageCount = 1500 } }
$combo = [pscustomobject]@{ SelectedItem = 'EX01'; Text = '' }
$txtStatus = [pscustomobject]@{ Text = '' }
$window = $null
$loadQueues = { }

$script:geloescht = 0; $script:wahl = $null; & $block
Check 'ohne Wahl wird nichts gelöscht' ($script:geloescht -eq 0)
$script:geloescht = 0; $script:wahl = @{ WithNdr = $false }; & $block
Check 'alle Nachrichten, auch über 1000' ($script:geloescht -eq 1500)
Check 'NDR-Angabe kommt an' ($script:ndr -eq $false)

$jaNein = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $a.Value -eq 'YesNoCancel' }, $true))
Check 'kein Dialog mit Ja/Nein/Abbrechen' ($jaNein.Count -eq 0)

if ($Bild) {
    $win = New-DeleteAllDialog -Queue 'EX01\Submission' -Count 42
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
