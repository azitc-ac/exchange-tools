<#
.SYNOPSIS
    Prüft, dass "Suspend Queue" erst nach der Rückfrage anhält, über Knopf und Kontextmenü.

.DESCRIPTION
    Dialog, Skriptblöcke und Klick-Anbindung kommen aus dem Syntaxbaum des Skripts, Suspend-Queue und
    die übrigen Cmdlets sind nachgebildet:
      - Suspend stimmt zu, Cancel und Schließen nicht, Cancel ist die Vorgabe für Enter und Esc,
      - ohne Zustimmung wird nichts angehalten, mit ihr genau das, was der Dialog nennt,
      - Resume und Retry laufen ohne Rückfrage.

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

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Get-ToolText lebt im Prolog, der hier nicht mitläuft; Sprache festnageln (Englisch hält die
# bisherigen englischen Erwartungen grün).
$script:ToolLanguage = 'en'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
foreach ($fn in 'New-SuspendQueueDialog', 'Invoke-ForEachItem') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    . ([scriptblock]::Create($def.Extent.Text))
}

# ---- Dialog
function Get-Teile($Win) {
    $alle = @($Win.Content.Children) + @($Win.Content.Children | Where-Object { $_ -is [Windows.Controls.StackPanel] } | ForEach-Object { $_.Children })
    @{
        Anhalten  = $alle | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Content -eq 'Suspend' }
        Abbrechen = $alle | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Content -eq 'Cancel' }
        Text      = ($alle | Where-Object { $_ -is [Windows.Controls.TextBlock] } | ForEach-Object { $_.Text }) -join ' '
    }
}
function Invoke-Klick($Element) {
    $ereignis = if ($Element -is [Windows.Controls.MenuItem]) { [Windows.Controls.MenuItem]::ClickEvent } else { [Windows.Controls.Primitives.ButtonBase]::ClickEvent }
    $Element.RaiseEvent((New-Object Windows.RoutedEventArgs $ereignis))
}
$win = New-SuspendQueueDialog -Queue 'EX01\7'; $t = Get-Teile $win
Check 'nennt die Warteschlange und die Folge' ($t.Text -match 'EX01\\7' -and $t.Text -match 'not delivered until.*Resume Queue')
Check 'Cancel ist Vorgabe für Enter und Esc' ($t.Abbrechen.IsDefault -and $t.Abbrechen.IsCancel -and -not $t.Anhalten.IsDefault)
Invoke-Klick $t.Abbrechen
Check 'Cancel: keine Zustimmung' ($null -eq $win.Tag)
$win = New-SuspendQueueDialog -Queue 'EX01\7'; $win.Close()
Check 'Schließen: keine Zustimmung' ($null -eq $win.Tag)
$win = New-SuspendQueueDialog -Queue 'EX01\7'; Invoke-Klick (Get-Teile $win).Anhalten
Check 'Suspend: Zustimmung' ($win.Tag -eq $true)
$t = Get-Teile (New-SuspendQueueDialog -Queue (1..12 | ForEach-Object { "EX01\$_" }))
Check 'viele Warteschlangen: Anzahl, zehn Namen und Rest' ($t.Text -match 'these 12 queues' -and $t.Text -match 'EX01\\10' -and $t.Text -notmatch 'EX01\\11' -and $t.Text -match '2 more')

# ---- Knopf und Kontextmenü mit der echten Anbindung
$lauf = @{ Getroffen = @(); Gefragt = ''; Antwort = $false }
foreach ($c in 'Suspend-Queue', 'Resume-Queue', 'Retry-Queue') {
    Set-Item "function:$c" ([scriptblock]::Create("[CmdletBinding()] param(`$Identity, `$Resubmit, [switch]`$Confirm) `$lauf.Getroffen += `"$c `$Identity`""))
}
function Show-ItemError { param($Verb, $Total, $Failed, $Kind) }
function Show-SuspendQueueDialog { param($Queue, $Owner)
    # Während der Dialog offen ist, ändert die automatische Aktualisierung die Auswahl.
    $lauf.Gefragt = $Queue -join '|'; $dataGrid.SelectedItems = @([pscustomobject]@{ Identity = 'EX01\fremd' }); $lauf.Antwort }
$window = $null; $loadQueues = { }
$dataGrid = [pscustomobject]@{ SelectedItems = @() }
$combo = [pscustomobject]@{ SelectedItem = 'EX01'; Text = '' }; $txtStatus = [pscustomobject]@{ Text = '' }
foreach ($n in 'miSuspend', 'miResume', 'miRetry') { Set-Variable $n (New-Object Windows.Controls.MenuItem) }
foreach ($n in 'btnSuspendQueue', 'btnResumeQueue', 'btnRetryQueue') { Set-Variable $n (New-Object Windows.Controls.Button) }
foreach ($n in 'runOnQueues', 'selectedQueues', 'doSuspendQueue', 'doResumeQueue', 'doRetryQueue') {
    . ([scriptblock]::Create($baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq "`$$n" }, $true).Extent.Text))
}
foreach ($a in $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $a.Extent.Text -match '^\$(mi(Suspend|Resume|Retry)|btn(Suspend|Resume|Retry)Queue)\.Add_Click' }, $true)) {
    . ([scriptblock]::Create($a.Extent.Text))
}
foreach ($weg in @(@{ Name = 'Knopf'; Suspend = $btnSuspendQueue; Rest = $btnResumeQueue, $btnRetryQueue }, @{ Name = 'Kontextmenü'; Suspend = $miSuspend; Rest = $miResume, $miRetry })) {
    $auswahl = @([pscustomobject]@{ Identity = 'EX01\7' }, [pscustomobject]@{ Identity = 'EX01\8' })
    $dataGrid.SelectedItems = $auswahl; $lauf.Getroffen = @(); $lauf.Gefragt = ''; $lauf.Antwort = $false
    Invoke-Klick $weg.Suspend
    Check "$($weg.Name): gefragt mit allen Namen, ohne Zustimmung nichts angehalten" ($lauf.Gefragt -eq 'EX01\7|EX01\8' -and $lauf.Getroffen.Count -eq 0)
    $dataGrid.SelectedItems = $auswahl; $lauf.Antwort = $true; $lauf.Getroffen = @()
    Invoke-Klick $weg.Suspend
    Check "$($weg.Name): mit Zustimmung genau die genannten" (($lauf.Getroffen -join '|') -eq 'Suspend-Queue EX01\7|Suspend-Queue EX01\8')
    $dataGrid.SelectedItems = $auswahl; $lauf.Getroffen = @(); $lauf.Gefragt = ''
    foreach ($e in $weg.Rest) { Invoke-Klick $e }
    Check "$($weg.Name): Resume und Retry ohne Rückfrage" ($lauf.Gefragt -eq '' -and ($lauf.Getroffen -join '|') -eq 'Resume-Queue EX01\7|Resume-Queue EX01\8|Retry-Queue EX01\7|Retry-Queue EX01\8')
}
$dataGrid.SelectedItems = @(); $lauf.Gefragt = 'nicht gefragt'; Invoke-Klick $btnSuspendQueue
Check 'ohne Auswahl keine Rückfrage' ($lauf.Gefragt -eq 'nicht gefragt')

if ($Bild) {
    $win = New-SuspendQueueDialog -Queue (1..12 | ForEach-Object { "EX01\$_" })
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
