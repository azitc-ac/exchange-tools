<#
.SYNOPSIS
    Prüft, dass der letzte Fehler vollständig zu lesen und zu kopieren ist.

.DESCRIPTION
    Öffnet das echte Fenster mit nachgebildeten Exchange-Cmdlets: Tooltip, Feld unter der Liste, Kopierbefehle,
    Rechtsklick, Nachrichtenliste und Nachrichtendetails. Die Zwischenablage bleibt unberührt.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
.PARAMETER Bild
    Ordner für Bilder der Fenster.
#>
[CmdletBinding()]
param([string]$Skript, [string]$Bild)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Queue Viewer replacement.ps1' }
# In einer getrennten Sitzung zeichnet WPF sonst nichts, die Bilder blieben leer.
[AppContext]::SetSwitch('Switch.System.Windows.Media.ShouldRenderEvenWhenNoDisplayDevicesAreAvailable', $true)
Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase

$global:QvPass = 0; $global:QvFail = 0; $global:QvBild = $Bild; $global:QvKopiert = $null; $global:QvSchritt = 0; $global:QvAbbruch = $null
function global:Check([string]$Name, $Ok) {
    if ($Ok) { $global:QvPass++; [Console]::WriteLine("  OK   $Name") } else { $global:QvFail++; [Console]::WriteLine("  FEHL $Name") }
}
$global:QvFehler = '[{LED=451 4.4.0 DNS query failed. The error was: DNS query failed with error ErrorRetry};{MSG=};{FQDN=mail.fabrikam.com};{IP=192.0.2.25};{LRT=12/1/2026 10:15:00 AM}]. ' + ('Last endpoint attempted was 192.0.2.25:25. ' * 6).Trim()
function Get-ExchangeServer { [CmdletBinding()] param() [pscustomobject]@{ Name = 'EX01'; IsHubTransportServer = $true; IsMailboxServer = $true } }
function Get-Queue { [CmdletBinding()] param($Server, $Identity, $ResultSize)
    foreach ($n in 'Submission', 'fabrikam.com', 'contoso.com') {
        $f = $n -eq 'fabrikam.com'
        [pscustomobject]@{ Identity = "EX01\$n"; NextHopDomain = $n; DeliveryType = $(if ($f) { 'DnsConnectorDelivery' } elseif ($n -eq 'Submission') { 'Undefined' } else { 'SmtpDeliveryToMailbox' })
            Status = $(if ($f) { 'Retry' } else { 'Ready' }); MessageCount = $(if ($f) { 2 } else { 0 }); NextRetryTime = $(if ($f) { '12/1/2026 10:20:00 AM' }); LastError = $(if ($f) { $global:QvFehler } else { '' }) }
    } }
function Get-Message { [CmdletBinding()] param($Queue, $Identity, $ResultSize, [switch]$IncludeRecipientInfo)
    1..2 | ForEach-Object { [pscustomobject]@{ Identity = "EX01\5\$_"; Subject = "Angebot $_"; FromAddress = 'anna@contoso.com'; Recipients = @("ben$_@fabrikam.com;2;2;[]"); Status = 'Retry'; Size = '12 KB'; MessageLatency = '00:10:00'; LastError = "400 4.4.7 Message delayed $_"; DateReceived = '12/1/2026 10:10:00 AM' } } }

$text = [IO.File]::ReadAllText($Skript)
$neu = ($text -replace '(?m)^Initialize-OnPremPrerequisite\s*$', '') -replace '\$env:COMPUTERNAME', "'EX01'"
$neu = $neu.Replace('function Open-QueueViewerDialog {', "function Copy-Text { param([string]`$Text) `$global:QvKopiert = `$Text }`nfunction Get-WmiObject { [pscustomobject]@{ Domain = 'contoso.com' } }`nfunction Open-QueueViewerDialog {")
if ($neu -eq $text) { throw 'Skript hat nicht den erwarteten Aufbau.' }
$kopie = Join-Path ([IO.Path]::GetTempPath()) ('qv-fehlertext-' + [guid]::NewGuid().ToString('N') + '.ps1')
[IO.File]::WriteAllText($kopie, $neu, (New-Object Text.UTF8Encoding $true))

function global:Get-Teile($O) { for ($j = 0; $j -lt [Windows.Media.VisualTreeHelper]::GetChildrenCount($O); $j++) { $c = [Windows.Media.VisualTreeHelper]::GetChild($O, $j); $c; Get-Teile $c } }
function global:Get-Liste($W) { Get-Teile $W | Where-Object { $_ -is [Windows.Controls.DataGrid] } | Select-Object -First 1 }
function global:Get-Punkt($Liste, [string]$Name) { $Liste.ContextMenu.Items | Where-Object { $_ -is [Windows.Controls.MenuItem] -and $_.Header -eq $Name } }
function global:Invoke-Punkt($Liste, [string]$Name) { $global:QvKopiert = $null; $p = Get-Punkt $Liste $Name; if ($p) { $p.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.MenuItem]::ClickEvent))) } }
function global:Get-Zelle($Liste, $Zeile, [string]$Spalte) { $s = $Liste.Columns | Where-Object { $_.Header -eq $Spalte }; $Liste.ScrollIntoView($Zeile, $s); $Liste.UpdateLayout(); $s.GetCellContent($Zeile) }
function global:Invoke-Rechtsklick($Element) {
    $e = New-Object Windows.Input.MouseButtonEventArgs ([Windows.Input.Mouse]::PrimaryDevice), 0, ([Windows.Input.MouseButton]::Right)
    $e.RoutedEvent = [Windows.Input.Mouse]::PreviewMouseDownEvent; $Element.RaiseEvent($e)
}
function global:Save-Bild($W, [string]$Name) {
    if (-not $global:QvBild) { return }
    $W.UpdateLayout(); $c = $W.Content; $b = New-Object Windows.Media.Imaging.RenderTargetBitmap ([int]$c.ActualWidth), ([int]$c.ActualHeight), 96, 96, ([Windows.Media.PixelFormats]::Pbgra32)
    $v = New-Object Windows.Media.DrawingVisual; $d = $v.RenderOpen(); $r = New-Object Windows.Rect 0, 0, $c.ActualWidth, $c.ActualHeight
    $d.DrawRectangle([Windows.Media.Brushes]::White, $null, $r); $d.DrawRectangle((New-Object Windows.Media.VisualBrush $c), $null, $r); $d.Close(); $b.Render($v)
    $p = New-Object Windows.Media.Imaging.PngBitmapEncoder; $p.Frames.Add([Windows.Media.Imaging.BitmapFrame]::Create($b)); $s = [IO.File]::Create((Join-Path $global:QvBild "$Name.png")); $p.Save($s); $s.Close()
}
$global:QvUhr = New-Object Windows.Threading.DispatcherTimer; $global:QvUhr.Interval = [TimeSpan]::FromMilliseconds(400); $global:QvRunden = 0
$global:QvUhr.Add_Tick({
    try {
        $global:QvRunden++
        $w = @([Windows.Interop.HwndSource]::CurrentSources | ForEach-Object { $_.RootVisual } | Where-Object { $_ -is [Windows.Window] })
        $haupt = $w | Where-Object Title -like '*Queue Viewer*'; $nachrichten = $w | Where-Object Title -like 'Messages in*'; $einzeln = $w | Where-Object Title -eq 'Message Details'
        if ($global:QvRunden -gt 60) { throw "Zeitlimit in Schritt $global:QvSchritt" }
        if ($global:QvSchritt -eq 0) {
            $l = Get-Liste $haupt; if (-not $l -or $l.Items.Count -ne 3) { return }
            # Erst verkleinern, geprüft und aufgenommen wird in der nächsten Runde.
            if ($haupt.Width -ne 1000) { $haupt.Width = 1000; $haupt.Height = 400; return }
            $mit = $l.Items | Where-Object NextHopDomain -eq 'fabrikam.com'; $ohne = $l.Items | Where-Object NextHopDomain -eq 'contoso.com'
            Check 'Tooltip zeigt den ganzen Fehler' ((Get-Zelle $l $mit 'LastError').ToolTip -eq $global:QvFehler)
            Check 'ohne Fehler kein Tooltip' ($null -eq (Get-Zelle $l $ohne 'LastError').ToolTip)
            $feld = Get-Teile $haupt | Where-Object { $_ -is [Windows.Controls.TextBox] -and $_.Name -eq 'LastErrorBox' }
            $l.SelectedItem = $mit
            Check 'Feld unter der Liste zeigt den ganzen Fehler, nur lesbar' ($feld -and $feld.Text -eq $global:QvFehler -and $feld.IsReadOnly -and $feld.ActualHeight -gt 40)
            Save-Bild $haupt 'warteschlangen'
            Invoke-Punkt $l 'Copy Last Error'; Check 'Copy Last Error kopiert den ganzen Fehler' ($global:QvKopiert -eq $global:QvFehler)
            Invoke-Punkt $l 'Copy Row'
            Check 'Copy Row kopiert die sichtbaren Spalten samt Fehler' ($global:QvKopiert -eq "fabrikam.com`tDnsConnectorDelivery`tRetry`t2`t12/1/2026 10:20:00 AM`t$($global:QvFehler)")
            $l.SelectAll(); Invoke-Punkt $l 'Copy Row'; Check 'mehrere Zeilen werden mehrere Zeilen' (@($global:QvKopiert -split "`r`n").Count -eq 3)
            $l.UnselectAll(); $l.SelectedItem = $mit
            Invoke-Rechtsklick (Get-Zelle $l $ohne 'Status')
            Check 'Rechtsklick wählt die Zeile unter der Maus' ($l.SelectedItems.Count -eq 1 -and $l.SelectedItem -eq $ohne)
            Check 'Feld ist leer, wenn die Zeile keinen Fehler hat' ($feld -and $feld.Text -eq '')
            $l.SelectAll(); Invoke-Rechtsklick (Get-Zelle $l $mit 'Status')
            Check 'Rechtsklick in eine Mehrfachauswahl lässt sie stehen' ($l.SelectedItems.Count -eq 3)
            $l.UnselectAll(); $l.SelectedItem = $mit; $global:QvSchritt = 1
            $k = Get-Teile $haupt | Where-Object { $_ -is [Windows.Controls.Button] -and "$($_.Content)" -like 'View Mess*' }
            $null = $haupt.Dispatcher.BeginInvoke([Action]{ $k.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }.GetNewClosure())
        }
        elseif ($global:QvSchritt -eq 1 -and $nachrichten) {
            $l = Get-Liste $nachrichten; if (-not $l -or $l.Items.Count -ne 2) { return }
            $z = $l.Items[1]
            Check 'Nachrichten: Tooltip mit dem Fehler' ((Get-Zelle $l $z 'LastError').ToolTip -eq '400 4.4.7 Message delayed 2')
            $l.SelectedItem = $z; Invoke-Punkt $l 'Copy Last Error'; Check 'Nachrichten: Copy Last Error' ($global:QvKopiert -eq '400 4.4.7 Message delayed 2')
            Invoke-Punkt $l 'Copy Row'; Check 'Nachrichten: Copy Row' ($global:QvKopiert -like "EX01\5\2`tAngebot 2`tanna@contoso.com`tben2@fabrikam.com`t*Message delayed 2`t*")
            $global:QvSchritt = 2
            $k = Get-Teile $nachrichten | Where-Object { $_ -is [Windows.Controls.Button] -and "$($_.Content)" -like 'View Det*' }
            $null = $nachrichten.Dispatcher.BeginInvoke([Action]{ $k.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent))) }.GetNewClosure())
        }
        elseif ($global:QvSchritt -eq 2 -and $einzeln) {
            $f = Get-Teile $einzeln | Where-Object { $_ -is [Windows.Controls.TextBox] -and $_.Text -eq '400 4.4.7 Message delayed 2' }
            Check 'Details: Fehler ist markierbar' ($f -and $f.IsReadOnly)
            Save-Bild $einzeln 'details'
            $global:QvUhr.Stop(); $einzeln.Close(); $nachrichten.Close(); $haupt.Close()
        }
    }
    catch { $global:QvUhr.Stop(); $global:QvAbbruch = "$_ $($_.InvocationInfo.PositionMessage)"; [array]::Reverse($w); foreach ($x in $w) { $x.Close() } }
})
$global:QvUhr.Start()
try { . $kopie } finally { $global:QvUhr.Stop(); Remove-Item -LiteralPath $kopie -ErrorAction SilentlyContinue }
if ($global:QvAbbruch) { Write-Output "  FEHL Abbruch: $global:QvAbbruch"; $global:QvFail++ }
Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $global:QvPass, $global:QvFail)
if ($global:QvFail -or $global:QvPass -lt 13) { exit 1 }
