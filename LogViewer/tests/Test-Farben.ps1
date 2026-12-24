<#
.SYNOPSIS
    Prüft Zeilenfarben, eigene Farben und die Spaltenbreiten am echten Fenster.

.DESCRIPTION
      - Warnungen und Fehler sind ohne Zutun gefärbt, der Schalter wird gemerkt,
      - eigene Farben gelten in jedem Format, gehen vor Gelb und Rot und überstehen einen Neustart,
      - die Antwort auf die Frage nach den Dateitypen löscht sie nicht,
      - Spalten passen sich dem Inhalt an, mit Höchstbreite.
    Einstellungen landen in einem eigenen Registry-Schlüssel, der am Ende entfernt wird.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
.PARAMETER Bild
    Ordner für Bilder der Fenster.
#>
[CmdletBinding()]
param([string]$Skript, [string]$Bild)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'LogViewer.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('lv-farben-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $ordner
$schluessel = 'HKCU:\Software\LogViewer-Test-' + [guid]::NewGuid().ToString('N')
$text = [IO.File]::ReadAllText($Skript)
$neu = $text.Replace("'HKCU:\Software\LogViewer'", "'$schluessel'").Replace('[System.Windows.Forms.Application]::Run($form)', '$null').Replace("    Invoke-FirstRunAssocPrompt`n", "`n")
if ($neu -eq $text -or $neu.Contains("'HKCU:\Software\LogViewer'") -or $neu.Contains('Run($form)')) { throw 'LogViewer.ps1 hat nicht den erwarteten Aufbau.' }
$kopie = Join-Path $ordner 'LogViewer.ps1'
[IO.File]::WriteAllText($kopie, $neu, (New-Object Text.UTF8Encoding $true))

function Zeichnen { $form.Refresh(); [System.Windows.Forms.Application]::DoEvents() }
function Foto($Fenster, [string]$Name) {
    if (-not $Bild) { return }
    $b = New-Object System.Drawing.Bitmap $Fenster.Width, $Fenster.Height
    $Fenster.DrawToBitmap($b, (New-Object System.Drawing.Rectangle 0, 0, $Fenster.Width, $Fenster.Height)); $b.Save((Join-Path $Bild "$Name.png")); $b.Dispose()
}
# Die Farbe, mit der das Grid die Zelle wirklich zeichnet
function Farbe([int]$Zeile, [int]$Spalte = 0) { $grid.ClearSelection(); $grid.Rows[$Zeile].Cells[$Spalte].FormattedValue | Out-Null; Zeichnen
    $b = New-Object System.Drawing.Bitmap $grid.Width, $grid.Height; $grid.DrawToBitmap($b, (New-Object System.Drawing.Rectangle 0, 0, $grid.Width, $grid.Height))
    $q = $grid.GetCellDisplayRectangle($Spalte, $Zeile, $true); $f = $b.GetPixel($q.Left + 1, $q.Top + 2); $b.Dispose(); '{0:X2}{1:X2}{2:X2}' -f $f.R, $f.G, $f.B }
$gelb = 'FFF8C8'; $rot = 'FFB4B4'; $blau = 'AAD2FF'; $weiss = 'FFFFFF'

try {
    $log = Join-Path $ordner 'dienst.log'
    [IO.File]::WriteAllLines($log, @('2026-12-01 10:00:01 INFO Dienst gestartet', '2026-12-01 10:00:02 WARNUNG Platte fast voll', '2026-12-01 10:00:03 Fehler beim Zustellen',
        '2026-12-01 10:00:04 EHLO, dann STARTTLS', '2026-12-01 10:00:05 ERROR nach StartTls'))
    . $kopie -Language de
    $form.StartPosition = 'Manual'; $form.Location = New-Object System.Drawing.Point 30, 30; $form.Show()
    Open-File $log; Zeichnen
    Check 'Warnung ist ohne Zutun gelb, Fehler rot, der Rest weiß' ((Farbe 1) -eq $gelb -and (Farbe 2) -eq $rot -and (Farbe 0) -eq $weiss)

    # Eigene Farbe über das Fenster anlegen
    $d = New-RulesDialog $script:ColorRules; $d.Show($form); $u = $script:RulesUi
    Check 'ohne Text ist Hinzufügen gesperrt' (-not $u.Add.Enabled -and -not $u.Remove.Enabled)
    $u.Text.Text = 'starttls'; $u.Add.PerformClick(); $u.Text.Text = 'Dienst'; $u.Add.PerformClick()
    Check 'erste Farbe ist blau, die zweite eine andere' ($u.List.Items.Count -eq 2 -and $u.List.Items[0].BackColor.R -eq 0xAA -and $u.List.Items[1].BackColor -ne $u.List.Items[0].BackColor)
    $u.Text.Text = 'STARTTLS'; $u.Add.PerformClick()
    Check 'derselbe Text ergibt keine zweite Zeile' ($u.List.Items.Count -eq 2)
    $u.List.Items[0].Selected = $true; $u.Color.BackColor = [System.Drawing.Color]::FromArgb(170, 210, 255); $u.Text.Text = 'starttls'; $u.Add.PerformClick()
    $u.List.Items[1].Selected = $true; $u.Up.PerformClick(); $oben = $u.List.Items[0].Text; $u.Down.PerformClick()
    Check 'Reihenfolge lässt sich ändern' ($oben -eq 'Dienst' -and $u.List.Items[0].Text -eq 'starttls')
    Foto $d 'eigene-farben'
    $u.Remove.PerformClick(); Check 'Entfernen nimmt die gewählte Zeile weg' ($u.List.Items.Count -eq 1)
    $u.Text.Text = 'gestartet'; $d.Controls['ok'].PerformClick()
    Check 'OK übernimmt auch einen eingetippten Text' ($d.DialogResult -eq 'OK' -and $u.List.Items.Count -eq 2)
    $d.Close(); $d.Dispose()

    Set-ColorRules @((New-ColorRule 'starttls' ([System.Drawing.Color]::FromArgb(170, 210, 255))))
    Check 'eigene Farbe färbt unabhängig von der Schreibung' ((Farbe 3) -eq $blau)
    Check 'eigene Farbe geht vor Rot' ((Farbe 4) -eq $blau -and (Farbe 2) -eq $rot)
    $grid.ClearSelection(); Zeichnen; Foto $form 'fenster'
    $markCheck.Checked = $false
    Check 'Schalter aus: nur die eigene Farbe bleibt' ((Farbe 2) -eq $weiss -and (Farbe 3) -eq $blau)
    Check 'auf einer dunklen Farbe ist die Schrift weiß' ((New-ColorRule 'x' ([System.Drawing.Color]::Navy)).Fore.ToArgb() -eq [System.Drawing.Color]::White.ToArgb())

    # Die Frage nach den Dateitypen, beantwortet durch den Eintrag "schon vorhanden"
    function Update-OutdatedRegistration { param($Ext) } ; function Test-FileTypesRegistered { param($Ext) $true }
    Invoke-FirstRunAssocPrompt
    Check 'die Frage nach den Dateitypen lässt Farben und Schalter stehen' ((Get-ViewerSetting 'AssocPrompt') -eq 'already' -and (Get-ViewerSetting 'ColorRules') -eq 'AAD2FF starttls' -and (Get-ViewerSetting 'MarkLevels') -eq 0)
    $form.Close()

    # Neustart
    . $kopie -Language de
    $form.StartPosition = 'Manual'; $form.Location = New-Object System.Drawing.Point 30, 30; $form.Show()
    Check 'nach dem Neustart gelten Farben und Schalter weiter' ($script:ColorRules.Count -eq 1 -and $script:ColorRules[0].Text -eq 'starttls' -and -not $markCheck.Checked)

    # CMTrace: Typspalte und eigene Farbe
    $cm = Join-Path $ordner 'cm.log'
    [IO.File]::WriteAllLines($cm, @(1..3 | ForEach-Object { '<![LOG[Schritt {0}{1}]LOG]!><time="10:00:0{0}.000+000" date="12-01-2026" component="Setup" context="" type="{2}" thread="1" file="">' -f $_, $(if ($_ -eq 3) { ' STARTTLS' }), $_ }))
    Open-File $cm; Zeichnen
    Check 'CMTrace: Typspalte färbt wie bisher, eigene Farbe geht vor' ((Farbe 1) -eq $gelb -and (Farbe 2) -eq $blau)
    Set-ColorRules @((New-ColorRule '2' ([System.Drawing.Color]::Lime)))
    Check 'CMTrace: die verborgene Typnummer zählt nicht als Text' ($null -eq (Get-RowStyle @('a', 'b', 'Info', 'c', 'd', 'e', '2')) -or (Get-RowStyle @('a', 'b', 'Info', 'c', 'd', 'e', '2')).Color -ne [System.Drawing.Color]::Lime)
    Set-ColorRules @()
    Check 'ohne eigene Farben bleibt nichts gespeichert' (-not @(Get-ViewerSetting 'ColorRules' | Where-Object { $_ }))

    # Spaltenbreiten
    $csv = Join-Path $ordner 'breit.csv'
    [IO.File]::WriteAllLines($csv, @('Nr;Adresse;Meldung;Leer') + @(1..500 | ForEach-Object { "$_;benutzer$_@contoso.com;$('Ein langer Text ' * 40);" }))
    Open-File $csv; Zeichnen
    $b = @($grid.Columns | ForEach-Object Width)
    $soll = [System.Windows.Forms.TextRenderer]::MeasureText('benutzer500@contoso.com', $grid.Font).Width
    Check "Adresse passt ganz hinein ($($b -join ', '))" ($b[1] -ge $soll - 6 -and $b[1] -le $soll + 30)
    Check 'kurze Spalten sind schmal' ($b[0] -lt 60 -and $b[3] -lt 70)
    Check 'lange Spalte füllt das Fenster, ohne dass man waagerecht rollen muss' (($b | Measure-Object -Sum).Sum -le $grid.ClientSize.Width -and $b[2] -gt 600)
    Foto $form 'spalten'
    $viele = Join-Path $ordner 'viele.csv'
    [IO.File]::WriteAllLines($viele, @('A;B;C;D') + @(1..5 | ForEach-Object { (@('Ein langer Text ' * 40) * 4) -join ';' }))
    Open-File $viele; Zeichnen
    Check 'mehrere lange Spalten: jede höchstens 40 % des Fensters' (@($grid.Columns | Where-Object { $_.Width -gt $grid.ClientSize.Width * 0.4 + 1 }).Count -eq 0)
    $grid.Columns[0].Width = 77; [IO.File]::AppendAllText($viele, "x;y;z;$('w' * 90)`r`n"); Invoke-Append
    Check 'neue Zeilen lassen eine von Hand gezogene Breite stehen' ($grid.RowCount -eq 6 -and $grid.Columns[0].Width -eq 77)
    $gross = Join-Path $ordner 'gross.csv'
    [IO.File]::WriteAllLines($gross, @('Nr;Text') + @(1..100000 | ForEach-Object { "$_;Zeile $_" }))
    Open-File $gross; $uhr = [Diagnostics.Stopwatch]::StartNew(); Set-FittedColumns; $ms = $uhr.ElapsedMilliseconds
    Check "100.000 Zeilen: Anpassen dauert unter einer Sekunde ($ms ms)" ($ms -lt 1000)
    $form.Close()
}
finally {
    if (Test-Path $schluessel) { Remove-Item $schluessel -Recurse -Force }
    Remove-Item -LiteralPath $ordner -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail -or $script:pass -lt 22) { exit 1 }
