<#
.SYNOPSIS
    Prüft das Öffnen der SMTP-Protokolle aus Exchange und das Zerlegen ihrer Zeilen.

.DESCRIPTION
    Die Funktionen kommen aus dem Syntaxbaum von LogViewer.ps1, Exchange ist nachgebildet:
      - Ordner beider Dienste und Richtungen, dieser Rechner zuerst, andere als Freigabepfad,
      - ohne Exchange-Verwaltungsshell oder ohne Berechtigung eine klare Meldung,
      - neueste Datei nach Name (Stunde, Nummer), nicht nach der Zeit im Verzeichnis,
      - Dialog: "Neuestes öffnen" liefert die Datei; leere und fehlende Ordner werden gemeldet,
      - Kommas innerhalb von Anführungszeichen verschieben keine Spalten.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'LogViewer.ps1' }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
foreach ($fn in 'Get-SmtpLogFolder', 'Get-NewestLogFile', 'New-SmtpLogDialog') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    . ([scriptblock]::Create($def.Extent.Text))
}
$tabelle = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq '$script:TextTable' }, $true)
. ([scriptblock]::Create($tabelle.Extent.Text))
$script:T = $script:TextTable.de
$unterschied = @(Compare-Object @($script:TextTable.de.Keys) @($script:TextTable.en.Keys))
Check 'Deutsch und Englisch haben dieselben Texte' ($unterschied.Count -eq 0)

function Get-Fehler([scriptblock]$Block) { try { $null = & $Block; '' } catch { $_.Exception.Message } }

# Ohne Exchange
$script:registriert = $false
function Get-PSSnapin { [CmdletBinding()] param([switch]$Registered, $Name) if ($script:registriert) { $Name } }
function Add-PSSnapin { [CmdletBinding()] param($Name) $script:geladen = $Name }
Check 'ohne Verwaltungsshell: klare Meldung' ((Get-Fehler { Get-SmtpLogFolder }) -eq $script:T.SmtpNoShell)
$script:registriert = $true
$meldung = Get-Fehler { Get-SmtpLogFolder }
Check 'Snap-in wird geladen; ohne Berechtigung klare Meldung' ($script:geladen -and $meldung -eq ($script:T.SmtpNoRight -f 'Get-FrontendTransportService'))

# Mit Exchange: ein anderer Server und dieser Rechner mit verschobenen Ordnern
$ich = $env:COMPUTERNAME
function Get-TransportService {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name = 'AAA-EX'; ReceiveProtocolLogPath = 'C:\Ex\Hub\SmtpReceive'; SendProtocolLogPath = 'C:\Ex\Hub\SmtpSend' }
    [pscustomobject]@{ Name = $ich; ReceiveProtocolLogPath = 'L:\Logs\HubR'; SendProtocolLogPath = $null }
}
function Get-FrontendTransportService {
    [CmdletBinding()] param()
    [pscustomobject]@{ Name = 'AAA-EX'; ReceiveProtocolLogPath = 'C:\Ex\Fe\SmtpReceive'; SendProtocolLogPath = 'C:\Ex\Fe\SmtpSend' }
    [pscustomobject]@{ Name = $ich; ReceiveProtocolLogPath = 'L:\Logs\FeR'; SendProtocolLogPath = 'L:\Logs\FeS' }
}
$o = @(Get-SmtpLogFolder)
Check 'alle eingetragenen Ordner, leere ausgelassen' ($o.Count -eq 7)
Check 'dieser Rechner zuerst, Pfad aus Exchange' (($o[0..2] | ForEach-Object { $_.Pfad }) -join '|' -eq 'L:\Logs\FeR|L:\Logs\FeS|L:\Logs\HubR')
Check 'anderer Server als Freigabepfad' ($o[3].Server -eq 'AAA-EX' -and $o[3].Pfad -eq '\\AAA-EX\C$\Ex\Fe\SmtpReceive')

$temp = Join-Path ([IO.Path]::GetTempPath()) ("lv-smtp-{0}" -f [guid]::NewGuid())
$leer = Join-Path $temp 'leer'
[void](New-Item -ItemType Directory -Path $leer -Force)
try {
    foreach ($n in 'RECV2026122221-11.LOG', 'RECV2026122222-2.LOG', 'RECV2026122222-10.LOG') { [IO.File]::WriteAllText("$temp\$n", 'x') }
    # Die ältere Datei trägt die jüngste Zeit - wie bei Protokollen, die Exchange noch offen hält.
    (Get-Item "$temp\RECV2026122221-11.LOG").LastWriteTime = (Get-Date).AddHours(1)
    Check 'neueste Datei nach Stunde und Nummer' ((Get-NewestLogFile $temp) -eq "$temp\RECV2026122222-10.LOG")

    # Dialog: Klicks auf dem nicht sichtbaren Fenster auslösen
    $klick = [System.Windows.Forms.Button].GetMethod('OnClick', [Reflection.BindingFlags]'Instance, NonPublic')
    function Invoke-Dialog([string]$Pfad) {
        $d = New-SmtpLogDialog -Ordner @([pscustomobject]@{ Server = 'S'; Dienst = 'Transport'; Richtung = 'Receive'; Pfad = $Pfad })
        $d.StartPosition = 'Manual'; $d.Location = New-Object System.Drawing.Point(-5000, -5000); $d.Show()
        # Vorher festhalten: Schließen räumt ein nicht modales Fenster ab.
        $text = $d.Controls['meldung']; $richtung = $d.Controls['liste'].Items[0].SubItems[2].Text
        [void]$klick.Invoke($d.Controls['neueste'], @([EventArgs]::Empty))
        [pscustomobject]@{ Tag = $d.Tag; Meldung = $text.Text; Richtung = $richtung }
        $d.Dispose()
    }
    $r = Invoke-Dialog $temp
    Check 'Dialog liefert die neueste Datei' ($r.Tag -eq "$temp\RECV2026122222-10.LOG" -and $r.Richtung -eq 'Empfang')
    $r = Invoke-Dialog $leer
    Check 'leerer Ordner wird gemeldet' ($null -eq $r.Tag -and $r.Meldung -eq $script:T.SmtpEmpty)
    $r = Invoke-Dialog "$temp\fehlt"
    Check 'fehlender Ordner wird gemeldet' ($null -eq $r.Tag -and $r.Meldung -like ($script:T.SmtpUnreadable -f '*'))

    # Lesekern: kommagetrennte W3C-Datei wie von Exchange
    $kern = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Add-Type' -and $a.Extent.Text -match 'class LogCore' }, $true)
    . ([scriptblock]::Create($kern.Extent.Text))
    $datei = "$temp\RECV2026122223-1.LOG"
    [IO.File]::WriteAllLines($datei, [string[]]@('#Software: Microsoft Exchange Server', '#Fields: date-time,session-id,data,context',
        't1,s1,"250 a, b und ""c""",ende', 't2,s2,EHLO,', 't3,s3,"offen, bis Zeilenende', 't4,s4,x,y'))
    $trenner = ' '
    $kopf = [LogCore]::ReadW3cFields($datei, [Text.Encoding]::UTF8, [ref]$trenner)
    $zeilen = [LogCore]::Load($datei, 'W3C', [Text.Encoding]::UTF8, 0, 100, $kopf, $trenner, ',').Rows
    Check 'Komma in Anführungszeichen verschiebt keine Spalte' ($zeilen[0][2] -eq '250 a, b und "c"' -and $zeilen[0][3] -eq 'ende')
    Check 'offenes Anführungszeichen greift nicht auf die nächste Zeile über' ($zeilen.Count -eq 4 -and $zeilen[3][1] -eq 's4')
} finally { Remove-Item $temp -Recurse -Force }

$knopf = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $a.Extent.Text -match '^\$btnSmtp\.Add_Click\(\{ Open-SmtpLog \}\)$' }, $true))
Check 'Knopf ruft die Funktion auf' ($knopf.Count -eq 1)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
