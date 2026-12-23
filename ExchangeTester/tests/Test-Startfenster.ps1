<#
.SYNOPSIS
    Prüft im ExchangeTester den Startbildschirm und die Hinweise auf den nächsten Schritt.
.DESCRIPTION
    Lädt das Skript ohne die Menüschleife am Ende. Läufe und Netzanfragen sind durch Attrappen ersetzt.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit eingebautem Fehler).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$src  = if ($Source) { $Source } else { Join-Path (Split-Path $root -Parent) 'ExchangeTester.ps1' }

$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, [scriptblock]$Bedingung) {
    $gut = try { [bool](& $Bedingung) } catch { $false }
    if ($gut) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}
$text = [IO.File]::ReadAllText($src)
$kopie = Join-Path ([IO.Path]::GetTempPath()) ("start-{0}.ps1" -f [guid]::NewGuid())
[IO.File]::WriteAllText($kopie, $text.Substring(0, $text.IndexOf('while ($true) {')), (New-Object Text.UTF8Encoding $true))
try { . $kopie } finally { Remove-Item $kopie -Force }
$ErrorActionPreference = 'Continue'

function Warte([scriptblock]$Bis, [int]$Sekunden = 8) {
    $ende = (Get-Date).AddSeconds($Sekunden)
    while (-not (& $Bis) -and (Get-Date) -lt $ende) { [System.Windows.Forms.Application]::DoEvents(); [System.Threading.Thread]::Sleep(30) }
}
function Zeige($f) { $f.StartPosition = 'Manual'; $f.Location = New-Object System.Drawing.Point -3000, 100; $f.Show(); [System.Windows.Forms.Application]::DoEvents() }

'--- Startbildschirm ---'
Zeige $lForm
Pruefe 'Titel nennt die Version' { $lForm.Text -eq "Exchange Tester $script:Version" }
$knoepfe = @($lForm.Controls | Where-Object { $_ -is [System.Windows.Forms.Button] } | Sort-Object Top)
Pruefe 'Reihenfolge nach Anliegen, Sammeltest zuletzt' { ($knoepfe | ForEach-Object { ($_.Text -split "`n")[0] }) -join '|' -eq 'Outlook cannot find Exchange|Mailbox migration to or from Exchange Online fails|Free/busy is missing|Not sure? Check all endpoints' }
Pruefe 'Tabulator folgt der Reihenfolge' { ($knoepfe | ForEach-Object TabIndex) -join ',' -eq '0,1,2,3' }
Pruefe 'jeder Knopf führt zum passenden Fenster' { ($knoepfe | ForEach-Object { $_.PerformClick(); $script:LauncherChoice }) -join ',' -eq 'auto,hybrid,freebusy,hcon' }
Pruefe 'alle Knöpfe passen ins Fenster' { $knoepfe[-1].Bottom -le $lForm.ClientSize.Height }
$lForm.Hide()

'--- MRS-Test ohne Prüfung aus Exchange Online ---'
$baum = [System.Management.Automation.Language.Parser]::ParseInput($script:HybridTestScript.ToString(), [ref]$null, [ref]$null)
$zeile = $baum.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$addRow' }, $true)
$exo = $baum.Find({ param($n) $n -is [System.Management.Automation.Language.IfStatementAst] -and $n.Clauses[0].Item1.Extent.Text -match '^\$runExo' }, $true)
$zweig = if ($exo.Clauses.Count -gt 1) { "if ($($exo.Clauses[1].Item1.Extent.Text)) $($exo.Clauses[1].Item2.Extent.Text)" } else { '' }
$script:HybridTestScript = [scriptblock]::Create('param($sync) $runExo = $sync.RunExo; $abort = $false; $addRow = ' + $zeile.Right.Extent.Text + '; & $addRow "a" "OK" "x"; ' + $zweig + '; $sync.Done = $true')
Zeige $hybForm
$hybTxtFqdn.Text = 'mail.contoso.example'
$hybChkExo.Checked = $false
$hybBtnTest.PerformClick(); Warte { $hybBtnTest.Enabled }
Pruefe 'Häkchen nicht gesetzt: nicht OK, sondern offen' { $hybForm.Text -match 'Not fully confirmed$' }
Pruefe 'die Zeile sagt, was zu tun ist' { @($hybLvwResults.Items | Where-Object { $_.SubItems[1].Text -eq 'SKIP' -and $_.SubItems[2].Text -match "Tick 'Verify from Exchange Online'" }).Count -eq 1 }
$hybForm.Hide()

'--- AutoDiscover ohne Treffer ---'
Zeige $form
$script:TestScript = { param($sync) $sync.Done = $true }
$txtEmail.Text = 'eva@contoso.example'
$radModernAuth.Checked = $true; $btnTest.PerformClick(); Warte { $btnTest.Enabled }
Pruefe 'Modern Auth: Verweis auf Windows Integrated Auth' { $rtbLog.Text -match "Mailbox on-premises\? Select 'Windows Integrated Auth'" }
$radWIA.Checked = $true; $btnTest.PerformClick(); Warte { $btnTest.Enabled }
Pruefe 'Windows-Anmeldung: Verweis auf Modern Auth' { $rtbLog.Text -match "Mailbox in Exchange Online\? Select 'Modern Auth" -and $rtbLog.Text -notmatch 'Mailbox on-premises' }
$form.Hide()

'--- Free/Busy ---'
$antwort = @{ Http = 200; ResponseCode = 'ErrorProxyRequestProcessingFailed'; Message = 'The OAuth token request failed.'; Fault = ''; ViewType = ''; Raw = '' }
$script:reiter = @()
function Get-OnPremEwsUrl { param($Mailbox, $IgnoreCert) $script:reiter += $fbTabCtrl.SelectedTab.Text; 'https://mail.contoso.example/EWS/Exchange.asmx' }
function Invoke-FreeBusyProbe { param($EwsUrl, $Target, $IgnoreCert) $script:reiter += $fbTabCtrl.SelectedTab.Text; $antwort }
function Get-FbGraphToken { $null }
Zeige $fbForm
$fbTxtOnp.Text = 'anna@contoso.example'; $fbTxtExo.Text = 'ben@contoso.example'
$fbBtnTest.PerformClick()
Pruefe 'während des Tests ist das Log zu sehen' { ($script:reiter -join ',') -eq 'Log,Log' }
Pruefe 'danach die Ergebnisse' { $fbTabCtrl.SelectedTab.Text -eq 'Results' -and $fbLvw.Items.Count -eq 2 }
Pruefe 'On-Prem → EXO gescheitert: Verweis auf HybridFreeBusyCheck in Zeile und Log' { $fbLvw.Items[0].SubItems[2].Text -match 'HybridFreeBusyCheck' -and $fbRtbLog.Text -match 'Test-HybridFreeBusy\.ps1' }
Pruefe 'Anmeldung verlangt nicht das Konto des Postfachs' { $text -notmatch "-As 'the EXO mailbox user'" }
$fbForm.Hide()

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 } else { exit 0 }
