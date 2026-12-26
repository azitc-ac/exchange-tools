<#
.SYNOPSIS
    Prüft im ExchangeTester, dass Ergebnisse nur so gut dastehen, wie sie belegt sind, und dass
    die Fenster nach Abbruch, Fehler und erneutem Öffnen bedienbar bleiben.
.DESCRIPTION
    Lädt das Skript ohne die Menüschleife am Ende. Die Hintergrundläufe werden durch kleine
    Ersatzskripte ersetzt, es entsteht keine Netzverbindung.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit zurückgebautem Schutz).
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
$kopie = Join-Path ([IO.Path]::GetTempPath()) ("urteile-{0}.ps1" -f [guid]::NewGuid())
[IO.File]::WriteAllText($kopie, $text.Substring(0, $text.IndexOf('while ($true) {')), (New-Object Text.UTF8Encoding $true))
# Sprache fest auf Englisch, damit die Prüfungen unabhängig von der Anzeigesprache des Rechners laufen.
[System.Threading.Thread]::CurrentThread.CurrentUICulture = [System.Globalization.CultureInfo]'en-US'
try { . $kopie } finally { Remove-Item $kopie -Force }
$ErrorActionPreference = 'Continue'

function Warte([scriptblock]$Bis, [int]$Sekunden = 8) {
    $ende = (Get-Date).AddSeconds($Sekunden)
    while (-not (& $Bis) -and (Get-Date) -lt $ende) { [System.Windows.Forms.Application]::DoEvents(); [System.Threading.Thread]::Sleep(30) }
    [bool](& $Bis)
}
function Zeige($f) { $f.StartPosition = 'Manual'; $f.Location = New-Object System.Drawing.Point -3000, 100; $f.Show(); [System.Windows.Forms.Application]::DoEvents() }

# Wie im Programm: Das Fenster läuft als Dialog und wird mitten im Test geschlossen.
function Schliesse-ImLauf($Fenster, $Knopf) {
    $Fenster.Hide()
    $uhr = New-Object System.Windows.Forms.Timer; $uhr.Interval = 200; $script:takt = 0
    $uhr.Add_Tick({ $script:takt++; if ($script:takt -eq 1) { $Knopf.PerformClick() } else { $uhr.Stop(); $Fenster.Close() } })
    $uhr.Start(); [void]$Fenster.ShowDialog(); $uhr.Dispose()
}

'--- Zertifikat ---'
$jetzt = [datetime]'2026-12-23 12:00'
Pruefe 'seit 10 Stunden abgelaufen: FAIL' { (Get-CertificateValidity $jetzt.AddYears(-1) $jetzt.AddHours(-10) $jetzt).Result -eq 'FAIL' }
Pruefe 'noch 10 Stunden gültig: WARN, 0 Tage' { $v = Get-CertificateValidity $jetzt.AddYears(-1) $jetzt.AddHours(10) $jetzt; $v.Result -eq 'WARN' -and $v.Text -match 'in 0 day' }
Pruefe 'noch 200 Tage gültig: OK' { (Get-CertificateValidity $jetzt.AddYears(-1) $jetzt.AddDays(200) $jetzt).Result -eq 'OK' }
$speicher = New-Object System.Security.Cryptography.X509Certificates.X509Store('AuthRoot', 'LocalMachine'); $speicher.Open('ReadOnly')
$oeffentlich = $speicher.Certificates | Select-Object -First 1; $speicher.Close()
if ($oeffentlich) { Pruefe 'öffentliche Stammzertifizierungsstelle erkannt' { Test-PublicRoot $oeffentlich } }
Pruefe 'unbekannte Stammzertifizierungsstelle gilt nicht als öffentlich' { (Test-PublicRoot ([pscustomobject]@{ Thumbprint = 'AB' * 20 })) -eq $false }
Pruefe 'Vertrauensprüfung benutzt die Liste' { $script:HybridTestScript.ToString() -match 'chainOk -and \(Test-PublicRoot \$root\)' }

'--- MRS-Anmeldung und SOAP ---'
Pruefe '401 ohne, 400 mit Anmeldung: belegt' { Test-SignInProven 401 400 }
Pruefe '400 ohne und mit Anmeldung: nicht belegt' { (Test-SignInProven 400 400) -eq $false }
Pruefe 'das Ergebnis der Anmeldung hängt daran' { $script:HybridTestScript.ToString() -match 'Test-SignInProven \$r\.Code \$r2\.Code' }
$huelle = '<s:Envelope xmlns:s="http://schemas.xmlsoap.org/soap/envelope/"><s:Body>{0}</s:Body></s:Envelope>'
Pruefe 'Webseite mit "default" und dem Pfad der Anfrage: kein Beleg' { (Get-MrsSoapKind '<html><body class="default">Fault: /EWS/mrsproxy.svc</body></html>') -eq 'other' }
Pruefe 'SOAP-Fehler: Dienst antwortet' { (Get-MrsSoapKind ($huelle -f '<s:Fault><faultcode>s:Client</faultcode></s:Fault>')) -eq 'fault' }
Pruefe 'Antwort des MRS-Proxys erkannt' { (Get-MrsSoapKind ($huelle -f '<s:Fault><detail>MailboxReplication</detail></s:Fault>')) -eq 'mrs' }
Pruefe 'abgeschalteter MRS-Proxy gilt nicht als aktiv' { (Get-MrsSoapKind ($huelle -f '<s:Fault><faultstring>MRSProxy is disabled</faultstring></s:Fault>')) -eq 'disabled' }

'--- Gesamturteil des Hybrid-Tests ---'
$baum = [System.Management.Automation.Language.Parser]::ParseInput($script:HybridTestScript.ToString(), [ref]$null, [ref]$null)
$zeile = $baum.Find({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Left.Extent.Text -eq '$addRow' }, $true)
$ersatz = 'param($sync) $addRow = ' + $zeile.Right.Extent.Text + '; {0}; $sync.Done = $true'
Zeige $hybForm
$hybTxtFqdn.Text = 'mail.contoso.example'
function Hybrid($Zeilen) {
    $script:HybridTestScript = [scriptblock]::Create($ersatz.Replace('{0}', $Zeilen))
    $hybBtnTest.PerformClick()
    [void](Warte { $hybBtnTest.Enabled })
    $hybForm.Text
}
Pruefe 'alles OK: Titel OK' { (Hybrid '& $addRow "a" "OK" "x"') -match '—  OK$' }
foreach ($e in 'WARN', 'INFO', 'SKIP') { Pruefe "$e offen: Titel nicht OK" { (Hybrid "& `$addRow 'a' 'OK' 'x'; & `$addRow 'b' '$e' 'x'") -match 'Not fully confirmed$' } }
Pruefe 'erwarteter Hinweis: Titel bleibt OK' { (Hybrid '& $addRow "a" "INFO" "x" $true') -match '—  OK$' }
Pruefe 'FAIL geht vor' { (Hybrid '& $addRow "a" "WARN" "x"; & $addRow "b" "FAIL" "x"') -match 'Issues found$' }

'--- Abbruch und erneutes Öffnen ---'
$script:HybridTestScript = { param($sync) throw 'Probe-Abbruch' }
$hybBtnTest.PerformClick()
Pruefe 'Hybrid-Lauf bricht mit Ausnahme ab: Fenster wieder frei, Grund im Log' { (Warte { $hybBtnTest.Enabled }) -and $hybForm.Text -match 'Aborted$' -and $hybRtbLog.Text -match 'Probe-Abbruch' }
$script:HybridTestScript = { param($sync) while (-not $sync.Cancel) { [System.Threading.Thread]::Sleep(50) } }
Schliesse-ImLauf $hybForm $hybBtnTest
Pruefe 'Hybrid-Fenster während des Tests geschlossen: danach bedienbar' { $hybBtnTest.Enabled -and -not $hybBtnCancel.Enabled }

$radDCF.Checked = $true; $txtEmail.Text = 'eva@contoso.example'
Zeige $form
$script:LastXml = '<alt/>'; $script:LastToken = 'Bearer ALT'; $script:LastTokenExpiry = (Get-Date).AddHours(1)
$script:TestScript = { param($sync) throw 'Probe-Abbruch' }
$btnTest.PerformClick()
Pruefe 'AutoDiscover-Lauf bricht mit Ausnahme ab: Fenster wieder frei, Grund im Log' { (Warte { $btnTest.Enabled }) -and $form.Text -match 'Aborted$' -and $rtbLog.Text -match 'Probe-Abbruch' }
Pruefe 'neuer Test verwirft Adressen und Token des vorigen Postfachs' { -not $script:LastXml -and -not $script:LastToken -and -not $btnAddTests.Enabled }
$script:TestScript = { param($sync) while (-not $sync.Cancel) { [System.Threading.Thread]::Sleep(50) } }
Schliesse-ImLauf $form $btnTest
Pruefe 'AutoDiscover-Fenster während des Tests geschlossen: danach bedienbar' { $btnTest.Enabled -and -not $btnCancel.Enabled }

'--- Auswahl der App ---'
Zeige $form
$script:TestScript = { param($sync) $sync.Done = $true }
$txtClientId.Text = 'eigene-app'; $txtTenantId.Text = 'eigener-mandant'
$btnTest.PerformClick(); $lauf = $script:CurrentSync
[void](Warte { $btnTest.Enabled })
Pruefe 'öffentliche Office-App gewählt: Angaben der eigenen App zählen nicht' { $lauf.UseDeviceCode -and $lauf.ClientId -eq '' -and $lauf.TenantId -eq '' }
Pruefe 'Gerätecode nimmt überall fest die Office-App' { [regex]::Matches($text, "'d3590ed6-").Count -eq 3 -and $text -notmatch "else \{ 'd3590ed6-" }
$txtEmail.Text = 'ohne-domaene@'; $radACF.Checked = $true
$txtEmail.Text = 'eva@contoso.example'; $txtTenantId.Text = 'eigener-mandant'
$btnTest.PerformClick(); $lauf = $script:CurrentSync
[void](Warte { $btnTest.Enabled })
Pruefe 'eigene App gewählt: ihre Angaben gelten' { -not $lauf.UseDeviceCode -and $lauf.ClientId -eq 'eigene-app' -and $lauf.TenantId -eq 'eigener-mandant' }
$radDCF.Checked = $true

'--- Prüfung aus Exchange Online ---'
Pruefe 'Anmeldedaten gehen als JSON-Text mit, Sonderzeichen bleiben erhalten' {
    $a = (New-MigrationTestRequest 'mail.contoso.example' 'CONTOSO\eva' 'a"b\c&ä' | ConvertFrom-Json).CmdletInput
    $c = $a.Parameters.Credentials
    $k = $c | ConvertFrom-Json
    $c -is [string] -and $k.UserName -eq 'CONTOSO\eva' -and $k.Password -eq 'a"b\c&ä' -and $a.Parameters.RemoteServer -eq 'mail.contoso.example' }
Pruefe 'der Hybrid-Test benutzt diese Anfrage' { $text -match '\$payload = New-MigrationTestRequest \$fqdn \$user \$pass' }

'--- Mandant ---'
$txtEmail.Text = 'ohne-domaene@'; $radACF.Checked = $true
$txtEmail.Text = 'eva@contoso.example'; $txtTenantId.Text = 'von-hand.example'
# Eine Abfrage käme nicht an der gesperrten Adresse vorbei, der Test bleibt ohne Netz.
[System.Net.WebRequest]::DefaultWebProxy = New-Object System.Net.WebProxy('http://127.0.0.1:9')
Resolve-TenantId
Pruefe 'von Hand eingetragene Tenant-ID bleibt stehen' { $txtTenantId.Text -eq 'von-hand.example' }
$script:DetectedTenantId = 'gefunden'; $txtTenantId.Text = 'gefunden'
Resolve-TenantId
Pruefe 'selbst ermittelte ID bleibt nicht für eine andere Domäne stehen' { $txtTenantId.Text -eq '' }

'--- Free/Busy, Rechte, XML ---'
$fbLvw.Items.Clear()
foreach ($c in 403, 503, 200) { Add-FbRow 'A' @{ Http = $c; ResponseCode = ''; Fault = ''; Raw = '<html/>' } 'x' -Direction A }
Pruefe 'HTTP 403, 503 und 200 ohne Antwort: FAIL' { @($fbLvw.Items | Where-Object { $_.SubItems[1].Text -eq 'FAIL' }).Count -eq 3 }
$fbRtbLog.Clear(); Add-FbWhereToLook 'A' @{ Http = 503; ResponseCode = ''; Fault = ''; ViewType = '' }
Pruefe 'HTTP 503: Hinweis im Log' { $fbRtbLog.Text -match 'application pool' }
Pruefe 'App-Registrierung verlangt keine Verzeichnisrechte' { $text -notmatch 'graph\.microsoft\.com/(Directory|AppRoleAssignment)\.' -and $text -match 'graph\.microsoft\.com/DelegatedPermissionGrant\.ReadWrite\.All' }
Pruefe 'Adresse mit & ergibt gültiges XML' { ([xml](New-FreeBusySoap -Target 'f&e@contoso.example')).OuterXml -match 'f&amp;e@contoso' }
Pruefe 'alle Anfragen maskieren die Adresse' { [regex]::Matches($text, '<EMailAddress>(?!\$\(ConvertTo-XmlText|'' \+ \(ConvertTo-XmlText)').Count -eq 0 }
Pruefe 'Hintergrundläufe kennen alle gemeinsamen Funktionen' {
    $r = New-TestRunspace; $r.Open(); $p = [System.Management.Automation.PowerShell]::Create(); $p.Runspace = $r
    [void]$p.AddScript('(Get-CertificateValidity ([datetime]"2020-01-01") ([datetime]"2020-02-01")).Result; Test-SignInProven 401 400; Get-MrsSoapKind "x"; ConvertTo-XmlText "a&b"; (New-MigrationTestRequest "s" "u" "p" | ConvertFrom-Json).CmdletInput.Parameters.Credentials.Length')
    $a = $p.Invoke() -join ','; $p.Dispose(); $r.Dispose(); $a -eq 'FAIL,True,other,a&amp;b,31' }

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 }
