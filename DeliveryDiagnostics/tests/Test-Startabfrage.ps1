<#
.SYNOPSIS
    Prüft Rückfragen, Menü und Urteile der Zustelldiagnose mit nachgebildeten Cmdlets.

.DESCRIPTION
      - ohne -BadServer: Auswahl mit Vorschlag, ohne Bediener Abbruch mit dem Parameternamen,
      - laufende Dienste eines entfernten Servers sind OK, Übersprungenes ist kein BAD,
      - der nächste Schritt erscheint nur zum passenden Befund,
      - ein schweigendes oder abweisendes Ziel wird mit Grund gemeldet, ohne endlos zu warten,
      - die Beweissicherung schreibt ihre Datei auch ohne Exchange,
      - das Menü ruft genau das gewählte Skript auf.

.PARAMETER Quelle
    Anderer Ordner mit den Skripten, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
function Hole-Funktion($Baum, [string]$Name) {
    $d = $Baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $Name }, $true)
    if ($d) { $d.Extent.Text } else { "function $Name { throw '$Name fehlt' }" }
}

function Lese-Baum([string]$Name) { [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle $Name), [ref]$null, [ref]$null) }
function Get-Fehler([scriptblock]$Block) { try { $null = & $Block; '' } catch { $_.Exception.Message } }
$tmd = Lese-Baum 'Test-MailboxDelivery.ps1'
foreach ($fn in 'Get-ToolText', 'Read-ToolValue', 'Read-ToolChoice', 'Read-ToolYesNo', 'Out-Both', 'Line', 'Invoke-OnServer', 'Get-TextLevel', 'Test-DeliveryPort', 'Get-SuspectServer', 'Read-DeliveryServer') {
    . ([scriptblock]::Create((Hole-Funktion $tmd $fn)))
}
$script:ToolLanguage = 'de'
$script:Buffer = New-Object Text.StringBuilder
function Save-Report { }
function Open-ToolResult { }
$script:da = $true
function Test-ToolInteractive { $script:da }
function Wait-ToolWindow { $script:gewartet++ }
# Ohne script: gelesen, weil die Attrappe auch aus aufgerufenen Skripten heraus antwortet.
$zaehler = @{ Fragen = 0 }
$antworten = New-Object System.Collections.Generic.Queue[string]
function Read-Host { param($Prompt) $zaehler.Fragen++; if (-not $antworten.Count) { throw 'unerwartete Frage' }; $antworten.Dequeue() }
function Antworte([string[]]$Text) { $zaehler.Fragen = 0; $antworten.Clear(); foreach ($t in $Text) { $antworten.Enqueue($t) } }

# ---- Serverauswahl
function Get-ExchangeServer { [CmdletBinding()] param($Identity) 'EX03', 'EX01', 'EX02' | ForEach-Object { [pscustomobject]@{ Name = $_; ServerRole = 'Mailbox'; Fqdn = "$_.contoso.test" } }; [pscustomobject]@{ Name = 'EDGE'; ServerRole = 'Edge' } }
function Get-Queue { [CmdletBinding()] param($Server, $ResultSize)
    if ($Server -eq 'EX03') { throw 'RPC nicht erreichbar' }
    if ($Server -eq 'EX01') {
        [pscustomobject]@{ DeliveryType = 'SmtpDeliveryToMailbox'; NextHopDomain = 'DB2'; MessageCount = 40 }
        [pscustomobject]@{ DeliveryType = 'SmartHostConnectorDelivery'; NextHopDomain = 'relay'; MessageCount = 900 }
    } }
function Get-MailboxDatabase { [CmdletBinding()] param($Identity, [switch]$Status) if ($Identity -eq 'DB2') { [pscustomobject]@{ MountedOnServer = 'EX02.contoso.test' } } }
Check 'verdächtig ist der Server mit der aktiven Datenbank, nicht der mit der Warteschlange' ((Get-SuspectServer 'EX01', 'EX02', 'EX03' 6>$null) -eq 'EX02')
Antworte '', '1'
$w = Read-DeliveryServer 6>$null
Check 'Vorschlag übernommen, Vergleichsserver gewählt' ($w.Bad -eq 'EX02' -and $w.Good -eq 'EX01')
Antworte '9', '1', '3'
$w = Read-DeliveryServer 6>$null
Check 'ungültige Nummer wird erneut gefragt, Vergleich mit keinem' ($w.Bad -eq 'EX01' -and $w.Good -eq '' -and $zaehler.Fragen -eq 3)
$pflicht = $tmd.ParamBlock.Parameters | Where-Object { $_.Name.Extent.Text -eq '$BadServer' }
Check 'BadServer ist nicht Mandatory' ($pflicht.Extent.Text -notmatch 'Mandatory')
$teil = $tmd.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(-not \$BadServer\)' }, $true)
$frage = [scriptblock]::Create($(if ($teil) { $teil.Extent.Text } else { 'throw "Abfrage fehlt"' }))
$script:da = $false; $BadServer = ''; $GoodServer = ''; Antworte @()
Check 'ohne Bediener: Abbruch nennt -BadServer, keine Frage' ((Get-Fehler { . $frage }) -match '-BadServer' -and $zaehler.Fragen -eq 0)
$script:da = $true

# ---- Urteile
function Schleife([string]$Muster) { [scriptblock]::Create($tmd.Find({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and $a.Condition.Extent.Text -eq '$servers' -and $a.Extent.Text -match $Muster }, $true).Extent.Text) }
function Invoke-Command { [CmdletBinding()] param($ComputerName, $ScriptBlock, $ArgumentList)
    if ($script:winrm) { throw 'WinRM antwortet nicht' }
    # Wie aus einer Remotesitzung: das Ergebnis geht durch die Serialisierung.
    [Management.Automation.PSSerializer]::Deserialize([Management.Automation.PSSerializer]::Serialize((& $ScriptBlock @ArgumentList))) }
function Get-Service { [CmdletBinding()] param($Name) [pscustomobject]@{ Name = 'MSExchangeDelivery'; Status = [ServiceProcess.ServiceControllerStatus]$script:dienst; StartType = 'Automatic' } }
Add-Type -AssemblyName System.ServiceProcess
$servers = @('ENTFERNT'); $SkipRemote = $false; $script:winrm = $false
function Neu { $script:Findings = New-Object Collections.ArrayList; $script:Uebersprungen = 0; $script:TlsGescheitert = @(); $script:NichtErreichbar = @() }
Neu; $script:dienst = 'Running'; $null = . (Schleife 'Get-Service') 6>&1
Check 'laufender Dienst eines entfernten Servers: OK' ($script:Findings.Count -eq 0)
Neu; $script:dienst = 'Stopped'; $null = . (Schleife 'Get-Service') 6>&1
Check 'gestoppter Dienst eines entfernten Servers: BAD' (@($script:Findings) -match '^\[BAD\].*Stopped')
$zert = $tmd.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(\$thumb\)' }, $true)
$zertBlock = [scriptblock]::Create('foreach ($s in $servers) { $thumb = "AA"; ' + $zert.Extent.Text + "`n}")
function Get-ExchangeCertificate { [CmdletBinding()] param($Server) [pscustomobject]@{ Thumbprint = 'AA'; Status = 'Valid'; Services = 'SMTP'; HasPrivateKey = $true } }
Neu; $SkipRemote = $true
$null = . (Schleife 'Get-Service') 6>&1; $null = . $zertBlock 6>&1
Check 'übersprungene Prüfungen: kein Befund, aber gezählt' ($script:Findings.Count -eq 0 -and $script:Uebersprungen -eq 2)
Neu; $SkipRemote = $false; $script:winrm = $true
$null = . $zertBlock 6>&1
Check 'nicht abfragbar: WARN, nicht BAD' ($script:Findings.Count -eq 1 -and "$($script:Findings[0])" -match '^\[WARN\] nicht abfragbar')

# ---- Zusammenfassung
$text = $tmd.Extent.Text.Replace("`r`n", "`n")
$ende = [scriptblock]::Create($text.Substring($text.IndexOf('if (-not $script:Findings.Count)')))
Neu; $aus = (. $ende 6>&1) -join "`n"
Check 'ohne Befund kein nächster Schritt' ($aus -match 'nichts Auffälliges' -and $aus -notmatch 'Nächster Schritt')
Neu; $script:Uebersprungen = 3; $aus = (. $ende 6>&1) -join "`n"
Check 'Übersprungenes macht das Ergebnis unvollständig' ($aus -match '3 Prüfungen.*unvollständig')
Neu; $script:TlsGescheitert = @('EX02'); $aus = (. $ende 6>&1) -join "`n"
Check 'TLS gescheitert: nur dieser Schritt' ($aus -match 'EX02: Port 475 antwortet' -and $aus -notmatch 'nicht erreichbar')
Neu; $script:NichtErreichbar = @('EX02'); $aus = (. $ende 6>&1) -join "`n"
Check 'Port zu: nur dieser Schritt' ($aus -match 'EX02: Port 475 ist nicht erreichbar' -and $aus -notmatch 'TLS-Handshake scheitert')

# ---- Verbindungsfehler: ein freier Port weist ab, ein Lauscher ohne Antwort schweigt
$lauscher = New-Object Net.Sockets.TcpListener ([Net.IPAddress]::Loopback), 0
$lauscher.Start(); $port = $lauscher.LocalEndpoint.Port
$frei = New-Object Net.Sockets.TcpListener ([Net.IPAddress]::Loopback), 0; $frei.Start(); $zu = $frei.LocalEndpoint.Port; $frei.Stop()
try {
    Check 'Port 475 abgewiesen: Grund statt Sammelmeldung' ((Test-DeliveryPort -Fqdn '127.0.0.1' -Port $zu -TimeoutMs 3000).Error -match '127\.0\.0\.1')
    $gsc = Hole-Funktion (Lese-Baum 'Get-SmtpCertificate.ps1') 'Get-StartTlsCertificate'
    . ([scriptblock]::Create($gsc))
    Check 'STARTTLS abgewiesen: Grund statt Sammelmeldung' ((Get-StartTlsCertificate -HostName '127.0.0.1' -Port $zu -TimeoutMs 3000) -match '127\.0\.0\.1')
    # Im eigenen Runspace mit Frist, damit ein endloses Warten den Test nicht anhält.
    # Get-ToolText-Attrappe mit, weil der eigene Runspace den Start-Prolog nicht geladen hat.
    $ps = [PowerShell]::Create(); [void]$ps.AddScript('function Get-ToolText([string]$De,[string]$En){ $De }' + "`n" + $gsc + "`nGet-StartTlsCertificate -HostName 127.0.0.1 -Port $port -TimeoutMs 700")
    $lauf = $ps.BeginInvoke(); $fertig = $lauf.AsyncWaitHandle.WaitOne(8000)
    $antwort = if ($fertig) { "$($ps.EndInvoke($lauf))" } else { '' }
    Check 'schweigendes Ziel: Ende nach der Zeitgrenze, mit Meldung' ($fertig -and $antwort -match '^Fehler: ')
} finally { $lauscher.Stop() }
if ($fertig) { $ps.Dispose() }
Check 'Zeitüberschreitung beim Verbinden liefert einen Text' ($gsc -notmatch 'return \$null' -and $gsc -match 'Zeitüberschreitung')

# ---- Get-SmtpTlsCertificate: Abfrage
$gst = Lese-Baum 'Get-SmtpTlsCertificate.ps1'
$teil = $gst.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match '^if \(-not \$Server\)' }, $true)
$text = if ($teil) { $teil.Extent.Text } else { 'throw "Abfrage fehlt"' }
$gstBlock = [scriptblock]::Create("param([string]`$Server, [int]`$Port = 587)`n$text`n`"`$Server|`$Port`"")
Antworte 'gibt.es.nicht.invalid', '127.0.0.1', '1'
Check 'unbekannter Name wird erneut gefragt, Port aus der Liste' ((& $gstBlock 6>$null) -eq '127.0.0.1|25' -and $zaehler.Fragen -eq 3)
Antworte '127.0.0.1'
Check 'angegebener Port wird nicht erfragt' ((& $gstBlock -Port 465 6>$null) -eq '127.0.0.1|465' -and $zaehler.Fragen -eq 1)
Antworte @()
Check 'mit Parameter keine Frage, Port 587' ((& $gstBlock -Server 'x' 6>$null) -eq 'x|587' -and $zaehler.Fragen -eq 0)
$script:da = $false
Check 'ohne Bediener: Abbruch nennt -Server' ((Get-Fehler { & $gstBlock }) -match '-Server')
$script:da = $true

# ---- Beweissicherung ohne Exchange und Menü: Kopien mit nachgebildeter Umgebung
$temp = Join-Path ([IO.Path]::GetTempPath()) ("dd-test-{0}" -f [guid]::NewGuid())
[void](New-Item -ItemType Directory -Path "$temp\menue" -Force)
try {
    function Get-Process { [CmdletBinding()] param($Name, $Id) }
    function Get-NetTCPConnection { [CmdletBinding()] param() [pscustomobject]@{ State = 'TimeWait'; LocalPort = 475; OwningProcess = 4 } }
    function Get-WinEvent { [CmdletBinding()] param($FilterHashtable) }
    function Get-CimInstance { [CmdletBinding()] param($ClassName, $Filter) }
    function netsh { 'Portbereich' }
    $attrappe = 'function Test-ToolInteractive { $false }; function Wait-ToolWindow { }; $script:ToolLanguage = ''de''' + "`n"
    $sde = [IO.File]::ReadAllText((Join-Path $Quelle 'Save-DeliveryEvidence.ps1')).Replace("`r`n", "`n").
        Replace("`nInitialize-OnPremPrerequisite`n", "`nthrow 'Snap-in fehlt'`n").Replace('# </prolog:start>', $attrappe + '# </prolog:start>')
    [IO.File]::WriteAllText("$temp\sde.ps1", $sde, (New-Object Text.UTF8Encoding $true))
    foreach ($c in 'Get-Queue', 'Get-MailboxDatabase') { Remove-Item "function:$c" }
    $null = Get-Fehler { & "$temp\sde.ps1" -OutFolder "$temp\aus" 6>$null }
    $datei = Get-ChildItem "$temp\aus" -Filter '*.txt' -ErrorAction SilentlyContinue | Select-Object -First 1
    $inhalt = if ($datei) { [IO.File]::ReadAllText($datei.FullName) } else { '' }
    Check 'ohne Exchange entsteht die Datei, Lücke ist benannt' ($inhalt -match 'UNVOLLSTÄNDIG.*Snap-in fehlt' -and $inhalt -match 'nicht gesichert: Get-Queue')
    Check 'die übrigen Abschnitte sind gesichert' ($inhalt -match 'davon TimeWait: 1' -and $inhalt -match '7\. Dienste')
    # Abbruch mitten im Lauf
    Remove-Item "$temp\aus" -Recurse -Force -ErrorAction SilentlyContinue
    $abbruch = $sde.Replace('Section (Get-ToolText "6. Ereignisse', "throw 'Strg+C'`nSection (Get-ToolText `"6. Ereignisse")
    [IO.File]::WriteAllText("$temp\sde.ps1", $abbruch, (New-Object Text.UTF8Encoding $true))
    $grund = Get-Fehler { & "$temp\sde.ps1" -OutFolder "$temp\aus" 6>$null }
    $datei = Get-ChildItem "$temp\aus" -Filter '*.txt' -ErrorAction SilentlyContinue | Select-Object -First 1
    Check 'nach einem Abbruch bleibt das bisher Gesammelte' ($grund -eq 'Strg+C' -and $datei -and [IO.File]::ReadAllText($datei.FullName) -match 'davon TimeWait: 1')

    $menue = [IO.File]::ReadAllText((Join-Path $Quelle 'Start-DeliveryDiagnostics.ps1')).Replace("`r`n", "`n")
    $menue = $menue.Replace('# </prolog:start>', 'function Test-ToolInteractive { $script:interaktiv }; function Wait-ToolWindow { }' + "`n`$script:interaktiv = `$env:DD_TEST -eq '1'`n# </prolog:start>")
    [IO.File]::WriteAllText("$temp\menue\Start.ps1", $menue, (New-Object Text.UTF8Encoding $true))
    foreach ($n in 'Save-DeliveryEvidence', 'Test-MailboxDelivery', 'Get-SmtpCertificate', 'Get-SmtpTlsCertificate') { [IO.File]::WriteAllText("$temp\menue\$n.ps1", "'lief: $n ' + `$PSBoundParameters.Count") }
    $env:DD_TEST = '1'
    $soll = 'Save-DeliveryEvidence', 'Test-MailboxDelivery', 'Get-SmtpCertificate', 'Get-SmtpTlsCertificate'
    $ist = foreach ($i in 1..5) { Antworte "$i"; "$(& "$temp\menue\Start.ps1" 6>$null)" }
    Check 'Menü ruft genau das gewählte Skript auf, "Beenden" keines' (($ist -join '|') -eq ((@($soll | ForEach-Object { "lief: $_ 0" }) + '') -join '|'))
    $env:DD_TEST = '0'; Antworte @()
    Check 'Menü ohne Bediener: Abbruch nennt die Skripte' ((Get-Fehler { & "$temp\menue\Start.ps1" }) -match 'Test-MailboxDelivery\.ps1' -and $zaehler.Fragen -eq 0)
} finally { Remove-Item env:DD_TEST -ErrorAction SilentlyContinue; Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue }
foreach ($n in 'Test-MailboxDelivery.ps1', 'Save-DeliveryEvidence.ps1', 'Get-SmtpCertificate.ps1', 'Get-SmtpTlsCertificate.ps1') {
    Check "$n hält das Fenster am Ende offen" ((Lese-Baum $n).EndBlock.Statements[-1].Extent.Text -eq 'Wait-ToolWindow')
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
