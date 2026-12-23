<#
.SYNOPSIS
    Prüft im ExchangeTester die Anmeldung per Gerätecode, die alle Tests gemeinsam benutzen.
.DESCRIPTION
    Ein Server auf localhost spielt die Anmeldeseite von Microsoft. Es entsteht keine Verbindung
    nach außen. Der Abstand zwischen zwei Abfragen beträgt mindestens 5 Sekunden, der Test dauert
    deshalb rund eine halbe Minute.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit zurückgebautem Schutz).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$root = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$src  = if ($Source) { $Source } else { Join-Path (Split-Path $root -Parent) 'ExchangeTester.ps1' }
Add-Type -AssemblyName System.Windows.Forms, System.Drawing
$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, [scriptblock]$Bedingung) {
    $gut = try { [bool](& $Bedingung) } catch { $false }
    if ($gut) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}
$text = [IO.File]::ReadAllText($src)
$ast  = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null)
$bausteine = foreach ($n in 'Get-MailTenant', 'Invoke-DeviceCodeSignIn') {
    $d = $ast.Find({ param($x) $x -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $x.Name -eq $n }, $true)
    if ($d) { $d.Extent.Text }
}
if ($bausteine) { Invoke-Expression ($bausteine -join "`n") }

$frei = [System.Net.Sockets.TcpListener]::new([System.Net.IPAddress]::Loopback, 0); $frei.Start(); $port = $frei.LocalEndpoint.Port; $frei.Stop()
$anfragen = [System.Collections.ArrayList]::Synchronized((New-Object System.Collections.ArrayList))
$hl = New-Object System.Net.HttpListener; $hl.Prefixes.Add("http://localhost:$port/"); $hl.Start()
$rs = [runspacefactory]::CreateRunspace(); $rs.Open()
$server = [powershell]::Create(); $server.Runspace = $rs
[void]$server.AddScript({
    param($hl, $anfragen)
    $zahl = @{}
    while ($hl.IsListening) {
        try { $c = $hl.GetContext() } catch { return }
        $form = (New-Object IO.StreamReader($c.Request.InputStream)).ReadToEnd()
        $pfad = $c.Request.Url.AbsolutePath
        [void]$anfragen.Add("$pfad $form")
        $mandant = $pfad.Split('/')[1]; $code = 200
        if ($mandant -eq 'gesperrt') { $code = 400; $a = '{"error":"invalid_client","error_description":"App gesperrt"}' }
        elseif ($pfad -match '/devicecode$') { $a = '{"user_code":"ABCD1234","device_code":"geraet&1","verification_uri":"https://example.invalid/code","interval":1,"expires_in":900}' }
        elseif ($mandant -eq 'abgelehnt') { $code = 400; $a = '{"error":"authorization_declined","error_description":"Nein"}' }
        elseif (++$zahl[$mandant] -eq 1) { $code = 400; $a = '{"error":"authorization_pending"}' }
        else { $a = '{"access_token":"PROBE"}' }
        $b = [Text.Encoding]::UTF8.GetBytes($a)
        $c.Response.StatusCode = $code; $c.Response.ContentLength64 = $b.Length
        $c.Response.OutputStream.Write($b, 0, $b.Length); $c.Response.Close()
    }
}).AddArgument($hl).AddArgument($anfragen)
[void]$server.BeginInvoke()
$ErrorActionPreference = 'Continue'
$url = "http://localhost:$port"
$zeilen = New-Object System.Collections.ArrayList
$merke = { param($t) [void]$zeilen.Add($t) }

try {
    # Der Lauf im Hintergrund wie bei AutoDiscover und Hybrid, gleichzeitig mit den Läufen hier.
    $rs2 = [runspacefactory]::CreateRunspace(); $rs2.ApartmentState = 'STA'; $rs2.ThreadOptions = 'UseNewThread'; $rs2.Open()
    $hinten = [powershell]::Create(); $hinten.Runspace = $rs2
    [void]$hinten.AddScript(($bausteine -join "`n") + "`n(Invoke-DeviceCodeSignIn -ClientId 'app' -Scope 's' -Tenant 'hintergrund' -LoginUrl '$url').Token")
    $lauf = $hinten.BeginInvoke()

    $r = Invoke-DeviceCodeSignIn -ClientId 'app-1' -Scope 'https://x.example/Lesen offline_access' -Tenant 'mandant' -Log $merke -LoginUrl $url
    Pruefe 'Anmeldung nach einer Wartezeit gelungen' { $r.Token -eq 'Bearer PROBE' -and -not $r.Error -and $zeilen[-1] -match 'acquired' }
    Pruefe 'Code, Adresse, Client-ID und Berechtigung stehen im Log' { ($zeilen -join "`n") -match 'ABCD1234' -and ($zeilen -join "`n") -match 'example\.invalid/code' -and ($zeilen -join "`n") -match 'client_id app-1, scope https://x\.example/Lesen' }
    Pruefe 'Token steht nicht im Log' { ($zeilen -join "`n") -notmatch 'PROBE' }
    Pruefe 'Anfragen gehen an den Mandanten, Sonderzeichen maskiert' { @($anfragen -match '^/mandant/oauth2/v2\.0/devicecode client_id=app-1&scope=https%3A%2F%2Fx').Count -eq 1 -and @($anfragen -match '^/mandant/oauth2/v2\.0/token .*device_code=geraet%261$').Count -eq 2 }

    $r = Invoke-DeviceCodeSignIn -ClientId 'a' -Scope 's' -Tenant 'abgelehnt' -Log $merke -LoginUrl $url
    Pruefe 'abgelehnt: Grund statt Token' { -not $r.Token -and $r.Error -eq 'authorization_declined: Nein' }
    $r = Invoke-DeviceCodeSignIn -ClientId 'a' -Scope 's' -Tenant 'gesperrt' -Log $merke -LoginUrl $url
    Pruefe 'kein Code erhalten: Grund von Microsoft, kein Fenster' { -not $r.Token -and $r.Error -eq 'invalid_client: App gesperrt' -and $zeilen[-1] -match 'device code request failed' }

    $script:beschriftung = ''
    $uhr = New-Object System.Windows.Forms.Timer; $uhr.Interval = 300
    $uhr.Add_Tick({
        $f = [System.Windows.Forms.Application]::OpenForms | Where-Object Text -eq 'Probe-Titel'
        if ($f) { $uhr.Stop(); $script:beschriftung = ($f.Controls | ForEach-Object Text) -join '|'; ($f.Controls | Where-Object Text -eq 'Cancel').PerformClick() } })
    $uhr.Start()
    $r = Invoke-DeviceCodeSignIn -ClientId 'a' -Scope 's' -Tenant 'abbruch' -Title 'Probe-Titel' -As 'an Exchange admin' -Log $merke -LoginUrl $url
    $uhr.Dispose()
    Pruefe 'Abbruch: weder Token noch Fehler' { $r -and -not $r.Token -and -not $r.Error -and $zeilen[-1] -match 'cancelled' }
    Pruefe 'Fenster nennt Code und Konto' { $script:beschriftung -match 'ABCD1234' -and $script:beschriftung -match 'sign in as an Exchange admin' }
    Pruefe 'auch im Hintergrundlauf' { $lauf.AsyncWaitHandle.WaitOne(20000) -and "$($hinten.EndInvoke($lauf))" -eq 'Bearer PROBE' }
} finally { $hl.Stop(); $hl.Close() }

Pruefe 'nur eine Fassung im Skript, vier Aufrufe' {
    [regex]::Matches($text, 'grant-type:device_code').Count -eq 1 -and [regex]::Matches($text, '= Invoke-DeviceCodeSignIn ').Count -eq 4 }
Pruefe 'kein Aufruf über den Mandanten common' { $text -notmatch 'microsoftonline\.com/common' }
Pruefe 'Hintergrundläufe kennen die Funktion' { $text -match "(?s)SharedFunctions = @\([^)]*'Get-MailTenant', 'Invoke-DeviceCodeSignIn'" }
"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 }
