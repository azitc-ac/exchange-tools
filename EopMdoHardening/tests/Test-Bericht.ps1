<#
.SYNOPSIS
    Prüft Bericht und Bedienung von Invoke-EopAudit gegen nachgebildete Cmdlets.

.DESCRIPTION
      - Die Liste "Von Hand zu prüfen" enthält genau die Punkte, zu denen das Skript keinen Befund vergibt.
      - Leere Trefferlisten, die das gute Ergebnis sind (ASO-08, ADV-03), stehen als OK im Bericht.
      - Der Name ist HTML-kodiert, ohne Angabe steht dort die Organisation.
      - Ist der Zielordner gesperrt, bricht das Audit vor der ersten Abfrage ab.
      - Texte von Audit und Hardening stehen mit echten Umlauten da.
      - Objekte gibt es nur mit -PassThru; ohne Parameter fragt das Skript, ohne Bediener nie.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Sprache fest auf Deutsch stellen, damit die geprüften deutschen Texte unabhängig von der Anzeigesprache entstehen.
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Invoke-EopAudit.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$text = $baum.Extent.Text

# 1. Liste gegen die vergebenen IDs
function Get-Tabelle([string]$Name) {
    $z = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq $Name }, $true)
    $z.Right.Expression.SafeGetValue()
}
$alle = @((Get-Tabelle '$script:Links').Keys)
$alias = Get-Tabelle '$script:LinkAliases'
$vergeben = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -in 'Add-Finding', 'Test-Value', 'Write-PolicyInventory' }, $true) | ForEach-Object {
    $e = @($_.CommandElements)
    for ($i = 0; $i -lt $e.Count - 1; $i++) {
        if ($e[$i] -is [System.Management.Automation.Language.CommandParameterAst] -and $e[$i].ParameterName -eq 'Id' -and $e[$i + 1] -is [System.Management.Automation.Language.StringConstantExpressionAst]) { $e[$i + 1].Value }
    }
})
$gedeckt = @(foreach ($id in $vergeben) { if ($alias.ContainsKey($id)) { $alias[$id] } elseif ($id -match '^([A-Z0-9]+-[0-9]+)') { $Matches[1] } })
$gedeckt += 'TABL-02', 'TABL-04', 'TABL-05', 'TABL-06'   # vergeben als TABL-<Art>
$gedeckt += 'AUTH-02'                                    # der Endqualifier -all wird in AUTH-01 bewertet
$soll = @($alle | Where-Object { $_ -notin $gedeckt } | Sort-Object)
$ist = @(Get-Tabelle '$script:ManualChecks' | Sort-Object)
$diff = @(Compare-Object $soll $ist | ForEach-Object { "$($_.InputObject) $($_.SideIndicator)" })
Check "Handliste deckt genau die Punkte ohne Befund ($($ist.Count) von $($alle.Count); Abweichung: $($diff -join ', '))" ($alle.Count -eq 120 -and $soll.Count -gt 0 -and -not $diff.Count)

# 2. Umschriften in Zeichenketten, Kommentaren und Hilfe. Ausgenommen: Adressen, der CSV-Wert "Nicht pruefbar"
#    samt CSS-Klasse und Wörter, in denen ae/oe/ue kein Umlaut ist.
$kein = 'https?://[^\s''"<>)]+|[\w.-]+@[\w.-]+|Nicht ?pruefbar|-noe\b|Vertrauenswürdig\w*|\w*([Vv]alue|[Tt]rue|[Cc]ontinue|[Ff]requen|[Qq]uell|[Mm]anuell|[Ss]teuer|[Aa]ktuelle|\b[Nn]eue|\b[Tt]euer|\b[Dd]auer|\b[Zz]uerst|abbauen|doesn)\w*'
$umschrift = '\w*([aou]e|[AOU]e)\w*|\b(ausschliess|einschliess|Massnahm|heiss|ausser|aussen|regelm[aä]ssig|standardm[aä]ssig)\w*'
foreach ($datei in $Skript, (Join-Path (Split-Path $hier -Parent) 'Invoke-EopHardening.ps1')) {
    $token = $null
    [void][System.Management.Automation.Language.Parser]::ParseFile($datei, [ref]$token, [ref]$null)
    $funde = @($token | Where-Object { $_.Kind -match 'String|Comment' } | ForEach-Object { [regex]::Matches(($_.Text -creplace $kein, ''), $umschrift) } | ForEach-Object { $_.Value } | Sort-Object -Unique)
    Check "echte Umlaute in $(Split-Path $datei -Leaf) (Umschriften: $($funde -join ', '))" ($token.Count -gt 1000 -and -not $funde.Count)
}

# 3. Läufe gegen Attrappen
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('eop-bericht-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $ordner
$global:EopAbfragen = 0; $global:EopFragen = 0; $global:EopGeoeffnet = ''
$global:EopAntworten = New-Object Collections.Queue
$cmdlets = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Invoke-SafeCommand' }, $true) | ForEach-Object {
    $_.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and $x.GetCommandName() -like 'Get-*' }, $true) | ForEach-Object { $_.GetCommandName() }
} | Where-Object { $_ -ne 'Get-SafeProperty' } | Sort-Object -Unique)
foreach ($c in $cmdlets) { Set-Item "function:global:$c" ([scriptblock]::Create("`$global:EopAbfragen++")) }
$global:EopOrg = 'contoso.onmicrosoft.com'; $global:EopConfig = $null
function global:Get-OrganizationConfig { [CmdletBinding()] param() if (-not $global:EopConfig) { throw 'keine Rechte' }; [pscustomobject]$global:EopConfig }
function global:Get-ConnectionInformation { [pscustomobject]@{ Organization = $global:EopOrg; UserPrincipalName = 'admin@contoso.com'; State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $false } }
function global:Read-Host { param($Prompt) $global:EopFragen++; if ($global:EopFragen -gt 20) { throw 'zu viele Fragen' }; if ($global:EopAntworten.Count) { $global:EopAntworten.Dequeue() } else { '' } }
function global:Invoke-Item { param($LiteralPath) $global:EopGeoeffnet = $LiteralPath }
function New-Kopie([bool]$Bediener) {
    $ziel = Join-Path $ordner "bediener-$Bediener.ps1"
    [IO.File]::WriteAllText($ziel, $text.Replace('# </prolog:start>', "# </prolog:start>`nfunction Test-ToolInteractive { `$$Bediener }`nfunction Wait-ToolWindow { }"), (New-Object Text.UTF8Encoding $true)); $ziel
}
$mit = New-Kopie $true; $ohne = New-Kopie $false
function Start-Lauf([string]$Datei, [hashtable]$Param = @{}, [string[]]$Antworten = @()) {
    $global:EopAbfragen = 0; $global:EopFragen = 0; $global:EopGeoeffnet = ''; $global:EopAntworten.Clear()
    foreach ($a in $Antworten) { $global:EopAntworten.Enqueue($a) }
    $script:fehler = ''; $script:aus = @()
    Push-Location $ordner
    try { $script:aus = @(& $Datei @Param 3>$null 6>&1) } catch { $script:fehler = "$_" } finally { Pop-Location }
    $script:konsole = ($script:aus | ForEach-Object { "$_" }) -join "`n"
    $script:befunde = @($script:aus | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Bewertung'] })
}
function Get-Html([string]$Pfad) { [IO.File]::ReadAllText((Get-ChildItem $Pfad -Filter *.html | Sort-Object LastWriteTime | Select-Object -Last 1).FullName) }

try {
    $z1 = Join-Path $ordner 'a'
    Start-Lauf $mit @{ OutputFolder = $z1; CustomerName = 'Meyer & <b>Co'; PassThru = $true }
    Check 'mit Parametern: keine Frage' ($global:EopFragen -eq 0 -and -not $script:fehler)
    Check 'keine Postfächer mit onmicrosoft.com: ASO-08 ist OK mit 0' (@($script:befunde | Where-Object { $_.ID -eq 'ASO-08' -and $_.Bewertung -eq 'OK' -and $_.IstWert -match '^0 ' }).Count -eq 1)
    Check 'keine Transportregeln: ADV-03 ist OK' (@($script:befunde | Where-Object { $_.ID -eq 'ADV-03' -and $_.Bewertung -eq 'OK' }).Count -eq 1)
    $html = Get-Html $z1
    Check 'Name im Bericht ist HTML-kodiert' ($html.Contains('Meyer &amp; &lt;b&gt;Co') -and -not $html.Contains('Meyer & <b>'))
    Check 'Handliste steht im Bericht, mit REP-02 ohne -IncludeProtectionAlerts' ($html.Contains("Von Hand zu pr&uuml;fen ($($ist.Count + 1))") -and $html.Contains('<b>HYB-01</b>') -and $html.Contains('<b>REP-02</b>'))

    function global:Get-HostedOutboundSpamFilterPolicy { 'Off', 'Automatic', 'On' | ForEach-Object { [pscustomobject]@{ Name = 'Default'; AutoForwardingMode = $_ } } }
    Start-Lauf $mit @{ OutputFolder = (Join-Path $ordner 'weiter'); PassThru = $true }
    $weiter = @($script:befunde | Where-Object { $_.ID -eq 'ASO-04' } | ForEach-Object { "$($_.IstWert)=$($_.Bewertung)" }) -join '; '
    Check "Weiterleitung nach extern: nur Off ist OK, On ist kritisch ($weiter)" ($weiter -eq 'Off=OK; Automatic=Verbesserung empfohlen; On=Kritisch')
    function global:Get-HostedOutboundSpamFilterPolicy { $global:EopAbfragen++ }

    # Ein Ordner unter einer Datei lässt sich nicht anlegen.
    $datei = Join-Path $ordner 'datei.txt'; [IO.File]::WriteAllText($datei, 'x')
    Start-Lauf $mit @{ OutputFolder = (Join-Path $datei 'unter') }
    Check 'gesperrter Zielordner: Abbruch vor der ersten Abfrage' ($script:fehler -match 'nicht schreiben' -and $global:EopAbfragen -eq 0)

    $z2 = Join-Path $ordner 'b'
    Start-Lauf $ohne @{ OutputFolder = $z2 }
    Check 'ohne -PassThru: keine Objekte, Pfad am Ende' ($script:befunde.Count -eq 0 -and $script:konsole -match 'Bericht: .*\.html')
    Check 'ohne Name: Organisation der Verbindung' ((Get-Html $z2).Contains('Kunde: <b>contoso.onmicrosoft.com</b>'))
    Start-Lauf $ohne
    Check 'ohne Parameter und ohne Bediener: läuft ohne Frage' ($global:EopFragen -eq 0 -and -not $script:fehler)

    # Anmeldung im Browser: Die Verbindung nennt keine Organisation.
    $global:EopOrg = ''; $global:EopConfig = @{ Name = 'fabrikam.onmicrosoft.com' }; $z4 = Join-Path $ordner 'd'
    Start-Lauf $ohne @{ OutputFolder = $z4 }
    Check 'Verbindung ohne Organisation: Name aus Get-OrganizationConfig' ((Get-Html $z4).Contains('Kunde: <b>fabrikam.onmicrosoft.com</b>') -and $script:konsole -match 'Organisation  : fabrikam\.onmicrosoft\.com')
    $global:EopConfig = $null; $z5 = Join-Path $ordner 'e'
    Start-Lauf $ohne @{ OutputFolder = $z5 }
    Check 'Get-OrganizationConfig nicht möglich: Domäne des Kontos' ((Get-Html $z5).Contains('Kunde: <b>contoso.com</b>'))
    $global:EopOrg = 'contoso.onmicrosoft.com'

    # Organisation ja, Name, erst gesperrter dann guter Ordner, JSON nein, öffnen ja
    $z3 = Join-Path $ordner "c d'e"
    Start-Lauf $mit @{} @('j', 'Fabrikam', (Join-Path $datei 'unter'), $z3, 'n', 'j')
    Check 'Abfrage: Bericht im gewählten Ordner, geöffnet' (-not $script:fehler -and $global:EopGeoeffnet -like "*c d'e*Fabrikam*.html" -and $global:EopFragen -eq 6)
    Check 'Abfrage: fertiger Aufruf stimmt' ($script:konsole.Contains("-CustomerName 'Fabrikam' -OutputFolder '$($z3.Replace("'", "''"))'") -and $script:konsole -notmatch 'direkt:[\s\S]*-ExportJson')

    # Sprachumschaltung: Mit englischer Anzeigesprache entsteht der Bericht auf Englisch.
    [Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'en-US'
    $zEn = Join-Path $ordner 'en'
    Start-Lauf $mit @{ OutputFolder = $zEn; CustomerName = 'Fabrikam'; PassThru = $true }
    $htmlEn = Get-Html $zEn
    Check 'englische Anzeigesprache: Bericht auf Englisch (Customer statt Kunde)' (-not $script:fehler -and $htmlEn.Contains('Customer: <b>Fabrikam</b>') -and $htmlEn.Contains('<html lang="en"') -and -not $htmlEn.Contains('Kunde: <b>'))
    [Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
} finally { Remove-Item $ordner -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
