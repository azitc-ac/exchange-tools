<#
.SYNOPSIS
    Prüft, dass Invoke-EopHardening nur nach Bestätigung und erst nach gelungener Sicherung etwas ändert.

.DESCRIPTION
    Das ganze Skript läuft gegen nachgebildete Cmdlets, ohne Verbindung. Die Set-Cmdlets
    ändern einen nachgebildeten Tenant und schreiben ihren Aufruf mit. Read-Host liefert vorbereitete Antworten.
      - ohne Bediener, ohne Verbindung, bei Nein oder Enter: keine Änderung,
      - bei Ja: erst Vorschau, dann die Frage, dann die Änderungen,
      - ohne Parameter: Abfrage und Vorschau, nie eine Änderung, am Ende der fertige Aufruf,
      - Vorschau zeigt Ist -> Soll nur für Abweichungen und zählt, was schon passt,
      - Sicherung enthält alle Vorher-Werte; scheitert sie oder eine Abfrage, ändert sich nichts.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Sprache fest auf Deutsch stellen, damit die geprüften deutschen Texte unabhängig von der Anzeigesprache entstehen.
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Invoke-EopHardening.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$ordner = Join-Path ([IO.Path]::GetTempPath()) ('eop-best-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $ordner
$global:EopGesetzt = New-Object Collections.ArrayList
$global:EopFragen = New-Object Collections.ArrayList
$global:EopAntworten = New-Object Collections.Queue
$global:EopVerbunden = $true

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
# Nachgebildeter Tenant: je Set-Cmdlet die Einstellungen, die das Skript setzt, alle mit einem anderen Wert.
$global:EopTenant = @{}; $global:EopFehler = @{}; $script:anfang = @{}
foreach ($a in $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Invoke-Setting' }, $true)) {
    $e = @($a.CommandElements); $set = ''; $namen = @()
    for ($i = 0; $i -lt $e.Count - 1; $i++) {
        if ($e[$i] -isnot [System.Management.Automation.Language.CommandParameterAst]) { continue }
        if ($e[$i].ParameterName -eq 'Cmdlet') { $set = $e[$i + 1].Value }
        if ($e[$i].ParameterName -eq 'Soll') { $h = $e[$i + 1].Find({ param($x) $x -is [System.Management.Automation.Language.HashtableAst] }, $true); $namen = @($h.KeyValuePairs | ForEach-Object { $_.Item1.Extent.Text }) }
    }
    if (-not $script:anfang[$set]) { $script:anfang[$set] = @{ Name = 'x' } }
    foreach ($n in $namen) { $script:anfang[$set][$n] = 'vorher' }
}
$setzer = @($script:anfang.Keys | Sort-Object)
$script:anfang['Set-AntiPhishPolicy']['TargetedUsersToProtect'] = @('Alt;alt@contoso.com')
$script:anfang['Set-HostedContentFilterPolicy']['SpamZapEnabled'] = $true
$script:anfang['Set-HostedContentFilterPolicy']['QuarantineRetentionPeriod'] = 15
foreach ($c in $setzer) {
    Set-Item "function:global:$c" ([scriptblock]::Create("
        `$p = @{}; for (`$i = 0; `$i -lt `$args.Count - 1; `$i += 2) { `$p[([string]`$args[`$i]).Trim('-', ':')] = `$args[`$i + 1] }
        `$null = `$global:EopGesetzt.Add([pscustomobject]@{ Cmdlet = '$c'; Werte = `$p; Dateien = @(Get-ChildItem -Filter 'EOP-Sicherung_*.json').Count })
        foreach (`$n in `$p.Keys) { if (`$n -ne 'Identity') { `$global:EopTenant['$c'][`$n] = if (`$p[`$n] -is [hashtable]) { @(`$global:EopTenant['$c'][`$n]) + `$p[`$n]['Add'] } else { `$p[`$n] } } }"))
    $g = $c -replace '^Set-', 'Get-'
    Set-Item "function:global:$g" ([scriptblock]::Create("[CmdletBinding()] param(`$Identity, `$QuarantinePolicyType)
        if (`$global:EopFehler['$g'] -eq 'abbruch') { throw 'Verbindung getrennt' }
        if (`$global:EopFehler['$g']) { Write-Error 'Zeit überschritten'; return }
        [pscustomobject]`$global:EopTenant['$c']"))
}
function global:Get-ConnectionInformation { if ($global:EopVerbunden) { [pscustomobject]$global:EopSitzung } }
$anmeldung = @{ Organization = 'contoso.onmicrosoft.com'; UserPrincipalName = 'admin@contoso.com'; State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $false; TenantID = '11111111-2222-3333-4444-555555555555' }
$global:EopSitzung = $anmeldung; $global:EopConfig = $null
function global:Get-OrganizationConfig { [CmdletBinding()] param() if (-not $global:EopConfig) { throw 'keine Rechte' }; [pscustomobject]$global:EopConfig }
function global:Get-AntiPhishPolicy {
    [CmdletBinding()] param($Identity)
    if ($global:EopFehler['Get-AntiPhishPolicy']) { throw 'Verbindung getrennt' }
    'Office365 AntiPhish Default', "Eigene d'Or", 'Standard Preset Security Policy1', 'Umbenannt' | Where-Object { -not $Identity -or $_ -eq $Identity } |
        ForEach-Object { $o = [pscustomobject]$global:EopTenant['Set-AntiPhishPolicy']; $o.Name = $_; $o | Add-Member RecommendedPolicyType $(if ($_ -eq 'Umbenannt') { 'Strict' } else { 'Custom' }) -PassThru }
}
$script:anfang['Set-SafeLinksPolicy']['Name'] = 'Links A'
$script:anfang['Set-SafeAttachmentPolicy']['Name'] = 'Built-In Protection Policy'; $script:anfang['Set-SafeAttachmentPolicy']['IsBuiltInProtection'] = $true
function global:Read-Host {
    param($Prompt)
    $null = $global:EopFragen.Add([pscustomobject]@{ Text = "$Prompt"; Gesetzt = $global:EopGesetzt.Count })
    if ($global:EopFragen.Count -gt 30) { throw 'zu viele Fragen' }
    if ($global:EopBeiFrage) { & $global:EopBeiFrage }
    if ($global:EopAntworten.Count) { $global:EopAntworten.Dequeue() } else { '' }
}

# Kopie, in der feststeht, ob jemand antworten kann.
function New-Kopie([bool]$Bediener) {
    $ziel = Join-Path $ordner "bediener-$Bediener.ps1"
    $text = [IO.File]::ReadAllText($Skript, [Text.Encoding]::UTF8)
    $text = $text.Replace('# </prolog:start>', "# </prolog:start>`nfunction Test-ToolInteractive { `$$Bediener }`nfunction Wait-ToolWindow { }")
    [IO.File]::WriteAllText($ziel, $text, (New-Object Text.UTF8Encoding $true)); $ziel
}
$mit = New-Kopie $true; $ohne = New-Kopie $false

# Die erste Sicherung des letzten Laufs. Gibt es keine, ein leeres Ergebnis, damit die Prüfungen fehlschlagen statt abzubrechen.
function Read-Sicherung {
    $d = @(Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json')
    if ($d.Count) { [IO.File]::ReadAllText($d[0].FullName) | ConvertFrom-Json } else { [pscustomobject]@{ Einstellungen = @() } }
}

function Start-Lauf([string]$Datei, [hashtable]$Param = @{}, [string[]]$Antworten = @(), [bool]$Verbunden = $true) {
    if (-not $script:behalten) { $global:EopTenant = @{}; foreach ($k in $script:anfang.Keys) { $global:EopTenant[$k] = $script:anfang[$k].Clone() } }
    Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json' | Remove-Item
    $global:EopGesetzt.Clear(); $global:EopFragen.Clear(); $global:EopAntworten.Clear(); $global:EopVerbunden = $Verbunden
    foreach ($a in $Antworten) { $global:EopAntworten.Enqueue($a) }
    $script:fehler = ''; $script:text = ''; $script:objekte = @()
    Push-Location $ordner
    try {
        # Einzeln einsammeln: Bei einem Abbruch bleibt die Ausgabe bis dahin erhalten.
        $alles = New-Object Collections.ArrayList
        & $Datei @Param 3>&1 6>&1 | ForEach-Object { $null = $alles.Add($_) }
    } catch { $script:fehler = "$_" } finally { Pop-Location }
    $script:text = ($alles | ForEach-Object { "$_" }) -join "`n"
    $script:objekte = @($alles | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Befehl'] })
}

try {
    Check "Set-Cmdlets sind nachgebildet ($($setzer.Count))" ($setzer.Count -ge 10)

    Start-Lauf $ohne @{ Execute = $true }
    Check 'ohne Bediener: Abbruch, keine Frage, keine Änderung' ($script:fehler -match 'Bestätigung' -and $global:EopGesetzt.Count -eq 0 -and $global:EopFragen.Count -eq 0)
    Start-Lauf $mit @{ Execute = $true; SkipConnect = $true } @('j', 'j') $false
    Check 'ohne Verbindung: Abbruch, keine Änderung' ($script:fehler -match 'Keine Verbindung' -and $global:EopGesetzt.Count -eq 0)
    Start-Lauf $mit @{ Execute = $true } @('')
    Check 'Enter ist ein Nein' ($global:EopGesetzt.Count -eq 0 -and $script:text -match 'nichts geändert' -and $global:EopFragen.Count -eq 1)
    Check 'die Frage nennt Organisation, Konto und Profil' ($global:EopFragen[0].Text -match 'contoso\.onmicrosoft\.com' -and $global:EopFragen[0].Text -match 'admin@contoso\.com' -and $global:EopFragen[0].Text -match 'Baseline')
    Check 'Nein: Vorschau war zu sehen' ($script:text -match '\[VORSCHAU\] ASI-01' -and -not (Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json'))
    Start-Lauf $mit @{ Execute = $true; PassThru = $true } @('j')
    Check 'Ja: es wird geändert' ($global:EopGesetzt.Count -ge 10 -and $global:EopFragen.Count -eq 1)
    Check 'Ja: vor der Frage ist noch nichts geändert' ($global:EopFragen[0].Gesetzt -eq 0)
    Check 'Ja: jede Änderung zählt einmal' ($script:objekte.Count -eq @($script:objekte.ID | Sort-Object -Unique).Count -and $script:text -match "Umgesetzt : $($script:objekte.Count)\b")

    $weiter = @($global:EopGesetzt | Where-Object { $_.Werte.ContainsKey('AutoForwardingMode') })
    Check 'automatische Weiterleitung nach extern wird auf Off gesetzt' ($weiter.Count -eq 1 -and $weiter[0].Werte['AutoForwardingMode'] -eq 'Off')

    # Sicherung: Stand vor der Änderung, vollständig, vor dem ersten Set-Cmdlet
    $datei = @(Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json')
    $s = Read-Sicherung
    Check 'Sicherung liegt vor der ersten Änderung und ihr Ort steht da' ($datei.Count -eq 1 -and $global:EopGesetzt[0].Dateien -eq 1 -and $script:text.Contains($datei[0].FullName))
    $geaendert = @($global:EopGesetzt | ForEach-Object { $c = $_.Cmdlet; $_.Werte.Keys | Where-Object { $_ -ne 'Identity' } | ForEach-Object { "$c.$_" } } | Sort-Object -Unique)
    $drin = @($s.Einstellungen | ForEach-Object { $c = $_.Befehl; $_.Vorher.PSObject.Properties.Name | ForEach-Object { "$c.$_" } })
    Check "Sicherung enthält jede geänderte Einstellung ($($geaendert.Count); fehlt: $(@($geaendert | Where-Object { $drin -notcontains $_ }) -join ', '))" ($geaendert.Count -ge 40 -and -not @($geaendert | Where-Object { $drin -notcontains $_ }).Count)
    $z = @($s.Einstellungen | Where-Object ID -eq 'ASI-07/08/09')[0]
    Check 'Sicherung: Vorher-Werte mit Typ, Organisation, Profil' ($z.Vorher.SpamZapEnabled -is [bool] -and $z.Vorher.QuarantineRetentionPeriod -eq 15 -and $z.Vorher.PhishZapEnabled -eq 'vorher' -and $z.Identity -eq 'Default' -and $s.Organisation -eq 'contoso.onmicrosoft.com' -and $s.Profil -eq 'Baseline')
    Check 'Vorschau: Ist -> Soll je Einstellung' ($script:text -match 'QuarantineRetentionPeriod: 15 -> 30' -and $script:text -match 'AutoForwardEnabled: vorher -> False')
    Check 'Vorschau: Passendes nur gezählt, nicht gesetzt' ($script:text -notmatch 'SpamZapEnabled: ' -and $script:text -match 'Schon passend: 1\.' -and $geaendert -notcontains 'Set-HostedContentFilterPolicy.SpamZapEnabled')
    $script:behalten = $true
    Start-Lauf $mit @{ Execute = $true } @('j')
    Check 'zweiter Lauf: alles passt, keine Frage, keine Sicherung, keine Änderung' ($global:EopGesetzt.Count -eq 0 -and $global:EopFragen.Count -eq 0 -and $script:text -match 'nichts zu ändern' -and -not (Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json'))
    $script:behalten = $false

    # Liste ergänzen: Vorhandenes bleibt und steht als Liste in der Sicherung
    Start-Lauf $mit @{ Execute = $true; ProtectedUsers = 'Alt;alt@contoso.com', 'Neu;neu@contoso.com' } @('j')
    $s = Read-Sicherung
    $z = @($s.Einstellungen | Where-Object ID -eq 'IMP-03')[0]
    $w = @($global:EopGesetzt | Where-Object { $_.Werte['TargetedUsersToProtect'] })[0].Werte['TargetedUsersToProtect']['Add']
    Check 'Liste: nur Neues wird ergänzt, Sicherung kennt den alten Stand und das Ergänzte' ("$w" -eq 'Neu;neu@contoso.com' -and $z.Vorher.TargetedUsersToProtect -is [array] -and "$($z.Vorher.TargetedUsersToProtect)" -eq 'Alt;alt@contoso.com' -and "$($z.Nachher.TargetedUsersToProtect.Add)" -eq 'Neu;neu@contoso.com')

    # Kein vollständiges Lesen, keine Sicherung, zwischenzeitlich geändert: nichts ändern
    foreach ($art in 'fehler', 'abbruch') {
        $global:EopFehler = @{ 'Get-MalwareFilterPolicy' = $art }
        Start-Lauf $mit @{ Execute = $true } @('j')
        Check "Abfrage gescheitert ($art): keine Änderung" ($global:EopGesetzt.Count -eq 0 -and $global:EopFragen.Count -eq 0 -and $script:fehler -match 'nicht vollständig lesbar')
    }
    Start-Lauf $mit @{ Execute = $true; SkipSections = 'AntiMalware' } @('j')
    Check 'gescheiterter Abschnitt ausgelassen: der Rest wird geändert' ($global:EopGesetzt.Count -ge 10)
    $global:EopFehler = @{}
    $alt = $script:anfang['Set-MalwareFilterPolicy']; $script:anfang['Set-MalwareFilterPolicy'] = $alt.Clone(); $script:anfang['Set-MalwareFilterPolicy'].Remove('ZapEnabled')
    Start-Lauf $mit @{ Execute = $true } @('j')
    Check 'Einstellung fehlt in der Antwort: keine Änderung, Name steht da' ($global:EopGesetzt.Count -eq 0 -and $script:text -match 'nicht in der Antwort enthalten: ZapEnabled')
    $script:anfang['Set-MalwareFilterPolicy'] = $alt
    $sperre = Join-Path $ordner 'sperre'; [IO.File]::WriteAllText($sperre, 'x')
    Start-Lauf $mit @{ Execute = $true; LogFile = (Join-Path $sperre 'x.log') } @('j')
    Check 'Sicherung nicht schreibbar: keine Änderung' ($global:EopGesetzt.Count -eq 0 -and $global:EopFragen.Count -eq 1 -and $script:fehler -and $script:text -match 'Sicherung ist gescheitert')
    $global:EopBeiFrage = { $global:EopTenant['Set-RemoteDomain']['AutoForwardEnabled'] = 'inzwischen' }
    Start-Lauf $mit @{ Execute = $true } @('j')
    Check 'seit der Vorschau geändert: keine Änderung' ($global:EopGesetzt.Count -eq 0 -and $script:fehler -match 'AutoForwardEnabled hat sich seit der Vorschau')
    $global:EopBeiFrage = $null

    Start-Lauf $mit @{ Execute = $true; UserPrincipalName = 'wer@fabrikam.com' } @('')
    Check 'anderes Konto: eigene Frage, Enter ist ein Nein' ($global:EopFragen.Count -eq 1 -and $global:EopFragen[0].Text -match 'Trotzdem' -and $global:EopGesetzt.Count -eq 0)

    Start-Lauf $mit @{ BaselineProfile = 'Strict' }
    Check 'mit Parametern: keine Frage, keine Änderung, keine Objekte' ($global:EopFragen.Count -eq 0 -and $global:EopGesetzt.Count -eq 0 -and $script:objekte.Count -eq 0 -and $script:text -match 'BulkThreshold 5')
    Start-Lauf $ohne
    Check 'ohne Parameter und ohne Bediener: Vorschau ohne Frage' ($global:EopFragen.Count -eq 0 -and $script:text -match 'Geplante Änderungen' -and -not $script:fehler)

    # Profil Strict, Organisation ja, eigene Policy, Person erst falsch dann richtig, Safe Links A
    Start-Lauf $mit @{} @('2', 'j', '2', 'Erika', 'Erika Beispiel;erika@contoso.com', '2')
    Check 'Abfrage: ändert nichts' ($global:EopGesetzt.Count -eq 0 -and -not $script:fehler)
    Check 'Abfrage: Werte stehen in der Vorschau' ($script:text -match 'BulkThreshold 5' -and $script:text -match 'erika@contoso\.com' -and $script:text -match 'SafeLinksPolicy -Identity "Links A"')
    Check 'Abfrage: falsches Format wird erklärt' ($script:text -match '"Erika" passt nicht')
    Check 'Abfrage: verwaltete Policies stehen nicht zur Wahl' ($script:text -match "Eigene d'Or" -and $script:text -notmatch 'Standard Preset|Umbenannt|Built-In|Welche Safe-Attachments')
    $soll = ".\Invoke-EopHardening.ps1 -Execute -BaselineProfile Strict -AntiPhishPolicy 'Eigene d''Or' -SafeLinksPolicy 'Links A' -ProtectedUsers 'Erika Beispiel;erika@contoso.com'"
    Check 'Abfrage: fertiger Aufruf stimmt' ($script:text.Contains($soll))

    # Verwaltete Policies als Parameter: auslassen und sagen, der Rest läuft weiter
    foreach ($fall in @(@{ P = @{ SafeAttachmentPolicy = 'Built-In Protection Policy' }; C = 'Set-SafeAttachmentPolicy' }, @{ P = @{ AntiPhishPolicy = 'Umbenannt' }; C = 'Set-AntiPhishPolicy' }, @{ P = @{ AntiPhishPolicy = 'Standard Preset Security Policy1' }; C = 'Set-AntiPhishPolicy' })) {
        $name = @($fall.P.Values)[0]; $fall.P['Execute'] = $true
        Start-Lauf $mit $fall.P @('j')
        $drin = @((Read-Sicherung).Einstellungen | Where-Object { $_.Befehl -eq $fall.C })
        Check "verwaltet ($name): ausgelassen, nicht gesichert, Rest geändert" (-not $script:fehler -and $global:EopGesetzt.Count -ge 10 -and @($global:EopGesetzt | Where-Object Cmdlet -eq $fall.C).Count -eq 0 -and $drin.Count -eq 0 -and $script:text -match 'Fehler    : 0')
        Check "verwaltet ($name): eine Meldung mit Ausweg" ([regex]::Matches($script:text, '\[AUSGELASSEN\]').Count -eq 1 -and $script:text.Contains('"' + $name + '" verwaltet Microsoft') -and $script:text -match "eigene Policy mit $($fall.C -replace 'Set-', '-') angeben" -and $script:text -match 'Ausgelassen: 1')
    }
    $script:behalten = $true
    Start-Lauf $mit @{ SafeAttachmentPolicy = 'Built-In Protection Policy'; SkipSections = 'AntiPhish', 'Impersonation' }
    Check 'verwaltet: "Alles passt schon" steht dann nicht da' ($script:text -match 'übrigen Policies gibt es nichts' -and $script:text -notmatch 'Alles passt schon')
    $script:behalten = $false

    # Organisation ohne Angabe in der Verbindung (Anmeldung im Browser)
    $leer = $anmeldung.Clone(); $leer['Organization'] = ''; $ohneKonto = $leer.Clone(); $ohneKonto['UserPrincipalName'] = ''
    foreach ($fall in @(
        @{ Was = 'Get-OrganizationConfig'; V = $leer; C = @{ Name = 'fabrikam.onmicrosoft.com' }; Soll = 'fabrikam.onmicrosoft.com' }
        @{ Was = 'onmicrosoft.com-Domäne vor Anzeigename'; V = $leer; C = @{ Name = 'Fabrikam GmbH'; Identity = 'fabrikam.onmicrosoft.com' }; Soll = 'fabrikam.onmicrosoft.com' }
        @{ Was = 'nur Anzeigename'; V = $leer; C = @{ Name = 'Fabrikam GmbH' }; Soll = 'Fabrikam GmbH' }
        @{ Was = 'Domäne des Kontos'; V = $leer; C = $null; Soll = 'contoso.com' }
        @{ Was = 'Tenant-ID'; V = $ohneKonto; C = $null; Soll = 'Tenant 11111111-2222-3333-4444-555555555555' })) {
        $global:EopSitzung = $fall.V; $global:EopConfig = $fall.C
        Start-Lauf $mit @{ Execute = $true } @('j')
        $datei = @(Get-ChildItem $ordner -Filter 'EOP-Sicherung_*.json')
        Check "Organisation über $($fall.Was): Anzeige, Rückfrage, Dateiname, Sicherung" ($script:text.Contains('Organisation  : ' + $fall.Soll) -and $global:EopFragen[0].Text.Contains('ändern in ' + $fall.Soll + ' (') -and
            $datei.Count -eq 1 -and $datei[0].Name.StartsWith('EOP-Sicherung_' + ($fall.Soll -replace ' ', '_') + '_') -and (Read-Sicherung).Organisation -eq $fall.Soll)
    }
    $global:EopSitzung = $anmeldung; $global:EopConfig = $null
} finally { Remove-Item $ordner -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
