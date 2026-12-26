<#
.SYNOPSIS
    Prüft Abfrage, Meldungen und Ausgabepfad von Invoke-DmarcReportAnalyzer ohne Netz und ohne Postfach.

.DESCRIPTION
      - Der Datumsfilter für -Mailbox geht als ISO-Zeit an Graph, in jeder Ländereinstellung.
      - Ohne Quelle wird gefragt, ohne Bediener abgebrochen.
      - Ohne Daten nennt die Meldung den Grund und einen passenden Zeitraum.
      - Ein nicht beschreibbarer Ausgabeort fällt vor dem Lesen auf, ein vorhandener Bericht bleibt erhalten.
      - Fehlt Get-MessageTraceV2 nach der Anmeldung, gibt es eine Warnung.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Invoke-DmarcReportAnalyzer.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$text = $baum.Extent.Text
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('dmarc-bed-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $ordner

# Einzelne Funktionen aus dem Syntaxbaum
foreach ($fn in 'Get-ToolText', 'Get-MailboxReportAttachments', 'Get-NoDataText', 'Get-DefaultReportPath', 'Connect-MessageTrace') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    . ([scriptblock]::Create($def.Extent.Text))
}
# Sprache deterministisch auf 'de' pinnen, damit die deutschen Erwartungen unabhaengig von der
# Anzeigesprache greifen (gilt fuer die extrahierten Funktionen und die Skriptkopien).
$script:ToolLanguage = 'de'
$marke = "`$script:ToolLanguage = `$(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })"
if (-not $text.Contains($marke)) { throw 'Sprachzeile zum Pinnen nicht gefunden - Test anpassen.' }
$text = $text.Replace($marke, "`$script:ToolLanguage = 'de'")
try {
    & {
        function Show-Progress { }
        function Write-Host { }
        function Get-GraphPages { param($Uri, $Token) $script:uri = $Uri }
        $kultur = [Threading.Thread]::CurrentThread.CurrentCulture
        try {
            foreach ($k in 'de-DE', 'en-US', 'ar-SA') {
                [Threading.Thread]::CurrentThread.CurrentCulture = $k
                $zeit = [datetime]::new(2026, 3, 4, 5, 6, 7, [DateTimeKind]::Utc)
                $null = Get-MailboxReportAttachments -Mailbox 'dmarc@contoso.com' -Token 't' -Since $zeit
                Check "Postfach: Datumsfilter in ISO-Form ($k)" ($script:uri.Contains('receivedDateTime ge 2026-03-04T05:06:07Z and'))
            }
        } finally { [Threading.Thread]::CurrentThread.CurrentCulture = $kultur }
    }

    $alt = [pscustomobject]@{ End = (Get-Date).ToUniversalTime().AddDays(-60) }
    Check 'keine Datei: sagt es' ((Get-NoDataText 0 @() 30 'Ordner C:\X') -match '^Keine \.xml')
    Check 'kein Report darunter: sagt es' ((Get-NoDataText 3 @() 30 'Ordner C:\X') -match '3 Dateien gelesen, darunter kein')
    $m = Get-NoDataText 3 @($alt) 30 'Ordner C:\X'
    Check "ältere Reports: Zeitraum reicht für den neuesten ($m)" ($m -match '-Days (\d+)' -and [int]$Matches[1] -gt 60 -and [int]$Matches[1] -le 62)
    Check 'älter als erlaubt: kein unmöglicher Vorschlag' ((Get-NoDataText 3 @([pscustomobject]@{ End = (Get-Date).AddDays(-900) }) 30 'Ordner C:\X') -notmatch '-Days')

    $jetzt = [datetime]'2026-03-04 05:06:07'
    $erster = Get-DefaultReportPath -Folder $ordner -Now $jetzt
    [IO.File]::WriteAllText($erster, 'x')
    $zweiter = Get-DefaultReportPath -Folder $ordner -Now $jetzt
    Check 'Dateiname: mit Uhrzeit nur, wenn es den Bericht schon gibt' ((Split-Path $erster -Leaf) -eq 'DMARC-Bericht-2026-03-04.html' -and (Split-Path $zweiter -Leaf) -eq 'DMARC-Bericht-2026-03-04-050607.html')
    Remove-Item $erster

    & {
        function Get-Command { param($Name, $ErrorAction) }
        function Install-ToolModule { param($Name, $MinimumVersion) }
        function Import-Module { [CmdletBinding()] param($Name, $MinimumVersion) }
        function Connect-ExchangeOnline { [CmdletBinding()] param([switch]$ShowBanner) }
        $w = @(Connect-MessageTrace 3>&1)
        Check 'Message Trace: angemeldet, aber Cmdlet fehlt: Warnung und $false' ($w.Count -eq 2 -and "$($w[0])" -match 'Leserecht' -and $w[1] -eq $false)
        function Install-ToolModule { throw 'kein Netz' }
        $w = @(Connect-MessageTrace 3>&1)
        Check 'Message Trace: Modul nicht installierbar: Warnung statt Abbruch' ("$($w[0])" -match 'kein Netz' -and $w[-1] -eq $false)
    }

    # Ganze Läufe in eigenem Prozess, Read-Host aus einer Liste
    $reports = Join-Path $ordner "Re'ports"; $null = New-Item -ItemType Directory $reports
    $leer = Join-Path $ordner 'leer'; $null = New-Item -ItemType Directory $leer
    $ende = [DateTimeOffset]::UtcNow.AddDays(-50).ToUnixTimeSeconds()
    $xml = "<feedback><report_metadata><org_name>Example</org_name><report_id>1</report_id><date_range><begin>$($ende - 86400)</begin><end>$ende</end></date_range></report_metadata>" +
        '<policy_published><domain>contoso.com</domain><p>none</p></policy_published><record><row><source_ip>192.0.2.1</source_ip><count>3</count><policy_evaluated><disposition>none</disposition><dkim>pass</dkim><spf>pass</spf></policy_evaluated></row>' +
        '<identifiers><header_from>contoso.com</header_from></identifiers><auth_results><dkim><domain>contoso.com</domain><result>pass</result></dkim></auth_results></record></feedback>'
    [IO.File]::WriteAllText((Join-Path $reports 'a.xml'), $xml)

    function Start-Lauf([bool]$Bediener, [string]$Argumente, [string[]]$Antworten = @()) {
        $kopie = Join-Path $ordner 'kopie.ps1'
        $liste = (@($Antworten | ForEach-Object { "'" + $_.Replace("'", "''") + "'" }) -join ',')
        $attrappe = "# </prolog:start>`nfunction Test-ToolInteractive { `$$Bediener }`nfunction Wait-ToolWindow { }`n" +
            "`$script:antw = New-Object Collections.Queue; foreach (`$a in @($liste)) { `$script:antw.Enqueue(`$a) }`n" +
            "function Read-Host { param(`$Prompt) [Console]::WriteLine('FRAGE ' + `$Prompt); if (`$script:antw.Count) { `$script:antw.Dequeue() } else { throw 'keine Antwort mehr' } }`n" +
            "function Install-ToolModule { param(`$Name, `$MinimumVersion) }`nfunction Import-Module { [CmdletBinding()] param(`$Name, `$MinimumVersion) }`nfunction Get-ConnectionInformation { }`n" +
            "function Connect-ExchangeOnline { [CmdletBinding()] param([switch]`$ShowBanner) [Console]::WriteLine('ANMELDUNG') }`n" +
            "function Get-MessageTraceV2 { [CmdletBinding()] param(`$SenderAddress, `$StartDate, `$EndDate, `$ResultSize) }`n" +
            "function Invoke-Item { param(`$LiteralPath) [Console]::WriteLine('OFFEN ' + `$LiteralPath) }"
        [IO.File]::WriteAllText($kopie, $text.Replace('# </prolog:start>', $attrappe), (New-Object Text.UTF8Encoding $true))
        $start = Join-Path $ordner 'start.ps1'
        [IO.File]::WriteAllText($start, "[Console]::OutputEncoding = [Text.Encoding]::UTF8; Set-Location '$leer'; & '$kopie' $Argumente; exit `$LASTEXITCODE", (New-Object Text.UTF8Encoding $true))
        $vor = [Console]::OutputEncoding; $eap = $ErrorActionPreference
        try { [Console]::OutputEncoding = [Text.Encoding]::UTF8; $ErrorActionPreference = 'Continue'
              $script:aus = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $start 2>&1 | ForEach-Object { "$_" }) -join "`n" }
        finally { [Console]::OutputEncoding = $vor; $ErrorActionPreference = $eap }
        $script:code = $LASTEXITCODE
    }
    $netz = '-NoReverseDns -NoRuaCheck -NoMicrosoftRanges'
    $r = $reports.Replace("'", "''")

    Start-Lauf $false $netz
    Check 'ohne Quelle und ohne Bediener: Abbruch nennt die Parameter' ($script:code -ne 0 -and $script:aus -match '-Path, -GroupMailbox oder -Mailbox' -and $script:aus -cnotmatch 'FRAGE')
    Start-Lauf $true "-Path '$r' -Days 30 $netz"
    Check 'nur ältere Reports: Exitcode 2, Vorschlag, keine Frage' ($script:code -eq 2 -and $script:aus -match '-Days 5[12]' -and $script:aus -cnotmatch 'FRAGE')
    Start-Lauf $true "-Path '$(Join-Path $r 'a.xml')' -Days 60 $netz"
    Check 'einzelne Datei als Quelle' ($script:code -eq 0 -and $script:aus -match 'Bericht: ' -and $script:aus -cnotmatch 'FRAGE')
    Start-Lauf $true $netz @('1', $leer, $reports, '999', '60', '', 'j')
    Check 'Abfrage: leerer Ordner und falscher Zeitraum werden erklärt' ($script:aus -match 'Dort liegt keine' -and $script:aus -match 'von 1 bis 400')
    Check 'Abfrage: Bericht entsteht und wird geöffnet' ($script:code -eq 0 -and $script:aus -match 'OFFEN .*DMARC-Bericht-[\d-]+\.html')
    Check 'Abfrage: ohne Zustimmung keine Anmeldung' ($script:aus -match 'Message Trace deines Tenants' -and $script:aus -cnotmatch 'ANMELDUNG')
    Check 'Abfrage: fertiger Aufruf stimmt' ($script:aus.Contains("direkt: .\Invoke-DmarcReportAnalyzer.ps1 -Path '$r' -Days 60"))
    Check 'zweiter Lauf am selben Tag lässt den ersten Bericht stehen' (@(Get-ChildItem $leer -Filter 'DMARC-Bericht-*.html').Count -eq 2)
    Start-Lauf $true "-Path '$r' -Days 60 $netz"
    Check 'ohne -MessageTrace keine Anmeldung' ($script:code -eq 0 -and $script:aus -cnotmatch 'ANMELDUNG')
    [IO.File]::WriteAllText((Join-Path $reports 'a.xml'), $xml.Replace('<dkim>pass</dkim><spf>pass</spf>', '<dkim>fail</dkim><spf>fail</spf>').Replace('<header_from>', '<envelope_to>fabrikam.com</envelope_to><header_from>'))
    Start-Lauf $true $netz @('1', $reports, '60', 'j', 'n')
    $b = Get-ChildItem $leer -Filter 'DMARC-Bericht-*.html' | Sort-Object LastWriteTime | Select-Object -Last 1
    Check 'mit Zustimmung: Anmeldung, Abgleich im Bericht, Aufruf mit -MessageTrace' ($script:aus -cmatch 'ANMELDUNG' -and $script:aus -match 'direkt: .*-MessageTrace' -and [IO.File]::ReadAllText($b.FullName) -match 'Nicht im eigenen Message Trace gefunden')
    $datei = Join-Path $ordner 'datei.txt'; [IO.File]::WriteAllText($datei, 'x')
    Start-Lauf $true "-Path '$r' -Days 60 -OutputPath '$(Join-Path $datei 'b.html')' $netz"
    Check 'Ausgabeort gesperrt: Abbruch vor dem Lesen' ($script:code -ne 0 -and $script:aus -match 'nicht schreiben' -and $script:aus -notmatch 'gelesen')
    Check 'Abbruch ohne rohen PowerShell-Stacktrace' ($script:aus -notmatch 'FullyQualifiedErrorId' -and $script:aus -notmatch '\.ps1:\d+ char')
} finally { Remove-Item $ordner -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
