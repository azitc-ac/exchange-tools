<#
.SYNOPSIS
    Wertet DMARC-Aggregate-Reports (RUA) aus und erzeugt einen HTML-Bericht samt CSV.

.DESCRIPTION
    Liest Reports als .xml, .xml.gz oder .zip - aus einem Ordner, aus dem Gruppenpostfach einer
    Microsoft-365-Gruppe oder aus einem persönlichen bzw. freigegebenen Postfach (Microsoft Graph,
    delegiert). Welche Datei ein Report ist, entscheidet der Inhalt, nicht Betreff oder Dateiname.

    Der Bericht zeigt je Domain Zeitraum, Menge und DMARC-Pass-Anteil, je sendender Quelle die
    Ergebnisse von SPF, DKIM und Alignment, ordnet Quellen bekannten Diensten zu und gibt
    Empfehlungen - auch zur nächsten Policy-Stufe. Er ist eine einzelne HTML-Datei ohne externe
    Skripte oder Schriften und lässt sich offline öffnen.

    Report-Inhalte sind Fremddaten: Alles, was in den Bericht geht, wird HTML-kodiert.

.PARAMETER Path
    Ordner mit Reports (.xml, .gz, .zip), Unterordner eingeschlossen, oder eine einzelne Datei.
    Ohne -Path, -GroupMailbox und -Mailbox fragt das Skript nach der Quelle.

.PARAMETER GroupMailbox
    Adresse einer Microsoft-365-Gruppe, in deren Postfach die Reports eingehen.
    Benötigt delegiert Group.Read.All. Dafür muss im Tenant einmal ein Administrator der App
    "Microsoft Graph Command Line Tools" zugestimmt haben; danach genügt die Anmeldung des
    Benutzers, der Zugriff auf die Gruppe hat.

.PARAMETER Mailbox
    Adresse eines persönlichen oder freigegebenen Postfachs (Vollzugriff nötig).
    Benötigt delegiert Mail.Read.Shared (keine Administratorzustimmung nötig).

.PARAMETER Days
    Nur Reports, deren Zeitraum in den letzten n Tagen endet. Standard 30.

.PARAMETER OutputPath
    Pfad der HTML-Datei. Die CSV entsteht daneben mit gleichem Namen. Standard:
    .\DMARC-Bericht-<Datum>.html im aktuellen Ordner, mit Uhrzeit, wenn es die Datei schon gibt.

.PARAMETER AccessToken
    Vorhandenes Graph-Token statt einer Anmeldung.

.PARAMETER Tenant
    Tenant für die Anmeldung (Domain oder ID). Standard 'organizations'.

.PARAMETER UseDeviceCode
    Anmeldung per Gerätecode statt im Browser - für Rechner ohne Browser oder Sitzungen, in denen
    sich keiner öffnen lässt. Standard ist die Anmeldung im Browser: Das Skript öffnet ihn selbst
    und nimmt die Antwort auf http://localhost an einem freien Port entgegen (PKCE).

.PARAMETER NoReverseDns
    Keine PTR-Abfragen - schneller, aber ohne Zuordnung zu Diensten über den Hostnamen.

.PARAMETER NoRuaCheck
    Die rua-Ziele nicht prüfen. Standard ist, je Domain den DMARC-Eintrag per DNS zu lesen und bei
    rua-Zielen auf fremden Domains die Freigabe <domain>._report._dmarc.<ziel> zu prüfen (RFC 9990).

.PARAMETER NoMicrosoftRanges
    Die Adressbereiche von Exchange Online nicht laden. Standard ist, die öffentliche Liste von
    Microsoft (endpoints.office.com) einmal abzurufen und Quellen darin als "Microsoft 365" zu
    erkennen, auch ohne passenden Rückwärtsnamen. Gesendet wird dabei nur eine Zufallskennung.

.PARAMETER MessageTrace
    Zu jeder auffälligen Quelle die Mails aus dem Message Trace von Exchange Online suchen:
    Absender @Domain an den Tagen des Befunds, passende Empfänger (Empfängerdomain aus dem
    Report, sonst die Domains des meldenden Anbieters) zuerst. Der Bericht sagt je Ursache, ob die
    Mails im eigenen Trace stehen, nicht gefunden wurden oder nicht prüfbar waren. Braucht das Modul
    ExchangeOnlineManagement und eine Anmeldung mit Leserecht auf den Message Trace; eine
    bestehende Verbindung wird genutzt. Findet nur Mails, die durch den eigenen Tenant liefen.

.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1
    Fragt Quelle und Zeitraum ab.
.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1 -Path C:\Reports
.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1 -GroupMailbox dmarc@contoso.onmicrosoft.com -Days 14
.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1 -Mailbox dmarc-reports@contoso.com -OutputPath C:\Temp\dmarc.html
.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1 -GroupMailbox dmarc@contoso.onmicrosoft.com -UseDeviceCode
.EXAMPLE
    .\Invoke-DmarcReportAnalyzer.ps1 -Mailbox dmarc-reports@contoso.com -MessageTrace
#>
[CmdletBinding(DefaultParameterSetName = 'Folder')]
param(
    [Parameter(ParameterSetName = 'Folder')][string]$Path,
    [Parameter(Mandatory, ParameterSetName = 'Group')][string]$GroupMailbox,
    [Parameter(Mandatory, ParameterSetName = 'Mailbox')][string]$Mailbox,
    [ValidateRange(1, 400)][int]$Days = 30,
    [string]$OutputPath,
    [Parameter(ParameterSetName = 'Group')][Parameter(ParameterSetName = 'Mailbox')][string]$AccessToken,
    [Parameter(ParameterSetName = 'Group')][Parameter(ParameterSetName = 'Mailbox')][string]$Tenant = 'organizations',
    [Parameter(ParameterSetName = 'Group')][Parameter(ParameterSetName = 'Mailbox')][switch]$UseDeviceCode,
    [switch]$NoReverseDns,
    [switch]$NoRuaCheck,
    [switch]$NoMicrosoftRanges,
    [switch]$MessageTrace
)

# Einzige Stelle für die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.5.0'

# Rückfragen und Modulinstallation: Block aus build/Prolog.Start.ps1, gepflegt von build/Sync-Prolog.ps1.
$script:ToolLanguage = 'de'
$script:ToolIsGui    = $false
# <prolog:start v1 - Quelle: build/Prolog.Start.ps1, eingefügt von build/Sync-Prolog.ps1.
#                    NICHT von Hand ändern - build/Test-Prolog.ps1 meldet jede Abweichung.>
# Erwartet davor gesetzt:
#   $script:ToolLanguage = 'de'|'en'      (Sprache der Rückfragen, Vorgabe de)
#   $script:ToolIsGui    = $true|$false   (bei $true keine Konsolenausgabe)

function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }

# Kann hier jemand antworten? Geplante Aufgaben, Dienste, -NonInteractive und umgeleitete Eingaben nicht.
function Test-ToolInteractive {
    if (-not [Environment]::UserInteractive) { return $false }
    if (@([Environment]::GetCommandLineArgs() | Where-Object { $_ -match '^[-/]noni' }).Count) { return $false }
    try { return -not [Console]::IsInputRedirected } catch { return $true }
}

# Fragt einen Wert ab, bis er passt. -Check gibt bei einem Fehler den Hinweistext zurück, sonst nichts.
function Read-ToolValue {
    param(
        [Parameter(Mandatory)][string]$Prompt,
        [string]$Default,
        [scriptblock]$Check,
        [switch]$Optional,
        [string]$ParameterName
    )
    if (-not (Test-ToolInteractive)) {
        if ($Optional -or $Default) { return $Default }
        throw (Get-ToolText "Ohne Rückfrage muss die Angabe als Parameter -$ParameterName kommen. Es fehlt: $Prompt" `
                            "Without a prompt, the value must be passed as parameter -$ParameterName. Missing: $Prompt")
    }
    $hint = if ($Default) { " [$Default]" } elseif ($Optional) { Get-ToolText ' (leer = überspringen)' ' (empty = skip)' } else { '' }
    while ($true) {
        # Anführungszeichen entfernen: "Als Pfad kopieren" im Explorer setzt sie um den Pfad.
        $value = "$(Read-Host "$Prompt$hint")".Trim().Trim('"')
        if (-not $value) { $value = $Default }
        if (-not $value) {
            if ($Optional) { return '' }
            Write-Host (Get-ToolText '  Hier wird eine Angabe gebraucht.' '  A value is needed here.') -ForegroundColor Yellow
            continue
        }
        $problem = if ($Check) { & $Check $value }
        if (-not $problem) { return $value }
        Write-Host "  $problem" -ForegroundColor Yellow
    }
}

# Auswahl aus einer nummerierten Liste, gibt den Index ab 0 zurück.
function Read-ToolChoice {
    param(
        [Parameter(Mandatory)][string]$Prompt,
        [Parameter(Mandatory)][string[]]$Options,
        [int]$Default = 0,
        [string]$ParameterName
    )
    if (-not (Test-ToolInteractive)) {
        throw (Get-ToolText "Ohne Rückfrage muss die Auswahl als Parameter kommen: $ParameterName. Es fehlt: $Prompt" `
                            "Without a prompt, the choice must be passed as a parameter: $ParameterName. Missing: $Prompt")
    }
    Write-Host "`n$Prompt" -ForegroundColor Cyan
    for ($i = 0; $i -lt $Options.Count; $i++) { Write-Host ('  {0}  {1}' -f ($i + 1), $Options[$i]) }
    while ($true) {
        $value = "$(Read-Host "$(Get-ToolText 'Nummer' 'Number') [$($Default + 1)]")".Trim()
        if (-not $value) { return $Default }
        $number = 0
        if ([int]::TryParse($value, [ref]$number) -and $number -ge 1 -and $number -le $Options.Count) { return $number - 1 }
        Write-Host (Get-ToolText "  Bitte eine Zahl von 1 bis $($Options.Count)." "  Please enter a number from 1 to $($Options.Count).") -ForegroundColor Yellow
    }
}

# Ja/Nein-Frage. Ohne Bediener gilt die Vorgabe, deshalb bei Änderungen -DefaultYes weglassen.
function Read-ToolYesNo {
    param([Parameter(Mandatory)][string]$Prompt, [switch]$DefaultYes)
    if (-not (Test-ToolInteractive)) { return [bool]$DefaultYes }
    $hint = if ($DefaultYes) { Get-ToolText '[J/n]' '[Y/n]' } else { Get-ToolText '[j/N]' '[y/N]' }
    while ($true) {
        $value = "$(Read-Host "$Prompt $hint")".Trim()
        if (-not $value) { return [bool]$DefaultYes }
        if ($value -match '^(j|ja|y|yes)$') { return $true }
        if ($value -match '^(n|nein|no)$') { return $false }
    }
}

# Bietet am Ende an, einen Bericht oder Ordner zu öffnen. Ohne Bediener geschieht nichts.
function Open-ToolResult([string]$Path) {
    if (-not (Test-ToolInteractive) -or -not (Test-Path -LiteralPath $Path)) { return }
    if (Read-ToolYesNo -Prompt (Get-ToolText 'Ergebnis jetzt öffnen?' 'Open the result now?') -DefaultYes) { Invoke-Item -LiteralPath $Path }
}

# Sorgt dafür, dass ein Modul aus der PowerShell Gallery in ausreichender Fassung da ist.
# Fehlt es, wird es für den angemeldeten Benutzer installiert. Gibt das Modul zurück, sonst Abbruch mit Grund.
function Install-ToolModule {
    param([Parameter(Mandatory)][string]$Name, [string]$MinimumVersion = '0.0')
    $find = { Get-Module -ListAvailable $Name | Where-Object { $_.Version -ge [Version]$MinimumVersion } |
              Sort-Object Version -Descending | Select-Object -First 1 }
    $module = & $find
    if ($module) { return $module }

    $text = Get-ToolText "Das Modul $Name fehlt oder ist zu alt und wird jetzt für deinen Benutzer installiert. Das dauert etwa eine Minute." `
                         "The module $Name is missing or too old and is now being installed for your user. This takes about a minute."
    if (-not $script:ToolIsGui) { Write-Host $text -ForegroundColor Cyan }
    Write-Progress -Activity $Name -Status $text
    try {
        if ($PSVersionTable.PSEdition -ne 'Core') {
            [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
            # Ohne diesen Anbieter fragt Install-Module nach, in einem Fenster ohne Konsole bliebe es dabei stehen.
            if (-not (Get-PackageProvider -ListAvailable -Name NuGet -ErrorAction SilentlyContinue | Where-Object { $_.Version -ge [Version]'2.8.5.201' })) {
                $null = Install-PackageProvider -Name NuGet -MinimumVersion 2.8.5.201 -Scope CurrentUser -Force -ErrorAction Stop
            }
        }
        Install-Module -Name $Name -MinimumVersion $MinimumVersion -Scope CurrentUser -Repository PSGallery -Force -AllowClobber -ErrorAction Stop
    } catch {
        throw (Get-ToolText "Das Modul $Name ließ sich nicht installieren: $($_.Exception.Message)`n`nOhne Internetzugang auf einem anderen Rechner laden (Save-Module $Name) und in einen Ordner aus `$env:PSModulePath kopieren." `
                            "The module $Name could not be installed: $($_.Exception.Message)`n`nWithout internet access, download it on another computer (Save-Module $Name) and copy it to a folder in `$env:PSModulePath.")
    } finally { Write-Progress -Activity $Name -Completed }

    $module = & $find
    if (-not $module) {
        throw (Get-ToolText "Das Modul $Name wurde installiert, ist aber nicht auffindbar. Bitte ein neues PowerShell-Fenster öffnen und erneut starten." `
                            "The module $Name was installed but cannot be found. Please open a new PowerShell window and start again.")
    }
    $module
}

# Nach "Mit PowerShell ausführen" schließt sich das Fenster sofort. Dann auf Enter warten, sonst nicht.
function Wait-ToolWindow {
    if (-not (Test-ToolInteractive)) { return }
    try {
        $me = Get-CimInstance Win32_Process -Filter "ProcessId=$PID" -ErrorAction Stop
        $parent = Get-Process -Id $me.ParentProcessId -ErrorAction Stop
        if ($parent.ProcessName -ne 'explorer' -or $me.CommandLine -notmatch '\.ps1' -or $me.CommandLine -match '-noe') { return }
    } catch { return }
    $null = Read-Host (Get-ToolText "`nFertig. Enter schließt das Fenster" "`nDone. Press Enter to close the window")
}
# </prolog:start>


#region ------------------------------------------------------------ Fortschritt

$script:ProgressTimer = [Diagnostics.Stopwatch]::StartNew()
function Show-Progress {
    <#
        Fortschritt für lange Phasen, höchstens alle 300 ms (Write-Progress ist unter 5.1 teuer).
        -Force zeigt sofort (Phasenbeginn). Ohne Konsole oder mit $ProgressPreference =
        'SilentlyContinue' passiert nichts; ein Host, der Write-Progress ablehnt, bricht den Lauf nicht ab.
    #>
    param([string]$Activity, [string]$Status, [int]$Current = 0, [int]$Total = 0, [switch]$Completed, [switch]$Force)
    try {
        if ($Completed) { Write-Progress -Activity $Activity -Completed; return }
        if (-not $Force -and $script:ProgressTimer.ElapsedMilliseconds -lt 300) { return }
        $script:ProgressTimer.Restart()
        $p = @{ Activity = $Activity; Status = $(if ($Status) { $Status } else { '...' }) }
        if ($Total -gt 0) { $p.PercentComplete = [math]::Min(100, [int](100 * $Current / $Total)) }
        Write-Progress @p
    } catch { }
}

#endregion

#region ------------------------------------------------------------ Einlesen

function ConvertFrom-DmarcAttachment {
    <#
        Ein Anhang oder eine Datei -> XML-Texte. Erkennung über die ersten Bytes:
        1F 8B = gzip, 50 4B = zip (jede .xml darin), sonst Text mit '<'.
        Liefert nichts, wenn es kein Report ist (z. B. ein Logo in der Mail).
    #>
    param([Parameter(Mandatory)][byte[]]$Bytes, [string]$Name = '')
    if ($Bytes.Length -lt 4) { return }
    if ($Bytes[0] -eq 0x1F -and $Bytes[1] -eq 0x8B) {
        $in = New-Object System.IO.MemoryStream(, $Bytes)
        $gz = New-Object System.IO.Compression.GZipStream($in, [System.IO.Compression.CompressionMode]::Decompress)
        $out = New-Object System.IO.MemoryStream
        try { $gz.CopyTo($out) } finally { $gz.Dispose() }
        return ConvertFrom-DmarcAttachment -Bytes $out.ToArray() -Name ($Name -replace '\.gz$', '')
    }
    if ($Bytes[0] -eq 0x50 -and $Bytes[1] -eq 0x4B) {
        Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue
        $zip = New-Object System.IO.Compression.ZipArchive((New-Object System.IO.MemoryStream(, $Bytes)), [System.IO.Compression.ZipArchiveMode]::Read)
        try {
            foreach ($e in $zip.Entries) {
                if ($e.Length -eq 0) { continue }
                $ms = New-Object System.IO.MemoryStream
                $s = $e.Open(); try { $s.CopyTo($ms) } finally { $s.Dispose() }
                ConvertFrom-DmarcAttachment -Bytes $ms.ToArray() -Name $e.FullName
            }
        } finally { $zip.Dispose() }
        return
    }
    # Text: BOM überspringen, Kodierung aus dem XML-Kopf übernimmt der XmlReader.
    $text = [System.Text.Encoding]::UTF8.GetString($Bytes).TrimStart([char]0xFEFF, ' ', "`r", "`n", "`t")
    if ($text.StartsWith('<') -and $text -match '<feedback[\s>]') { return $text }
}

function ConvertFrom-DmarcXml {
    <#
        Ein Report (XML-Text) -> ein Objekt mit Kopf und Zeilen. Wirft bei XML, das kein
        DMARC-Report ist. DTD-Verarbeitung ist aus (Fremddaten).
    #>
    param([Parameter(Mandatory)][string]$Xml)
    $settings = New-Object System.Xml.XmlReaderSettings
    $settings.DtdProcessing = [System.Xml.DtdProcessing]::Prohibit
    $settings.XmlResolver = $null
    $reader = [System.Xml.XmlReader]::Create((New-Object System.IO.StringReader($Xml)), $settings)
    $doc = New-Object System.Xml.XmlDocument
    try { $doc.Load($reader) } finally { $reader.Dispose() }

    # Namespace (RFC 7489 ohne, RFC 9990: urn:ietf:params:xml:ns:dmarc-2.0) ignorieren: über local-name() lesen.
    $fb = $doc.SelectSingleNode("/*[local-name()='feedback']")
    if (-not $fb) { throw 'Kein DMARC-Report (Wurzelelement <feedback> fehlt).' }
    function V($node, [string]$path) {
        $parts = $path -split '/'
        $x = '.'
        foreach ($p in $parts) { $x += "/*[local-name()='$p']" }
        $n = $node.SelectSingleNode($x)
        if ($n) { return $n.InnerText.Trim() } else { return '' }
    }
    function T([string]$unix) {
        $u = 0L
        if ([long]::TryParse($unix, [ref]$u)) { return [DateTimeOffset]::FromUnixTimeSeconds($u).UtcDateTime }
        return $null
    }

    $report = [pscustomobject]@{
        Reporter  = V $fb 'report_metadata/org_name'
        Email     = V $fb 'report_metadata/email'
        ReportId  = V $fb 'report_metadata/report_id'
        Begin     = T (V $fb 'report_metadata/date_range/begin')
        End       = T (V $fb 'report_metadata/date_range/end')
        Domain    = (V $fb 'policy_published/domain').ToLower()
        Adkim     = V $fb 'policy_published/adkim'
        Aspf      = V $fb 'policy_published/aspf'
        Policy    = V $fb 'policy_published/p'
        SubPolicy = V $fb 'policy_published/sp'
        Pct       = V $fb 'policy_published/pct'       # nur RFC 7489; nach RFC 9989 historisch
        Np        = V $fb 'policy_published/np'        # np: Policy für nicht existierende Subdomains (RFC 9989; Report-Feld RFC 9990)
        Testing   = V $fb 'policy_published/testing'   # t=y Testmodus (RFC 9989; Report-Feld RFC 9990)
        Records   = @()
    }

    $rows = @()
    foreach ($rec in $fb.SelectNodes("./*[local-name()='record']")) {
        $count = 0; [void][int]::TryParse((V $rec 'row/count'), [ref]$count)
        $dkimAuth = @(foreach ($d in $rec.SelectNodes("./*[local-name()='auth_results']/*[local-name()='dkim']")) {
            '{0}={1}' -f (V $d 'domain'), (V $d 'result')
        })
        $dkimSel = @(foreach ($d in $rec.SelectNodes("./*[local-name()='auth_results']/*[local-name()='dkim']")) {
            $s = V $d 'selector'; if ($s) { '{0}:{1}' -f (V $d 'domain'), $s }
        })
        # Freiwillig (RFC 7489 Anhang C): Grund für eine abweichende Behandlung, z. B. forwarded.
        $reason = @(foreach ($g in $rec.SelectNodes("./*[local-name()='row']/*[local-name()='policy_evaluated']/*[local-name()='reason']")) {
            $ty = V $g 'type'; $co = V $g 'comment'
            if ($co) { '{0}: {1}' -f $ty, $co } elseif ($ty) { $ty }
        })
        $spfAuth = @(foreach ($s in $rec.SelectNodes("./*[local-name()='auth_results']/*[local-name()='spf']")) {
            '{0}={1}' -f (V $s 'domain'), (V $s 'result')
        })
        $dkimAligned = (V $rec 'row/policy_evaluated/dkim') -eq 'pass'
        $spfAligned  = (V $rec 'row/policy_evaluated/spf') -eq 'pass'
        $rows += [pscustomobject]@{
            SourceIp     = V $rec 'row/source_ip'
            Count        = $count
            Disposition  = V $rec 'row/policy_evaluated/disposition'
            DkimAligned  = $dkimAligned
            SpfAligned   = $spfAligned
            DmarcPass    = ($dkimAligned -or $spfAligned)
            HeaderFrom   = (V $rec 'identifiers/header_from').ToLower()
            EnvelopeFrom = (V $rec 'identifiers/envelope_from').ToLower()
            EnvelopeTo   = (V $rec 'identifiers/envelope_to').ToLower()
            Reason       = ($reason -join '; ')
            DkimSelector = ($dkimSel -join '; ')
            DkimAuth     = ($dkimAuth -join '; ')
            SpfAuth      = ($spfAuth -join '; ')
        }
    }
    $report.Records = $rows
    return $report
}

function Get-DmarcRows {
    <#
        Reports -> flache Zeilen (eine je Record) mit Kopfdaten. Doppelte Reports (gleicher
        Reporter + Report-ID, etwa zweimal zugestellt) zählen einmal.
    #>
    param([object[]]$Reports)
    $seen = @{}
    foreach ($r in $Reports) {
        $key = "$($r.Reporter)|$($r.ReportId)"
        if ($r.ReportId -and $seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $begin = if ($r.Begin) { $r.Begin } else { $r.End }   # fehlender Beginn: Ende nehmen, nicht abstürzen
        foreach ($rec in $r.Records) {
            [pscustomobject]@{
                Reporter = $r.Reporter; ReportId = $r.ReportId; Begin = $begin; End = $r.End
                Domain = $r.Domain; Policy = $r.Policy; SubPolicy = $r.SubPolicy; Pct = $r.Pct; Np = $r.Np; Testing = $r.Testing; Adkim = $r.Adkim; Aspf = $r.Aspf
                SourceIp = $rec.SourceIp; Count = $rec.Count; Disposition = $rec.Disposition
                DkimAligned = $rec.DkimAligned; SpfAligned = $rec.SpfAligned; DmarcPass = $rec.DmarcPass
                HeaderFrom = $rec.HeaderFrom; EnvelopeFrom = $rec.EnvelopeFrom
                EnvelopeTo = $rec.EnvelopeTo; Reason = $rec.Reason; DkimSelector = $rec.DkimSelector
                DkimAuth = $rec.DkimAuth; SpfAuth = $rec.SpfAuth
                Ptr = ''; Service = ''
            }
        }
    }
}

#endregion

#region ------------------------------------------------------------ Auswerten

function Get-SenderService {
    <# Bekannte Dienste nach Hostnamen-Endung (PTR). Bewusst kurz: lieber "unbekannt" als falsch. #>
    param([string]$Ptr)
    if (-not $Ptr) { return '' }
    # Weiterleitungen zuerst: Sie senden fremde Mails weiter, sind also keine Absender der Domain.
    # Name beginnt mit 'Weiterleitung' - daran erkennt Get-DmarcRowFinding sie.
    $known = @(
    @{ Pattern = '\.unverified-forwarding\.1e100\.net$';             Name = 'Weiterleitung (Google)' }
    @{ Pattern = '^mout-bounce\.(gmx|web)\.(net|de|com)$';           Name = 'Weiterleitung (GMX/WEB.DE)' }
    @{ Pattern = '\.(outlook|protection\.outlook)\.com$';            Name = 'Microsoft 365' }
    @{ Pattern = '\.1e100\.net$';                                     Name = 'Google' }
    @{ Pattern = '\.(google|googlemail)\.com$';                       Name = 'Google' }
    @{ Pattern = '\.sendgrid\.net$';                                  Name = 'SendGrid' }
    @{ Pattern = '\.(mcsv\.net|mcdlv\.net|rsgsv\.net|mandrillapp\.com)$'; Name = 'Mailchimp/Mandrill' }
    @{ Pattern = '\.amazonses\.com$';                                 Name = 'Amazon SES' }
    @{ Pattern = '\.mailgun\.(net|org)$';                             Name = 'Mailgun' }
    @{ Pattern = '\.sparkpostmail\.com$';                             Name = 'SparkPost' }
    @{ Pattern = '\.(sendinblue|brevo)\.com$';                        Name = 'Brevo' }
    @{ Pattern = '\.hubspotemail\.net$';                              Name = 'HubSpot' }
    @{ Pattern = '\.(exacttarget|salesforce)\.com$';                  Name = 'Salesforce' }
    @{ Pattern = '\.zendesk\.com$';                                   Name = 'Zendesk' }
    @{ Pattern = '\.(yahoo|yahoodns)\.(com|net)$';                    Name = 'Yahoo' }
    )
    foreach ($k in $known) { if ($Ptr -match $k.Pattern) { return $k.Name } }
    return ''
}

function Resolve-Ptr {
    param([string]$Ip)
    if (-not $script:PtrCache) { $script:PtrCache = @{} }
    if ($script:PtrCache.ContainsKey($Ip)) { return $script:PtrCache[$Ip] }
    $name = ''
    try {
        $r = Resolve-DnsName -Name $Ip -Type PTR -QuickTimeout -ErrorAction Stop | Where-Object { $_.Type -eq 'PTR' } | Select-Object -First 1
        if ($r) { $name = "$($r.NameHost)".TrimEnd('.').ToLower() }
    } catch { }
    $script:PtrCache[$Ip] = $name
    return $name
}

function Resolve-PtrBatch {
    <#
        Rückwärtsnamen parallel (Runspaces, auch unter 5.1). Nacheinander wartet jede Adresse ohne PTR
        ihren Timeout ab - bei vielen Quellen summiert sich das auf viele Sekunden. Ergebnis landet in $script:PtrCache wie bei
        Resolve-Ptr. -Resolver nur für Tests: Skriptblock mit param($ip), gibt den Namen oder '' zurück.
    #>
    param([string[]]$Ips, [int]$Threads = 16, [scriptblock]$Resolver)
    if (-not $script:PtrCache) { $script:PtrCache = @{} }
    $todo = @($Ips | Where-Object { $_ -and -not $script:PtrCache.ContainsKey($_) } | Sort-Object -Unique)
    if (-not $todo) { return }
    if (-not $Resolver) {
        $Resolver = { param($ip)
            try {
                $r = Resolve-DnsName -Name $ip -Type PTR -QuickTimeout -ErrorAction Stop | Where-Object { $_.Type -eq 'PTR' } | Select-Object -First 1
                if ($r) { "$($r.NameHost)".TrimEnd('.').ToLower() } else { '' }
            } catch { '' } }
    }
    $pool = [runspacefactory]::CreateRunspacePool(1, [math]::Max(1, [math]::Min($Threads, $todo.Count)))
    $pool.Open()
    $jobs = @(); $i = 0
    try {
        foreach ($ip in $todo) {
            $ps = [powershell]::Create().AddScript($Resolver.ToString()).AddArgument($ip)
            $ps.RunspacePool = $pool
            $jobs += [pscustomobject]@{ Ip = $ip; Ps = $ps; H = $ps.BeginInvoke() }
        }
        foreach ($j in $jobs) {
            $out = @(try { $j.Ps.EndInvoke($j.H) } catch { })
            $script:PtrCache[$j.Ip] = if ($out.Count) { "$($out[0])" } else { '' }
            $i++
            Show-Progress -Activity 'Rückwärtsnamen (PTR)' -Status ("IP {0} von {1}" -f $i, $todo.Count) -Current $i -Total $todo.Count
        }
    } finally {
        foreach ($j in $jobs) { $j.Ps.Dispose() }
        $pool.Close(); $pool.Dispose()
        Show-Progress -Activity 'Rückwärtsnamen (PTR)' -Completed
    }
}

function Test-DomainRelated {
    <# Entspannte Zuordnung: gleiche Domain oder eine ist Subdomain der anderen. #>
    param([string]$A, [string]$B)
    $a = $A.Trim().TrimEnd('.').ToLower(); $b = $B.Trim().TrimEnd('.').ToLower()
    if (-not $a -or -not $b) { return $false }
    return ($a -eq $b -or $a.EndsWith(".$b") -or $b.EndsWith(".$a"))
}

function Get-DmarcRowFinding {
    <#
        Eine Zeile -> Befund-Schlüssel ('' = unauffällig). Der eine gemeinsame Weg für
        Quellen-Tabelle, Empfehlungen und CSV - damit nichts nur an einer Stelle sichtbar ist.
          Weiterleitung  Quelle ist ein bekannter Weiterleiter
          Fail           DMARC nicht bestanden
          DkimGebrochen  Signatur der eigenen Domain vorhanden, aber ungültig; Pass nur über SPF
          NurSpf         keine Signatur der eigenen Domain; Pass nur über SPF
          ZweitSignatur  eine eigene Signatur gültig, eine weitere ungültig (DMARC besteht)
    #>
    param($Row)
    if ("$($Row.Service)" -like 'Weiterleitung*') { return 'Weiterleitung' }
    # Der Empfänger selbst meldet die Weiterleitung (policy_evaluated/reason).
    if ("$($Row.Reason)" -match '(^|; )(forwarded|mailing_list|trusted_forwarder)\b') { return 'Weiterleitung' }
    if (-not $Row.DmarcPass) { return 'Fail' }
    $hf = if ($Row.HeaderFrom) { $Row.HeaderFrom } else { $Row.Domain }
    $broken = $false
    foreach ($p in ("$($Row.DkimAuth)" -split ';')) {
        $kv = $p.Trim() -split '=', 2
        if ($kv.Count -eq 2 -and $kv[1] -in 'fail', 'permerror', 'temperror' -and (Test-DomainRelated $kv[0] $hf)) { $broken = $true }
    }
    if (-not $Row.DkimAligned) { if ($broken) { return 'DkimGebrochen' } else { return 'NurSpf' } }
    if ($broken) { return 'ZweitSignatur' }
    return ''
}

function Get-FindingLabel {
    param([string]$Key)
    switch ($Key) {
        'Weiterleitung' { 'Weiterleitung' }
        'Fail'          { 'DMARC fail' }
        'DkimGebrochen' { 'DKIM gebrochen, nur SPF' }
        'NurSpf'        { 'kein DKIM, nur SPF' }
        'ZweitSignatur' { 'gültig signiert, alte Signatur ungültig' }
        default         { $Key }
    }
}

function Format-DayList {
    <# ['2026-11-16','2026-11-17'] -> '16.11., 17.11.' (höchstens 5, dann '…'). #>
    param([string[]]$Days)
    $d = @($Days | Sort-Object -Unique)
    $s = (@($d | Select-Object -First 5 | ForEach-Object { ([datetime]$_).ToString('dd.MM.') }) -join ', ')
    if ($d.Count -gt 5) { $s += " … (zuletzt $(([datetime]$d[-1]).ToString('dd.MM.')))" }
    return $s
}

function Get-DmarcSources {
    <#
        Zeilen -> je Domain und Quell-IP zusammengefasst, mit Zeitraum, rohen DKIM-Ergebnissen
        und Befunden (Anzahl Mails und Tage je Befund). Id dient als Sprungziel im HTML.
    #>
    param([object[]]$Rows)
    $i = 0
    $Rows | Group-Object Domain, SourceIp | ForEach-Object {
        $g = $_.Group
        $total = ($g | Measure-Object Count -Sum).Sum
        $sum = { param($cond) (($g | Where-Object $cond | Measure-Object Count -Sum).Sum) + 0 }
        $findings = @{}; $findingDays = @{}
        foreach ($r in $g) {
            $k = Get-DmarcRowFinding $r
            if (-not $k) { continue }
            $findings[$k] = [int]$findings[$k] + $r.Count
            $findingDays[$k] = @($findingDays[$k]) + $r.Begin.ToString('yyyy-MM-dd') | Where-Object { $_ } | Sort-Object -Unique
        }
        $days = @($g | ForEach-Object { $_.Begin } | Sort-Object)
        [pscustomobject]@{
            FirstDay     = $days[0]
            LastDay      = $days[-1]
            DkimResults  = (@($g | ForEach-Object { if ($_.DkimAuth) { $_.DkimAuth } else { '(keine Signatur)' } } | Sort-Object -Unique) -join ' | ')
            Findings     = $findings
            FindingDays  = $findingDays
            Domain       = $g[0].Domain
            SourceIp     = $g[0].SourceIp
            Ptr          = $g[0].Ptr
            Service      = $g[0].Service
            Count        = $total
            DmarcPass    = & $sum { $_.DmarcPass }
            DkimAligned  = & $sum { $_.DkimAligned }
            SpfAligned   = & $sum { $_.SpfAligned }
            Rejected     = & $sum { $_.Disposition -eq 'reject' }
            Quarantined  = & $sum { $_.Disposition -eq 'quarantine' }
            Reporters    = (@($g.Reporter | Sort-Object -Unique) -join ', ')
            HeaderFrom   = (@($g.HeaderFrom | Sort-Object -Unique) -join ', ')
        }
    } | Sort-Object Domain, @{ Expression = 'Count'; Descending = $true } |
        ForEach-Object { $i++; $_ | Add-Member -NotePropertyName Id -NotePropertyValue "src-$i" -PassThru }
}

function Get-DmarcDomainSummary {
    param([object[]]$Rows)
    $Rows | Group-Object Domain | ForEach-Object {
        $g = $_.Group
        $total = ($g | Measure-Object Count -Sum).Sum
        $pass  = (($g | Where-Object DmarcPass | Measure-Object Count -Sum).Sum) + 0
        $latest = $g | Sort-Object End -Descending | Select-Object -First 1
        [pscustomobject]@{
            Domain   = $_.Name
            From     = ($g | Sort-Object Begin | Select-Object -First 1).Begin
            To       = $latest.End
            Count    = $total
            Pass     = $pass
            PassPct  = $(if ($total) { [math]::Round(100.0 * $pass / $total, 1) } else { 0 })
            Policy   = $latest.Policy
            SubPolicy = $latest.SubPolicy
            Pct      = $latest.Pct
            Np       = $latest.Np
            Testing  = $latest.Testing
            Adkim    = $latest.Adkim
            Aspf     = $latest.Aspf
            Quarantined = (($g | Where-Object Disposition -eq 'quarantine' | Measure-Object Count -Sum).Sum) + 0
            Rejected    = (($g | Where-Object Disposition -eq 'reject' | Measure-Object Count -Sum).Sum) + 0
            Reports  = @($g | Select-Object Reporter, ReportId -Unique).Count
            Sources  = @($g.SourceIp | Sort-Object -Unique).Count
            Reporters = (@($g.Reporter | Sort-Object -Unique) -join ', ')
        }
    }
}

function Format-MailCount { param([int]$Count) if ($Count -eq 1) { '1 Mail' } else { "$Count Mails" } }

function Get-DmarcCauses {
    <#
        Zeilen -> eine Meldung je Ursache statt je IP-Adresse. Ort sagt, wo sie liegt:
        "bei dir", "beim Empfänger" oder "unklar". "Beim Empfänger" nur mit Beleg in den Daten:
          - ungültige und gültige Signatur je Tag gleich oft: derselbe Empfänger zählt jede Mail zweimal
          - nur dieser eine Empfänger meldet ungültige Signaturen, mindestens drei andere nicht
        Anchors sind die Ids der betroffenen Quellen.
    #>
    param([object[]]$Rows, [object[]]$Sources)
    $ids = @{}; foreach ($s in @($Sources | Where-Object { $_ })) { $ids["$($s.Domain)|$($s.SourceIp)"] = $s.Id }
    $sum = { param($r) [int](($r | Measure-Object Count -Sum).Sum) }
    $tag = { param($r) $r.Begin.ToString('yyyy-MM-dd') }
    foreach ($dg in @($Rows | Where-Object { $_ } | Group-Object Domain)) {
        $nach = @{}; foreach ($r in $dg.Group) { $k = Get-DmarcRowFinding $r; $nach[$k] = @($nach[$k] | Where-Object { $_ }) + $r }
        $neu = { param($key, $ort, $stufe, $betroffen, $kurz, $text)
            $tage = @($betroffen | ForEach-Object { & $tag $_ } | Sort-Object -Unique)
            $a = @($betroffen | ForEach-Object { $ids["$($_.Domain)|$($_.SourceIp)"] } | Where-Object { $_ } | Select-Object -Unique)
            [pscustomobject]@{ Domain = $dg.Name; Key = $key; Ort = $ort; Stufe = $stufe; Count = (& $sum $betroffen); Days = $tage; Rows = @($betroffen)
                               Kurz = $kurz; Text = $text.Replace('{tage}', "(am $(Format-DayList $tage))"); Anchors = $a; Anchor = "$($a | Select-Object -First 1)" } }
        # Dienst, sonst die einzelne Adresse: zehn Adressen von Microsoft 365 sind eine Quelle.
        $jeQuelle = { param($r) $r | Group-Object { if ($_.Service) { $_.Service } else { $_.SourceIp } } }
        $name = { param($r) if ($r.Service) { $r.Service } elseif ($r.Ptr) { "$($r.Ptr) ($($r.SourceIp))" } else { $r.SourceIp } }

        # ---- nicht bestanden
        foreach ($g in @(& $jeQuelle $nach['Fail'] | Where-Object { $_.Name })) {
            $wer = & $name $g.Group[0]; $svc = $g.Group[0].Service
            $signiert = @($g.Group | Where-Object { $hf = if ($_.HeaderFrom) { $_.HeaderFrom } else { $_.Domain }
                @("$($_.DkimAuth)" -split ';' | Where-Object { $kv = $_.Trim() -split '=', 2; $kv.Count -eq 2 -and (Test-DomainRelated $kv[0] $hf) }).Count })
            $ohne = @($g.Group | Where-Object { $signiert -notcontains $_ })
            if ($signiert) {
                $an = @($signiert.EnvelopeTo | Where-Object { $_ } | Sort-Object -Unique) -join ', '
                $n = Format-MailCount (& $sum $signiert)
                & $neu 'Fail' 'unklar' 'Mittel' $signiert "$n von $wer nicht bestanden, vermutlich weitergeleitet" ("$n von $wer {tage}$(if ($an) { " an $an" }) ohne DMARC-Pass, aber mit einer ungültigen Signatur deiner Domain. " +
                    "Das spricht für eine echte Mail von dir, die unterwegs weitergeleitet und verändert wurde, eher nicht für Missbrauch. Ein Beweis ist es nicht, denn eine Signatur lässt sich kopieren. Prüfen: Ging an diesem Tag eine Mail dorthin (-MessageTrace)?")
            }
            if ($ohne) {
                $n = & $sum $ohne; $alle = & $sum @($dg.Group | Where-Object { if ($svc) { $_.Service -eq $svc } else { $_.SourceIp -eq $g.Name } })
                $stufe = if ($n / $alle -ge 0.5) { 'Hoch' } else { 'Mittel' }
                if ($svc) {
                    & $neu 'Fail' 'bei dir' $stufe $ohne "$svc`: $(Format-MailCount $n) nicht bestanden" "$svc sendet $(Format-MailCount $alle), davon $n ohne DMARC-Pass {tage}. Ist der Dienst gewollt: DKIM mit der eigenen Domain einrichten (bevorzugt) oder den Dienst in den SPF-Eintrag aufnehmen."
                } else {
                    & $neu 'Fail' 'unklar' $stufe $ohne "$(Format-MailCount $n) von $wer nicht bestanden, Absender unbekannt" "$wer sendet $(Format-MailCount $n) ohne DMARC-Pass {tage} und ist keinem bekannten Dienst zuzuordnen. Prüfen: vergessener eigener Dienst oder Missbrauch der Domain."
                }
            }
        }

        # ---- Signatur ungültig, nur SPF
        $kaputt = @($nach['DkimGebrochen'] | Where-Object { $_ })
        $rest = @($kaputt)
        $empfaenger = @($kaputt.EnvelopeTo | Where-Object { $_ } | Sort-Object -Unique)
        $andere = @($dg.Group | Where-Object { $_.DkimAligned -and $_.EnvelopeTo -and $empfaenger -notcontains $_.EnvelopeTo } | ForEach-Object { $_.EnvelopeTo } | Sort-Object -Unique)
        foreach ($z in $empfaenger) {
            $b = @($kaputt | Where-Object EnvelopeTo -eq $z); $n = & $sum $b
            $g = @($dg.Group | Where-Object { $_.EnvelopeTo -eq $z -and $_.DkimAligned })
            $paar = $n -ge 3
            foreach ($t in @($b | ForEach-Object { & $tag $_ } | Sort-Object -Unique)) {
                if ((& $sum @($b | Where-Object { (& $tag $_) -eq $t })) -ne (& $sum @($g | Where-Object { (& $tag $_) -eq $t }))) { $paar = $false }
            }
            $allein = $empfaenger.Count -eq 1 -and $andere.Count -ge 3 -and -not @($kaputt | Where-Object { -not $_.EnvelopeTo }).Count
            if (-not $paar -and -not $allein) { continue }
            $rest = @($rest | Where-Object { $b -notcontains $_ })
            $warum = if ($paar) { "An denselben Tagen meldet dieser Empfänger genauso viele Mails mit gültiger Signatur. Vermutlich zählt er jede Mail zweimal: beim Eintreffen und noch einmal, nachdem ein System auf seiner Seite sie verändert hat." }
                     else { 'Nur dieser Empfänger meldet das. Vermutlich verändert ein System auf seiner Seite die Mail, bevor geprüft wird.' }
            $sonst = if ($andere.Count) { " Bei $($andere.Count) anderen Empfängerdomains war die Signatur gültig." } else { '' }
            & $neu 'DkimGebrochen' 'beim Empfänger' 'Info' $b "$(Format-MailCount $n) an $z mit ungültiger Signatur, vermutlich dort verändert" "$(Format-MailCount $n) an $z mit ungültiger DKIM-Signatur {tage}, DMARC bestand über SPF. $warum$sonst Für dich nichts zu tun. Zur Kontrolle: Zahl der Mails dorthin im Message Trace vergleichen (-MessageTrace)."
        }
        if ($rest) {
            $ziele = @($rest.EnvelopeTo | Where-Object { $_ } | Sort-Object -Unique); $n = & $sum $rest
            $ort = if ($ziele.Count -ge 3) { 'bei dir' } else { 'unklar' }
            $wo = if ($ziele.Count -ge 3) { "Betroffen sind $($ziele.Count) Empfängerdomains ($(@($ziele | Select-Object -First 5) -join ', ')$(if ($ziele.Count -gt 5) { ', …' })). Das spricht für eine Ursache auf deiner Seite, etwa ein Signatur- oder Disclaimer-Gateway oder einen Virenscanner hinter dem Signieren. Diesen Schritt vor das Signieren legen." }
                  else { "Die Mail wurde nach dem Signieren verändert: entweder auf deiner Seite (Signatur- oder Disclaimer-Gateway, Virenscanner, Verteiler) oder beim Empfänger. Aus diesen Berichten lässt sich das nicht entscheiden$(if ($ziele) { " (gemeldet von: $($ziele -join ', '))" }). Prüfen: Testmail an ein anderes Postfach schicken und dort im Kopf nach dkim=pass sehen." }
            & $neu 'DkimGebrochen' $ort 'Mittel' $rest "$(Format-MailCount $n) mit ungültiger Signatur" "$(Format-MailCount $n) mit ungültiger DKIM-Signatur {tage}, DMARC bestand nur über SPF. $wo"
        }

        # ---- gar nicht signiert, nur SPF
        foreach ($g in @(& $jeQuelle $nach['NurSpf'] | Where-Object { $_.Name })) {
            $n = Format-MailCount (& $sum $g.Group); $wer = & $name $g.Group[0]
            & $neu 'NurSpf' 'bei dir' 'Mittel' $g.Group "$wer`: $n ohne DKIM-Signatur" "$wer`: $n ohne DKIM-Signatur deiner Domain {tage}, DMARC bestand nur über SPF. Die Adresse ist in deinem SPF-Eintrag erlaubt, gehört also zu einem deiner Versandwege. Bei Weiterleitungen geht SPF verloren: für diesen Weg DKIM mit der eigenen Domain einrichten oder ihn über einen signierenden Dienst leiten."
        }

        # ---- zwei eigene Signaturen, eine gültig
        $zwei = @($nach['ZweitSignatur'] | Where-Object { $_ })
        if ($zwei) {
            $n = Format-MailCount (& $sum $zwei)
            & $neu 'ZweitSignatur' 'bei dir' 'Info' $zwei "$n mit einer zusätzlichen, veralteten Signatur" "$n mit zwei Signaturen deiner Domain {tage}, eine gültig, eine ungültig. DMARC besteht, es ist nichts zu tun. Meist entsteht das so: Exchange Online signiert, ein Gateway verändert die Mail und gibt sie zurück, am Ausgang wird neu signiert. Sauberer ist es, wenn das Gateway die alte Signatur vorher entfernt."
        }

        # ---- Weiterleitungen sind vom Absender aus nicht zu beheben, nur melden, wenn etwas durchfiel
        foreach ($g in @(& $jeQuelle @($nach['Weiterleitung'] | Where-Object { $_ -and -not $_.DmarcPass }) | Where-Object { $_.Name })) {
            $n = Format-MailCount (& $sum $g.Group); $wer = & $name $g.Group[0]
            & $neu 'Weiterleitung' 'beim Empfänger' 'Info' $g.Group "$n nach einer Weiterleitung nicht bestanden" "$wer hat $n ohne DMARC-Pass weitergeleitet {tage}. Die Weiterleitung hat dabei die DKIM-Signatur verändert; vom Absender aus nicht zu beheben, nur zur Kenntnis."
        }
    }
}

function Get-DmarcRecommendation {
    <#
        Reine Regeln, testbar. Eingabe: Domain-Zusammenfassungen, Zeilen und Quellen (für die Sprungziele).
        Ausgabe: Objekte mit Domain, Stufe (Hoch/Mittel/Info), Ort, Kurz (fürs Fazit), Text und Anchors.
    #>
    param([object[]]$Domains, [object[]]$Rows, [object[]]$Sources)
    $ursachen = @(Get-DmarcCauses -Rows $Rows -Sources $Sources)
    $ursachen
    foreach ($d in $Domains) {
        $tage = if ($d.From -and $d.To) { ($d.To - $d.From).TotalDays } else { 0 }
        # Strengere Stufe erst, wenn keine Mail mehr allein an SPF hängt: Unter quarantine/reject
        # fiele so eine Mail bei jeder Weiterleitung durch.
        # Was beim Empfänger entsteht, zählt nicht mit: Daran lässt sich hier nichts ändern.
        $spfUrsachen = @($ursachen | Where-Object { $_.Domain -eq $d.Domain -and $_.Key -in 'DkimGebrochen', 'NurSpf' -and $_.Ort -ne 'beim Empfänger' })
        $spfOnly = [int](($spfUrsachen | Measure-Object Count -Sum).Sum); $spfDays = @($spfUrsachen | ForEach-Object { $_.Days })
        $vorher = if ($spfOnly) { "Vor dem nächsten Schritt erst die Punkte der Stufen Hoch und Mittel klären: $(Format-MailCount $spfOnly) nur über SPF bestanden (zuletzt am $(([datetime](@($spfDays | Sort-Object)[-1])).ToString('dd.MM.yyyy'))). Unter einer strengeren Policy würden solche Mails nach einer Weiterleitung abgewiesen." }
        # Stufen nach RFC 9989 (kein prozentualer Teilrollout mehr):
        # p=none -> p=quarantine; t=y -> p=quarantine -> p=reject; t=y -> p=reject.
        # t=y heißt: keine Durchsetzung, Empfänger wenden eine Stufe milder an.
        $test = ($d.Testing -eq 'y')
        $policyText = "p=$($d.Policy)$(if ($test) { '; t=y' })"
        $stufe = { param($schritt)
            $kopf = "Policy ist $policyText, $($d.PassPct) % bestehen DMARC über $([int]$tage) Tage."
            $text = if ($spfOnly) { "$kopf $vorher Danach: $schritt" } else { "$kopf Nächster Schritt: $schritt" }
            [pscustomobject]@{ Domain = $d.Domain; Stufe = 'Info'; Ort = ''; Kurz = ''; Anchors = @(); Text = $text; Schritt = "Im DNS den TXT-Eintrag _dmarc.$($d.Domain) anpassen: $schritt Die übrigen Felder (rua= usw.) unverändert lassen."; Anchor = '' } }
        switch ($d.Policy) {
            'none' {
                if ($d.PassPct -ge 98 -and $tage -ge 14) { & $stufe 'p=quarantine; t=y (Testmodus, noch keine Durchsetzung).' }
                else {
                    [pscustomobject]@{ Domain = $d.Domain; Stufe = 'Info'; Ort = ''; Kurz = ''; Anchors = @(); Text = "Policy ist p=none (nur beobachten). Für eine strengere Stufe sollten über mindestens 14 Tage mindestens 98 % bestehen - aktuell $($d.PassPct) % über $([int]$tage) Tage."; Anchor = '' }
                }
            }
            'quarantine' {
                if ($test) { if ($d.PassPct -ge 98 -and $tage -ge 14) { & $stufe 't=y entfernen, dann gilt p=quarantine.' } }
                elseif ($d.PassPct -ge 99 -and $tage -ge 14) { & $stufe 'p=reject; t=y. Das wirkt noch wie quarantine und kündigt reject nur an; bleibt alles unauffällig, später t=y entfernen.' }
            }
            'reject' {
                if ($test -and $d.PassPct -ge 99 -and $tage -ge 14) { & $stufe 't=y entfernen, dann gilt p=reject.' }
            }
        }
        # sp gilt für Subdomains ohne eigenen DMARC-Eintrag; fehlt es, gilt p (RFC 7489, 6.3).
        # Unterhalb einer anderen ausgewerteten Domain ist sp wirkungslos.
        $rang = @{ none = 1; quarantine = 2; reject = 3 }
        $istSub = @($Domains | Where-Object { $d.Domain -like "*.$($_.Domain)" }).Count -gt 0
        if (-not $istSub -and $d.SubPolicy -and $rang["$($d.Policy)"] -gt [int]$rang["$($d.SubPolicy)"]) {
            # sp gilt nach RFC 9989 nur für BESTEHENDE Subdomains. Nicht existierende regelt np (eigener Befund unten).
            [pscustomobject]@{ Domain = $d.Domain; Stufe = 'Mittel'; Ort = 'bei dir'; Kurz = "Lücke bei Subdomains: p=$($d.Policy), aber sp=$($d.SubPolicy)"; Anchors = @(); Anchor = ''
                Text = "p=$($d.Policy) gilt nur für $($d.Domain) selbst. Für bestehende Subdomains ohne eigenen DMARC-Eintrag gilt sp=$($d.SubPolicy). Sind die Versandwege deiner Subdomains geprüft: sp aus dem Eintrag entfernen, dann gilt dort ebenfalls p=$($d.Policy)."; Schritt = "DNS-TXT-Eintrag _dmarc.$($d.Domain) bearbeiten und den Teil sp=$($d.SubPolicy) entfernen." }
        }
        # np gilt nach RFC 9989 für NICHT existierende Subdomains. Wirksam ist np, sonst sp, sonst p.
        # Gewarnt wird nach derselben Rang-Regel wie bei sp: wirksames np schwächer als p.
        if (-not $istSub) {
            $npWirk     = if ($d.Np) { $d.Np } elseif ($d.SubPolicy) { $d.SubPolicy } else { $d.Policy }
            $npHerkunft = if ($d.Np) { "np=$($d.Np)" } elseif ($d.SubPolicy) { "np fehlt, erbt sp=$($d.SubPolicy)" } else { "np und sp fehlen, erbt p=$($d.Policy)" }
            if ($rang["$($d.Policy)"] -gt [int]$rang["$npWirk"]) {
                [pscustomobject]@{ Domain = $d.Domain; Stufe = 'Mittel'; Ort = 'bei dir'; Kurz = "Lücke bei erfundenen Subdomains: p=$($d.Policy), aber np wirksam=$npWirk"; Anchors = @(); Anchor = ''
                    Text = "Für nicht existierende Subdomains von $($d.Domain) (erfundene wie rechnung.$($d.Domain)) gilt $npHerkunft. Angreifer fälschen gern solche Namen. Für vollen Schutz np=reject in den DMARC-Eintrag setzen."; Schritt = "DNS-TXT-Eintrag _dmarc.$($d.Domain) bearbeiten und np=reject ergänzen, z.B. v=DMARC1; p=$($d.Policy); np=reject; rua=..." }
            }
        }
        if ($d.Pct -and $d.Pct -ne '100') {
            [pscustomobject]@{ Domain = $d.Domain; Stufe = 'Info'; Ort = ''; Kurz = ''; Anchors = @(); Text = "pct=$($d.Pct) ist nach RFC 9989 historisch und wird ignoriert. Für eine Testphase t=y verwenden, pct aus dem Eintrag entfernen. Empfänger, die noch nach RFC 7489 arbeiten, werten pct gegebenenfalls weiter aus."; Schritt = "DNS-TXT-Eintrag _dmarc.$($d.Domain) bearbeiten: pct=$($d.Pct) entfernen; für eine Testphase stattdessen t=y setzen."; Anchor = '' }
        }
    }
}

function Get-DmarcRuaFinding {
    <#
        Liest _dmarc.<Domain> per DNS und prüft jedes rua-Ziel auf einer fremden Domain nach RFC 9990
        Abschnitt 4: Ohne TXT-Eintrag <Domain>._report._dmarc.<Zielhost>, der mit v=DMARC1 beginnt,
        verwirft der Empfänger das Ziel. Ein Wildcard-Eintrag beim Ziel beantwortet die Abfrage mit.
        "Fremd" ist hier vereinfacht: weder gleiche Domain noch Sub-/Oberdomain (statt Tree Walk).
        -Resolver nur für Tests: Skriptblock mit param($name), gibt die TXT-Zeichenketten zurück.
    #>
    param([string[]]$Domains, [scriptblock]$Resolver)
    if (-not $Resolver) {
        $Resolver = { param($name)
            try { @(Resolve-DnsName -Name $name -Type TXT -DnsOnly -QuickTimeout -ErrorAction Stop | Where-Object Type -eq 'TXT' | ForEach-Object { $_.Strings -join '' }) }
            catch { @() } }
    }
    foreach ($dom in $Domains) {
        $rec = @(& $Resolver "_dmarc.$dom" | Where-Object { $_ -match '^\s*v\s*=\s*DMARC1\s*(;|$)' }) | Select-Object -First 1
        if (-not $rec) { continue }
        $rua = ($rec -split ';' | Where-Object { $_ -match '^\s*rua\s*=' } | Select-Object -First 1)
        if (-not $rua) { continue }
        foreach ($uri in (($rua -replace '^\s*rua\s*=', '') -split ',')) {
            if ($uri.Trim() -notmatch '^mailto:[^@]+@([^!\s]+)') { continue }
            $ziel = $Matches[1].TrimEnd('.').ToLower()
            if (Test-DomainRelated $dom $ziel) { continue }
            $name = "$dom._report._dmarc.$ziel"
            $ok = @(& $Resolver $name | Where-Object { $_ -match '^\s*v\s*=\s*DMARC1\s*(;|$)' }).Count -gt 0
            if (-not $ok) {
                [pscustomobject]@{ Domain = $dom; Stufe = 'Mittel'; Ort = 'bei dir'; Anchor = ''; Anchors = @(); Kurz = "Freigabe für Berichte an $ziel fehlt im DNS"
                    Text = "Deine Berichte gehen an eine fremde Domain ($ziel), und die hat dem nicht zugestimmt. Manche Anbieter schicken deshalb keine Berichte, die Auswertung kann also Lücken haben. Dein Mailversand ist nicht betroffen. Es fehlt der DNS-Eintrag $name (TXT ""v=DMARC1""; RFC 9990, Abschnitt 4), setzen muss ihn $ziel. Geht das nicht, etwa unter onmicrosoft.com, im DMARC-Eintrag (rua) ein Postfach auf der eigenen Domain angeben." }
            }
        }
    }
}

function Test-IpInCidr {
    <# Liegt die Adresse im Netz? IPv4 und IPv6, ohne .NET-8-Typen (läuft auch in Windows PowerShell 5.1). #>
    param([string]$Ip, [string]$Cidr)
    $teil = $Cidr -split '/', 2
    $a = $null; $n = $null
    if (-not [System.Net.IPAddress]::TryParse($Ip, [ref]$a) -or -not [System.Net.IPAddress]::TryParse($teil[0], [ref]$n)) { return $false }
    if ($a.AddressFamily -ne $n.AddressFamily) { return $false }
    $ab = $a.GetAddressBytes(); $nb = $n.GetAddressBytes()
    $bits = if ($teil.Count -eq 2) { [int]$teil[1] } else { $ab.Length * 8 }
    for ($i = 0; $i -lt $ab.Length -and $bits -gt 0; $i++) {
        $m = if ($bits -ge 8) { 0xFF } else { (0xFF -shl (8 - $bits)) -band 0xFF }
        if (($ab[$i] -band $m) -ne ($nb[$i] -band $m)) { return $false }
        $bits -= 8
    }
    return $true
}

function Get-Microsoft365Ranges {
    <#
        Adressbereiche von Exchange Online aus der öffentlichen Liste von Microsoft. Ohne Netz oder
        bei Fehlern leer - dann bleibt es bei der Erkennung über den Rückwärtsnamen.
    #>
    try {
        $url = 'https://endpoints.office.com/endpoints/worldwide?ServiceAreas=Exchange&NoIPv6=false&clientrequestid=' + [guid]::NewGuid()
        $liste = Invoke-RestMethod -Uri $url -TimeoutSec 20 -ErrorAction Stop
        return @($liste | Where-Object { $_.ips } | ForEach-Object { $_.ips } | Sort-Object -Unique)
    } catch {
        Write-Warning "Adressbereiche von Microsoft nicht abrufbar ($($_.Exception.Message)) - Microsoft 365 nur über den Rückwärtsnamen erkannt."
        return @()
    }
}

function Test-Microsoft365Ip {
    param([string]$Ip, [string[]]$Ranges)
    foreach ($c in $Ranges) { if (Test-IpInCidr $Ip $c) { return $true } }
    return $false
}

function Get-ReporterTargets {
    <#
        Empfängerdomains, die zu einem Melder gehören. $null = nicht eingrenzbar, etwa
        "Enterprise Outlook" (Microsoft 365): Das kann jede Domain eines Tenants sein.
    #>
    param([string]$Reporter)
    $o = "$Reporter".Trim().ToLower()
    if ($o -match 'google') { return @('gmail.com', 'googlemail.com') }
    if ($o -match 'outlook\.com') { return @('outlook.com', 'outlook.de', 'hotmail.com', 'hotmail.de', 'live.com', 'live.de', 'msn.com') }
    if ($o -match 'yahoo') { return @('yahoo.com', 'yahoo.de', 'ymail.com', 'aol.com', 'aol.de') }
    if ($o -match '^[a-z0-9-]+(\.[a-z0-9-]+)+$') { return @($o) }
    return $null
}

function Select-TraceCandidates {
    <#
        Message-Trace-Zeilen -> Kandidaten für eine Quelle. Passend = zugestellt und Empfängerdomain
        gleich oder Subdomain eines Ziels. Passende zuerst, dann neueste. Rein, testbar.
    #>
    param([object[]]$Trace, [string[]]$Targets, [int]$Max = 20)
    $out = foreach ($m in @($Trace | Where-Object { $_ })) {
        $rd = ("$($m.RecipientAddress)" -split '@')[-1].ToLower()
        $passt = $false
        foreach ($z in @($Targets | Where-Object { $_ })) { if ($rd -eq $z -or $rd.EndsWith(".$z")) { $passt = $true } }
        # Nie zugestellt = nie beim Melder angekommen, kann also nicht im Report stehen.
        if ("$($m.Status)" -eq 'Failed') { $passt = $false }
        [pscustomobject]@{ Received = $m.Received; Sender = $m.SenderAddress; Recipient = $m.RecipientAddress
                           Subject = $m.Subject; Status = $m.Status; Passt = $passt }
    }
    @($out | Sort-Object @{ Expression = 'Passt'; Descending = $true }, @{ Expression = 'Received'; Descending = $true } | Select-Object -First $Max)
}

function Set-TraceStatus {
    <# Vermerkt an einem Datensatz das Ergebnis des Abgleichs: Gefunden, NichtGefunden oder NichtPruefbar. #>
    param($Row, [string]$Status, [string]$Grund = '', [int]$Treffer = 0)
    $Row | Add-Member -Force -NotePropertyMembers @{ TraceStatus = $Status; TraceGrund = $Grund; TraceTreffer = $Treffer }
}

function Get-TraceCandidates {
    <#
        Je auffälliger Quelle (DMARC fail, nur SPF, DKIM gebrochen) die Mails aus dem Message Trace:
        Absender *@Absenderdomain an allen Tagen, die der Report abdeckt (je Tag eine Abfrage, je Domain
        und Tag nur einmal). Ergebnis: Hashtable Quellen-Id -> @{ Anzahl; Passend; Eingrenzbar; Absender; Mails }.
        Jeder Datensatz bekommt über Set-TraceStatus sein Ergebnis. "NichtGefunden" nur, wenn alle Tage
        vollständig abgefragt sind; der Trace reicht 90 Tage zurück, eine Abfrage liefert höchstens 5000 Zeilen.
    #>
    param([object[]]$Sources, [object[]]$Rows, [int]$MaxAbfragen = 40, [datetime]$Now = (Get-Date).ToUniversalTime())
    $ergebnis = @{}; $cache = @{}; $abfragen = 0; $i = 0; $grenze = $false
    foreach ($s in $Sources) {
        $i++
        Show-Progress -Activity 'Message Trace' -Status ("Quelle {0} von {1}, Abfragen {2}" -f $i, @($Sources).Count, $abfragen) -Current $i -Total @($Sources).Count
        $eigene = @($Rows | Where-Object { $_.Domain -eq $s.Domain -and $_.SourceIp -eq $s.SourceIp -and (Get-DmarcRowFinding $_) -in 'Fail', 'DkimGebrochen', 'NurSpf' })
        if (-not $eigene) { continue }
        $alleZiele = @(); $offen = $false; $alleTage = @()
        foreach ($r in $eigene) {
            $von = if ($r.HeaderFrom) { $r.HeaderFrom } else { $r.Domain }
            $schluessel = @()
            $letzter = if ($r.End -and $r.End -gt $r.Begin) { $r.End.AddSeconds(-1).Date } else { $r.Begin.Date }
            for ($t = $r.Begin.Date; $t -le $letzter -and $schluessel.Count -le $MaxAbfragen; $t = $t.AddDays(1)) {
                $key = "$von|$($t.ToString('yyyy-MM-dd'))"; $schluessel += $key
                if ($cache.ContainsKey($key)) { continue }
                $start = [datetime]::SpecifyKind($t, [DateTimeKind]::Utc)
                if ($start -lt $Now.AddDays(-90)) { $cache[$key] = @{ Mails = @(); Grund = 'älter als 90 Tage, so weit reicht der Message Trace nicht zurück' }; continue }
                if ($abfragen -ge $MaxAbfragen) {
                    if (-not $grenze) { $grenze = $true; Write-Warning "Message Trace: höchstens $MaxAbfragen Abfragen je Lauf, weitere Tage ausgelassen." }
                    $cache[$key] = @{ Mails = @(); Grund = "Grenze von $MaxAbfragen Abfragen je Lauf erreicht" }; continue
                }
                $abfragen++
                try {
                    $m = @(Get-MessageTraceV2 -SenderAddress "*@$von" -StartDate $start -EndDate $start.AddDays(1) -ResultSize 5000 -ErrorAction Stop)
                    $cache[$key] = @{ Mails = $m; Grund = $(if ($m.Count -ge 5000) { 'an dem Tag mehr als 5000 Mails, die Abfrage ist unvollständig' } else { '' }) }
                } catch {
                    Write-Warning "Message Trace für $von am $($t.ToString('dd.MM.yyyy')) gescheitert: $($_.Exception.Message)"
                    $cache[$key] = @{ Mails = @(); Grund = 'die Abfrage ist gescheitert' }
                }
            }
            $alleTage += $schluessel

            $ziele = @(if ($r.EnvelopeTo) { $r.EnvelopeTo } else { Get-ReporterTargets $r.Reporter }) | Where-Object { $_ }
            if (-not $ziele) { $offen = $true; Set-TraceStatus $r 'NichtPruefbar' "$($r.Reporter) nennt keine Empfängerdomain"; continue }
            $alleZiele += $ziele
            # Mails an die eigene Domain stehen auch dann im Trace, wenn ein Fremder sie geschickt hat.
            $fremd = @($ziele | Where-Object { -not (Test-DomainRelated $_ $r.Domain) })
            if (-not $fremd) { Set-TraceStatus $r 'NichtPruefbar' 'Empfänger ist die eigene Domain, dort stehen auch eingehende Fälschungen im Trace'; continue }
            $mails = @($schluessel | ForEach-Object { $cache[$_].Mails })
            $treffer = @(Select-TraceCandidates -Trace $mails -Targets $fremd -Max ([int]::MaxValue) | Where-Object Passt).Count
            $grund = @($schluessel | ForEach-Object { $cache[$_].Grund } | Where-Object { $_ } | Select-Object -Unique) -join '; '
            if ($treffer) { Set-TraceStatus $r 'Gefunden' '' $treffer }
            elseif ($grund) { Set-TraceStatus $r 'NichtPruefbar' $grund }
            else { Set-TraceStatus $r 'NichtGefunden' }
        }
        $trace = @($alleTage | Sort-Object -Unique | ForEach-Object { $cache[$_].Mails })
        $alleZiele = @($alleZiele | Sort-Object -Unique)
        $kand = @(Select-TraceCandidates -Trace $trace -Targets $alleZiele)
        $ergebnis[$s.Id] = [pscustomobject]@{ Anzahl = $trace.Count; Passend = @($kand | Where-Object Passt).Count
                                               Eingrenzbar = ($alleZiele.Count -gt 0 -and -not $offen); Mails = $kand
                                               Absender = @($eigene | ForEach-Object { if ($_.HeaderFrom) { $_.HeaderFrom } else { $_.Domain } } | Sort-Object -Unique) }
    }
    Show-Progress -Activity 'Message Trace' -Completed
    return $ergebnis
}

function Get-TraceVerdict {
    <# Datensätze einer Ursache -> je vorkommendem Ergebnis des Abgleichs Titel und Erklärung. Ohne Abgleich leer. #>
    param([object[]]$Rows)
    $mit = @($Rows | Where-Object { $_ -and $_.TraceStatus })
    foreach ($st in 'Gefunden', 'NichtGefunden', 'NichtPruefbar') {
        $g = @($mit | Where-Object TraceStatus -eq $st)
        if (-not $g) { continue }
        $n = [int](($g | Measure-Object Count -Sum).Sum)
        $n = if ($n -eq 1) { '1 gemeldete Mail' } else { "$n gemeldete Mails" }
        switch ($st) {
            'Gefunden' { [pscustomobject]@{ Status = $st; Titel = "Passende Mail im eigenen Message Trace ($n)"
                Text = 'An den gemeldeten Tagen steht dort mindestens eine passende Mail: Absender deiner Domain, Empfänger beim Melder. Das spricht dafür, dass die Mails aus deiner Organisation kamen.' } }
            'NichtGefunden' { [pscustomobject]@{ Status = $st; Titel = "Nicht im eigenen Message Trace gefunden ($n)"
                Text = 'Das ist kein Beweis für eine Fälschung. Die Mails können auch über einen Dienst gegangen sein, der nicht durch deinen Tenant läuft (Newsletter, Webserver, eigener Mailserver), oder unterwegs weitergeleitet worden sein.' } }
            'NichtPruefbar' { [pscustomobject]@{ Status = $st; Titel = "Im Message Trace nicht prüfbar ($n)"
                Text = "Grund: $(@($g.TraceGrund | Sort-Object -Unique) -join '; ')." } }
        }
    }
}

function Connect-MessageTrace {
    <# Bestehende Verbindung nutzen, sonst ExchangeOnlineManagement laden und anmelden. $false = nicht möglich. #>
    if (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue) {
        try { if (Get-ConnectionInformation -ErrorAction Stop | Where-Object State -eq 'Connected') { return $true } } catch { }
    }
    # Get-MessageTraceV2 gibt es laut Microsoft ab Modulversion 3.7.0.
    try {
        $null = Install-ToolModule -Name ExchangeOnlineManagement -MinimumVersion 3.7.0
        Import-Module ExchangeOnlineManagement -MinimumVersion 3.7.0 -ErrorAction Stop
        Connect-ExchangeOnline -ShowBanner:$false -ErrorAction Stop
    } catch {
        Write-Warning "Der Bericht entsteht ohne Message Trace. Exchange Online ist nicht erreichbar: $($_.Exception.Message)"
        return $false
    }
    if (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue) { return $true }
    Write-Warning ('Der Bericht entsteht ohne Message Trace. Angemeldet, aber Get-MessageTraceV2 fehlt: ' +
                   'Dem Konto fehlt das Leserecht auf den Message Trace, oder das Modul ist zu alt (Update-Module ExchangeOnlineManagement).')
    return $false
}

#endregion

#region ------------------------------------------------------------ Darstellung

function New-DmarcHtmlReport {
    param([object[]]$Domains, [object[]]$Sources, [object[]]$Recommendations, [object[]]$Rows, [string]$Title, [string]$Origin,
          [hashtable]$Trace = @{})
    $e = { param($v) [System.Net.WebUtility]::HtmlEncode("$v") }
    $brk = { param($v) ([System.Net.WebUtility]::HtmlEncode("$v")) -replace '([.:])', '$1<wbr>' }
    $sb = New-Object System.Text.StringBuilder
    $fmtDate = { param($d) if ($d) { $d.ToString('dd.MM.yyyy') } else { '' } }

    [void]$sb.Append(@"
<!doctype html><html lang="de"><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1">
<title>$(& $e $Title)</title><style>
:root{--bg:#fff;--fg:#1f2328;--mut:#59636e;--line:#d1d9e0;--ok:#1a7f37;--bad:#cf222e;--warn:#9a6700;--card:#f6f8fa;--hl:#fff8c5}
@media (prefers-color-scheme:dark){:root{--bg:#0d1117;--fg:#e6edf3;--mut:#9198a1;--line:#3d444d;--ok:#3fb950;--bad:#f85149;--warn:#d29922;--card:#151b23;--hl:#2e2a14}}
tr.hl td{background:var(--hl)}tr.det td{border-bottom:1px solid var(--line);padding-top:0}tr.det details{margin:2px 0;box-sizing:border-box;max-width:min(100%,calc(100vw - 56px));position:sticky;left:0}tr.det li,tr.det p{white-space:normal;overflow-wrap:anywhere}tr:target td{outline:2px solid var(--warn)}a{color:inherit}
details{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:8px 14px;margin:14px 0}summary{cursor:pointer;font-weight:600}
.fazit{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:10px 14px;margin:8px 0}.fazit ul{margin:2px 0 6px;padding-left:20px}
.schritt{margin:5px 0;padding:5px 9px;border-left:3px solid #4a90d9;background:rgba(74,144,217,.10);border-radius:4px}
details li{margin:3px 0}.trace{margin-top:4px}.small{font-size:12px}
body{background:var(--bg);color:var(--fg);font:14px/1.45 system-ui,Segoe UI,sans-serif;margin:0;padding:16px;max-width:1200px;margin:auto}
h1{font-size:22px;margin:0 0 4px}h2{font-size:17px;margin:28px 0 8px;border-bottom:1px solid var(--line);padding-bottom:4px}
.mut{color:var(--mut)}table{border-collapse:collapse;width:100%;margin:6px 0}th,td{text-align:left;padding:5px 6px;border-bottom:1px solid var(--line);vertical-align:top}
th{font-weight:600;color:var(--mut)}td.n{text-align:right;font-variant-numeric:tabular-nums}.wrap{overflow-x:auto}
.ok{color:var(--ok)}.bad{color:var(--bad)}.warn{color:var(--warn)}
.cards{display:flex;flex-wrap:wrap;gap:10px}.card{background:var(--card);border:1px solid var(--line);border-radius:8px;padding:10px 14px;min-width:150px}
.card b{display:block;font-size:20px}.tag{font-size:12px;padding:1px 6px;border-radius:10px;border:1px solid var(--line)}
.verlauf{box-sizing:border-box;padding-right:28px;margin-top:14px;font-size:10px;line-height:12px;color:var(--mut);break-inside:avoid}.balken{position:relative;height:140px;border-top:1px dashed var(--line);border-bottom:1px solid var(--line)}
.balken svg{display:block;width:100%;height:140px}.balken span{position:absolute;right:100%;margin-right:4px;transform:translateY(-50%)}.tage{position:relative;height:18px}.tage span{position:absolute;top:4px;transform:translateX(-50%);white-space:nowrap}
td.dkim{overflow-wrap:anywhere;min-width:8em}td.auff{min-width:7em}td.wo{min-width:5.5em}td.dom{min-width:6em}td.dom,td.hin{overflow-wrap:anywhere}details.q{margin:4px 0;padding:2px 10px}details.q summary{font-weight:400;font-size:12px}
@media (max-width:1100px){table{font-size:13px}th,td{padding:4px 5px}}@media (max-width:700px){body{padding:10px}}
</style></head><body>
<h1>$(& $e $Title)</h1><div class="mut">Quelle: $(& $e $Origin) · erstellt $(Get-Date -Format 'dd.MM.yyyy HH:mm') · DmarcReportAnalyzer $script:Version</div>
"@)

    # Fazit: je Domain, was zu tun ist und was nicht - offen und vor allen Zahlen.
    [void]$sb.Append('<h2>Fazit</h2>')
    foreach ($d in $Domains) {
        $durch = $d.Count - $d.Pass; $hart = [int]$d.Quarantined + [int]$d.Rejected
        $mit = @($Recommendations | Where-Object { $_ -and $_.Domain -eq $d.Domain -and $_.Kurz })
        $offen = @($mit | Where-Object Stufe -ne 'Info')
        $satz = if ($durch) { "$durch von $(Format-MailCount $d.Count) nicht bestanden$(if ($hart) { ", $hart in Quarantäne oder abgewiesen" })." }
                elseif ($d.Count -eq 1) { 'Die eine gemeldete Mail hat DMARC bestanden.' } else { "Alle $($d.Count) gemeldeten Mails haben DMARC bestanden." }
        # Ein-Satz-Einordnung fuer Eilige, vor der Aufschlüsselung.
        $gesamt = if (-not $offen) { ' Insgesamt: Die Domain ist sauber aufgestellt.' }
                  else {
                    $zustand = if ($d.PassPct -ge 98) { 'steht im Großen sauber' } elseif ($d.PassPct -ge 90) { 'ist überwiegend in Ordnung' } else { 'hat erkennbaren Handlungsbedarf' }
                    $nb = @($offen | Where-Object Ort -eq 'bei dir').Count; $nk = @($offen | Where-Object Ort -ne 'bei dir').Count
                    $punkte = @(); if ($nb) { $punkte += "$nb bei dir" }; if ($nk) { $punkte += "$nk zu klären" }
                    " Insgesamt: Die Domain $zustand - $($punkte -join ', ') (siehe unten)." }
        [void]$sb.Append("<div class='fazit'><b>$(& $e $d.Domain)</b> $(& $e $satz)$(& $e $gesamt)")
        $teile = @(
            @{ Titel = 'Bei dir zu tun'; Klasse = 'warn'; Liste = @($offen | Where-Object Ort -eq 'bei dir') }
            @{ Titel = 'Zu klären'; Klasse = 'warn'; Liste = @($offen | Where-Object Ort -ne 'bei dir') }
            @{ Titel = 'Nichts zu tun'; Klasse = 'mut'; Liste = @($mit | Where-Object Stufe -eq 'Info') })
        if (-not $offen) { [void]$sb.Append("<div class='ok'>Für dich ist nichts zu tun.</div>") }
        foreach ($t in $teile) {
            if ($t.Liste.Count) { [void]$sb.Append("<div class='$($t.Klasse)'>$($t.Titel):</div><ul>$(-join @($t.Liste | ForEach-Object { "<li>$(& $e $_.Kurz)</li>" }))</ul>") }
        }
        [void]$sb.Append('</div>')
    }

    [void]$sb.Append(@'
<details><summary>So liest du den Bericht</summary><ul>
<li><b>Woher die Zahlen kommen:</b> Empfänger wie Microsoft oder Google schicken täglich eine Zusammenfassung: welche IP-Adresse wie viele Mails mit deiner Domain im Absender geschickt hat und ob sie die Prüfungen bestanden. Betreff, Inhalt und Empfängeradresse stehen nicht drin, höchstens die Domain des Empfängers. Nicht jeder Empfänger schickt Reports - die Zahlen sind eine Stichprobe, keine Gesamtmenge.</li>
<li><b>DMARC-Pass</b> heißt: SPF <i>oder</i> DKIM hat bestanden <i>und</i> passt zur Absenderdomain (in den Berichten &bdquo;aligned&ldquo;). Damit ist bestätigt, dass die Mail wirklich von dir kommt.</li>
<li><b>DKIM ist das Wichtigere:</b> Die Signatur übersteht Weiterleitungen, SPF nicht. Ziel ist, dass bei jeder eigenen Quelle DKIM passt. Eine Mail, die nur über SPF besteht, fällt nach einer Weiterleitung durch. Umgekehrt ist es normal, wenn bei weitergeleiteten Mails nur DKIM passt.</li>
<li><b>Spalte &bdquo;Wo&ldquo;:</b> <i>bei dir</i> - auf deiner Seite zu beheben; <i>beim Empfänger</i> - das Muster in den Daten spricht für eine Ursache dort; <i>unklar</i> - aus den Berichten nicht zu entscheiden. Das ist eine Einschätzung, kein Beweis.</li>
<li><b>Spalte &bdquo;Auffällig&ldquo;</b> (gelb hinterlegte Zeilen): <i>kein DKIM, nur SPF</i> - der Versandweg signiert nicht; <i>DKIM gebrochen, nur SPF</i> - signiert, aber die Mail wurde danach verändert, bei dir oder beim Empfänger; <i>gültig signiert, alte Signatur ungültig</i> - DMARC besteht, nichts zu tun; <i>Weiterleitung</i> - jemand hat deine Mail weitergeleitet, kein fremder Absender; <i>DMARC fail</i> - nicht bestanden: fremder Dienst, vergessener eigener Dienst oder Missbrauch.</li>
<li><b>Spalte &bdquo;DKIM-Ergebnis&ldquo;:</b> je Zeile eine Kombination, wie sie in den Datensätzen vorkam (Signaturdomain=Ergebnis). Trug eine Mail mehrere Signaturen, sind sie mit &bdquo;+&ldquo; verbunden.</li>
<li><b>Übersicht je Domain:</b> &bdquo;ausgewertet&ldquo; ist die Zahl der gemeldeten Mails; wie viele davon tatsächlich in Quarantäne kamen oder abgewiesen wurden, steht darunter. Die Policy ist nur die veröffentlichte Regel.</li>
<li><b>Einzelheiten</b> unter einer auffälligen Quelle: je Datensatz Tag, Melder, Anzahl, Empfängerdomain (falls gemeldet), SPF, DKIM mit Selektor, Return-Path und Grund (etwa <i>forwarded</i>). Mit <code>-MessageTrace</code> stehen darunter die passenden Mails aus dem Message Trace des eigenen Tenants, und jede Empfehlung sagt, ob die Mails dort zu finden waren.</li>
<li><b>Empfehlungen</b> fassen zusammen, was dieselbe Ursache hat, nennen die Tage und verlinken die betroffenen Quellen. Alle Einzeldatensätze (je Report und Tag) stehen in der CSV daneben, mit derselben Spalte &bdquo;Auffaellig&ldquo;.</li>
<li><b>Begriffe:</b> <i>Selektor</i> - Name des Schlüssels, mit dem signiert wurde; <i>Return-Path</i> - technische Absenderadresse, an die Fehlermeldungen gehen und die SPF prüft; <i>rua</i> - Adresse im DMARC-Eintrag, an die die Berichte gehen; <i>Message Trace</i> - Nachrichtenverfolgung in Exchange Online.</li>
<li><b>Policy-Stufen:</b> p=none beobachtet nur, p=quarantine schickt Fehlschläge in den Junk-Ordner, p=reject weist sie ab. Eine Stufe weiter erst, wenn über mindestens 14 Tage nahezu alles besteht und keine Mail mehr allein an SPF hängt.</li>
<li><b>Wie oft:</b> wöchentlich, solange du an der Policy drehst; sonst monatlich und nach jeder Änderung am Mailfluss (Connector, Gateway, neuer Versanddienst).</li>
</ul></details>
'@)

    [void]$sb.Append('<h2>Übersicht je Domain</h2><div class="cards">')
    # r=relaxed (Standard, erlaubt Subdomains), s=strict (verlangt exakt dieselbe Domain). Fehlt der Wert, gilt relaxed.
    $align = { param($v) if ("$v" -eq 's') { 'strict (streng)' } else { 'relaxed (locker)' } }
    foreach ($d in $Domains) {
        # Menge und Policy getrennt, sonst liest sich "40 Mails · p=quarantine" wie "40 Mails in Quarantäne".
        $hart = [int]$d.Quarantined + [int]$d.Rejected
        # Rot nur, wenn wirklich Mail abgewiesen/quarantänt wurde ODER der Pass-Anteil sehr niedrig ist;
        # sonst (z.B. nur Weiterleitungen, nichts hart abgewiesen) gelb statt alarmierendem Rot.
        $cls = if ($d.PassPct -ge 98) { 'ok' } elseif ($d.PassPct -ge 90) { 'warn' } elseif ($hart -gt 0 -or $d.PassPct -lt 70) { 'bad' } else { 'warn' }
        $hartCls = if ($hart -gt 0) { 'bad' } else { 'mut' }
        [void]$sb.Append("<div class='card'><span class='mut'>$(& $e $d.Domain)</span><b class='$cls'>$($d.PassPct) % Pass</b>$(Format-MailCount $d.Count) ausgewertet<br><span class='$hartCls'>davon $hart in Quarantäne/abgewiesen</span><br>Policy: p=$(& $e $d.Policy)$(if ($d.SubPolicy -and $d.SubPolicy -ne $d.Policy) { "; sp=$(& $e $d.SubPolicy)" })$(if ($d.Testing -eq 'y') { "; t=y (Test)" })$(if ($d.Np) { "; np=$(& $e $d.Np)" })$(if ($d.Pct -and $d.Pct -ne '100') { ", pct=$(& $e $d.Pct) (historisch)" })<br><span class='mut'>$(& $fmtDate $d.From) – $(& $fmtDate $d.To) · $($d.Reports) Report$(if ($d.Reports -ne 1) { 's' }) · $($d.Sources) Quelle$(if ($d.Sources -ne 1) { 'n' })</span><br><span class='mut'>Berichtet von: $(& $e $d.Reporters)</span><details class='tech'><summary>Technische Details</summary><span class='mut small'>Ausrichtung (Alignment): DKIM $(& $align $d.Adkim), SPF $(& $align $d.Aspf). Strict verlangt exakt dieselbe Domain, relaxed erlaubt Subdomains.<br>Veröffentlichte Richtlinie: p=$(& $e $d.Policy)$(if ($d.SubPolicy) { "; sp=$(& $e $d.SubPolicy)" })$(if ($d.Np) { "; np=$(& $e $d.Np)" })$(if ($d.Testing -eq 'y') { '; t=y' })$(if ($d.Pct) { "; pct=$(& $e $d.Pct)" }).</span></details></div>")
    }
    [void]$sb.Append('</div>')

    [void]$sb.Append('<h2>Empfehlungen</h2>')
    if (-not $Recommendations) { [void]$sb.Append('<p class="ok">Keine Auffälligkeiten.</p>') }
    else {
        [void]$sb.Append('<div class="wrap"><table><tr><th>Stufe</th><th>Domain</th><th>Wo</th><th>Hinweis</th></tr>')
        foreach ($r in ($Recommendations | Sort-Object @{ Expression = { @{ Hoch = 0; Mittel = 1; Info = 2 }[$_.Stufe] } }, Domain)) {
            $cls = @{ Hoch = 'bad'; Mittel = 'warn'; Info = 'mut' }[$r.Stufe]
            $a = @($r.Anchors | Where-Object { $_ })
            $link = if ($a.Count -eq 1) { " <a class='small' href='#$(& $e $a[0])'>&rarr; Zeile</a>" }
                    elseif ($a.Count) { $ip = @{}; foreach ($q in $Sources) { $ip[$q.Id] = $q.SourceIp }
                        "<details class='q'><summary>$($a.Count) Quellen</summary>$(@($a | ForEach-Object { "<a class='small' href='#$(& $e $_)'>$(& $brk $ip[$_])</a>" }) -join '<br>')</details>" } else { '' }
            $abgleich = -join @(Get-TraceVerdict $r.Rows | ForEach-Object { "<div class='small trace'><b>$(& $e $_.Titel):</b> $(& $e $_.Text)</div>" })
            # Ist abgeglichen, beantwortet das Ergebnis darunter die Frage nach der Mail.
            $text = if ($abgleich) { $r.Text -replace ' Prüfen: Ging an diesem Tag eine Mail dorthin \(-MessageTrace\)\?', '' } else { $r.Text }
            $schrittBox = if ($r.Schritt) { "<div class='schritt small'><b>Nächster Schritt:</b> $(& $e $r.Schritt)</div>" } else { '' }
            [void]$sb.Append("<tr><td class='$cls'>$(& $e $r.Stufe)</td><td class='dom'>$(& $e $r.Domain)</td><td class='wo'>$(& $e $r.Ort)</td><td class='hin'>$(& $e $text)$link$schrittBox$abgleich</td></tr>")
        }
        [void]$sb.Append('</table></div>')
    }

    # Tagesverlauf: Mails je Tag (Report-Beginn), Pass grün, Fail rot. Inline-SVG, keine Bibliothek.
    $daily = @($Rows | Group-Object { $_.Begin.ToString('yyyy-MM-dd') } | Sort-Object Name | ForEach-Object {
        [pscustomobject]@{ Day = $_.Name
            Pass = (($_.Group | Where-Object DmarcPass | Measure-Object Count -Sum).Sum) + 0
            Fail = (($_.Group | Where-Object { -not $_.DmarcPass } | Measure-Object Count -Sum).Sum) + 0 }
    })
    if ($daily.Count -gt 0) {
        # Durchgehende Zeitachse: Tage ohne Report bleiben als Lücke sichtbar, statt zu verschwinden.
        $byDay = @{}; foreach ($d in $daily) { $byDay[$d.Day] = $d }
        $first = [datetime]::ParseExact($daily[0].Day, 'yyyy-MM-dd', $null); $last = [datetime]::ParseExact($daily[-1].Day, 'yyyy-MM-dd', $null)
        $span = @(for ($t = $first; $t -le $last; $t = $t.AddDays(1)) { $t })
        $max = ($daily | ForEach-Object { $_.Pass + $_.Fail } | Measure-Object -Maximum).Maximum
        if (-not $max) { $max = 1 }
        # Die Balken liegen in einem SVG ohne feste Breite: Es dehnt sich auf die Seite, höchstens 22 px je Tag.
        # Zahlen und Datum stehen als HTML daneben, sonst würden sie mit den Balken gestaucht.
        $n = $span.Count; $pitch = 22; $h = 140
        $left = [math]::Max(34, "$max".Length * 6 + 10)
        # Höchstens acht Beschriftungen, das reicht auch bei 600 px; bei wenigen Tagen jede zweite.
        $step = [math]::Max(2, [math]::Ceiling($n / 8))
        $format = if ($n -gt 180) { 'dd.MM.yy' } else { 'dd.MM.' }
        # Bei vielen Tagen ohne Lücke zwischen den Balken, sie wäre schmaler als ein Bildpunkt.
        $bx, $bw = if ($n -gt 120) { 0, 22 } else { 3, 16 }
        [void]$sb.Append("<h2>Verlauf je Tag</h2><div class='verlauf' style='max-width:$($left + $n * $pitch + 28)px;padding-left:${left}px'><div class='balken'><span style='top:0'>$max</span><span style='top:100%'>0</span>")
        [void]$sb.Append("<svg viewBox='0 0 $($n * $pitch) $h' preserveAspectRatio='none' role='img' aria-label='Mails je Tag'>")
        $marken = New-Object System.Text.StringBuilder
        $i = 0
        foreach ($t in $span) {
            $key = $t.ToString('yyyy-MM-dd'); $label = $t.ToString($format)
            $x = $i * $pitch + $bx
            $day = $byDay[$key]
            if ($day) {
                $hp = [math]::Round($h * $day.Pass / $max); $hf = [math]::Round($h * $day.Fail / $max)
                [void]$sb.Append("<rect x='$x' y='$($h - $hp - $hf)' width='$bw' height='$hf' fill='var(--bad)'><title>$label $($day.Fail) Fail</title></rect>")
                [void]$sb.Append("<rect x='$x' y='$($h - $hp)' width='$bw' height='$hp' fill='var(--ok)'><title>$label $($day.Pass) Pass</title></rect>")
            } else {
                [void]$sb.Append("<rect class='leer' x='$x' y='$($h - 3)' width='$bw' height='3' fill='var(--line)'><title>$label kein Report</title></rect>")
            }
            if ($i % $step -eq 0) { [void]$marken.Append("<span style='left:$([math]::Round(100 * ($i + 0.5) / $n, 2))%'>$label</span>") }
            $i++
        }
        [void]$sb.Append("</svg></div><div class='tage'>$marken</div></div><div class='mut'><span class='ok'>■</span> DMARC-Pass &nbsp; <span class='bad'>■</span> DMARC-Fail &nbsp; <span style='color:var(--line)'>▬</span> Tag ohne Report</div>")
        [void]$sb.Append("<div class='mut small'>$($first.ToString('dd.MM.yyyy')) bis $($last.ToString('dd.MM.yyyy')). Höhe: Mails je Tag nach Beginn des Report-Zeitraums, alle Domains zusammen; die gestrichelte Linie ist der höchste Tag ($max Mails).</div>")
    }

    [void]$sb.Append('<h2>Quellen</h2><p class="mut small">&bdquo;Passt&ldquo; heißt: Prüfung bestanden, und die geprüfte Domain gehört zum Absender. Für DMARC genügt eins von beiden, DKIM oder SPF.</p><div class="wrap"><table><tr><th>Domain</th><th>Quelle</th><th>Dienst</th><th>Auffällig</th><th>Zeitraum</th><th class="n">Mails</th><th class="n">DMARC-Pass</th><th class="n">DKIM passt</th><th class="n">SPF passt</th><th class="n">Quarantäne/<wbr>Reject</th><th>DKIM-Ergebnis</th><th>Berichtet von</th></tr>')
    foreach ($s in $Sources) {
        $pct = if ($s.Count) { [math]::Round(100.0 * $s.DmarcPass / $s.Count) } else { 0 }
        $cls = if ($pct -ge 98) { 'ok' } elseif ($pct -ge 50) { 'warn' } else { 'bad' }
        # Hostnamen und IPv6 dürfen nach Punkt/Doppelpunkt umbrechen - sonst schiebt ein langer
        # Rückwärtsname (mail-...protection.outlook.com) die Tabelle über den Rand.
        $src = if ($s.Ptr) { "$(& $brk $s.SourceIp)<br><span class='mut'>$(& $brk $s.Ptr)</span>" } else { & $brk $s.SourceIp }
        $zeit = if ($s.FirstDay) { $a = $s.FirstDay.ToString('dd.MM.'); $b = $s.LastDay.ToString('dd.MM.'); if ($a -eq $b) { $a } else { "$a – $b" } } else { '' }
        $auff = @(); $hl = $false
        foreach ($k in 'Fail', 'DkimGebrochen', 'NurSpf', 'Weiterleitung', 'ZweitSignatur') {
            if (-not ($s.Findings -and $s.Findings[$k])) { continue }
            $tcls = if ($k -eq 'Fail') { 'bad' } elseif ($k -in 'DkimGebrochen', 'NurSpf') { 'warn' } else { 'mut' }
            if ($k -in 'Fail', 'DkimGebrochen', 'NurSpf') { $hl = $true }
            $auff += "<span class='$tcls'>$(& $e (Get-FindingLabel $k)): $($s.Findings[$k])</span><br><span class='mut small'>$(& $e (Format-DayList $s.FindingDays[$k]))</span>"
        }
        $trc = if ($hl) { " class='hl'" } else { '' }
        $dkimCls = if ($s.DkimAligned -lt $s.Count -and "$($s.Service)" -notlike 'Weiterleitung*') { 'n warn' } else { 'n' }
        # DKIM: eine Zeile je vorgekommener Kombination, mehrere Signaturen derselben Mail mit "+".
        $dkimHtml = (@("$($s.DkimResults)" -split ' \| ' | ForEach-Object { & $e (($_ -split ';\s*') -join ' + ') }) -join '<br>')
        [void]$sb.Append("<tr id='$(& $e $s.Id)'$trc><td>$(& $brk $s.Domain)</td><td>$src</td><td>$(& $e $s.Service)</td><td class='auff'>$($auff -join '<br>')</td><td>$zeit</td><td class='n'>$($s.Count)</td><td class='n $cls'>$pct %</td><td class='$dkimCls'>$($s.DkimAligned)</td><td class='n'>$($s.SpfAligned)</td><td class='n'>$($s.Quarantined + $s.Rejected)</td><td class='small dkim'>$dkimHtml</td><td>$(& $brk $s.Reporters)</td></tr>")
        # Einzelheiten: die auffälligen Datensätze dieser Quelle - wann, wer meldet, wohin, wie.
        $det = @($Rows | Where-Object { $_.Domain -eq $s.Domain -and $_.SourceIp -eq $s.SourceIp -and (Get-DmarcRowFinding $_) } | Sort-Object Begin -Descending)
        if ($det.Count) {
            [void]$sb.Append("<tr class='det'><td colspan='12'><details><summary>Einzelheiten ($($det.Count) $(if ($det.Count -eq 1) { 'Datensatz' } else { 'Datensätze' }))</summary><ul class='small'>")
            foreach ($r in ($det | Select-Object -First 50)) {
                $teile = @($r.Begin.ToString('dd.MM.yyyy'), $r.Reporter, "$($r.Count) Mails", (Get-FindingLabel (Get-DmarcRowFinding $r)))
                $teile += $(if ($r.EnvelopeTo) { "an $($r.EnvelopeTo)" } else { 'Empfängerdomain nicht gemeldet' })
                $teile += "SPF $($r.SpfAuth)"
                # Mehrere Signaturen wie in der Tabelle mit "+" (in der CSV bleibt "; ").
                $teile += $(if ($r.DkimAuth) { "DKIM $(($r.DkimAuth -split '\s*;\s*') -join ' + ')" } else { 'DKIM: keine Signatur' })
                if ($r.DkimSelector) { $teile += "Selektor $(($r.DkimSelector -split '\s*;\s*') -join ' + ')" }
                if ($r.EnvelopeFrom) { $teile += "Return-Path $($r.EnvelopeFrom)" }
                if ($r.Disposition -and $r.Disposition -ne 'none') { $teile += $r.Disposition }
                if ($r.Reason) { $teile += "Grund $($r.Reason)" }
                [void]$sb.Append("<li>$(& $e ($teile -join ' · '))</li>")
            }
            [void]$sb.Append('</ul>')
            $tr = $Trace[$s.Id]
            if ($tr) {
                $wie = if ($tr.Eingrenzbar) { "davon $($tr.Passend) an Empfänger, die zum Melder passen$(if ($tr.Passend) { ' (oben)' })" } else { 'der Melder lässt sich keiner Empfängerdomain zuordnen' }
                [void]$sb.Append("<p class='mut small'>Message Trace an diesen Tagen: $($tr.Anzahl) Mails von @$(& $e ($tr.Absender -join ', @')), $(& $e $wie). Kandidaten, kein Nachweis - der Report nennt keine einzelne Mail.</p>")
                if ($tr.Mails) {
                    [void]$sb.Append('<ul class="small">')
                    foreach ($m in $tr.Mails) {
                        $mc = if ($m.Passt) { '' } else { " class='mut'" }
                        $wann = if ($m.Received) { ([datetime]$m.Received).ToString('dd.MM.yyyy HH:mm') + ' UTC' } else { '' }
                        [void]$sb.Append("<li$mc>$(& $e "$wann · $($m.Sender) → $($m.Recipient) · Betreff: $($m.Subject) · $($m.Status)")</li>")
                    }
                    [void]$sb.Append('</ul>')
                }
            }
            [void]$sb.Append('</details></td></tr>')
        }
    }
    [void]$sb.Append('</table></div>')
    [void]$sb.Append("<p class='mut'>Alle Einzeldatensätze stehen in der CSV daneben.</p></body></html>")
    return $sb.ToString()
}

#endregion

#region ------------------------------------------------------------ Graph

$script:GraphClientId = '14d82eec-204b-4c2f-b7e8-296a70dab67e'   # Microsoft Graph Command Line Tools

function Get-GraphAccessToken {
    <# Einziger Weg zum Token: vorhandenes Token, sonst Browser (Standard), sonst Gerätecode. #>
    param([string]$Scope, [string]$Tenant = 'organizations', [string]$AccessToken, [switch]$UseDeviceCode)
    if ($AccessToken) { return $AccessToken }
    if ($UseDeviceCode) { return Get-GraphTokenDeviceCode -Scope $Scope -Tenant $Tenant }
    Get-GraphTokenBrowser -Scope $Scope -Tenant $Tenant
}

function ConvertTo-Base64Url {
    param([byte[]]$Bytes)
    [Convert]::ToBase64String($Bytes).TrimEnd('=').Replace('+', '-').Replace('/', '_')
}

function New-PkceVerifier {
    <# 32 Zufallsbytes -> 43 Zeichen base64url (RFC 7636, 4.1). #>
    $b = New-Object byte[] 32
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($b) } finally { $rng.Dispose() }
    ConvertTo-Base64Url $b
}

function Get-PkceChallenge {
    <# S256: base64url(SHA256(ASCII(verifier))) (RFC 7636, 4.2). #>
    param([Parameter(Mandatory)][string]$Verifier)
    $sha = [Security.Cryptography.SHA256]::Create()
    try { ConvertTo-Base64Url $sha.ComputeHash([Text.Encoding]::ASCII.GetBytes($Verifier)) } finally { $sha.Dispose() }
}

function ConvertFrom-AuthRedirect {
    <#
        Wertet die erste Zeile der HTTP-Anfrage aus, mit der der Browser nach der Anmeldung auf den
        lokalen Port zurückkommt. Liefert den Code; $null für fremde Anfragen (favicon, leere
        Vorab-Verbindungen), die einfach übergangen werden. Fehler und falscher state werfen.
    #>
    param([string]$RequestLine, [Parameter(Mandatory)][string]$ExpectedState)
    if ($RequestLine -notmatch '^GET\s+/?\?(\S*)\s') { return $null }
    $q = @{}
    foreach ($pair in ($Matches[1] -split '&')) {
        if (-not $pair) { continue }
        $k, $v = $pair -split '=', 2
        $q[[uri]::UnescapeDataString($k.Replace('+', ' '))] = [uri]::UnescapeDataString("$v".Replace('+', ' '))
    }
    if (-not ($q.ContainsKey('code') -or $q.ContainsKey('error'))) { return $null }
    if ($q['state'] -ne $ExpectedState) { throw 'Anmeldung verworfen: Die Antwort an den lokalen Port gehört nicht zu dieser Anmeldung (state passt nicht).' }
    if ($q['error']) {
        $txt = if ($q['error'] -eq 'access_denied') { 'Anmeldung abgelehnt oder abgebrochen' } else { 'Anmeldung fehlgeschlagen' }
        throw "$txt ($($q['error'])): $($q['error_description'])"
    }
    $q['code']
}

function Get-GraphTokenBrowser {
    <#
        Anmeldung im Browser: Autorisierungscode mit PKCE (S256), Rückkehr auf http://localhost:<freier Port>.
        Der Port wird per TcpListener nur auf der Loopback-Adresse geöffnet - ohne URL-ACL,
        ohne Adminrechte, ohne Firewall-Freigabe. Bei Microsoft ist für diese App http://localhost
        registriert; der Port ist bei localhost frei wählbar.
    #>
    param([string]$Scope, [string]$Tenant = 'organizations', [int]$TimeoutSeconds = 300)
    $base = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
    $verifier = New-PkceVerifier
    $state = New-PkceVerifier
    $listeners = @()
    $v4 = New-Object Net.Sockets.TcpListener([Net.IPAddress]::Loopback, 0)
    $v4.Start(); $listeners += $v4
    $port = ([Net.IPEndPoint]$v4.LocalEndpoint).Port
    # localhost kann im Browser auch auf ::1 auflösen - denselben Port dort mit öffnen, wenn möglich.
    try { $v6 = New-Object Net.Sockets.TcpListener([Net.IPAddress]::IPv6Loopback, $port); $v6.Start(); $listeners += $v6 } catch { }
    $redirect = "http://localhost:$port/"
    $scopes = "https://graph.microsoft.com/$Scope offline_access"
    $url = "$base/authorize?client_id=$($script:GraphClientId)&response_type=code&response_mode=query" +
           "&redirect_uri=$([uri]::EscapeDataString($redirect))&scope=$([uri]::EscapeDataString($scopes))" +
           "&state=$state&code_challenge=$(Get-PkceChallenge $verifier)&code_challenge_method=S256&prompt=select_account"
    $code = $null
    try {
        Write-Host 'Anmeldung im Browser - falls sich keiner öffnet, diese Adresse aufrufen:' -ForegroundColor Yellow
        Write-Host $url -ForegroundColor Yellow
        try { Start-Process $url } catch { Write-Warning "Browser ließ sich nicht starten: $($_.Exception.Message)" }
        $deadline = (Get-Date).AddSeconds($TimeoutSeconds)
        while (-not $code) {
            if ((Get-Date) -ge $deadline) {
                throw "Keine Anmeldung im Browser innerhalb von $([math]::Ceiling($TimeoutSeconds / 60)) Minuten. Skript neu starten - oder mit -UseDeviceCode per Gerätecode anmelden. Zeigte der Browser 'Administratorgenehmigung erforderlich'? Dann muss ein Administrator einmal zustimmen, siehe README, Abschnitt 'Einmalige Administratorzustimmung'."
            }
            $l = $listeners | Where-Object { $_.Pending() } | Select-Object -First 1
            if (-not $l) { Start-Sleep -Milliseconds 200; continue }
            $client = $l.AcceptTcpClient()
            try {
                $stream = $client.GetStream(); $stream.ReadTimeout = 5000
                $line = $null
                try { $line = (New-Object IO.StreamReader($stream, [Text.Encoding]::ASCII)).ReadLine() } catch { }
                $err = $null
                try { $code = ConvertFrom-AuthRedirect -RequestLine $line -ExpectedState $state } catch { $err = $_ }
                $msg = if ($err) { 'Anmeldung fehlgeschlagen - Details im PowerShell-Fenster.' }
                       elseif ($code) { 'Anmeldung abgeschlossen. Dieses Fenster kann geschlossen werden.' } else { $null }
                $status = if ($msg) { '200 OK' } else { '404 Not Found' }
                $body = [Text.Encoding]::UTF8.GetBytes("<!doctype html><meta charset=`"utf-8`"><title>DmarcReportAnalyzer</title><p style=`"font-family:sans-serif`">$msg</p>")
                $head = [Text.Encoding]::ASCII.GetBytes("HTTP/1.1 $status`r`nContent-Type: text/html; charset=utf-8`r`nContent-Length: $($body.Length)`r`nConnection: close`r`n`r`n")
                try { $stream.Write($head, 0, $head.Length); $stream.Write($body, 0, $body.Length); $stream.Flush() } catch { }
                if ($err) { throw $err }
            } finally { $client.Close() }
        }
    } finally { foreach ($x in $listeners) { $x.Stop() } }
    $t = Invoke-RestMethod -Method POST -Uri "$base/token" -Body @{
        grant_type = 'authorization_code'; client_id = $script:GraphClientId; code = $code
        redirect_uri = $redirect; code_verifier = $verifier; scope = $scopes }
    $t.access_token
}

function Get-GraphTokenDeviceCode {
    <#
        Anmeldung per Gerätecode über REST mit der Microsoft-Graph-Kommandozeilen-App (-UseDeviceCode).
        Für Rechner ohne Browser. Bewusst ohne Graph-Modul: Connect-MgGraph scheitert in Hosts ohne
        Konsole am Listener-Fehler.
    #>
    param([string]$Scope, [string]$Tenant = 'organizations')
    $client = $script:GraphClientId
    $base = "https://login.microsoftonline.com/$Tenant/oauth2/v2.0"
    $dc = Invoke-RestMethod -Method POST -Uri "$base/devicecode" -Body @{ client_id = $client; scope = "https://graph.microsoft.com/$Scope" }
    Write-Host $dc.message -ForegroundColor Yellow
    $deadline = (Get-Date).AddSeconds([int]$dc.expires_in)
    while ((Get-Date) -lt $deadline) {
        Start-Sleep -Seconds ([int]$dc.interval)
        try {
            $t = Invoke-RestMethod -Method POST -Uri "$base/token" -Body @{ grant_type = 'urn:ietf:params:oauth:grant-type:device_code'; client_id = $client; device_code = $dc.device_code }
            return $t.access_token
        } catch {
            if ("$_" -match 'expired_token|code_expired') { break }
            if ("$_" -match 'authorization_declined') { throw 'Anmeldung abgelehnt.' }
            if ("$_" -notmatch 'authorization_pending|slow_down') { throw }
        }
    }
    throw "Keine Anmeldung innerhalb der Frist ($([int]([int]$dc.expires_in / 60)) Minuten) - der Code ist abgelaufen. Skript neu starten und mit dem neuen Code anmelden."
}

function Invoke-Graph {
    param([string]$Uri, [string]$Token)
    Invoke-RestMethod -Method GET -Uri $Uri -Headers @{ Authorization = "Bearer $Token" }
}

function Get-GraphPages {
    <#
        Alle Seiten einer Graph-Liste. Mit -DateField werden ältere Einträge ÜBERSPRUNGEN, nicht
        als Abbruchsignal genommen: Die Unterhaltungen einer Gruppe kommen nicht verlässlich nach
        Datum sortiert - ein Abbruch beim ersten älteren Thread könnte die Mehrzahl der Reports
        verlieren.
    #>
    param([string]$Uri, [string]$Token, [datetime]$SkipBefore, [string]$DateField)
    while ($Uri) {
        $r = Invoke-Graph -Uri $Uri -Token $Token
        foreach ($v in $r.value) {
            if ($DateField -and $v.$DateField -and ([datetime]$v.$DateField) -lt $SkipBefore) { continue }
            $v
        }
        $Uri = $r.'@odata.nextLink'
    }
}

function Get-GroupReportAttachments {
    <# Gruppenpostfach: Unterhaltungen (neueste zuerst) -> Beiträge -> Anhänge mit Inhalt. #>
    param([string]$Group, [string]$Token, [datetime]$Since)
    $g = Invoke-Graph -Uri ("https://graph.microsoft.com/v1.0/groups?`$filter=mail eq '{0}'&`$select=id,displayName" -f $Group.Replace("'", "''")) -Token $Token
    if (-not $g.value) { throw "Keine Microsoft-365-Gruppe mit der Adresse '$Group' gefunden (oder kein Zugriff)." }
    $gid = $g.value[0].id
    Write-Host "Gruppe: $($g.value[0].displayName)" -ForegroundColor Gray
    Write-Host 'Lese Unterhaltungen und Anhänge ... (bei vielen Reports einige Minuten)' -ForegroundColor Gray
    $akt = 'Gruppenpostfach lesen'
    Show-Progress -Activity $akt -Status 'Unterhaltungen auflisten' -Force
    # Erst beim Server nach Datum filtern: große Gruppen haben Hunderte alter Unterhaltungen, deren
    # Auflisten allein schon spürbar dauert. /threads nimmt $filter nicht an; /conversations
    # unterstützt laut Learn $select und $filter. Abgelehnt oder leer -> alle Threads holen.
    # Die Datumsprüfung hier unten gilt in beiden Fällen.
    $base = "https://graph.microsoft.com/v1.0/groups/$gid/threads?`$select=id,topic,lastDeliveredDateTime,hasAttachments&`$top=50"
    $sinceIso = $Since.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
    $all = @(); $serverFilter = $false; $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $conv = @(Get-GraphPages -Uri "https://graph.microsoft.com/v1.0/groups/$gid/conversations?`$filter=lastDeliveredDateTime ge $sinceIso&`$select=id,lastDeliveredDateTime" -Token $Token)
        Write-Verbose ("Datumsfilter auf conversations: {0} Treffer seit {1} ({2:N1} s)" -f $conv.Count, $sinceIso, $sw.Elapsed.TotalSeconds)
        if ($conv.Count) {
            $all = @(foreach ($c in $conv) { Get-GraphPages -Uri "https://graph.microsoft.com/v1.0/groups/$gid/conversations/$($c.id)/threads?`$select=id,topic,lastDeliveredDateTime,hasAttachments" -Token $Token })
            $serverFilter = $true
        }
    } catch {
        # Unter 5.1 steht die Antwort von Graph (Fehlercode, Text) in ErrorDetails, nicht in der Exception.
        Write-Verbose ("Datumsfilter auf conversations abgelehnt: {0} {1}" -f $_.Exception.Message, $_.ErrorDetails.Message)
    }
    if (-not $serverFilter) {
        $sw.Restart(); $all = @(Get-GraphPages -Uri $base -Token $Token)
        Write-Verbose ("Alle Threads gelistet: {0} ({1:N1} s)" -f $all.Count, $sw.Elapsed.TotalSeconds)
    }
    $inRange = @($all | Where-Object { -not $_.lastDeliveredDateTime -or ([datetime]$_.lastDeliveredDateTime) -ge $Since })
    $n = @{ Posts = 0; PostsMitAnhang = 0; Anhaenge = 0 }
    $i = 0
    foreach ($t in $inRange) {
        $i++
        Show-Progress -Activity $akt -Status ("Unterhaltung {0} von {1}, Anhänge bisher {2}" -f $i, $inRange.Count, $n.Anhaenge) -Current $i -Total $inRange.Count
        # hasAttachments der Unterhaltung nicht als Filter nehmen - nur zählen, die Beiträge entscheiden.
        foreach ($p in (Get-GraphPages -Uri "https://graph.microsoft.com/v1.0/groups/$gid/threads/$($t.id)/posts?`$select=id,receivedDateTime,hasAttachments" -Token $Token)) {
            $n.Posts++
            if (-not $p.hasAttachments) { continue }
            $n.PostsMitAnhang++
            foreach ($a in (Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/groups/$gid/threads/$($t.id)/posts/$($p.id)/attachments" -Token $Token).value) {
                if ($a.contentBytes) { $n.Anhaenge++; [pscustomobject]@{ Name = $a.name; Bytes = [Convert]::FromBase64String($a.contentBytes) } }
            }
        }
    }
    Show-Progress -Activity $akt -Completed
    $gesamt = if ($serverFilter) { 'Filter beim Server' } else { "$($all.Count) gesamt" }
    Write-Host ("Unterhaltungen: {0}, {1} seit {2:dd.MM.yyyy}; Beiträge: {3}, davon mit Anhang {4}; Anhänge: {5}" -f `
        $gesamt, $inRange.Count, $Since, $n.Posts, $n.PostsMitAnhang, $n.Anhaenge) -ForegroundColor Gray
}

function Get-MailboxReportAttachments {
    <# Persönliches oder freigegebenes Postfach: Nachrichten mit Anhang seit $Since. #>
    param([string]$Mailbox, [string]$Token, [datetime]$Since)
    # Eigener Name: $since wäre derselbe Bezeichner wie der [datetime]-Parameter und würde zurückgewandelt.
    $sinceIso = $Since.ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ', [Globalization.CultureInfo]::InvariantCulture)
    $uri = "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($Mailbox))/messages?`$filter=receivedDateTime ge $sinceIso and hasAttachments eq true&`$select=id,receivedDateTime&`$top=50"
    Write-Host 'Lese Nachrichten mit Anhang ... (bei vielen Reports einige Minuten)' -ForegroundColor Gray
    $akt = 'Postfach lesen'
    Show-Progress -Activity $akt -Status 'Nachrichten auflisten' -Force
    $msgs = @(Get-GraphPages -Uri $uri -Token $Token)
    $i = 0
    foreach ($m in $msgs) {
        $i++
        Show-Progress -Activity $akt -Status ("Nachricht {0} von {1}" -f $i, $msgs.Count) -Current $i -Total $msgs.Count
        foreach ($a in (Invoke-Graph -Uri "https://graph.microsoft.com/v1.0/users/$([uri]::EscapeDataString($Mailbox))/messages/$($m.id)/attachments" -Token $Token).value) {
            if ($a.contentBytes) { [pscustomobject]@{ Name = $a.name; Bytes = [Convert]::FromBase64String($a.contentBytes) } }
        }
    }
    Show-Progress -Activity $akt -Completed
}

#endregion

#region ------------------------------------------------------------ Ablauf

function Get-NoDataText {
    <# Sagt, warum es nichts auszuwerten gibt und was hilft. $Reports: alle gelesenen, auch außerhalb des Zeitraums. #>
    param([int]$FileCount, [object[]]$Reports, [int]$Days, [string]$Origin)
    if ($FileCount -eq 0) {
        if ($Origin -match '^(Ordner|Datei) ') { return "Keine .xml, .gz oder .zip gefunden: $Origin" }
        return "Keine Anhänge in den letzten $Days Tagen: $Origin. Längerer Zeitraum mit -Days."
    }
    $neuester = @($Reports | Where-Object { $_ -and $_.End } | Sort-Object End -Descending)
    if (-not $neuester.Count) { return "$FileCount Dateien gelesen, darunter kein DMARC-Report: $Origin" }
    $tage = [math]::Ceiling(((Get-Date).ToUniversalTime() - $neuester[0].End).TotalDays) + 1
    $rat = if ($tage -gt $Days -and $tage -le 400) { " Zeitraum erweitern mit -Days $tage." }
           elseif ($tage -gt 400) { " Die neuesten Daten sind älter als 400 Tage - so weit reicht der auswertbare Zeitraum nicht (Höchstwert 400 Tage). Das sind vermutlich alte Reports." } else { '' }
    "Keine DMARC-Daten in den letzten $Days Tagen. $($neuester.Count) Reports gelesen, der neueste endet am $($neuester[0].End.ToString('dd.MM.yyyy')).$rat"
}

function Get-DefaultReportPath {
    <# DMARC-Bericht-<Datum>.html; gibt es den Bericht oder seine CSV schon, mit Uhrzeit. #>
    param([string]$Folder, [datetime]$Now = (Get-Date))
    $p = Join-Path $Folder ('DMARC-Bericht-{0}.html' -f $Now.ToString('yyyy-MM-dd'))
    if ((Test-Path -LiteralPath $p) -or (Test-Path -LiteralPath ([IO.Path]::ChangeExtension($p, '.csv')))) {
        $p = Join-Path $Folder ('DMARC-Bericht-{0}.html' -f $Now.ToString('yyyy-MM-dd-HHmmss'))
    }
    $p
}

function Assert-ReportPath {
    <# Legt den Ordner an und schreibt zur Probe, bevor minutenlang gelesen wird. #>
    param([string]$File)
    if (Test-Path -LiteralPath $File -PathType Container) {
        throw "-OutputPath zeigt auf einen vorhandenen Ordner: $File. Bitte einen Dateinamen angeben, z.B. einen Pfad wie $File\DMARC-Bericht.html."
    }
    $dir = Split-Path $File -Parent
    try {
        $null = [IO.Directory]::CreateDirectory($dir)
        $probe = Join-Path $dir ('probe-' + [guid]::NewGuid().ToString('N') + '.tmp')
        [IO.File]::WriteAllText($probe, 'x'); [IO.File]::Delete($probe)
    } catch { throw "In diesen Ordner lässt sich nicht schreiben: $dir ($($_.Exception.GetBaseException().Message)). Anderen Ort mit -OutputPath angeben." }
}

function Read-ReportSource {
    <# Fragt ab, wo die Reports liegen. Liefert Quelle (Folder, Group, Mailbox) und Wert. #>
    param([string]$Here)
    $art = Read-ToolChoice -Prompt 'Wo liegen die DMARC-Reports?' -ParameterName '-Path, -GroupMailbox oder -Mailbox' -Options @(
        'in einem Ordner auf diesem Rechner (.xml, .gz, .zip)'
        'im Postfach einer Microsoft-365-Gruppe'
        'in einem persönlichen oder freigegebenen Postfach')
    if ($art -eq 0) {
        # Der aktuelle Ordner ist nur ein Vorschlag, wenn dort auch Reports liegen könnten.
        $da = @(Get-ChildItem -LiteralPath $Here -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -match '^\.(xml|gz|zip)$' })
        $ask = @{ Prompt = 'Ordner oder Datei'; ParameterName = 'Path' }
        if ($da.Count) { $ask.Default = $Here }
        $wert = Read-ToolValue @ask -Check { param($v)
            if (-not (Test-Path -LiteralPath $v)) { return "Nicht gefunden: $v" }
            if (-not (Get-ChildItem -LiteralPath $v -Recurse -File -ErrorAction SilentlyContinue | Where-Object { $_.Extension -match '^\.(xml|gz|zip)$' } | Select-Object -First 1)) { 'Dort liegt keine .xml, .gz oder .zip.' } }
        return [pscustomobject]@{ Quelle = 'Folder'; Parameter = 'Path'; Wert = $wert }
    }
    $wert = Read-ToolValue -Prompt 'E-Mail-Adresse' -ParameterName $(if ($art -eq 1) { 'GroupMailbox' } else { 'Mailbox' }) `
        -Check { param($v) if ($v -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') { 'Das ist keine vollständige E-Mail-Adresse, Beispiel: dmarc@contoso.com' } }
    if ($art -eq 1) { return [pscustomobject]@{ Quelle = 'Group'; Parameter = 'GroupMailbox'; Wert = $wert } }
    [pscustomobject]@{ Quelle = 'Mailbox'; Parameter = 'Mailbox'; Wert = $wert }
}

$ErrorActionPreference = 'Stop'
trap { Write-Host "Abbruch: $($_.Exception.Message)" -ForegroundColor Red; Wait-ToolWindow; exit 1 }
Add-Type -AssemblyName System.IO.Compression -ErrorAction SilentlyContinue

$quelle = $PSCmdlet.ParameterSetName
$abgefragt = $null
if ($quelle -eq 'Folder' -and -not $Path) {
    $abgefragt = Read-ReportSource -Here (Get-Location).ProviderPath
    $quelle = $abgefragt.Quelle
    Set-Variable -Name $abgefragt.Parameter -Value $abgefragt.Wert
    if (-not $PSBoundParameters.ContainsKey('Days')) {
        $Days = [int](Read-ToolValue -Prompt 'Zeitraum in Tagen' -Default 30 -ParameterName 'Days' `
            -Check { param($v) $n = 0; if (-not [int]::TryParse($v, [ref]$n) -or $n -lt 1 -or $n -gt 400) { 'Bitte eine Zahl von 1 bis 400.' } })
    }
    if (-not $PSBoundParameters.ContainsKey('MessageTrace')) {
        $MessageTrace = Read-ToolYesNo -Prompt 'Auffällige Mails im Message Trace deines Tenants suchen? Dazu meldest du dich an Exchange Online an.'
    }
}

if (-not $OutputPath) { $OutputPath = Get-DefaultReportPath -Folder (Get-Location).ProviderPath }
# Relativ zum PowerShell-Ort auflösen, nicht zum Prozess-Arbeitsverzeichnis von .NET.
$OutputPath = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputPath)
Assert-ReportPath -File $OutputPath

$since = (Get-Date).ToUniversalTime().AddDays(-$Days)
# Reports kommen mit 1-3 Tagen Verzug - im Postfach etwas weiter zurück lesen.
$mailSince = $since.AddDays(-3)

# Dauer je Phase in den Statuszeilen, damit sichtbar wird, wo ein langer Lauf die Zeit verbringt.
$phase = [Diagnostics.Stopwatch]::StartNew()
function Get-PhaseTime { $s = '({0:N0} s)' -f $phase.Elapsed.TotalSeconds; $phase.Restart(); $s }

$files = @()
switch ($quelle) {
    'Folder' {
        if (-not (Test-Path -LiteralPath $Path)) { throw "Ordner oder Datei nicht gefunden: $Path" }
        $origin = if (Test-Path -LiteralPath $Path -PathType Container) { "Ordner $Path" } else { "Datei $Path" }
        $files = @(Get-ChildItem -LiteralPath $Path -Recurse -File | Where-Object { $_.Extension -match '^\.(xml|gz|zip)$' } |
                   ForEach-Object { [pscustomobject]@{ Name = $_.Name; Bytes = [IO.File]::ReadAllBytes($_.FullName) } })
    }
    'Group' {
        $origin = "Gruppenpostfach $GroupMailbox"
        $tok = Get-GraphAccessToken -Scope 'Group.Read.All' -Tenant $Tenant -AccessToken $AccessToken -UseDeviceCode:$UseDeviceCode
        $files = @(Get-GroupReportAttachments -Group $GroupMailbox -Token $tok -Since $mailSince)
    }
    'Mailbox' {
        $origin = "Postfach $Mailbox"
        $tok = Get-GraphAccessToken -Scope 'Mail.Read.Shared' -Tenant $Tenant -AccessToken $AccessToken -UseDeviceCode:$UseDeviceCode
        $files = @(Get-MailboxReportAttachments -Mailbox $Mailbox -Token $tok -Since $mailSince)
    }
}
Write-Host "Anhänge/Dateien gelesen: $($files.Count) $(Get-PhaseTime)" -ForegroundColor Gray

$reports = @(); $broken = 0; $i = 0
foreach ($f in $files) {
    $i++
    Show-Progress -Activity 'Reports entpacken und lesen' -Status ("Datei {0} von {1}" -f $i, $files.Count) -Current $i -Total $files.Count
    try { foreach ($x in (ConvertFrom-DmarcAttachment -Bytes $f.Bytes -Name $f.Name)) { $reports += ConvertFrom-DmarcXml -Xml $x } }
    catch { $broken++; Write-Warning "Nicht lesbar: $($f.Name) - $($_.Exception.Message)" }
}
Show-Progress -Activity 'Reports entpacken und lesen' -Completed
$alleReports = $reports
$reports = @($reports | Where-Object { $_.End -and $_.End -ge $since })
$rows = @(Get-DmarcRows -Reports $reports)
Write-Host ("Reports im Zeitraum: {0}, Datensätze: {1}, nicht lesbar: {2} {3}" -f $reports.Count, $rows.Count, $broken, (Get-PhaseTime)) -ForegroundColor Gray
if ($rows.Count -eq 0) { Write-Warning (Get-NoDataText -FileCount $files.Count -Reports $alleReports -Days $Days -Origin $origin); Wait-ToolWindow; exit 2 }

if (-not $NoReverseDns) {
    $ips = @($rows.SourceIp | Sort-Object -Unique)
    Write-Host "Reverse-DNS für $($ips.Count) Quellen ... (abschalten mit -NoReverseDns)" -ForegroundColor Gray
    Resolve-PtrBatch -Ips $ips
    Write-Host "Reverse-DNS fertig $(Get-PhaseTime)" -ForegroundColor Gray
    foreach ($r in $rows) { $r.Ptr = $script:PtrCache[$r.SourceIp]; $r.Service = Get-SenderService $r.Ptr }
}
if (-not $NoMicrosoftRanges) {
    # Viele Ausgänge von Exchange Online haben keinen sprechenden Rückwärtsnamen (vor allem IPv6).
    $msRanges = @(Get-Microsoft365Ranges)
    if ($msRanges.Count) {
        $msIp = @{}
        foreach ($ip in @($rows.SourceIp | Sort-Object -Unique)) { $msIp[$ip] = Test-Microsoft365Ip $ip $msRanges }
        foreach ($r in $rows) { if (-not $r.Service -and $msIp[$r.SourceIp]) { $r.Service = 'Microsoft 365' } }
    }
    Write-Host "Adressbereiche Microsoft 365 geprüft $(Get-PhaseTime)" -ForegroundColor Gray
}

$domains = @(Get-DmarcDomainSummary -Rows $rows)
$sources = @(Get-DmarcSources -Rows $rows)
$recs    = @(Get-DmarcRecommendation -Domains $domains -Rows $rows -Sources $sources)
if (-not $NoRuaCheck) {
    Write-Host 'rua-Ziele prüfen ... (abschalten mit -NoRuaCheck)' -ForegroundColor Gray
    $recs = @(Get-DmarcRuaFinding -Domains @($domains.Domain)) + $recs
}
$trace   = @{}
if ($MessageTrace) {
    if (Connect-MessageTrace) {
        Write-Host 'Message Trace für auffällige Quellen ...' -ForegroundColor Gray
        $trace = Get-TraceCandidates -Sources $sources -Rows $rows
    } else {
        foreach ($r in $rows) { if ((Get-DmarcRowFinding $r) -in 'Fail', 'DkimGebrochen', 'NurSpf') { Set-TraceStatus $r 'NichtPruefbar' 'keine Verbindung zum Message Trace' } }
    }
}

$html = New-DmarcHtmlReport -Domains $domains -Sources $sources -Recommendations $recs -Rows $rows -Title "DMARC-Bericht, letzte $Days Tage" -Origin $origin -Trace $trace
[IO.File]::WriteAllText($OutputPath, $html, (New-Object Text.UTF8Encoding($true)))
$csv = [IO.Path]::ChangeExtension($OutputPath, '.csv')
$rows | Select-Object Domain, Reporter, ReportId, @{ n = 'Begin'; e = { $_.Begin.ToString('yyyy-MM-dd HH:mm') } }, @{ n = 'End'; e = { $_.End.ToString('yyyy-MM-dd HH:mm') } },
    SourceIp, Ptr, Service, Count, DmarcPass, DkimAligned, SpfAligned, @{ n = 'Auffaellig'; e = { Get-FindingLabel (Get-DmarcRowFinding $_) } }, Disposition, HeaderFrom, EnvelopeFrom, EnvelopeTo, Reason, DkimAuth, DkimSelector, SpfAuth, Policy, Pct, SubPolicy, Np, Adkim, Aspf, TraceStatus, TraceGrund |
    Export-Csv -LiteralPath $csv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
if ($trace.Count) {
    $traceCsv = [IO.Path]::ChangeExtension($OutputPath, '.trace.csv')
    @(foreach ($s in $sources) { if ($trace[$s.Id]) { foreach ($m in $trace[$s.Id].Mails) {
        [pscustomobject]@{ Domain = $s.Domain; SourceIp = $s.SourceIp; Received = $m.Received; Sender = $m.Sender
                           Recipient = $m.Recipient; Subject = $m.Subject; Status = $m.Status; PasstZumMelder = $m.Passt } } } }) |
        Export-Csv -LiteralPath $traceCsv -NoTypeInformation -Encoding UTF8 -Delimiter ';'
    Write-Host "Trace:   $traceCsv" -ForegroundColor Green
} else {
    # Kein Trace in diesem Lauf: eine .trace.csv aus einem frueheren Lauf am selben Pfad waere veraltet.
    $traceCsv = [IO.Path]::ChangeExtension($OutputPath, '.trace.csv')
    if (Test-Path -LiteralPath $traceCsv) { Remove-Item -LiteralPath $traceCsv -Force }
}

Write-Host "Bericht: $OutputPath" -ForegroundColor Green
Write-Host "CSV:     $csv" -ForegroundColor Green
foreach ($r in ($recs | Where-Object Stufe -eq 'Hoch')) { Write-Warning "$($r.Domain): $($r.Text)" }
if ($abgefragt) {
    $befehl = ".\Invoke-DmarcReportAnalyzer.ps1 -$($abgefragt.Parameter) '$($abgefragt.Wert.Replace("'", "''"))' -Days $Days$(if ($MessageTrace) { ' -MessageTrace' })"
    Write-Host "`nBeim nächsten Mal direkt: $befehl" -ForegroundColor Cyan
    Open-ToolResult $OutputPath
}
Wait-ToolWindow
exit 0

#endregion
