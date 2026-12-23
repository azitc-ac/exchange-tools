<#
.SYNOPSIS
    Sichert im Störungsfall den LAUFZEITZUSTAND der Exchange-Zustellung - bevor jemand neu startet.

.DESCRIPTION
    Gedacht für den Fall "Zustellung ins Postfach hängt, Konfiguration sieht aber sauber aus".
    Ein Neustart räumt genau die Spuren weg, die man braucht. Dieses Skript sammelt sie in
    wenigen Sekunden ein - rein lesend, es ändert und startet nichts.

    Die Datei wächst mit jedem Abschnitt. Bricht der Lauf ab, bleibt das bis dahin Gesammelte.
    Fehlt die Exchange-Verwaltungsshell, entfallen nur Warteschlangen und Zustellprotokolle.

    Gesammelt wird:
      1. Warteschlangen samt letztem Fehler
      2. Transportprozesse: Handles, Threads, Speicher, Laufzeit (Lecks und Neustarts erkennen)
      3. TCP-Zustand: Verbindungen nach Status, Auslastung des dynamischen Portbereichs,
         AUSGESCHLOSSENE Portbereiche (Hyper-V/WinNAT reserviert gern Bereiche und bricht damit
         ausgehende Verbindungen - verschwindet nach Reboot, kommt wieder)
      4. Verbindungen auf Port 475 und ausgehende Verbindungen der Transportprozesse
      5. Connectivity- und SMTP-Protokolle der Zustellung (zeigen den echten Abbruch)
      6. Ereignisprotokoll
      7. Dienste und deren Startzeit

    WICHTIG für die Eingrenzung: Vor einem Server-Neustart erst die DIENSTE neu starten
    (MSExchangeTransport, MSExchangeDelivery). Hilft das schon, liegt es im Dienst (Leck,
    hängende Worker). Hilft nur der Reboot, liegt es im Netzwerkstack oder Systemzustand.

.EXAMPLE
    .\Save-DeliveryEvidence.ps1
    .\Save-DeliveryEvidence.ps1 -Server SRVA -OutFolder D:\Temp -EventHours 12
#>
[CmdletBinding()]
param(
    [string]$Server = $env:COMPUTERNAME,
    [string]$OutFolder = (Join-Path $env:TEMP 'DeliveryEvidence'),
    [int]$EventHours = 6,
    [int]$LogTailLines = 60
)
$ErrorActionPreference = 'Continue'

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-Queue', 'Get-TransportService', 'Get-MailboxTransportService')
$script:ToolIsGui       = $false
$script:ToolLanguage = 'de'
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
# Ohne Exchange wird gesichert, was sonst noch zu haben ist.
$script:ExchangeFehlt = ''
try {
# <prolog:onprem v2 - Quelle: build/Prolog.OnPrem.ps1, eingefügt von build/Sync-Prolog.ps1.
#                     NICHT von Hand ändern - build/Test-Prolog.ps1 meldet jede Abweichung.>
# Erwartet davor gesetzt:
#   $script:RequiredCmdlets = @('Get-Queue')      (Cmdlets, die das Werkzeug wirklich braucht)
#   $script:ToolIsGui       = $true|$false        (bei $true kommen Fehler als MessageBox)
#   Start-Prolog                                  (liefert Get-ToolText)
function Initialize-OnPremPrerequisite {
    [CmdletBinding()]
    param(
        [string[]]$Cmdlets = $script:RequiredCmdlets,
        [bool]$Gui         = [bool]$script:ToolIsGui
    )

    function Stop-WithReason([string]$Text) {
        # Eine mit -noConsole gebaute EXE hat kein Fenster für Write-Host oder throw;
        # ohne MessageBox bliebe der Start wortlos erfolglos.
        if ($Gui) {
            try {
                Add-Type -AssemblyName System.Windows.Forms -ErrorAction Stop
                [void][System.Windows.Forms.MessageBox]::Show($Text, (Get-ToolText 'Voraussetzung fehlt' 'Prerequisite missing'), 'OK', 'Warning')
            } catch { Write-Warning $Text }
        }
        throw $Text
    }

    # 1. Das Exchange-Snap-in ist .NET-Framework-Code und lädt nur in Windows PowerShell 5.1.
    #    In PowerShell 7 scheitert Add-PSSnapin mit einer Meldung, die das nicht verrät.
    if ($PSVersionTable.PSEdition -eq 'Core') {
        Stop-WithReason (Get-ToolText ("Dieses Werkzeug braucht die Exchange-Verwaltungsshell und läuft deshalb nur in " +
                         "Windows PowerShell 5.1, nicht in PowerShell $($PSVersionTable.PSVersion).`n`n" +
                         'Über "Exchange Management Shell" starten oder powershell.exe statt pwsh.exe verwenden.') `
                         ("This tool needs the Exchange Management Shell and therefore only runs in " +
                         "Windows PowerShell 5.1, not in PowerShell $($PSVersionTable.PSVersion).`n`n" +
                         'Start it from the "Exchange Management Shell" or use powershell.exe instead of pwsh.exe.'))
    }

    # 2. Snap-in laden, falls die Sitzung es noch nicht hat (etwa beim Start per Doppelklick
    #    oder aus einer EXE heraus - dort ist die EMS-Umgebung nicht vorhanden).
    if (-not (Get-PSSnapin -Name Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction SilentlyContinue)) {
        if (-not (Get-PSSnapin -Registered -Name Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction SilentlyContinue)) {
            Stop-WithReason (Get-ToolText ("Auf diesem Rechner ist keine Exchange-Verwaltungsshell installiert.`n`n" +
                             'Dieses Werkzeug gehört auf einen Exchange-Server oder einen Rechner mit den Exchange-Verwaltungswerkzeugen.') `
                             ("The Exchange Management Shell is not installed on this computer.`n`n" +
                             'Run this tool on an Exchange server or on a computer with the Exchange management tools.'))
        }
        try { Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop }
        catch { Stop-WithReason (Get-ToolText "Das Exchange-Snap-in ließ sich nicht laden: $($_.Exception.Message)" "The Exchange snap-in could not be loaded: $($_.Exception.Message)") }
    }

    # 3. Snap-in geladen heißt noch nicht berechtigt: auch on-premises blendet RBAC
    #    Cmdlets aus, für die die Rolle nicht reicht.
    $fehlt = @($Cmdlets | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) })
    if ($fehlt) {
        Stop-WithReason ((Get-ToolText "Die Exchange-Verwaltungsshell ist geladen, aber diese Cmdlets fehlen:`n" `
                                        "The Exchange Management Shell is loaded, but these cmdlets are missing:`n") +
                         ("    " + ($fehlt -join "`n    ")) +
                         (Get-ToolText "`n`nDas ist eine Frage der RBAC-Rolle, nicht der Installation." `
                                       "`n`nThis is a matter of the RBAC role, not of the installation."))
    }

    # 4. Exchange gibt Datumsangaben und Zahlen in der Sprache des Servers zurück.
    #    Ohne feste Kultur brechen Vergleiche und Parser auf deutschen Systemen.
    [Threading.Thread]::CurrentThread.CurrentCulture = [Globalization.CultureInfo]::InvariantCulture
}
Initialize-OnPremPrerequisite
# </prolog:onprem>
} catch { $script:ExchangeFehlt = $_.Exception.Message }

if (-not (Test-Path $OutFolder)) { New-Item -ItemType Directory -Path $OutFolder -Force | Out-Null }
$stamp = Get-Date -Format 'yyyyMMdd_HHmmss'
$outFile = Join-Path $OutFolder ("DeliveryEvidence_{0}_{1}.txt" -f $Server, $stamp)
$script:Buffer = New-Object Text.StringBuilder

function Out-Both {
    param([string]$Text, [string]$Color = 'Gray')
    Write-Host $Text -ForegroundColor $Color
    [void]$script:Buffer.AppendLine($Text)
}
function Save-Buffer { [IO.File]::WriteAllText($outFile, $script:Buffer.ToString(), (New-Object Text.UTF8Encoding $true)) }
function Section([string]$T) {
    # Vor jedem neuen Abschnitt den bisherigen Stand sichern.
    try { Save-Buffer } catch { Write-Host "Zwischenstand nicht gespeichert: $($_.Exception.Message)" -ForegroundColor Yellow }
    Out-Both ''; Out-Both ("=== $T ===") 'Cyan'
}
function Test-ExchangeCmdlet([string]$Name) {
    if (Get-Command $Name -ErrorAction SilentlyContinue) { return $true }
    Out-Both "  nicht gesichert: $Name steht nicht zur Verfügung" 'Yellow'
    return $false
}
function Get-NewestLog {
    # Neueste Protokolle, älteste zuerst. Der Name entscheidet (…2026122302-1.LOG): Bei offenen Dateien
    # hinkt die Zeit im Verzeichnis hinterher.
    param([object[]]$Files, [int]$Count = 1)
    $Files | Where-Object { $_ } | Sort-Object `
        @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { $Matches[1].PadRight(10, '0') } else { '' } } },
        @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { [int]$Matches[2] } else { 0 } } },
        LastWriteTime | Select-Object -Last $Count
}
function Dump($Object) {
    if ($null -eq $Object) { Out-Both '  (nichts)'; return }
    $text = ($Object | Format-Table -AutoSize -Wrap | Out-String).TrimEnd()
    if (-not $text) { $text = ($Object | Out-String).TrimEnd() }
    foreach ($l in ($text -split "`r?`n")) { Out-Both "  $l" }
}

$local = ($Server -eq $env:COMPUTERNAME -or $Server -like "$env:COMPUTERNAME.*")
function Remote([scriptblock]$Script, [object[]]$ArgumentList = @()) {
    # ArgumentList statt Closure: bei Invoke-Command kaemen lokale Variablen sonst nicht mit.
    if ($local) { return (& $Script @ArgumentList) }
    try { return (Invoke-Command -ComputerName $Server -ScriptBlock $Script -ArgumentList $ArgumentList -ErrorAction Stop) }
    catch { return "nicht abfragbar: $($_.Exception.Message)" }
}

Out-Both ("Beweissicherung Zustellung - {0} - {1}" -f $Server, (Get-Date -Format 'yyyy-MM-dd HH:mm:ss')) 'White'
Out-Both ("Erhoben von {0} auf {1}" -f $env:USERNAME, $env:COMPUTERNAME)
if ($script:ExchangeFehlt) { Out-Both "UNVOLLSTÄNDIG, Exchange-Abfragen fehlen: $script:ExchangeFehlt" 'Yellow' }

#--------------------------------------------------------------- 1. Warteschlangen
Section '1. Warteschlangen'
if (Test-ExchangeCmdlet 'Get-Queue') { try {
    $q = @(Get-Queue -Server $Server -ErrorAction Stop)
    Dump ($q | Select-Object Identity, Status, MessageCount, NextHopDomain, DeliveryType, LastRetryTime)
    foreach ($item in ($q | Where-Object { $_.LastError })) {
        Out-Both ("  LETZTER FEHLER [{0}]: {1}" -f $item.Identity, $item.LastError) 'Red'
    }
    Out-Both ("  Nachrichten gesamt in Warteschlangen: {0}" -f (($q | Measure-Object MessageCount -Sum).Sum))
} catch { Out-Both "  Get-Queue fehlgeschlagen: $($_.Exception.Message)" 'Yellow' } }

#--------------------------------------------------------------- 2. Prozesse
Section '2. Transportprozesse (Lecks und Laufzeit)'
$proc = Remote {
    Get-Process MSExchangeTransport, MSExchangeDelivery, MSExchangeSubmission, MSExchangeFrontendTransport, EdgeTransport -ErrorAction SilentlyContinue |
        Select-Object Name, Id, Handles,
            @{n='Threads';e={$_.Threads.Count}},
            @{n='PrivateMB';e={[math]::Round($_.PrivateMemorySize64/1MB)}},
            @{n='WorkingMB';e={[math]::Round($_.WorkingSet64/1MB)}},
            @{n='CPUsek';e={[math]::Round($_.CPU)}},
            StartTime,
            @{n='LaeuftSeitStd';e={[math]::Round(((Get-Date) - $_.StartTime).TotalHours,1)}}
}
Dump $proc
Out-Both '  Richtwerte: Handles pro Prozess dauerhaft > 20000 oder PrivateMB > 4000 sind verdaechtig;'
Out-Both '  eine sehr kurze Laufzeit verraet einen unbemerkten Dienstneustart (Absturz).'

#--------------------------------------------------------------- 3. TCP-Zustand
Section '3. TCP-Zustand und Portbereiche'
$tcp = Remote {
    try { $all = @(Get-NetTCPConnection -ErrorAction Stop) } catch { return "Verbindungen nicht pruefbar: $($_.Exception.Message)" }
    [pscustomobject]@{
        ByState  = ($all | Group-Object State | Select-Object Name, Count | Sort-Object Count -Descending)
        Total    = $all.Count
        TimeWait = @($all | Where-Object State -eq 'TimeWait').Count
    }
}
if ($tcp -is [string]) { Out-Both "  $tcp" 'Yellow' }
else {
    Out-Both ("  Verbindungen gesamt: {0}, davon TimeWait: {1}" -f $tcp.Total, $tcp.TimeWait) `
             $(if ($tcp.TimeWait -gt 10000) { 'Red' } elseif ($tcp.TimeWait -gt 4000) { 'Yellow' } else { 'Gray' })
    Dump $tcp.ByState
}

$ports = Remote {
    [pscustomobject]@{
        Dynamic   = (netsh int ipv4 show dynamicport tcp | Out-String).Trim()
        Excluded  = (netsh int ipv4 show excludedportrange tcp | Out-String).Trim()
        Dynamic6  = (netsh int ipv6 show dynamicport tcp | Out-String).Trim()
        Excluded6 = (netsh int ipv6 show excludedportrange tcp | Out-String).Trim()
    }
}
if ($ports -is [string]) { Out-Both "  $ports" 'Yellow' }
else {
    Out-Both '  --- dynamischer Portbereich (IPv4) ---'
    foreach ($l in ($ports.Dynamic -split "`r?`n")) { Out-Both "  $l" }
    Out-Both '  --- AUSGESCHLOSSENE Portbereiche (IPv4) ---'
    foreach ($l in ($ports.Excluded -split "`r?`n")) { Out-Both "  $l" }
    Out-Both '  --- dynamischer Portbereich (IPv6) ---'
    foreach ($l in ($ports.Dynamic6 -split "`r?`n")) { Out-Both "  $l" }
    Out-Both '  --- AUSGESCHLOSSENE Portbereiche (IPv6) ---'
    foreach ($l in ($ports.Excluded6 -split "`r?`n")) { Out-Both "  $l" }
    Out-Both '  Hinweis: Ueberschneiden sich ausgeschlossene Bereiche mit dem dynamischen Bereich,'
    Out-Both '  fehlen dem Transportdienst Quellports - typischerweise nach einem Hyper-V/WinNAT-Start.'
}

#--------------------------------------------------------------- 4. Port 475
Section '4. Verbindungen der Zustellung (Port 475)'
$conn = Remote {
    try { $all = @(Get-NetTCPConnection -ErrorAction Stop) } catch { return "Verbindungen nicht pruefbar: $($_.Exception.Message)" }
    $l = @($all | Where-Object LocalPort -eq 475 |
           Group-Object State | Select-Object Name, Count)
    $procIds = @(Get-Process MSExchangeTransport, MSExchangeDelivery -ErrorAction SilentlyContinue | Select-Object -Expand Id)
    $out = @($all |
             Where-Object { $procIds -contains $_.OwningProcess } |
             Group-Object State | Select-Object Name, Count)
    [pscustomobject]@{ Port475 = $l; ByTransport = $out; TransportPids = ($procIds -join ', ') }
}
if ($conn -is [string]) { Out-Both "  $conn" 'Yellow' }
else {
    Out-Both '  Verbindungen auf Port 475 nach Status:'
    Dump $conn.Port475
    Out-Both ("  Verbindungen der Transportprozesse (PID {0}) nach Status:" -f $conn.TransportPids)
    Dump $conn.ByTransport
}

#--------------------------------------------------------------- 5. Protokolle
Section '5. Protokolle der Zustellung (die eigentliche Fehlerquelle)'
if (Test-ExchangeCmdlet 'Get-MailboxTransportService') { try {
    $mts = Get-MailboxTransportService $Server -ErrorAction Stop
    $ts  = Get-TransportService $Server -ErrorAction SilentlyContinue
    $paths = @(
        @{ Name = 'Delivery Connectivity'; Path = $mts.ConnectivityLogPath }
        @{ Name = 'Delivery SendProtocol'; Path = $mts.SendProtocolLogPath }
        @{ Name = 'Delivery ReceiveProtocol'; Path = $mts.ReceiveProtocolLogPath }
        @{ Name = 'Transport Connectivity'; Path = $ts.ConnectivityLogPath }
    )
    foreach ($p in $paths) {
        if (-not $p.Path) { continue }
        $unc = "$($p.Path)" -replace '^([A-Za-z]):', "\\$Server\`$1`$"
        Out-Both ("  --- {0}: {1}" -f $p.Name, $p.Path)
        try {
            $newest = Get-NewestLog @(Get-ChildItem $unc -Filter *.log -ErrorAction Stop)
            if (-not $newest) { Out-Both '      (keine Protokolldatei)'; continue }
            Out-Both ("      neueste Datei: {0} ({1:yyyy-MM-dd HH:mm})" -f $newest.Name, $newest.LastWriteTime)
            $tail = Get-Content $newest.FullName -Tail $LogTailLines -ErrorAction Stop
            foreach ($l in $tail) { Out-Both "      $l" }
        } catch { Out-Both "      nicht lesbar: $($_.Exception.Message)" 'Yellow' }
    }
} catch { Out-Both "  Protokollpfade nicht ermittelbar: $($_.Exception.Message)" 'Yellow' } }

#--------------------------------------------------------------- 6. Ereignisse
Section "6. Ereignisse der letzten $EventHours Stunden"
$ev = Remote {
    param($h)
    # "Keine Treffer" meldet Get-WinEvent auch als Fehler (ObjectNotFound). Jeder andere Fehler
    # geht als Text zurueck, damit eine gescheiterte Abfrage nicht wie ein ruhiges Protokoll aussieht.
    $err = $null
    try { $alle = @(Get-WinEvent -FilterHashtable @{ LogName = 'Application', 'System'; StartTime = (Get-Date).AddHours(-$h); Level = 1, 2, 3 } -ErrorAction SilentlyContinue -ErrorVariable err) }
    catch { $alle = @(); $err = @($_) }
    $echt = @($err | Where-Object { $_.CategoryInfo.Category -ne 'ObjectNotFound' })
    if ($echt) { "Ereignisse nicht vollstaendig pruefbar: $($echt[0].Exception.Message)" }
    $alle |
        Where-Object { $_.ProviderName -match 'MSExchange|Schannel|Kerberos|LsaSrv|Tcpip|NETLOGON' } |
        Select-Object TimeCreated, ProviderName, Id, LevelDisplayName, @{n='Msg';e={ ($_.Message -split "`n")[0].Trim() }}
} @($EventHours)
$hinweis = @($ev | Where-Object { $_ -is [string] })
$ev = @($ev | Where-Object { $_ -and $_ -isnot [string] })
foreach ($t in $hinweis) { Out-Both "  $t" 'Yellow' }
if (-not $ev -and $hinweis) { }
elseif (-not $ev) { Out-Both '  keine passenden Ereignisse' }
else {
    $seen = @{}
    foreach ($e in $ev) {
        $k = "$($e.ProviderName)/$($e.Id)"
        if ($seen.ContainsKey($k)) { $seen[$k]++; continue }
        $seen[$k] = 1
        Out-Both ("  {0:yyyy-MM-dd HH:mm} {1} ({2}) {3}: {4}" -f $e.TimeCreated, $e.ProviderName, $e.Id, $e.LevelDisplayName, $e.Msg) `
                 $(if ($e.LevelDisplayName -match 'Fehler|Error') { 'Red' } else { 'Gray' })
    }
    foreach ($k in ($seen.Keys | Where-Object { $seen[$_] -gt 1 } | Sort-Object)) {
        Out-Both ("     ({0} weitere von {1})" -f ($seen[$k] - 1), $k)
    }
}

#--------------------------------------------------------------- 7. Dienste
Section '7. Dienste'
Dump (Remote {
    Get-CimInstance Win32_Service -Filter "Name LIKE 'MSExchange%'" |
        Where-Object { $_.Name -match 'Transport|Delivery|Submission|IS$' } |
        Select-Object Name, State, StartMode, ProcessId
})

#--------------------------------------------------------------- Ende
Section 'Nächste Schritte'
Out-Both '  1. NICHT sofort neu starten - erst diese Datei sichern.'
Out-Both '  2. Dann NUR die Dienste neu starten:'
Out-Both '       Restart-Service MSExchangeTransport, MSExchangeDelivery'
Out-Both '     Hilft das -> Ursache im Dienst (Leck, haengende Worker).'
Out-Both '     Hilft nur ein Reboot -> Ursache im Netzwerkstack/Systemzustand (Portbereiche, Treiber).'
Out-Both '  3. Diese Datei mit der Aufnahme eines fehlerfreien Zeitpunkts vergleichen -'
Out-Both '     die Differenz zeigt, was sich aufgebaut hat.'

Write-Host ''
try { Save-Buffer }
catch {
    Write-Host "Die Datei ließ sich nicht schreiben: $($_.Exception.Message)" -ForegroundColor Red
    Wait-ToolWindow
    exit 1
}
if ($script:ExchangeFehlt) { Write-Host 'Unvollständig: Die Exchange-Abfragen fehlen, der Grund steht oben in der Datei.' -ForegroundColor Yellow }
Write-Host "Gesichert in: $outFile" -ForegroundColor Green
if (-not $PSBoundParameters.Count) { Open-ToolResult $outFile }
Wait-ToolWindow
