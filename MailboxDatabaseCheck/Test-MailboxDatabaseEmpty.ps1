#Requires -Version 5.1

<#
.SYNOPSIS
    Prüft, ob eine Postfachdatenbank leer ist - und nennt für jeden Rest den Befehl, der ihn entfernt.

.DESCRIPTION
    Remove-MailboxDatabase und die Deinstallation des letzten Exchange-Servers scheitern, solange
    noch ein Postfach in der Datenbank liegt. Gemeint ist nicht nur das Benutzerpostfach: auch
    Archive, Public-Folder-, Arbitration- und AuditLog-Postfächer blockieren. Das Skript sucht alle
    Arten zusammen und gibt je Fund aus:

      - Typ und Name
      - Blockiert: ja | nein | unklar
      - den passenden Befehl: Umzug in eine andere Datenbank, solange es eine gibt, sonst
        Entfernen bzw. Deaktivieren

    Getrennte Postfächer (soft-deleted, disabled) blockieren nicht, werden aber angezeigt: Ihr
    Inhalt verschwindet mit der Datenbank.

    Das Skript ändert nichts. Die Befehle sind Vorschläge zum Kopieren.

.PARAMETER Database
    Eine oder mehrere Datenbanken. Ohne Angabe erscheint eine Auswahl (Mehrfachauswahl möglich),
    auf Server Core als nummerierte Liste.

.PARAMETER PassThru
    Gibt die Funde zusätzlich als Objekte zurück, etwa für Export-Csv.

.EXAMPLE
    .\Test-MailboxDatabaseEmpty.ps1
    .\Test-MailboxDatabaseEmpty.ps1 -Database DB01
    .\Test-MailboxDatabaseEmpty.ps1 -Database DB01, DB02 -PassThru | Export-Csv rest.csv -NoTypeInformation -Encoding UTF8

.NOTES
    Exchange 2013/2016/2019/SE, Windows PowerShell 5.1, Exchange-Verwaltungsshell.
    Exitcode: 0 = alle gewählten Datenbanken ohne blockierende Postfächer,
              1 = mindestens ein blockierendes oder unklares Postfach,
              2 = nichts geprüft (keine Auswahl, Datenbank unbekannt),
              3 = mindestens eine Datenbank nicht prüfbar, weil eine Abfrage gescheitert ist.
#>
[CmdletBinding()]
param(
    [string[]]$Database,
    [switch]$PassThru
)

$script:Version = '1.2.0'
$ErrorActionPreference = 'Stop'

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand aendern.
$script:RequiredCmdlets = @('Get-Mailbox', 'Get-MailboxDatabase', 'Get-MailboxStatistics', 'Set-ADServerSettings')
$script:ToolIsGui       = $false
# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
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

function ConvertTo-PsLiteral {
    # Identitäten können Apostrophe enthalten (O'Brien) - im Vorschlag sicher quoten.
    param([string]$Text)
    "'" + ($Text -replace "'", "''") + "'"
}

function New-Occupant {
    param($Database, $Typ, $Detail, $Name, $Identity, $Blockiert, $Befehl, $Hinweis)
    [pscustomobject]@{
        Database  = $Database
        Typ       = $Typ
        Detail    = $Detail
        Name      = $Name
        Identity  = $Identity
        Blockiert = $Blockiert
        Befehl    = $Befehl     # so ausführbar, oder leer
        Hinweis   = $Hinweis    # was davor zu bedenken ist
    }
}

function Get-DatabaseOccupant {
    <#
        Sammelt alles, was in einer Datenbank liegt. Exchange-Aufrufe nur über Get-Mailbox und
        Get-MailboxStatistics, damit der Test sie durch Attrappen ersetzen kann.
        -ErrorAction Stop steht an jeder Abfrage: In der Exchange-Verwaltungsshell sind die Cmdlets
        importiert und richten sich nicht nach $ErrorActionPreference des Skripts. Ohne den Parameter
        sähe eine gescheiterte Abfrage aus wie eine leere Datenbank.
        $AllMailboxes: einmal organisationsweit gelesen, für Archive, deren primäres Postfach in
        einer anderen Datenbank liegt (ArchiveDatabase zeigt hierher).
        $MoveTarget: Name einer anderen Datenbank. Damit lautet der Vorschlag Umzug statt Entfernen.
    #>
    param(
        [Parameter(Mandatory)][string]$Database,
        [object[]]$AllMailboxes = @(),
        [bool]$Mounted = $true,
        [string]$MoveTarget
    )
    $ziel = if ($MoveTarget) { ConvertTo-PsLiteral $MoveTarget }
    $funde = New-Object System.Collections.Generic.List[object]

    # Postfächer ohne Schalter. Discovery-Postfächer kommen hier mit und werden nur einmal
    # gezählt - unter ihrem eigenen Typ.
    foreach ($m in @(Get-Mailbox -Database $Database -ResultSize Unlimited -ErrorAction Stop)) {
        $id = ConvertTo-PsLiteral "$($m.Identity)"
        $discovery = "$($m.RecipientTypeDetails)" -eq 'DiscoveryMailbox'
        if ($ziel) { $befehl = "New-MoveRequest -Identity $id -TargetDatabase $ziel"; $hinweis = '' }
        elseif ($discovery) { $befehl = "Remove-Mailbox -Identity $id"; $hinweis = '' }
        else { $befehl = ''; $hinweis = "nach Exchange Online migrieren; nur wenn verzichtbar: Disable-Mailbox -Identity $id" }
        $funde.Add((New-Occupant $Database $(if ($discovery) { 'Discovery' } else { 'Postfach' }) "$($m.RecipientTypeDetails)" $m.DisplayName "$($m.Identity)" 'ja' $befehl $hinweis))
    }
    $umzugMitPostfach = @($funde | ForEach-Object { $_.Identity })

    $sonder = @(
        @{ Schalter = 'Arbitration';  Blockiert = 'ja'; Hinweis = 'nur beim Entfernen des letzten Exchange-Servers'
           Befehl = 'Remove-Mailbox -Identity {0} -Arbitration -RemoveArbitrationMailboxWithOABsAllowed -RemoveLastArbitrationMailboxAllowed' }
        @{ Schalter = 'AuditLog';     Blockiert = 'ja'; Hinweis = ''; Befehl = 'Remove-Mailbox -Identity {0} -AuditLog' }
        @{ Schalter = 'PublicFolder'; Blockiert = 'ja'; Hinweis = 'erst nach der Public-Folder-Migration'; Befehl = 'Remove-Mailbox -Identity {0} -PublicFolder' }
        # Health-Postfächer stehen nicht in Microsofts Liste der Blocker; ob sie stören, ist offen.
        @{ Schalter = 'Monitoring';   Blockiert = 'unklar'; Hinweis = 'Health-Postfach, nur nötig, wenn sich die Datenbank sonst nicht entfernen lässt'; Befehl = 'Disable-Mailbox -Identity {0}' }
    )
    foreach ($s in $sonder) {
        $p = @{ Database = $Database; ResultSize = 'Unlimited'; ErrorAction = 'Stop'; $s.Schalter = $true }
        foreach ($m in @(Get-Mailbox @p)) {
            $id = ConvertTo-PsLiteral "$($m.Identity)"
            $befehl = $s.Befehl -f $id; $hinweis = $s.Hinweis
            if ($ziel -and $s.Schalter -ne 'Monitoring') {
                $befehl = "Get-Mailbox -Identity $id -$($s.Schalter) | New-MoveRequest -TargetDatabase $ziel"; $hinweis = ''
            }
            $funde.Add((New-Occupant $Database $s.Schalter "$($m.RecipientTypeDetails)" $m.DisplayName "$($m.Identity)" $s.Blockiert $befehl $hinweis))
        }
    }

    # Archive: beide Wege wie in Microsofts Anleitung, doppelte Treffer nur einmal.
    $archive = @(Get-Mailbox -Archive -Database $Database -ResultSize Unlimited -ErrorAction Stop)
    $archive += @($AllMailboxes | Where-Object { "$($_.ArchiveDatabase)" -eq $Database })
    $gesehen = @{}
    foreach ($m in $archive) {
        $key = "$($m.Identity)"
        if ($gesehen.ContainsKey($key)) { continue }
        $gesehen[$key] = $true
        $id = ConvertTo-PsLiteral $key
        if ($ziel -and $key -in $umzugMitPostfach) { $befehl = ''; $hinweis = 'zieht mit dem Postfach um' }
        elseif ($ziel) { $befehl = "New-MoveRequest -Identity $id -ArchiveOnly -ArchiveTargetDatabase $ziel"; $hinweis = '' }
        else { $befehl = "Disable-Mailbox -Identity $id -Archive"; $hinweis = 'trennt das Archiv, der Inhalt geht mit der Datenbank verloren' }
        $funde.Add((New-Occupant $Database 'Archiv' "$($m.RecipientTypeDetails)" $m.DisplayName $key 'ja' $befehl $hinweis))
    }

    # Getrennte Postfächer liest nur Get-MailboxStatistics - und das nur bei eingehängter DB.
    if ($Mounted) {
        foreach ($st in @(Get-MailboxStatistics -Database $Database -ErrorAction Stop | Where-Object { "$($_.DisconnectReason)" -in 'SoftDeleted', 'Disabled' })) {
            $funde.Add((New-Occupant $Database "$($st.DisconnectReason)" '' $st.DisplayName "$($st.MailboxGuid)" 'nein' '' 'blockiert nicht; Inhalt geht mit der Datenbank verloren (bei Bedarf vorher New-MailboxRestoreRequest)'))
        }
    }

    # Einzeln in die Pipeline - der Aufrufer sammelt mit @(...).
    $funde.ToArray()
}

function Exit-Tool([int]$Code) { Wait-ToolWindow; exit $Code }

# Grund zeigen, bevor sich das Fenster schließt. Der Fehler selbst bleibt für den Aufrufer erhalten.
trap { Write-Host "`n$($_.Exception.Message)" -ForegroundColor Red; Wait-ToolWindow; break }

# ------------------------------------------------------------------------------------------
# Ablauf
# ------------------------------------------------------------------------------------------

$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Postfachdatenbank prüfen' 'Mailbox database check') + "  -  $script:BlogUrl" } catch { }

# Bei mehreren Domänen sonst nur die eigene - Postfächer anderer Domänen fehlten in der Liste.
try {
    Set-ADServerSettings -ViewEntireForest $true -ErrorAction Stop
    $alleDbs = @(Get-MailboxDatabase -Status -ErrorAction Stop)
} catch {
    Write-Warning (Get-ToolText "Nicht prüfbar, die Datenbanken lassen sich nicht abfragen: $($_.Exception.Message)" "Not verifiable, the databases cannot be queried: $($_.Exception.Message)")
    Exit-Tool 3
}
if ($Database) {
    $unbekannt = @($Database | Where-Object { $_ -notin @($alleDbs.Name) })
    if ($unbekannt) {
        Write-Warning ((Get-ToolText "Unbekannte Datenbank: {0}. Vorhanden: {1}" "Unknown database: {0}. Available: {1}") -f ($unbekannt -join ', '), (@($alleDbs.Name) -join ', '))
        Exit-Tool 2
    }
    $wahl = @($alleDbs | Where-Object { $_.Name -in $Database })
} else {
    if (-not (Test-ToolInteractive)) {
        Write-Warning (Get-ToolText 'Keine Datenbank angegeben - nichts geprüft. Ohne Rückfrage bitte -Database übergeben.' 'No database specified - nothing checked. Without a prompt, please pass -Database.')
        exit 2
    }
    if (-not $alleDbs) { Write-Warning (Get-ToolText 'Es gibt keine Postfachdatenbank - nichts geprüft.' 'There is no mailbox database - nothing checked.'); Exit-Tool 2 }
    $namen = if (Get-Command Out-GridView -ErrorAction SilentlyContinue) {
        @($alleDbs | Select-Object Name, Server, Mounted |
          Out-GridView -PassThru -Title (Get-ToolText 'Datenbank(en) zum Prüfen wählen (Mehrfachauswahl mit Strg)' 'Choose database(s) to check (multi-select with Ctrl)') | ForEach-Object { $_.Name })
    } else {
        # Server Core hat kein Out-GridView.
        Write-Host (Get-ToolText 'Postfachdatenbanken:' 'Mailbox databases:') -ForegroundColor Cyan
        for ($i = 0; $i -lt $alleDbs.Count; $i++) { Write-Host ('  {0}  {1}  ({2})' -f ($i + 1), $alleDbs[$i].Name, $alleDbs[$i].Server) }
        $antwort = Read-ToolValue -Prompt (Get-ToolText 'Welche prüfen? (Nummern mit Komma, oder leer = alle)' 'Which to check? (numbers separated by commas, or empty = all)') -Default 'alle' -ParameterName 'Database' -Check {
            param($v)
            if ($v -ne 'alle' -and @($v -split ',' | Where-Object { $_.Trim() -notmatch '^[1-9]\d{0,3}$' -or [int]$_ -gt $alleDbs.Count }).Count) { (Get-ToolText "Bitte leer lassen (= alle) oder Nummern von 1 bis $($alleDbs.Count) eingeben." "Please leave empty (= all) or enter numbers from 1 to $($alleDbs.Count).") }
        }
        if ($antwort -eq 'alle') { @($alleDbs.Name) } else { @($antwort -split ',' | ForEach-Object { $alleDbs[[int]$_ - 1].Name } | Select-Object -Unique) }
    }
    if (-not $namen) {
        Write-Warning (Get-ToolText 'Keine Datenbank gewählt - nichts geprüft.' 'No database selected - nothing checked.')
        Exit-Tool 2
    }
    $wahl = @($alleDbs | Where-Object { $_.Name -in $namen })
    Write-Host ((Get-ToolText 'Beim nächsten Mal direkt: .\{0} -Database {1}' 'Next time directly: .\{0} -Database {1}') -f (Split-Path $PSCommandPath -Leaf), (@($wahl | ForEach-Object { ConvertTo-PsLiteral $_.Name }) -join ', '))
}

# Ziel für Umzugsvorschläge: eine eingehängte Datenbank, die nicht selbst geleert werden soll.
$umzugsziel = @($alleDbs | Where-Object { $_.Mounted -and -not $_.Recovery -and $_.Name -notin @($wahl.Name) } | ForEach-Object { $_.Name })[0]

# Einmal für alle Datenbanken: Archive, deren Hauptpostfach woanders liegt.
try { $alleMbx = @(Get-Mailbox -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ArchiveDatabase }) }
catch {
    Write-Warning (Get-ToolText "Nicht prüfbar, die Postfächer der Organisation lassen sich nicht abfragen: $($_.Exception.Message)" "Not verifiable, the organization's mailboxes cannot be queried: $($_.Exception.Message)")
    Exit-Tool 3
}

$ergebnis = @()
$nichtPruefbar = @()
foreach ($db in $wahl) {
    Write-Host ''
    Write-Host (Get-ToolText "Prüfe Datenbank: $($db.Name)" "Checking database: $($db.Name)") -ForegroundColor Cyan
    $mounted = [bool]$db.Mounted
    if (-not $mounted) {
        Write-Warning (Get-ToolText "$($db.Name) ist nicht eingehängt: getrennte Postfächer (soft-deleted, disabled) lassen sich nicht prüfen." "$($db.Name) is not mounted: disconnected mailboxes (soft-deleted, disabled) cannot be checked.")
    }

    try { $funde = @(Get-DatabaseOccupant -Database $db.Name -AllMailboxes $alleMbx -Mounted $mounted -MoveTarget $umzugsziel) }
    catch {
        $nichtPruefbar += $db.Name
        Write-Host (Get-ToolText "  NICHT PRÜFBAR: $($_.Exception.Message)" "  NOT VERIFIABLE: $($_.Exception.Message)") -ForegroundColor Red
        Write-Host (Get-ToolText '  Ob die Datenbank leer ist, steht nicht fest. Nicht entfernen, bevor die Abfrage gelingt.' '  Whether the database is empty is not certain. Do not remove it before the query succeeds.') -ForegroundColor Red
        continue
    }
    $ergebnis += $funde
    $block  = @($funde | Where-Object { $_.Blockiert -eq 'ja' })
    $unklar = @($funde | Where-Object { $_.Blockiert -eq 'unklar' })

    if (-not $funde -and -not $mounted) {
        Write-Host (Get-ToolText '  Keine blockierenden Postfächer. Ob getrennte Postfächer darin liegen, ist nicht prüfbar, solange die Datenbank nicht eingehängt ist.' '  No blocking mailboxes. Whether disconnected mailboxes remain cannot be checked while the database is not mounted.') -ForegroundColor Yellow
        continue
    }
    if (-not $funde) {
        Write-Host (Get-ToolText '  Leer. Die Datenbank kann entfernt werden.' '  Empty. The database can be removed.') -ForegroundColor Green
        continue
    }
    if ($block) {
        Write-Host ((Get-ToolText "  {0} blockierend, {1} unklar." "  {0} blocking, {1} unclear.") -f $block.Count, $unklar.Count) -ForegroundColor Yellow
    } elseif ($unklar) {
        Write-Host ((Get-ToolText "  0 blockierend, {0} unklar (Health-Postfächer). Sie stehen nicht in Microsofts Liste der Hindernisse;" "  0 blocking, {0} unclear (health mailboxes). They are not on Microsoft's list of blockers;") -f $unklar.Count) -ForegroundColor Yellow
        Write-Host (Get-ToolText '  ob sie stören, ist offen. Remove-MailboxDatabase bricht ab, falls doch.' '  whether they interfere is open. Remove-MailboxDatabase aborts if they do.') -ForegroundColor Yellow
    } else {
        Write-Host (Get-ToolText '  Keine blockierenden Postfächer. Nur getrennte Postfächer, deren Inhalt mit der Datenbank verloren geht:' '  No blocking mailboxes. Only disconnected mailboxes whose content is lost with the database:') -ForegroundColor Green
    }
    $spalten = @(
        @{ Label = (Get-ToolText 'Typ' 'Type');          Expression = { $_.Typ } }
        @{ Label = 'Detail';                             Expression = { $_.Detail } }
        @{ Label = 'Name';                               Expression = { $_.Name } }
        @{ Label = (Get-ToolText 'Blockiert' 'Blocked'); Expression = { $_.Blockiert } }
    )
    $funde | Sort-Object Blockiert, Typ, Name | Format-Table $spalten -AutoSize | Out-Host
    if ($block -or $unklar) {
        Write-Host (Get-ToolText '  Vorschläge (nichts wurde ausgeführt). Zeilen mit # sind Hinweise:' '  Suggestions (nothing was executed). Lines with # are notes:')
        if ($umzugsziel -and $block) { Write-Host (Get-ToolText "    # Ziel $umzugsziel ist ein Vorschlag. Beim letzten Exchange-Server stattdessen entfernen oder migrieren." "    # Target $umzugsziel is a suggestion. On the last Exchange server, remove or migrate instead.") }
        foreach ($f in @($block) + @($unklar)) {
            if ($f.Hinweis) { Write-Host "    # $($f.Name): $($f.Hinweis)" }
            if ($f.Befehl)  { Write-Host "    $($f.Befehl)" }
        }
    }
}

if ($PassThru) { $ergebnis }
if (@($ergebnis | Where-Object { $_.Blockiert -ne 'nein' }).Count -gt 0) { Exit-Tool 1 }
if ($nichtPruefbar) { Write-Warning ((Get-ToolText "Nicht prüfbar: {0}" "Not verifiable: {0}") -f ($nichtPruefbar -join ', ')); Exit-Tool 3 }
Exit-Tool 0
