<#
.SYNOPSIS
    Documents an on-premises Exchange organization as CSV and text files.

.DESCRIPTION
    Reads servers, databases, organization, mailboxes, groups, transport, policies, hybrid configuration and
    recipients of the whole forest and writes them to EXOnprem-Doku next to the script. It only reads.

    A query that fails does not stop the run. The file then contains NOT DETERMINED with the reason, and
    NotDetermined.csv lists all failed queries. If the organization itself cannot be read, nothing is written.

    Without parameters the script asks for the parts that take long. It needs Windows PowerShell 5.1 and the
    Exchange Management Shell.

.PARAMETER includeMailboxFolderPermissions
    Also reads the permissions of every mailbox folder. One query per folder, the slowest part.

.PARAMETER includeInboxRules
    Also reads the inbox rules. One query per mailbox.

.PARAMETER includeMobileDevices
    Also reads the mobile devices. One query per mailbox.

.EXAMPLE
    .\Get-ExchangeDocumentation.ps1
    Asks for the scope and documents the organization.

.EXAMPLE
    .\Get-ExchangeDocumentation.ps1 -includeInboxRules -includeMobileDevices
    Standard scope plus inbox rules and mobile devices, without a question.
#>

param(
    [switch]$includeMailboxFolderPermissions,
    [switch]$includeInboxRules,
    [switch]$includeMobileDevices
)

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.2.0'

# Rückfragen und Modulinstallation: Block aus build/Prolog.Start.ps1, gepflegt von build/Sync-Prolog.ps1.
# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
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

function Wait-RunEnd {
    # Keeps the window open after "Run with PowerShell". PowerShell itself would show an error only after the
    # wait, when the window closes, so it is shown before.
    param([string]$ErrorText)
    if ($ErrorText -and [Environment]::CommandLine -match '\.ps1' -and [Environment]::CommandLine -notmatch '-noe') { Write-Host "`n$ErrorText" -ForegroundColor Red }
    Wait-ToolWindow
}

# The prolog switches to the invariant culture; numbers and dates in the files follow the system.
$systemCulture = [Threading.Thread]::CurrentThread.CurrentCulture
$script:RequiredCmdlets = @('Get-OrganizationConfig', 'Get-ExchangeServer', 'Get-Mailbox')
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
} catch { Wait-RunEnd $_.Exception.Message; throw }
[Threading.Thread]::CurrentThread.CurrentCulture = $systemCulture

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Exchange-Dokumentation' 'Exchange documentation') + "  -  $script:BlogUrl" } catch { }

$FormatEnumerationLimit = -1
$sep         = [char]0x00A7  # §  — multi-value separator within CSV fields
$csvDelim    = ";"
$csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 7) { "utf8BOM" } else { "UTF8" }  # PS5.1 UTF8 already includes BOM

#region Functions

function ConvertTo-FlatObject {
    param(
        [Parameter(ValueFromPipeline)]
        $InputObject,
        [string]$Separator = $sep
    )
    process {
        if ($null -eq $InputObject) { return }
        $hash = [ordered]@{}
        foreach ($prop in $InputObject.PSObject.Properties) {
            $val = $prop.Value
            # Exactly one branch may answer: a string and an array are IEnumerable as well, and two
            # answers for one property end up as "System.Object[]" in the CSV.
            $hash[$prop.Name] = if ($null -eq $val) { "" }
                elseif ($val -is [string]) { $val }
                elseif ($val -is [System.Collections.IEnumerable]) {
                    try {
                        $parts = [System.Collections.Generic.List[string]]::new()
                        $enum = ([System.Collections.IEnumerable]$val).GetEnumerator()
                        while ($enum.MoveNext()) { $parts.Add([string]$enum.Current) }
                        $parts -join $Separator
                    } catch { [string]$val }
                }
                else { "$val" }
        }
        [pscustomobject]$hash
    }
}

function Convert-BytesToSizeString {
    param([long]$Bytes)
    $units = "B","KB","MB","GB","TB","PB"
    $size  = [double]$Bytes
    $i     = 0
    while ($size -ge 1024 -and $i -lt ($units.Count - 1)) { $size /= 1024; $i++ }
    $s = [System.String]::Format([System.Globalization.CultureInfo]::InvariantCulture, "{0:0.##}", $size)
    return "$s $($units[$i])"
}

function Get-EXKey {
    # Unique text for -Identity. The Exchange Management Shell delivers copies of the objects, and no
    # cmdlet accepts such a copy as identity. The name alone can be ambiguous.
    param($InputObject)
    foreach ($p in 'DistinguishedName', 'Guid', 'Identity') { if ("$($InputObject.$p)") { return "$($InputObject.$p)" } }
}

function ConvertTo-EXBytes {
    # Size in bytes: from the object, or from its text "1.2 GB (1,234,567 bytes)" in the Exchange Management Shell.
    param($Size)
    if ("$Size" -match '\(([\d.,\s\u00A0\u202F'']+)\s*[Bb]ytes') { return [long]($Matches[1] -replace '\D') }
    if ($Size -and $Size.Value -and $Size.Value.PSObject.Methods['ToBytes']) { return $Size.Value.ToBytes() }
}

function Test-EXSelf {
    # Is this the account "SELF", which every mailbox has?
    param($User)
    return "$User" -match '(^|\\)(SELF|SELBST)$'
}

$script:QueryErrors = [ordered]@{}   # "query|message" -> query, message, count, first target

function Add-EXQueryError {
    param([string]$Query, [string]$Target, [string]$Message)
    $key = "$Query|$Message"
    if ($script:QueryErrors.Contains($key)) { $script:QueryErrors[$key].Count++; return }
    $script:QueryErrors[$key] = [pscustomobject]@{ Query = $Query; Count = 1; FirstTarget = $Target; Message = $Message }
}

function Get-EXQueryError {
    # First error message of these queries, $null if all of them were answered.
    param([string[]]$Query)
    $hit = @($script:QueryErrors.Values | Where-Object { $_.Query -in $Query })
    if ($hit) { return "$($hit[0].Query): $(("$($hit[0].Message)" -replace '\s+', ' ').Trim())" }
}

function Invoke-EXQuery {
    <#
      Runs a query and passes its output on. Errors are recorded instead of swallowed, otherwise
      a failed query would look like "nothing configured" in the documentation.
    #>
    param([string]$QueryName, [scriptblock]$QueryBlock, [string]$QueryTarget)
    try {
        & $QueryBlock 2>&1 | ForEach-Object {
            if ($_ -is [System.Management.Automation.ErrorRecord]) { Add-EXQueryError $QueryName $QueryTarget $_.Exception.Message }
            else { $_ }
        }
    } catch { Add-EXQueryError $QueryName $QueryTarget $_.Exception.Message }
}

function Get-EXState {
    # Text for the summary: a failed query is neither YES nor NO.
    param($Value, [string]$Query, [string]$Yes = 'YES', [string]$No = 'NO')
    if ($Value) { return $Yes }
    $reason = Get-EXQueryError $Query
    if ($reason) { "NOT DETERMINED ($reason)" } else { $No }
}

function Export-EXData {
    [CmdletBinding()]
    param(
        [Parameter(ValueFromPipeline)]
        $Data,
        [Parameter(Mandatory)]
        [string]$FileName,
        [string[]]$Query
    )
    # -Query: queries behind this file. If one failed, an empty file says so instead of looking like "none".
    begin   { $buf = [System.Collections.Generic.List[PSObject]]::new() }
    process { if ($null -ne $Data) { $buf.Add($Data) } }
    end {
        $path = Join-Path $logpath ($Kunde + "_" + $FileName)
        $count  = $buf.Count
        $reason = Get-EXQueryError $Query
        if ($reason -and $count -eq 0) { $buf.Add([pscustomobject]@{ Info = "NOT DETERMINED: $reason" }) }
        $buf | Export-Csv $path -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Force
        if ($reason) { Write-Host "    -> $($Kunde)_$FileName  ($count records, INCOMPLETE: $reason)" -ForegroundColor Yellow }
        else         { Write-Host "    -> $($Kunde)_$FileName  ($count records)" }
    }
}

function Get-MailboxFolderPermissionsForAllFolders {
    param(
        [Parameter(Mandatory)]
        $Mailbox
    )
    $smtp    = [string]$Mailbox.PrimarySmtpAddress
    $skip    = "Recoverable Items","SubstrateHolds","Purges","Deletions","Calendar Logging","Versions"
    $special = "Top of Information Store","Oberste Ebene des Informationsspeichers",
               "Haut de la banque d'informations","Bovenste map van gegevensarchief"

    $stats   = @(Invoke-EXQuery 'Get-MailboxFolderStatistics' { Get-MailboxFolderStatistics -Identity (Get-EXKey $Mailbox) } $smtp)
    $results = [System.Collections.Generic.List[PSObject]]::new()
    $total   = $stats.Count
    $i       = 0

    foreach ($folder in $stats) {
        $i++
        Write-Progress -Activity "Folder permissions [$smtp]" -ParentId 1 `
            -PercentComplete ($i / $total * 100) -Status "$i/$total - $($folder.Name)"

        # Extract relative folder path: everything after the first backslash in Identity.
        # Identity format from Get-MailboxFolderStatistics is "{DisplayName|GUID}\{FolderName}\..."
        # We always use $smtp as the mailbox part — avoids display-name / GUID ambiguity.
        $identityStr  = $folder.Identity.ToString()
        $backslashPos = $identityStr.IndexOf('\')
        if ($backslashPos -lt 0) { continue }

        $relativePart = $identityStr.Substring($backslashPos + 1)
        $topFolder    = $relativePart.Split('\')[0]

        if ($topFolder -in $skip) { continue }

        # Top-of-store maps to "smtp:\", all others to "smtp:\relative\path"
        $folderPath = if ($topFolder -in $special) { "$($smtp):\" } else { "$($smtp):\$relativePart" }

        $perms = Invoke-EXQuery 'Get-MailboxFolderPermission' { Get-MailboxFolderPermission $folderPath } $folderPath
        if (-not $perms) { continue }

        foreach ($p in $perms) {
            if ([string]$p.User -match "Default|Standard|Anonym") { continue }
            # Safe AccessRights enumeration — avoids PS 5.1 SZArrayEnumerator pipeline issue
            $arParts = [System.Collections.Generic.List[string]]::new()
            try {
                $arEnum = ([System.Collections.IEnumerable]$p.AccessRights).GetEnumerator()
                while ($arEnum.MoveNext()) { $arParts.Add([string]$arEnum.Current) }
            } catch { $arParts.Add([string]$p.AccessRights) }

            $results.Add([pscustomobject]@{
                Mailbox                = $smtp
                FolderName             = $folder.Name
                FolderPath             = $folderPath
                User                   = [string]$p.User
                AccessRights           = $arParts -join $sep
                SharingPermissionFlags = [string]$p.SharingPermissionFlags
            })
        }
    }
    Write-Host (Get-ToolText "    [$smtp] $total Ordner geprüft, $($results.Count) eigene Berechtigungen gefunden" "    [$smtp] $total folders scanned, $($results.Count) custom permissions found")
    Write-Progress -Activity "Folder permissions [$smtp]" -ParentId 1 -Completed
    return $results
}

#endregion Functions

#region Init

# Without the organization there is nothing to document: stop before a file is written.
try {
    $OrgSettings = Get-OrganizationConfig -ErrorAction Stop
    $Kunde       = "$($OrgSettings.Name)"
    if (-not $Kunde) { throw 'no answer' }
} catch {
    $reason = Get-ToolText "Die Exchange-Organisation ist nicht lesbar, es wurde nichts geschrieben: $($_.Exception.Message)" "The Exchange organization cannot be read, nothing was written: $($_.Exception.Message)"
    Wait-RunEnd $reason
    throw $reason
}

# Without parameters: ask for the parts that take one query per mailbox or folder
$asked = -not $PSBoundParameters.Count -and (Test-ToolInteractive)
if ($asked) {
    Write-Host (Get-ToolText "Organisation: $Kunde. Dieses Skript liest nur, es ändert nichts." "Organization: $Kunde. This script only reads, it changes nothing.")
    $what = Read-ToolChoice -Prompt (Get-ToolText 'Was soll dokumentiert werden?' 'What should be documented?') -Options @(
        (Get-ToolText 'Standard: alles außer den folgenden Teilen' 'Standard: everything except the parts below')
        (Get-ToolText 'Standard plus Berechtigungen jedes Postfachordners, Posteingangsregeln und Mobilgeräte (dauert viel länger)' 'Standard plus permissions of every mailbox folder, inbox rules and mobile devices (takes much longer)')
        (Get-ToolText 'Jeden Teil einzeln wählen' 'Choose each part'))
    if ($what -eq 1) { $includeMailboxFolderPermissions = $true; $includeInboxRules = $true; $includeMobileDevices = $true }
    if ($what -eq 2) {
        $includeMailboxFolderPermissions = Read-ToolYesNo -Prompt (Get-ToolText 'Berechtigungen jedes Postfachordners (eine Abfrage je Ordner, langsamster Teil)?' 'Permissions of every mailbox folder (one query per folder, slowest part)?')
        $includeInboxRules    = Read-ToolYesNo -Prompt (Get-ToolText 'Posteingangsregeln (eine Abfrage je Postfach)?' 'Inbox rules (one query per mailbox)?')
        $includeMobileDevices = Read-ToolYesNo -Prompt (Get-ToolText 'Mobilgeräte (eine Abfrage je Postfach)?' 'Mobile devices (one query per mailbox)?')
    }
    $command = '.\Get-ExchangeDocumentation.ps1'
    if ($includeMailboxFolderPermissions) { $command += ' -includeMailboxFolderPermissions' }
    if ($includeInboxRules)               { $command += ' -includeInboxRules' }
    if ($includeMobileDevices)            { $command += ' -includeMobileDevices' }
    Write-Host (Get-ToolText "`nNächstes Mal direkt:`n  $command" "`nNext time directly:`n  $command") -ForegroundColor Cyan
}

$logpath     = "$PSScriptRoot\EXOnprem-Doku"
if (-not (Test-Path $logpath)) { New-Item -ItemType Directory -Path $logpath | Out-Null }
Push-Location $logpath

$runStart = Get-Date
Write-Host (Get-ToolText "`nExchange-On-Premises-Dokumentation v3.2" "`nExchange On-Premises Documentation v3.2") -ForegroundColor White
Write-Host (Get-ToolText "Organisation  : $Kunde"   "Organization  : $Kunde")
Write-Host (Get-ToolText "Ausgabepfad   : $logpath" "Output path   : $logpath")
Write-Host (Get-ToolText "Gestartet     : $runStart" "Started       : $runStart")
Write-Host ("-" * 60)

# All domains of the forest, not only the one of this server. Set back at the end.
$adSettings = Invoke-EXQuery 'Get-ADServerSettings' { Get-ADServerSettings -ErrorAction Stop }
Invoke-EXQuery 'Set-ADServerSettings' { Set-ADServerSettings -ViewEntireForest $true -ErrorAction Stop }

#endregion Init

# ============================================================
#region Infrastructure
# ============================================================
Write-Host (Get-ToolText "`n## [1/9] Infrastruktur ##" "`n## [1/9] Infrastructure ##") -ForegroundColor Cyan
$sectionStart = Get-Date

$exServers = Invoke-EXQuery 'Get-ExchangeServer' { Get-ExchangeServer }
$exServers | ConvertTo-FlatObject | Export-EXData -FileName "Infrastructure_ExchangeServers.csv" -Query 'Get-ExchangeServer'

Invoke-EXQuery 'Get-MailboxDatabase' { Get-MailboxDatabase -Status } |
    ConvertTo-FlatObject | Export-EXData -FileName "Infrastructure_MailboxDatabases.csv" -Query 'Get-MailboxDatabase'

Invoke-EXQuery 'Get-DatabaseAvailabilityGroup' { Get-DatabaseAvailabilityGroup } |
    ConvertTo-FlatObject | Export-EXData -FileName "Infrastructure_DAG.csv" -Query 'Get-DatabaseAvailabilityGroup'

# Certificates from all Exchange servers
$certList = [System.Collections.Generic.List[PSObject]]::new()
foreach ($srv in $exServers) {
    $certs = Invoke-EXQuery 'Get-ExchangeCertificate' { Get-ExchangeCertificate -Server $srv.Name } $srv.Name
    foreach ($c in $certs) {
        $flat = $c | ConvertTo-FlatObject
        $flat | Add-Member -MemberType NoteProperty -Name 'Server' -Value $srv.Name -Force
        $certList.Add($flat)
    }
}
$certList | Export-EXData -FileName "Infrastructure_ExchangeCertificates.csv" -Query 'Get-ExchangeServer', 'Get-ExchangeCertificate'

# Client Access URLs (virtual directories) from all CAS servers
$vDirList  = [System.Collections.Generic.List[PSObject]]::new()
$casServers = $exServers | Where-Object { $_.IsClientAccessServer }

# vDir types accessible via -Server parameter
$vDirTypes = @(
    [pscustomobject]@{ Type = "OWA";        Cmd = "Get-OwaVirtualDirectory"           }
    [pscustomobject]@{ Type = "ECP";        Cmd = "Get-EcpVirtualDirectory"           }
    [pscustomobject]@{ Type = "EWS";        Cmd = "Get-WebServicesVirtualDirectory"   }
    [pscustomobject]@{ Type = "MAPI";       Cmd = "Get-MapiVirtualDirectory"          }
    [pscustomobject]@{ Type = "ActiveSync"; Cmd = "Get-ActiveSyncVirtualDirectory"    }
    [pscustomobject]@{ Type = "OAB";        Cmd = "Get-OabVirtualDirectory"           }
    [pscustomobject]@{ Type = "PowerShell"; Cmd = "Get-PowerShellVirtualDirectory"    }
)

foreach ($srv in $casServers) {
    foreach ($vt in $vDirTypes) {
        $vdirs = Invoke-EXQuery $vt.Cmd { & $vt.Cmd -Server $srv.Name } $srv.Name
        foreach ($vd in $vdirs) {
            $vDirList.Add([pscustomobject]@{
                Server      = $srv.Name
                vDirType    = $vt.Type
                Name        = $vd.Name
                InternalUrl = [string]$vd.InternalUrl
                ExternalUrl = [string]$vd.ExternalUrl
            })
        }
    }
    # Autodiscover is not a classic vDir — lives on Get-ClientAccessService
    $cas = Invoke-EXQuery 'Get-ClientAccessService' { Get-ClientAccessService $srv.Name } $srv.Name
    if ($cas) {
        $vDirList.Add([pscustomobject]@{
            Server      = $srv.Name
            vDirType    = "Autodiscover"
            Name        = "Autodiscover"
            InternalUrl = [string]$cas.AutoDiscoverServiceInternalUri
            ExternalUrl = ""
        })
    }
}
$vDirList | Export-EXData -FileName "Infrastructure_ClientAccessURLs.csv" -Query (@('Get-ExchangeServer', 'Get-ClientAccessService') + $vDirTypes.Cmd)

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Infrastructure

# ============================================================
#region HybridConfig
# ============================================================
Write-Host (Get-ToolText "`n## [2/9] Hybridkonfiguration ##" "`n## [2/9] Hybrid Configuration ##") -ForegroundColor Cyan
$sectionStart = Get-Date

$hybridConfig = Invoke-EXQuery 'Get-HybridConfiguration' { Get-HybridConfiguration }

if ($hybridConfig) {
    $hybridConfig | ConvertTo-FlatObject | Export-EXData -FileName "Hybrid_HybridConfiguration.csv"
} else {
    [pscustomobject]@{ Info = (Get-EXState $null 'Get-HybridConfiguration' -No 'No hybrid configuration found') } |
        Export-EXData -FileName "Hybrid_HybridConfiguration.csv"
}

$intraOrgConns = Invoke-EXQuery 'Get-IntraOrganizationConnector' { Get-IntraOrganizationConnector }
$intraOrgConns | ConvertTo-FlatObject | Export-EXData -FileName "Hybrid_IntraOrgConnectors.csv" -Query 'Get-IntraOrganizationConnector'

Invoke-EXQuery 'Get-AuthServer' { Get-AuthServer } |
    ConvertTo-FlatObject | Export-EXData -FileName "Hybrid_AuthServers.csv" -Query 'Get-AuthServer'
Invoke-EXQuery 'Get-FederationTrust' { Get-FederationTrust } |
    ConvertTo-FlatObject | Export-EXData -FileName "Hybrid_FederationTrusts.csv" -Query 'Get-FederationTrust'
Invoke-EXQuery 'Get-OrganizationRelationship' { Get-OrganizationRelationship } |
    ConvertTo-FlatObject | Export-EXData -FileName "Hybrid_OrganizationRelationships.csv" -Query 'Get-OrganizationRelationship'

# Human-readable hybrid summary
$hmaEnabled = $intraOrgConns | Where-Object { $_.Enabled -eq $true }
$oAuthServer = Invoke-EXQuery 'Get-AuthServer' { Get-AuthServer } | Where-Object { $_.Name -like "*ACS*" -or $_.AuthMetadataUrl -like "*.microsoft.com*" }
$fedTrust = Invoke-EXQuery 'Get-FederationTrust' { Get-FederationTrust }
$summaryLines = @(
    "=== HYBRID SUMMARY ==="
    "Organisation             : $Kunde"
    "Generated                : $(Get-Date)"
    "---"
    "Hybrid deployed          : $(Get-EXState $hybridConfig 'Get-HybridConfiguration')"
)
if ($hybridConfig) {
    $summaryLines += "Hybrid Features          : $($hybridConfig.Features)"
    $summaryLines += "Centralized Mail Transport: $($hybridConfig.CentralizedTransportEnabled)"
    $summaryLines += "HybridDomains            : $(($hybridConfig.Domains | ForEach-Object {"$_"}) -join ', ')"
    $summaryLines += "SendingTransportServers  : $(($hybridConfig.SendingTransportServers | ForEach-Object {"$_"}) -join ', ')"
    $summaryLines += "ReceivingTransportServers: $(($hybridConfig.ReceivingTransportServers | ForEach-Object {"$_"}) -join ', ')"
}
$summaryLines += "---"
$summaryLines += "Hybrid Modern Auth (HMA)  : $(Get-EXState $hmaEnabled 'Get-IntraOrganizationConnector' 'ENABLED (IntraOrgConnector active)' 'DISABLED or not configured')"
$summaryLines += "OAuth / AuthServer        : $(Get-EXState $oAuthServer 'Get-AuthServer')"
$summaryLines += "Federation Trust          : $(Get-EXState $fedTrust 'Get-FederationTrust')"
$summaryLines | Out-File (Join-Path $logpath ($Kunde + "_Hybrid_Summary.txt")) -Encoding $csvEncoding -Force
$summaryLines | ForEach-Object { Write-Host "  $_" }

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion HybridConfig

# ============================================================
#region Organization
# ============================================================
Write-Host (Get-ToolText "`n## [3/9] Organisation ##" "`n## [3/9] Organization ##") -ForegroundColor Cyan
$sectionStart = Get-Date

# Full OrgConfig (all properties — ConvertTo-FlatObject handles the wide output)
$OrgSettings | ConvertTo-FlatObject | Export-EXData -FileName "Org_OrganizationConfig.csv"

$acceptedDomains = Invoke-EXQuery 'Get-AcceptedDomain' { Get-AcceptedDomain }
$acceptedDomains | ConvertTo-FlatObject | Export-EXData -FileName "Org_AcceptedDomains.csv" -Query 'Get-AcceptedDomain'

Invoke-EXQuery 'Get-RemoteDomain' { Get-RemoteDomain } |
    ConvertTo-FlatObject | Export-EXData -FileName "Org_RemoteDomains.csv" -Query 'Get-RemoteDomain'
Invoke-EXQuery 'Get-EmailAddressPolicy' { Get-EmailAddressPolicy } |
    ConvertTo-FlatObject | Export-EXData -FileName "Org_EmailAddressPolicies.csv" -Query 'Get-EmailAddressPolicy'
Invoke-EXQuery 'Get-AddressList' { Get-AddressList } |
    ConvertTo-FlatObject | Export-EXData -FileName "Org_AddressLists.csv" -Query 'Get-AddressList'
Invoke-EXQuery 'Get-GlobalAddressList' { Get-GlobalAddressList } |
    ConvertTo-FlatObject | Export-EXData -FileName "Org_GlobalAddressLists.csv" -Query 'Get-GlobalAddressList'
Invoke-EXQuery 'Get-OfflineAddressBook' { Get-OfflineAddressBook } |
    ConvertTo-FlatObject | Export-EXData -FileName "Org_OfflineAddressBooks.csv" -Query 'Get-OfflineAddressBook'

# MX records for all accepted domains
$mxList = [System.Collections.Generic.List[PSObject]]::new()
foreach ($domain in $acceptedDomains) {
    $noMx = "(no MX record)"
    $mxRecords = $null
    try {
        $mxRecords = Resolve-DnsName $domain.DomainName -Type MX -ErrorAction Stop |
                     Where-Object { $_.Type -eq 'MX' } |
                     Sort-Object Preference
    } catch {
        # 9003 = name does not exist, 9501 = no such record. Anything else is a failed lookup.
        if ($_.Exception.NativeErrorCode -notin 9003, 9501) {
            $noMx = "(not determined: $($_.Exception.Message))"
            Add-EXQueryError 'Resolve-DnsName MX' "$($domain.DomainName)" $_.Exception.Message
        }
    }
    if ($mxRecords) {
        foreach ($mx in $mxRecords) {
            $mxList.Add([pscustomobject]@{
                AcceptedDomain = $domain.Name
                DomainName     = [string]$domain.DomainName
                DomainType     = [string]$domain.DomainType
                IsDefault      = $domain.Default
                MXHost         = $mx.NameExchange
                Preference     = $mx.Preference
            })
        }
    } else {
        $mxList.Add([pscustomobject]@{
            AcceptedDomain = $domain.Name
            DomainName     = [string]$domain.DomainName
            DomainType     = [string]$domain.DomainType
            IsDefault      = $domain.Default
            MXHost         = $noMx
            Preference     = ""
        })
    }
}
$mxList | Export-EXData -FileName "Org_MXRecords.csv" -Query 'Get-AcceptedDomain', 'Resolve-DnsName MX'

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Organization

# ============================================================
#region Transport
# ============================================================
Write-Host (Get-ToolText "`n## [4/9] Transport ##" "`n## [4/9] Transport ##") -ForegroundColor Cyan
$sectionStart = Get-Date

Invoke-EXQuery 'Get-ReceiveConnector' { Get-ReceiveConnector } |
    ConvertTo-FlatObject | Export-EXData -FileName "Transport_ReceiveConnectors.csv" -Query 'Get-ReceiveConnector'
Invoke-EXQuery 'Get-SendConnector' { Get-SendConnector } |
    ConvertTo-FlatObject | Export-EXData -FileName "Transport_SendConnectors.csv" -Query 'Get-SendConnector'

# Full transport rule export — conditions + actions expandiert
Invoke-EXQuery 'Get-TransportRule' { Get-TransportRule -ResultSize Unlimited } |
    ConvertTo-FlatObject | Export-EXData -FileName "Transport_TransportRules.csv" -Query 'Get-TransportRule'

Invoke-EXQuery 'Get-JournalRule' { Get-JournalRule } |
    ConvertTo-FlatObject | Export-EXData -FileName "Transport_JournalRules_Global.csv" -Query 'Get-JournalRule'

# Per-database journaling (second journaling level in Exchange, separate from transport rules)
$dbJournal = Invoke-EXQuery 'Get-MailboxDatabase' { Get-MailboxDatabase } |
    Where-Object { $_.JournalRecipient } |
    Select-Object Name, @{N="Server";E={[string]$_.Server}},
        @{N="JournalRecipient";E={[string]$_.JournalRecipient}}
if ($dbJournal) {
    $dbJournal | Export-EXData -FileName "Transport_JournalRules_PerDB.csv"
} else {
    Write-Host "    $(Get-EXState $null 'Get-MailboxDatabase' -No 'No per-database journaling configured')"
}

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Transport

# ============================================================
#region Policies
# ============================================================
Write-Host (Get-ToolText "`n## [5/9] Richtlinien ##" "`n## [5/9] Policies ##") -ForegroundColor Cyan
$sectionStart = Get-Date

Invoke-EXQuery 'Get-OwaMailboxPolicy' { Get-OwaMailboxPolicy } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_OwaMailboxPolicies.csv" -Query 'Get-OwaMailboxPolicy'
Invoke-EXQuery 'Get-MobileDeviceMailboxPolicy' { Get-MobileDeviceMailboxPolicy } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_MobileDevicePolicies.csv" -Query 'Get-MobileDeviceMailboxPolicy'

Invoke-EXQuery 'Get-RetentionPolicy' { Get-RetentionPolicy } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_RetentionPolicies.csv" -Query 'Get-RetentionPolicy'
Invoke-EXQuery 'Get-RetentionPolicyTag' { Get-RetentionPolicyTag } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_RetentionPolicyTags.csv" -Query 'Get-RetentionPolicyTag'

Invoke-EXQuery 'Get-IRMConfiguration' { Get-IRMConfiguration } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_IRMConfiguration.csv" -Query 'Get-IRMConfiguration'
Invoke-EXQuery 'Get-RMSTemplate' { Get-RMSTemplate } |
    ConvertTo-FlatObject | Export-EXData -FileName "Policies_RMSTemplates.csv" -Query 'Get-RMSTemplate'

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Policies

# ============================================================
#region Mailboxes
# ============================================================
Write-Host (Get-ToolText "`n## [6/9] Postfächer ##" "`n## [6/9] Mailboxes ##") -ForegroundColor Cyan
$sectionStart = Get-Date

Write-Host (Get-ToolText "  Lade alle Postfächer..." "  Loading all mailboxes...") -NoNewline
$users = @(Invoke-EXQuery 'Get-Mailbox' { Get-Mailbox -ResultSize Unlimited })
Write-Host (Get-ToolText " $($users.Count) gefunden." " $($users.Count) found.")

$users | Select-Object `
    UserPrincipalName, Identity, DisplayName, Alias,
    PrimarySmtpAddress,
    @{N="EmailAddresses";           E={ ($_.EmailAddresses            | ForEach-Object {"$_"}) -join $sep }},
    RecipientTypeDetails, AccountDisabled, IsInactiveMailbox,
    ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward,
    LitigationHoldEnabled, LitigationHoldDuration, LitigationHoldDate, LitigationHoldOwner,
    RetentionPolicy, RetentionHoldEnabled, EndDateForRetentionHold, StartDateForRetentionHold,
    SingleItemRecoveryEnabled,
    AuditEnabled,
    @{N="AuditAdmin";               E={ ($_.AuditAdmin               | ForEach-Object {"$_"}) -join $sep }},
    @{N="AuditDelegate";            E={ ($_.AuditDelegate            | ForEach-Object {"$_"}) -join $sep }},
    HiddenFromAddressListsEnabled,
    MaxSendSize, MaxReceiveSize,
    ProhibitSendQuota, ProhibitSendReceiveQuota, IssueWarningQuota, UseDatabaseQuotaDefaults,
    ArchiveStatus, ArchiveName, ArchiveDatabase,
    ExchangeUserAccountControl, Office, Database,
    CustomAttribute1, CustomAttribute2, CustomAttribute3,
    CustomAttribute4, CustomAttribute5,
    @{N="ExtensionCustomAttribute1";E={ ($_.ExtensionCustomAttribute1 | ForEach-Object {"$_"}) -join $sep }},
    @{N="ExtensionCustomAttribute2";E={ ($_.ExtensionCustomAttribute2 | ForEach-Object {"$_"}) -join $sep }} `
    | Export-EXData -FileName "Mailboxes_Mailboxes.csv" -Query 'Get-Mailbox'

# Mailbox counts by type
$countFile = Join-Path $logpath ($Kunde + "_Mailboxes_CountByType.csv")
$users | Group-Object RecipientTypeDetails | Select-Object Count, Name |
    Export-Csv $countFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding
Invoke-EXQuery 'Get-Mailbox -GroupMailbox' { Get-Mailbox -GroupMailbox -ResultSize Unlimited } |
    Group-Object RecipientTypeDetails | Select-Object Count, Name |
    Export-Csv $countFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Append
Invoke-EXQuery 'Get-Mailbox -PublicFolder' { Get-Mailbox -PublicFolder -ResultSize Unlimited } |
    Group-Object RecipientTypeDetails | Select-Object Count, Name |
    Export-Csv $countFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Append
Invoke-EXQuery 'Get-Mailbox -Archive' { Get-Mailbox -Archive -ResultSize Unlimited } |
    Group-Object RecipientTypeDetails | Select-Object Count, @{N="Name";E={"MBX with Archive"}} |
    Export-Csv $countFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Append
foreach ($q in 'Get-Mailbox', 'Get-Mailbox -GroupMailbox', 'Get-Mailbox -PublicFolder', 'Get-Mailbox -Archive') {
    if (Get-EXQueryError $q) {
        [pscustomobject]@{ Count = 'NOT DETERMINED'; Name = $q } |
            Export-Csv $countFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Append -Force
    }
}
Write-Host "    -> $($Kunde)_Mailboxes_CountByType.csv"

# --- Mailbox Permissions ---
Write-Host (Get-ToolText "  Sammle Postfachberechtigungen (FullAccess, SendAs, SendOnBehalf, Weiterleitung)..." "  Collecting mailbox permissions (FullAccess, SendAs, SendOnBehalf, Forwarding)...")
$total = $users.Count
$i     = 0

$fullAccessList = [System.Collections.Generic.List[PSObject]]::new()
$sendAsList     = [System.Collections.Generic.List[PSObject]]::new()

foreach ($user in $users) {
    $i++
    Write-Progress -Activity "Get-MailboxPermission / Get-ADPermission" `
        -PercentComplete ($i / $total * 100) -Status "$i/$total - $($user.Alias)"

    # FullAccess
    $fa = Invoke-EXQuery 'Get-MailboxPermission' { Get-MailboxPermission -Identity (Get-EXKey $user) } $user.UserPrincipalName |
          Where-Object { -not (Test-EXSelf $_.User) -and $_.IsInherited -eq $false }
    foreach ($p in $fa) {
        $fullAccessList.Add([pscustomobject]@{
            UserPrincipalName = $user.UserPrincipalName
            Identity          = [string]$p.Identity
            User              = [string]$p.User
            AccessRights      = ($p.AccessRights | ForEach-Object {"$_"}) -join $sep
        })
    }

    # SendAs. Get-RecipientPermission exists in Exchange Online only
    $sa = Invoke-EXQuery 'Get-ADPermission' { Get-ADPermission -Identity (Get-EXKey $user) } $user.UserPrincipalName |
          Where-Object { $_.ExtendedRights -like "*Send-As*" -and -not (Test-EXSelf $_.User) }
    foreach ($p in $sa) {
        $sendAsList.Add([pscustomobject]@{
            UserPrincipalName = $user.UserPrincipalName
            Identity          = [string]$p.Identity
            Trustee           = [string]$p.User
            AccessRights      = 'SendAs'
            Inherited         = [string]$p.IsInherited
            Deny              = [string]$p.Deny
        })
    }
}
Write-Progress -Activity "Get-MailboxPermission / Get-ADPermission" -Completed

$fullAccessList | Export-EXData -FileName "Mailboxes_FullAccess.csv" -Query 'Get-Mailbox', 'Get-MailboxPermission'
$sendAsList     | Export-EXData -FileName "Mailboxes_SendAs.csv" -Query 'Get-Mailbox', 'Get-ADPermission'

$users |
    Select-Object UserPrincipalName, Alias,
        @{N="GrantSendOnBehalfTo";E={ ($_.GrantSendOnBehalfTo | ForEach-Object {"$_"}) -join $sep }} |
    Where-Object { $_.GrantSendOnBehalfTo } |
    Export-EXData -FileName "Mailboxes_SendOnBehalf.csv" -Query 'Get-Mailbox'

$users |
    Select-Object UserPrincipalName, Alias, ForwardingAddress, ForwardingSmtpAddress, DeliverToMailboxAndForward |
    Where-Object { $_.ForwardingAddress -or $_.ForwardingSmtpAddress } |
    Export-EXData -FileName "Mailboxes_ForwardTo.csv" -Query 'Get-Mailbox'

# --- Mailbox Statistics ---
Write-Host (Get-ToolText "  Sammle Postfachstatistiken..." "  Collecting mailbox statistics...")
$i = 0
$mbxStatList = [System.Collections.Generic.List[PSObject]]::new()
$arcStatList = [System.Collections.Generic.List[PSObject]]::new()
$archiveUsers = $users | Where-Object { $_.ArchiveName }

foreach ($user in $users) {
    $i++
    Write-Progress -Activity "Get-MailboxStatistics" `
        -PercentComplete ($i / $total * 100) -Status "$i/$total - $($user.Alias)"
    $stats = Invoke-EXQuery 'Get-MailboxStatistics' { Get-MailboxStatistics -Identity (Get-EXKey $user) } $user.UserPrincipalName |
        Select-Object DisplayName, MailboxType, MailboxTypeDetail, Database,
            ItemCount, TotalItemSize,
            @{N="TotalItemSizeBytes";E={ConvertTo-EXBytes $_.TotalItemSize}},
            LastLoggedOnUserAccount, LastLogonTime
    if ($stats) {
        $stats | Add-Member -MemberType NoteProperty -Name 'UserPrincipalName' -Value $user.UserPrincipalName
        $mbxStatList.Add($stats)
    }
}
Write-Progress -Activity "Get-MailboxStatistics" -Completed
$mbxStatList | Select-Object UserPrincipalName, DisplayName, MailboxType, MailboxTypeDetail, Database,
    ItemCount, TotalItemSize, TotalItemSizeBytes, LastLoggedOnUserAccount, LastLogonTime |
    Export-EXData -FileName "Mailboxes_MailboxStatistics.csv" -Query 'Get-Mailbox', 'Get-MailboxStatistics'

$i = 0
foreach ($user in $archiveUsers) {
    $i++
    Write-Progress -Activity "Get-MailboxStatistics (Archive)" `
        -PercentComplete ($i / [Math]::Max($archiveUsers.Count,1) * 100) -Status "$i/$($archiveUsers.Count) - $($user.Alias)"
    $stats = Invoke-EXQuery 'Get-MailboxStatistics -Archive' { Get-MailboxStatistics -Identity (Get-EXKey $user) -Archive } $user.UserPrincipalName |
        Select-Object DisplayName, MailboxType, MailboxTypeDetail, Database,
            ItemCount, TotalItemSize,
            @{N="TotalItemSizeBytes";E={ConvertTo-EXBytes $_.TotalItemSize}},
            LastLoggedOnUserAccount, LastLogonTime
    if ($stats) {
        $stats | Add-Member -MemberType NoteProperty -Name 'UserPrincipalName' -Value $user.UserPrincipalName
        $arcStatList.Add($stats)
    }
}
Write-Progress -Activity "Get-MailboxStatistics (Archive)" -Completed
$arcStatList | Select-Object UserPrincipalName, DisplayName, MailboxType, MailboxTypeDetail, Database,
    ItemCount, TotalItemSize, TotalItemSizeBytes, LastLoggedOnUserAccount, LastLogonTime |
    Export-EXData -FileName "Mailboxes_MailboxStatistics_Archive.csv" -Query 'Get-Mailbox', 'Get-MailboxStatistics -Archive'

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Mailboxes

# ============================================================
#region Groups
# ============================================================
Write-Host (Get-ToolText "`n## [7/9] Gruppen ##" "`n## [7/9] Groups ##") -ForegroundColor Cyan
$sectionStart = Get-Date

Write-Host (Get-ToolText "  Lade Verteiler- / E-Mail-aktivierte Sicherheitsgruppen..." "  Loading distribution / mail-enabled security groups...") -NoNewline
$allGroups = @(Invoke-EXQuery 'Get-DistributionGroup' { Get-DistributionGroup -ResultSize Unlimited })
Write-Host (Get-ToolText " $($allGroups.Count) gefunden." " $($allGroups.Count) found.")

$allGroups | Select-Object `
    Name, DisplayName, Alias, PrimarySmtpAddress,
    @{N="EmailAddresses";                    E={ ($_.EmailAddresses                    | ForEach-Object {"$_"}) -join $sep }},
    GroupType, RecipientTypeDetails,
    @{N="ManagedBy";                         E={ ($_.ManagedBy                         | ForEach-Object {"$_"}) -join $sep }},
    MemberJoinRestriction, MemberDepartRestriction,
    RequireSenderAuthenticationEnabled,
    HiddenFromAddressListsEnabled,
    @{N="AcceptMessagesOnlyFrom";            E={ ($_.AcceptMessagesOnlyFrom            | ForEach-Object {"$_"}) -join $sep }},
    @{N="AcceptMessagesOnlyFromDLMembers";   E={ ($_.AcceptMessagesOnlyFromDLMembers   | ForEach-Object {"$_"}) -join $sep }},
    @{N="RejectMessagesFrom";               E={ ($_.RejectMessagesFrom               | ForEach-Object {"$_"}) -join $sep }},
    @{N="GrantSendOnBehalfTo";              E={ ($_.GrantSendOnBehalfTo              | ForEach-Object {"$_"}) -join $sep }},
    CustomAttribute1, CustomAttribute2, CustomAttribute3 `
    | Export-EXData -FileName "Groups_DistributionGroups.csv" -Query 'Get-DistributionGroup'

# Members
Write-Host (Get-ToolText "  Sammle Gruppenmitglieder..." "  Collecting group members...")
$memberList = [System.Collections.Generic.List[PSObject]]::new()
$gi = 0
foreach ($grp in $allGroups) {
    $gi++
    Write-Progress -Activity "Get-DistributionGroupMember" `
        -PercentComplete ($gi / $allGroups.Count * 100) -Status "$gi/$($allGroups.Count) - $($grp.Alias)"
    $members = Invoke-EXQuery 'Get-DistributionGroupMember' { Get-DistributionGroupMember -Identity (Get-EXKey $grp) -ResultSize Unlimited } $grp.Name
    foreach ($m in $members) {
        $memberList.Add([pscustomobject]@{
            GroupName                  = $grp.Name
            GroupSmtpAddress           = [string]$grp.PrimarySmtpAddress
            GroupType                  = [string]$grp.GroupType
            MemberName                 = $m.Name
            MemberAlias                = $m.Alias
            MemberSmtpAddress          = [string]$m.PrimarySmtpAddress
            MemberRecipientType        = [string]$m.RecipientType
            MemberRecipientTypeDetails = [string]$m.RecipientTypeDetails
        })
    }
}
Write-Progress -Activity "Get-DistributionGroupMember" -Completed
$memberList | Export-EXData -FileName "Groups_DistributionGroupMembers.csv" -Query 'Get-DistributionGroup', 'Get-DistributionGroupMember'

# Dynamic distribution groups
Write-Host (Get-ToolText "  Lade dynamische Verteilergruppen..." "  Loading dynamic distribution groups...") -NoNewline
$dynGroups = @(Invoke-EXQuery 'Get-DynamicDistributionGroup' { Get-DynamicDistributionGroup -ResultSize Unlimited })
Write-Host (Get-ToolText " $($dynGroups.Count) gefunden." " $($dynGroups.Count) found.")
$dynGroups | Select-Object `
    Name, DisplayName, Alias, PrimarySmtpAddress,
    @{N="EmailAddresses";E={ ($_.EmailAddresses | ForEach-Object {"$_"}) -join $sep }},
    RecipientFilter, LdapRecipientFilter, RecipientContainer,
    @{N="ManagedBy";E={ ($_.ManagedBy | ForEach-Object {"$_"}) -join $sep }},
    HiddenFromAddressListsEnabled `
    | Export-EXData -FileName "Groups_DynamicDistributionGroups.csv" -Query 'Get-DynamicDistributionGroup'

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Groups

# ============================================================
#region Other Recipients
# ============================================================
Write-Host (Get-ToolText "`n## [8/9] Weitere Empfänger ##" "`n## [8/9] Other Recipients ##") -ForegroundColor Cyan
$sectionStart = Get-Date

Write-Host (Get-ToolText "  E-Mail-Kontakte..." "  Mail contacts...") -NoNewline
$contacts = @(Invoke-EXQuery 'Get-MailContact' { Get-MailContact -ResultSize Unlimited })
Write-Host (Get-ToolText " $($contacts.Count) gefunden." " $($contacts.Count) found.")
$contacts | Select-Object `
    Name, Alias, DisplayName, ExternalEmailAddress,
    @{N="EmailAddresses";E={ ($_.EmailAddresses | ForEach-Object {"$_"}) -join $sep }},
    HiddenFromAddressListsEnabled, UsePreferMessageFormat,
    CustomAttribute1, CustomAttribute2, CustomAttribute3 `
    | Export-EXData -FileName "Recipients_MailContacts.csv" -Query 'Get-MailContact'

Write-Host (Get-ToolText "  E-Mail-Benutzer..." "  Mail users...") -NoNewline
$mailUsers = @(Invoke-EXQuery 'Get-MailUser' { Get-MailUser -ResultSize Unlimited })
Write-Host (Get-ToolText " $($mailUsers.Count) gefunden." " $($mailUsers.Count) found.")
$mailUsers | Select-Object `
    Name, Alias, DisplayName, UserPrincipalName, ExternalEmailAddress,
    @{N="EmailAddresses";E={ ($_.EmailAddresses | ForEach-Object {"$_"}) -join $sep }},
    HiddenFromAddressListsEnabled, RecipientTypeDetails `
    | Export-EXData -FileName "Recipients_MailUsers.csv" -Query 'Get-MailUser'

# Resource mailboxes + CalendarProcessing
Write-Host (Get-ToolText "  Ressourcenpostfächer (Raum + Ausstattung) + CalendarProcessing..." "  Resource mailboxes (Room + Equipment) + CalendarProcessing...") -NoNewline
$resourceMBX = $users | Where-Object { $_.RecipientTypeDetails -in "RoomMailbox","EquipmentMailbox" }
Write-Host (Get-ToolText " $($resourceMBX.Count) gefunden." " $($resourceMBX.Count) found.")
$calProcList = [System.Collections.Generic.List[PSObject]]::new()
foreach ($r in $resourceMBX) {
    $cp = Invoke-EXQuery 'Get-CalendarProcessing' { Get-CalendarProcessing -Identity (Get-EXKey $r) } $r.UserPrincipalName | ConvertTo-FlatObject
    if ($cp) {
        $cp | Add-Member -MemberType NoteProperty -Name 'PrimarySmtpAddress'   -Value ([string]$r.PrimarySmtpAddress)   -Force
        $cp | Add-Member -MemberType NoteProperty -Name 'RecipientTypeDetails' -Value ([string]$r.RecipientTypeDetails) -Force
        $cp | Add-Member -MemberType NoteProperty -Name 'DisplayName'          -Value ([string]$r.DisplayName)          -Force
        $calProcList.Add($cp)
    }
}
$calProcList | Export-EXData -FileName "Recipients_ResourceMBX_CalendarProcessing.csv" -Query 'Get-Mailbox', 'Get-CalendarProcessing'

Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Other Recipients

# ============================================================
#region Public Folders
# ============================================================
Write-Host (Get-ToolText "`n## [9/9] Öffentliche Ordner ##" "`n## [9/9] Public Folders ##") -ForegroundColor Cyan
$sectionStart = Get-Date

$PF = $null
try {
    $PF = Get-PublicFolder -Recurse -ResultSize Unlimited -ErrorAction Stop

    $PF | Select-Object Name, ParentPath | Export-EXData -FileName "PF_Structure.csv"

    Invoke-EXQuery 'Get-PublicFolderStatistics' { Get-PublicFolderStatistics -ResultSize Unlimited } |
        Select-Object Name, @{N="Identity";E={$_.Identity.ToString()}},
            ItemCount, TotalItemSize, LastModificationTime |
        Export-EXData -FileName "PF_Statistics.csv" -Query 'Get-PublicFolderStatistics'

    Invoke-EXQuery 'Get-PublicFolderClientPermission' { foreach ($f in $PF) { Get-PublicFolderClientPermission -Identity "$($f.Identity)" } } |
        Select-Object Identity, User,
            @{N="AccessRights";E={ ($_.AccessRights | ForEach-Object {"$_"}) -join $sep }} |
        Export-EXData -FileName "PF_Permissions.csv" -Query 'Get-PublicFolderClientPermission'

    # Mail-enabled public folders
    $mepf = Invoke-EXQuery 'Get-MailPublicFolder' { Get-MailPublicFolder -ResultSize Unlimited }
    $mepf | Select-Object `
        Name, Alias, PrimarySmtpAddress,
        @{N="EmailAddresses";       E={ ($_.EmailAddresses       | ForEach-Object {"$_"}) -join $sep }},
        @{N="GrantSendOnBehalfTo";  E={ ($_.GrantSendOnBehalfTo  | ForEach-Object {"$_"}) -join $sep }},
        HiddenFromAddressListsEnabled, ContentMailbox `
        | Export-EXData -FileName "PF_MailPublicFolders.csv" -Query 'Get-MailPublicFolder'

    # SendAs on mail-enabled PFs (via ADPermission)
    $mepfSendAs = [System.Collections.Generic.List[PSObject]]::new()
    foreach ($mpf in $mepf) {
        $adPerms = Invoke-EXQuery 'Get-ADPermission' { Get-ADPermission -Identity (Get-EXKey $mpf) } $mpf.Name |
                   Where-Object { $_.ExtendedRights -like "*Send-As*" }
        foreach ($p in $adPerms) {
            $mepfSendAs.Add([pscustomobject]@{
                Identity = [string]$p.Identity
                User     = [string]$p.User
                Deny     = [string]$p.Deny
            })
        }
    }
    $mepfSendAs | Export-EXData -FileName "PF_MailPublicFolders_SendAs.csv" -Query 'Get-MailPublicFolder', 'Get-ADPermission'

    # SendOnBehalf on mail-enabled PFs
    $mepf | Where-Object { $_.GrantSendOnBehalfTo } |
        Select-Object Name, PrimarySmtpAddress,
            @{N="GrantSendOnBehalfTo";E={ ($_.GrantSendOnBehalfTo | ForEach-Object {"$_"}) -join $sep }} |
        Export-EXData -FileName "PF_MailPublicFolders_SendOnBehalf.csv" -Query 'Get-MailPublicFolder'
}
catch {
    # Without a public folder mailbox Exchange reports ObjectNotFoundException; anything else is a failure.
    if (-not $PF -and $_.FullyQualifiedErrorId -notmatch 'ObjectNotFoundException') {
        Add-EXQueryError 'Get-PublicFolder' '\' $_.Exception.Message
        Export-EXData -FileName "PF_Structure.csv" -Query 'Get-PublicFolder'
    } elseif (-not $PF) {
        Write-Host (Get-ToolText "  Keine öffentlichen Ordner gefunden." "  No public folders found.") -ForegroundColor Yellow
        [pscustomobject]@{ Info = "No public folders found" } | Export-EXData -FileName "PF_Structure.csv"
    } else {
        Write-Host (Get-ToolText "  Fehler: $($_.Exception.Message)" "  Error: $($_.Exception.Message)") -ForegroundColor Red
    }
}
Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
#endregion Public Folders

# ============================================================
#region Optional — Inbox Rules
# ============================================================
if ($includeInboxRules) {
    Write-Host (Get-ToolText "`n## [Opt] Posteingangsregeln ##" "`n## [Opt] Inbox Rules ##") -ForegroundColor Cyan
    $sectionStart = Get-Date
    $inboxRulesDir = Join-Path $logpath "InboxRules"
    if (-not (Test-Path $inboxRulesDir)) { New-Item -ItemType Directory -Path $inboxRulesDir | Out-Null }

    $total = $users.Count; $i = 0
    foreach ($user in $users) {
        $i++
        Write-Progress -Activity "Get-InboxRule" `
            -PercentComplete ($i / $total * 100) -Status "$i/$total - $($user.Alias)"
        $rules = Invoke-EXQuery 'Get-InboxRule' { Get-InboxRule -Mailbox (Get-EXKey $user) } $user.UserPrincipalName
        if ($rules) {
            $rules | ConvertTo-FlatObject |
                Export-Csv (Join-Path $inboxRulesDir "$($user.Alias).csv") `
                    -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding
        }
    }
    Write-Progress -Activity "Get-InboxRule" -Completed
    Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
}
#endregion Optional — Inbox Rules

# ============================================================
#region Optional — Mobile Devices
# ============================================================
if ($includeMobileDevices) {
    Write-Host (Get-ToolText "`n## [Opt] Mobilgeräte ##" "`n## [Opt] Mobile Devices ##") -ForegroundColor Cyan
    $sectionStart = Get-Date
    $mobileList = [System.Collections.Generic.List[PSObject]]::new()
    $total = $users.Count; $i = 0

    foreach ($user in $users) {
        $i++
        Write-Progress -Activity "Get-MobileDeviceStatistics" `
            -PercentComplete ($i / $total * 100) -Status "$i/$total - $($user.Alias)"
        $devices = Invoke-EXQuery 'Get-MobileDeviceStatistics' { Get-MobileDeviceStatistics -Mailbox (Get-EXKey $user) } $user.UserPrincipalName
        foreach ($d in $devices) {
            $mobileList.Add([pscustomobject]@{
                UserPrincipalName   = $user.UserPrincipalName
                DeviceFriendlyName  = $d.DeviceFriendlyName
                DeviceModel         = $d.DeviceModel
                DeviceOS            = $d.DeviceOS
                DeviceType          = $d.DeviceType
                LastSyncAttemptTime = $d.LastSyncAttemptTime
                LastSuccessSync     = $d.LastSuccessSync
                Status              = $d.Status
                DevicePolicyApplied = $d.DevicePolicyApplied
            })
        }
    }
    Write-Progress -Activity "Get-MobileDeviceStatistics" -Completed
    $mobileList | Export-EXData -FileName "Optional_MobileDevices.csv" -Query 'Get-Mailbox', 'Get-MobileDeviceStatistics'
    Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
}
#endregion Optional — Mobile Devices

# ============================================================
#region Optional — Mailbox Folder Permissions
# ============================================================
if ($includeMailboxFolderPermissions) {
    Write-Host (Get-ToolText "`n## [Opt] Postfachordner-Berechtigungen ##" "`n## [Opt] Mailbox Folder Permissions ##") -ForegroundColor Cyan
    $sectionStart = Get-Date
    $mbxPermsDir = Join-Path $logpath "MBXPerms"
    if (-not (Test-Path $mbxPermsDir)) { New-Item -ItemType Directory -Path $mbxPermsDir | Out-Null }

    $total = $users.Count; $i = 0
    foreach ($mbx in $users) {
        $i++
        Write-Progress -Activity "Mailbox folder permissions" `
            -PercentComplete ($i / $total * 100) -Status "$i/$total - $($mbx.Alias)" -Id 1
        $result = Get-MailboxFolderPermissionsForAllFolders -Mailbox $mbx
        if ($result.Count -gt 0) {
            $result | Export-Csv (Join-Path $mbxPermsDir "$($mbx.Alias).csv") `
                -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding
        }
    }
    Write-Progress -Activity "Mailbox folder permissions" -Completed -Id 1
    Write-Host (Get-ToolText "  Fertig in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s" "  Done in $([math]::Round(((Get-Date)-$sectionStart).TotalSeconds))s")
}
#endregion Optional — Mailbox Folder Permissions

# ============================================================
#region Merge & Summary
# ============================================================
Write-Host (Get-ToolText "`n## Zusammenführung & Übersicht ##" "`n## Merge & Summary ##") -ForegroundColor Cyan

$mbxInfos     = @(Import-Csv (Join-Path $logpath ($Kunde + "_Mailboxes_Mailboxes.csv"))             -Delimiter $csvDelim | Where-Object { -not $_.PSObject.Properties['Info'] })
$mbxStatInfos = Import-Csv (Join-Path $logpath ($Kunde + "_Mailboxes_MailboxStatistics.csv"))       -Delimiter $csvDelim
$arcStatInfos = Import-Csv (Join-Path $logpath ($Kunde + "_Mailboxes_MailboxStatistics_Archive.csv")) -Delimiter $csvDelim

$statsIndex = @{}
foreach ($s in $mbxStatInfos) { if ($s.UserPrincipalName) { $statsIndex[$s.UserPrincipalName.ToLower()] = $s } }

$arcIndex = @{}
foreach ($a in $arcStatInfos) { if ($a.UserPrincipalName) { $arcIndex[$a.UserPrincipalName.ToLower()] = $a } }

$merged = foreach ($m in $mbxInfos) {
    $key     = if ($m.UserPrincipalName) { $m.UserPrincipalName.ToLower() } else { "" }
    $stat    = if ($key -and $statsIndex.ContainsKey($key)) { $statsIndex[$key] } else { $null }
    $arcStat = if ($key -and $arcIndex.ContainsKey($key))   { $arcIndex[$key]   } else { $null }

    $props = [ordered]@{}
    foreach ($p in $m.PSObject.Properties.Name)    { $props[$p] = $m.$p }
    if ($stat) {
        foreach ($p in $stat.PSObject.Properties.Name) { if (-not $props.Contains($p)) { $props[$p] = $stat.$p } }
    }

    $primBytes = [long]0; $arcBytes = [long]0; $primCount = [long]0; $arcCount = [long]0
    if ($stat)    {
        [void][int64]::TryParse(($stat.TotalItemSizeBytes    -replace '[^0-9\-]',''), [ref]$primBytes)
        [void][int64]::TryParse(($stat.ItemCount              -replace '[^0-9\-]',''), [ref]$primCount)
    }
    if ($arcStat) {
        [void][int64]::TryParse(($arcStat.TotalItemSizeBytes -replace '[^0-9\-]',''), [ref]$arcBytes)
        [void][int64]::TryParse(($arcStat.ItemCount           -replace '[^0-9\-]',''), [ref]$arcCount)
    }
    $props['CombinedItemCount']      = $primCount + $arcCount
    $props['CombinedItemSizeBytes']  = $primBytes + $arcBytes
    $props['CombinedItemSize']       = Convert-BytesToSizeString -Bytes ($primBytes + $arcBytes)
    $props['Archive_ItemCount']      = $arcCount
    $props['Archive_ItemSizeBytes']  = $arcBytes

    [pscustomobject]$props
}

$merged | Export-Csv (Join-Path $logpath ($Kunde + "_Merged_MailboxesAndStatistics.csv")) `
    -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Force
Write-Host "    -> $($Kunde)_Merged_MailboxesAndStatistics.csv ($($merged.Count) records)"

$measure = $merged | Where-Object { $_.CombinedItemSizeBytes -match '^\d+$' } |
    Measure-Object -Property CombinedItemSizeBytes -Sum -Average -Maximum -Minimum

[pscustomobject]@{
    Count  = $measure.Count
    Min_GB = "{0:N2}" -f ([double]$measure.Minimum / 1GB)
    Max_GB = "{0:N2}" -f ([double]$measure.Maximum / 1GB)
    Sum_GB = "{0:N2}" -f ([double]$measure.Sum     / 1GB)
    Avg_GB = "{0:N2}" -f ([double]$measure.Average / 1GB)
    Min_MB = "{0:N2}" -f ([double]$measure.Minimum / 1MB)
    Max_MB = "{0:N2}" -f ([double]$measure.Maximum / 1MB)
    Sum_MB = "{0:N2}" -f ([double]$measure.Sum     / 1MB)
    Avg_MB = "{0:N2}" -f ([double]$measure.Average / 1MB)
} | Out-File (Join-Path $logpath ($Kunde + "_Merged_MailboxSizeSummary.txt")) -Encoding $csvEncoding -Force
Write-Host "    -> $($Kunde)_Merged_MailboxSizeSummary.txt"

#endregion Merge & Summary

$notDetermined = @($script:QueryErrors.Values)
$ndFile = Join-Path $logpath ($Kunde + "_NotDetermined.csv")
if ($notDetermined) { $notDetermined | Export-Csv $ndFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Force }
else { [pscustomobject]@{ Info = 'All queries were answered' } | Export-Csv $ndFile -Delimiter $csvDelim -NoTypeInformation -Encoding $csvEncoding -Force }

if ($adSettings) { Set-ADServerSettings -ViewEntireForest ([bool]$adSettings.ViewEntireForest) }
Pop-Location

$totalSecs = [math]::Round(((Get-Date) - $runStart).TotalSeconds)
Write-Host "`n$("=" * 60)" -ForegroundColor White
Write-Host (Get-ToolText "Fertig.  Gesamtlaufzeit: ${totalSecs}s" "All done.  Total runtime: ${totalSecs}s") -ForegroundColor Green
if ($notDetermined) {
    Write-Host (Get-ToolText "Unvollständig: diese Abfragen scheiterten, Details in $($Kunde)_NotDetermined.csv" "Incomplete: these queries failed, details in $($Kunde)_NotDetermined.csv") -ForegroundColor Yellow
    foreach ($g in ($notDetermined | Group-Object Query)) { Write-Host (Get-ToolText "  - $($g.Name): $(($g.Group | Measure-Object Count -Sum).Sum) Fehler" "  - $($g.Name): $(($g.Group | Measure-Object Count -Sum).Sum) error(s)") -ForegroundColor Yellow }
}
Write-Host (Get-ToolText "Ausgabe: $logpath" "Output: $logpath") -ForegroundColor Green
if ($asked) { Open-ToolResult $logpath }
Wait-RunEnd
