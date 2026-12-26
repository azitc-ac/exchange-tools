<#
.SYNOPSIS
    Migrates a public folder with its subfolders to a shared mailbox on Exchange Server.

.DESCRIPTION
    Creates the mailbox if needed and copies folders, items and permissions over EWS. A repeated run copies only
    new items. Mail flow changes only with -CutoverMailflow, and -RollbackCutover undoes that.

    Without a source folder the script asks for everything, shows the plan and copies only after you confirm.
    Supports -WhatIf and -Confirm. It needs Windows PowerShell 5.1, the Exchange Management Shell,
    PFmig-Functions.ps1 in the same folder and the RBAC role ApplicationImpersonation.

.PARAMETER PublicFolderPath
    Source folder, e.g. '\Sales\Archive'. Its subfolders are included.

.PARAMETER OUforMBX
    OU for the shared mailbox if it has to be created.

.PARAMETER TargetMailboxName
    Name of the target mailbox. Default: PF_<folder name>.

.PARAMETER DoNotCopyItems
    Creates the folders only, without items.

.PARAMETER CopyOnly
    Copies folders and items, but does not transfer the permissions of the public folders. On a new mailbox your
    own account still gets FullAccess.

.PARAMETER CutoverMailflow
    Disables the mail-enabled folders and moves their addresses to the target mailbox.

.PARAMETER RollbackCutover
    Address file of a cutover, PFMig_<timestamp>_addresses.csv. Gives the folders their addresses back.
    Nothing else is done in this run.

.PARAMETER PermissionMode
    FullMailbox: FullAccess for everyone who has a write role on every migrated folder, rights per folder for all
    others. FolderACL: rights per folder for everyone.

.PARAMETER Url
    EWS address. Default: the first of the local server and the internal URLs of Exchange that answers.

.PARAMETER AutodiscoverUrl
    Autodiscover address for the public folder routing.

.PARAMETER AdditionalAdminSam
    Account that additionally becomes Owner of the target folders.

.PARAMETER MaxItemSize
    Items larger than this are skipped and listed. Default: 48MB. That is the largest message Exchange Web Services
    carry with the default settings of Exchange (64 MB including about a third for encoding).

.PARAMETER SkipCertificateCheck
    Accepts an invalid certificate, for the Exchange host only.

.PARAMETER PassThru
    Returns an object with the outcome.

.EXAMPLE
    .\Migrate-PublicFolders.ps1
    Asks for task, folder, mailbox and OU.

.EXAMPLE
    .\Migrate-PublicFolders.ps1 -PublicFolderPath '\Sales' -TargetMailboxName 'PF_Sales' -OUforMBX 'OU=Shared,DC=contoso,DC=com' -WhatIf
    Shows what a copy run would do.

.EXAMPLE
    .\Migrate-PublicFolders.ps1 -RollbackCutover .\PFMig_<timestamp>_addresses.csv
    Undoes a cutover.
#>

[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [string]$PublicFolderPath,
    [string]$OUforMBX,
    [string]$TargetMailboxName,
    [switch]$DoNotCopyItems,
    [switch]$CopyOnly,
    [switch]$CutoverMailflow,
    # Undo a cutover: PFMig_<timestamp>_addresses.csv. Nothing else is done in this run.
    [string]$RollbackCutover,
    [ValidateSet('FullMailbox','FolderACL')][string]$PermissionMode = 'FullMailbox',
    [string]$Url,
    [string]$AutodiscoverUrl,
    [string]$AdditionalAdminSam,
    [long]$MaxItemSize = 48MB,
    # Accept an invalid (e.g. self-signed) certificate, but only for the Exchange host.
    [switch]$SkipCertificateCheck,
    # Return an object with the outcome (used by the batch script)
    [switch]$PassThru
)

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.4.0'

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


# Load functions
. "$PSScriptRoot\PFmig-Functions.ps1"

$script:RequiredCmdlets = @('Get-PublicFolder', 'Get-Mailbox', 'Set-ADServerSettings')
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

function Select-SourceFolder {
    # Path of the public folder chosen from a list, nothing on cancel.
    if (-not (Test-ToolInteractive)) { throw (Get-ToolText 'Es fehlt eine Angabe: Quellordner. Ohne Rückfrage als Parameter -PublicFolderPath übergeben.' 'A value is missing: source folder. Without a prompt, pass it as parameter -PublicFolderPath.') }
    Write-Host (Get-ToolText 'Lese die öffentlichen Ordner ...' 'Reading the public folders ...')
    $list = @(Get-PublicFolder -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath } |
        Select-Object Name, ParentPath, MailEnabled)
    if (-not $list.Count) { throw (Get-ToolText 'Es gibt keine öffentlichen Ordner.' 'There are no public folders.') }
    $choice = $list | Out-GridView -OutputMode Single -Title (Get-ToolText 'Quellordner wählen (seine Unterordner sind eingeschlossen)' 'Select the source folder (its subfolders are included)')
    if ($choice) { return ($choice.ParentPath.TrimEnd('\') + '\' + $choice.Name) }
}

function Read-MigrationCall {
    <#
      Asks for everything a run needs and returns the parameters for it, nothing on cancel.
      Mail flow is never switched from here: for that and for the undo it returns a preview,
      and the caller shows the command that does it.
    #>
    param([System.Collections.IDictionary]$Bound)
    $call = [ordered]@{}; $given = @{}
    foreach ($k in $Bound.Keys) { $call[$k] = $Bound[$k]; $given[$k] = $Bound[$k] }

    $task = 0
    if (-not $given.Contains('WhatIf')) {
        $task = Read-ToolChoice -Prompt (Get-ToolText 'Was möchtest du tun?' 'What do you want to do?') -Options @(
            (Get-ToolText 'Vorschau: zeigt, was ein Kopierlauf täte, es wird nichts geändert' 'Preview: show what a copy run would do, nothing is changed')
            (Get-ToolText 'Kopieren: Postfach bei Bedarf anlegen, Ordner, Elemente und Rechte kopieren (für neue Elemente wiederholen)' 'Copy: create the mailbox if needed, copy folders, items and permissions (repeat it for new items)')
            (Get-ToolText 'Mailfluss auf das Postfach umschalten: Vorschau, dann der Befehl dafür' 'Switch mail flow to the mailbox: preview, then the command for it')
            (Get-ToolText 'Ein Umschalten des Mailflusses rückgängig machen: Vorschau, dann der Befehl dafür' 'Undo a switch of the mail flow: preview, then the command for it'))
    }
    if ($task -ne 1) { $call['WhatIf'] = $true }

    if ($task -eq 3) {
        $newest = Get-ChildItem -LiteralPath $PSScriptRoot -Filter 'PFMig_*_addresses.csv' | Sort-Object Name -Descending | Select-Object -First 1
        $file = Read-ToolValue -Prompt (Get-ToolText 'Adressdatei des Umschaltens' 'Address file of the switch') -Default "$($newest.FullName)" -Check { param($v) if (-not (Test-Path -LiteralPath $v -PathType Leaf)) { Get-ToolText 'Diese Datei gibt es nicht.' 'This file does not exist.' } }
        $call['RollbackCutover'] = (Resolve-Path -LiteralPath $file).ProviderPath
        if (@(Import-Csv -LiteralPath $file | Where-Object { -not $_.Mailbox }).Count) {
            $call['TargetMailboxName'] = Read-ToolValue -Prompt (Get-ToolText 'Die Datei nennt das Postfach nicht. Postfach, das die Adressen jetzt hat' 'The file does not name the mailbox. Mailbox that has the addresses now')
        }
        return $call
    }

    Set-ADServerSettings -ViewEntireForest:$true
    $path = Select-SourceFolder
    if (-not $path) { return }
    $call['PublicFolderPath'] = $path

    if (-not $given.Contains('TargetMailboxName')) {
        $call['TargetMailboxName'] = Read-ToolValue -Prompt (Get-ToolText 'Name des Zielpostfachs' 'Name of the target mailbox') -Default (Get-TargetMailboxName $path) `
            -Check { param($v) if ($v.Length -gt 64) { Get-ToolText 'Höchstens 64 Zeichen.' 'At most 64 characters.' } }
    }
    $mailbox = Get-Mailbox -Identity $call['TargetMailboxName'] -ErrorAction SilentlyContinue
    if ($task -eq 2 -and -not $mailbox) { Write-Host (Get-ToolText 'Dieses Postfach gibt es noch nicht. Erst einen Kopierlauf machen.' 'This mailbox does not exist yet. Run a copy first.') -ForegroundColor Yellow; return }
    if ($task -eq 1 -and -not $mailbox -and -not $given.Contains('OUforMBX')) {
        $call['OUforMBX'] = Get-TargetOU -ConfigPath (Join-Path $PSScriptRoot 'PFMig.OU.config')
        if (-not $call['OUforMBX']) { return }
    }

    # Find an EWS address that works, before anything is created
    $admin = Get-AdminMailboxSmtp -Identity "$env:USERDOMAIN\$env:USERNAME"
    Load-EWSManagedAPI
    $ews = Read-EwsUrl -MailboxSmtp $admin -Url "$($given['Url'])" -SkipCertificateCheck:([bool]$given['SkipCertificateCheck'])
    if (-not $ews) { return }
    $call['Url'] = $ews.Url
    if ($ews.SkipCertificateCheck) { $call['SkipCertificateCheck'] = $true }
    if ($task -eq 2) { $call['CutoverMailflow'] = $true }

    # Plan
    $folders = @(Get-PublicFolder $path -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath })
    Write-Host (Get-ToolText "`nPlan" "`nPlan") -ForegroundColor Cyan
    Write-Host ((Get-ToolText "  Quelle      : {0} ({1} Ordner, mailaktiviert: {2})" "  Source      : {0} ({1} folders, mail-enabled: {2})") -f $path, $folders.Count, @($folders | Where-Object { $_.MailEnabled }).Count)
    if ($mailbox) { Write-Host ((Get-ToolText "  Ziel        : {0} ist schon da, die Ordner werden ergänzt" "  Target      : {0} already exists, the folders are added to it") -f $call['TargetMailboxName']) -ForegroundColor Yellow }
    else { Write-Host ((Get-ToolText "  Ziel        : {0}, neues freigegebenes Postfach {1}" "  Target      : {0}, new shared mailbox {1}") -f $call['TargetMailboxName'], $(if ($call['OUforMBX']) { (Get-ToolText 'in ' 'in ') + $call['OUforMBX'] })) }
    if ($DoNotCopyItems) { Write-Host (Get-ToolText '  Elemente    : nicht kopiert, nur Ordner' '  Items       : not copied, folders only') }
    else {
        Write-Host (Get-ToolText '  Lese die Größen der Elemente ...' '  Reading the item sizes ...')
        $size = Get-MigrationSize -Folders $folders -AdminMailboxSmtp $admin -Url $call['Url'] -SkipCertificateCheck:([bool]$call['SkipCertificateCheck']) -MaxItemSize $MaxItemSize -Mailbox $mailbox
        Format-MigrationSize $size | ForEach-Object { Write-Host "  $($_ -replace '^(.{12}) ', '$1')" -ForegroundColor $(if ($_ -match 'could not be|nicht ermittel|INCOMPLETE|UNVOLLST|: [1-9]\d* item\(s\) over|: [1-9]\d* Element\(e\) über|, [1-9]\d* item\(s\) are larger|, [1-9]\d* Element\(e\) sind größer') { 'Yellow' } else { 'Gray' }) }
    }
    Write-Host ((Get-ToolText "  Rechte      : {0}" "  Permissions : {0}") -f $(if ($CopyOnly) { Get-ToolText 'nicht übertragen' 'not transferred' } else { (Get-ToolText 'übertragen' 'transferred') + " ($PermissionMode)" }))
    Write-Host  (Get-ToolText "  Mailfluss   : unverändert, mailaktivierte Ordner empfangen weiter" "  Mail flow   : not changed, mail-enabled folders keep receiving")
    if ($task -eq 1 -and -not (Read-ToolYesNo -Prompt (Get-ToolText 'Kopieren starten?' 'Start copying?'))) { return }
    return $call
}

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Öffentliche Ordner migrieren' 'Public folder migration') + "  -  $script:BlogUrl" } catch { }

# Without a source folder everything is asked for. The run itself is a normal call with parameters.
if (-not $PublicFolderPath -and -not $RollbackCutover -and -not $CutoverMailflow -and (Test-ToolInteractive)) {
    $runError = ''
    try {
        try { $call = Read-MigrationCall -Bound $PSBoundParameters } finally { Restore-CertificateValidation }
        if (-not $call) {
            Write-Host (Get-ToolText 'Abgebrochen, es wurde nichts geändert.' 'Cancelled, nothing was changed.')
            if ($PassThru) { [pscustomobject]@{ Status = 'Cancelled' } }
            return
        }
        $command = Format-ToolCommand -Script (Split-Path $PSCommandPath -Leaf) -Arguments $call
        Write-Host ((Get-ToolText "`nNächstes Mal direkt:`n  {0}`n" "`nNext time directly:`n  {0}`n") -f $command) -ForegroundColor Cyan
        $toolPrompted = $true
        & $PSCommandPath @call
        if ($call['WhatIf']) { Write-Host ((Get-ToolText "`nDas war eine Vorschau. Um es wirklich zu tun:`n  {0}" "`nThis was a preview. To really do it:`n  {0}") -f ($command -replace ' -WhatIf(?= |$)', '')) -ForegroundColor Cyan }
    } catch { $runError = $_.Exception.Message; throw }
    finally { $toolPrompted = $false; Wait-RunEnd $runError }
    return
}

# Relative to the caller's folder, before the location changes
if ($RollbackCutover) { $RollbackCutover = (Resolve-Path -LiteralPath $RollbackCutover -ErrorAction Stop).ProviderPath }

cd $PSScriptRoot
$start = Get-Date
$log   = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}.log" -f $start)
Start-Transcript -Path $log -Append | Out-Null

# Version-aware CSV encoding: PS 5.1 writes 'UTF8' with BOM already,
# PS 6+/7 needs 'utf8BOM' for same result
$csvEncoding = if ($PSVersionTable.PSVersion.Major -ge 6) { 'utf8BOM' } else { 'UTF8' }

$runError = ''
$adminFullAccessAdded = $false
try {
    Write-Host ((Get-ToolText "`nMigration öffentlicher Ordner  -  {0:yyyy-MM-dd HH:mm}" "`nPublic Folder Migration  -  {0:yyyy-MM-dd HH:mm}") -f $start) -ForegroundColor Green

    Set-ADServerSettings -ViewEntireForest:$true

    if ($RollbackCutover) {
        Write-Host ((Get-ToolText "Stelle die Mailadressen aus {0} wieder her" "Restoring mail addresses from {0}") -f $RollbackCutover)
        Undo-MailflowCutover -BackupPath $RollbackCutover -MailboxName $TargetMailboxName
        if ($PassThru) { [pscustomobject]@{ Status = $(if ($WhatIfPreference) { 'Preview' } else { 'OK' }) } }
        return
    }

    $adminSam = "$env:USERDOMAIN\$env:USERNAME"
    $adminUser = Get-User -Identity $adminSam
    $adminUPN  = $adminUser.UserPrincipalName
    Write-Verbose "Running as [$adminSam]"

    if (-not $PublicFolderPath) {
        $PublicFolderPath = Select-SourceFolder
        if (-not $PublicFolderPath) { Write-Host (Get-ToolText 'Abgebrochen.' 'Cancelled.'); if ($PassThru) { [pscustomobject]@{ Status = 'Cancelled' } }; return }
        Write-Verbose ("Source PF path: {0}" -f $PublicFolderPath)
    }

    # Everything a run needs is checked before the mailbox is created: source, account, EWS and certificate
    $folders = @(Get-PublicFolder $PublicFolderPath -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath })
    Write-Verbose (($folders | Format-Table | Out-String))
    $adminMbxSmtp = Get-AdminMailboxSmtp -Identity $adminSam
    Load-EWSManagedAPI
    # Explicit local endpoint by default: in hybrid setups Autodiscover may lead to the cloud,
    # which breaks on-prem ApplicationImpersonation
    $Url = Find-EwsUrl -MailboxSmtp $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck

    # Check ApplicationImpersonation role (warn, don't fail – effective user resolution can be unreliable)
    try {
        $impAssign = Get-ManagementRoleAssignment -Role ApplicationImpersonation -GetEffectiveUsers -ErrorAction Stop |
                     Where-Object { $_.EffectiveUserName -eq $adminUser.Name -or $_.EffectiveUserName -eq $adminSam }
        if (-not $impAssign) {
            Write-Warning (((Get-ToolText "Die Rolle ApplicationImpersonation für [{0}] ließ sich nicht bestätigen. " "Could not confirm ApplicationImpersonation role for [{0}]. ") -f $adminSam) +
                (Get-ToolText "Falls der Zugriff auf das Ziel scheitert: " "If target access fails: ") +
                "New-ManagementRoleAssignment -Name 'PFMig-Impersonation' -Role ApplicationImpersonation -User '$adminSam'" +
                (Get-ToolText " (RBAC-Cache ~15 Min.)." " (RBAC cache ~15 min)."))
        } else {
            Write-Verbose ("ApplicationImpersonation role confirmed for [{0}]." -f $adminSam)
        }
    } catch {
        Write-Verbose ("RBAC preflight skipped: {0}" -f $_.Exception.Message)
    }

    # Derive/create target mailbox
    if (-not $TargetMailboxName) { $TargetMailboxName = Get-TargetMailboxName $PublicFolderPath }

    Write-Verbose "Checking/creating target mailbox..."
    $mailboxJustCreated = $false
    $mbx = Get-Mailbox -Identity $TargetMailboxName -ErrorAction SilentlyContinue
    if (-not $mbx) {
        # Schutz: Ein Cutover eines Unterordners in eine Mailbox, die es nicht gibt, schaltet den
        # Mailfluss in eine neue, leere Mailbox statt in die des obersten Ordners, in den der
        # Unterordner migriert wurde. Ohne ausdrueckliches -TargetMailboxName wird daher abgebrochen.
        if ($CutoverMailflow -and -not $PSBoundParameters.ContainsKey('TargetMailboxName') -and $PublicFolderPath.TrimStart('\').Contains('\')) {
            throw (Get-ToolText `
                   ("Cutover für den Unterordner '{0}' in das Postfach '{1}', das es nicht gibt. " -f $PublicFolderPath, $TargetMailboxName +
                   "Ein Unterordner wird in das Postfach seines obersten Ordners migriert, dort also den Mailfluss umschalten: " +
                   "-TargetMailboxName dieses Postfachs angeben (für '\A\B' ist das die Mailbox von '\A') und -CutoverMailflow erneut ausführen. " +
                   "Es wurde kein Postfach angelegt und kein Mailfluss geändert.") `
                   ("Cutover for the subfolder '{0}' into the mailbox '{1}', which does not exist. " -f $PublicFolderPath, $TargetMailboxName +
                   "A subfolder is migrated into the mailbox of its top-level folder, so switch its mail flow there: " +
                   "pass -TargetMailboxName of that mailbox (for '\A\B' that is the mailbox of '\A') and run -CutoverMailflow again. " +
                   "No mailbox was created and no mail flow was changed."))
        }
        $mailboxJustCreated = $true
        if (-not $OUforMBX -and $WhatIfPreference) {
            $ouDn = 'selected when it is created'
        }
        elseif (-not $OUforMBX) {
            # No OU-DN per parameter → offer saved path or OGV selection
            # (see Get-TargetOU). Selection is persisted to this config file.
            $ouConfig = Join-Path $PSScriptRoot 'PFMig.OU.config'
            $ouDn = Get-TargetOU -ConfigPath $ouConfig
            if (-not $ouDn) { Write-Host (Get-ToolText 'Abgebrochen.' 'Cancelled.'); if ($PassThru) { [pscustomobject]@{ Status = 'Cancelled' } }; return }
        }
        else {
            $ouDn = $OUforMBX
        }
        if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Create in OU '{0}'" -f $ouDn))) {
            #New-Mailbox -Name $TargetMailboxName -OrganizationalUnit $ouDn -Shared -Database "DB01" | Out-Null
            New-Mailbox -Name $TargetMailboxName -OrganizationalUnit $ouDn -Shared -ErrorAction Stop | Out-Null
        } else {
            Write-Host ((Get-ToolText "Das Zielpostfach '{0}' gibt es nicht und wird jetzt nicht angelegt. Was ein Lauf hinein kopieren würde:" "The target mailbox '{0}' does not exist and is not created now. What a run would copy to it:") -f $TargetMailboxName) -ForegroundColor Yellow
            if (-not $DoNotCopyItems) {
                foreach ($f in $folders) {
                    if (Test-StopRequest) { break }
                    $size = Get-MigrationSize -Folders $f -AdminMailboxSmtp $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck -MaxItemSize $MaxItemSize
                    Write-Host ("  {0,-40} {1}" -f ($f.ParentPath.TrimEnd('\') + '\' + $f.Name), $(
                        if ($size.NotRead.Count) { (Get-ToolText "nicht lesbar: {0}" "could not be read: {0}") -f $size.NotRead[0] }
                        else { (Get-ToolText "{0} Elemente, {1}, davon {2} über der Grenze" "{0} items, {1}, {2} of them over the limit") -f $size.Items, (Format-ByteSize $size.Bytes), $size.Over }))
                }
            }
            Write-Host (Get-ToolText 'Rechte lassen sich erst in der Vorschau zeigen, wenn das Postfach existiert.' 'Permissions can only be previewed once the mailbox exists.')
            if ($PassThru) { [pscustomobject]@{ Status = 'Preview' } }
            return
        }

        # wait until resolvable
        $mbx = Wait-TargetMailbox -Name $TargetMailboxName

        # admin FullAccess (no automapping)
        if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),"Grant FullAccess to current admin")) {
            Add-MailboxPermission -Identity $TargetMailboxName -User $adminSam -AccessRights FullAccess -AutoMapping:$false -WarningAction SilentlyContinue | Out-Null
            $adminFullAccessAdded = $true   # nur dieser Lauf hat es gesetzt; am Ende wieder abbauen
        }
    } else {
        Write-Verbose "Using existing mailbox [$TargetMailboxName]"
    }

    $targetAlias = $mbx.Alias

    # Wait for valid target SMTP (address policy can take a few seconds to apply)
    $targetSmtp = Resolve-MailboxSmtp -Mailbox $mbx
    $waited = 0
    while ([string]::IsNullOrWhiteSpace($targetSmtp) -and $waited -lt 60) {
        Write-Verbose "Waiting for target mailbox SMTP address..."
        Start-Sleep 5; $waited += 5
        $mbx = Get-Mailbox -Identity $TargetMailboxName -ErrorAction SilentlyContinue
        $targetSmtp = Resolve-MailboxSmtp -Mailbox $mbx
    }
    if ([string]::IsNullOrWhiteSpace($targetSmtp)) {
        throw ((Get-ToolText "Die SMTP-Adresse des Zielpostfachs '{0}' ließ sich nicht ermitteln." "Could not determine SMTP address for target mailbox '{0}'.") -f $TargetMailboxName)
    }

    Write-Host ""
    Write-Host ((Get-ToolText "Quelle : {0}" "Source : {0}") -f $PublicFolderPath)
    Write-Host ((Get-ToolText "Ziel   : {0}  ({1})" "Target : {0}  ({1})") -f $TargetMailboxName, $targetSmtp)

    # Two separate EWS instances
    # $service      → PF access (with PF routing headers set)
    # $targetService → target mailbox access with impersonation
    $service       = Connect-Exchange -MailboxName $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck
    $targetService = Connect-Exchange -MailboxName $adminMbxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck

    # Set impersonation on target mailbox (requires ApplicationImpersonation role)
    $targetService.ImpersonatedUserId = New-Object Microsoft.Exchange.WebServices.Data.ImpersonatedUserId(
        [Microsoft.Exchange.WebServices.Data.ConnectingIdType]::SmtpAddress,
        $targetSmtp
    )
    Write-Verbose ("EWS impersonation set for [{0}]" -f $targetSmtp)

    # Derive Autodiscover URL once from working EWS host (if not explicitly provided via -AutodiscoverUrl)
    if (-not $AutodiscoverUrl) {
        $AutodiscoverUrl = Resolve-AutodiscoverUrl -Service $service
        if ($AutodiscoverUrl) {
            Write-Verbose ("Autodiscover URL derived: {0}" -f $AutodiscoverUrl)
        } else {
            Write-Warning (Get-ToolText "Keine Autodiscover-URL ableitbar - die PF-Routing-Header werden über eine SCP-Suche versucht." "No Autodiscover URL derivable - PF routing headers will be attempted via SCP lookup.")
        }
    } else {
        Write-Verbose ("Autodiscover-URL (Parameter): {0}" -f $AutodiscoverUrl)
    }

    # Actively test EWS access to target (Bind + Retry)
    # Waits for Store provisioning of newly created mailbox AND validates impersonation
    # On permanent 401/impersonation error: fail fast with clear message instead of cryptic downstream errors
    Write-Verbose "Testing EWS access to target mailbox (impersonation)..."
    # Newly created mailboxes take longer for Store to provision → larger time window (~5 min) vs standard 2 min
    $accessAttempts = if ($mailboxJustCreated) { 30 } else { 12 }
    Test-EwsMailboxAccess -Service $targetService -MailboxSmtp $targetSmtp -Context 'Target mailbox' -MaxAttempts $accessAttempts | Out-Null

    Write-Host ""
    Write-Host ((Get-ToolText "Migriere {0} Ordner..." "Migrating {0} folders...") -f $folders.Count)
    $folderIndex = 0

    # Cutover: every address is written here before its folder is mail-disabled
    $addressBackup = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_addresses.csv" -f $start)

    # Copy log: named after the mailbox GUID, because the cutover changes the address.
    # Older versions named it after the address; those files are still read.
    $copyLog = Join-Path $PSScriptRoot ("PFMig_copied_{0}.csv" -f $mbx.Guid)
    $oldCopyLogs = @(@($targetSmtp) + @($mbx.EmailAddresses | ForEach-Object { "$_" } | Where-Object { $_ -like 'smtp:*' } | ForEach-Object { $_.Substring(5) }) |
        Sort-Object -Unique | ForEach-Object { Join-Path $PSScriptRoot ("{0}.csv" -f ($_ -replace '[^a-zA-Z0-9._-]','_')) })

    # Read all folder permissions first: FullAccess depends on the rights on every folder
    $folderPerms = @{}
    $fullAccessUsers = @()
    $permsComplete = $true
    foreach ($f in $folders) {
        $path = (($f.ParentPath + "\" + $f.Name).Replace("\\","\"))
        try { $folderPerms[$path] = @(Get-PublicFolderClientPermission -Identity $path -ErrorAction Stop) }
        catch {
            $permsComplete = $false; $folderPerms[$path] = @()
            Write-Warning ((Get-ToolText "Die Rechte von '{0}' sind nicht lesbar und werden nicht übertragen: {1}" "Permissions of '{0}' cannot be read and are not transferred: {1}") -f $path, $_.Exception.Message)
        }
    }
    if ($PermissionMode -eq 'FullMailbox') {
        if ($permsComplete) { $fullAccessUsers = @(Get-FullAccessUser @($folderPerms.Values)) }
        else { Write-Warning (Get-ToolText 'FullAccess wird niemandem gewährt, weil die Rechte unvollständig sind. Stattdessen werden Ordnerrechte verwendet.' 'FullAccess is not granted to anyone because the permissions are incomplete. Folder permissions are used instead.') }
        foreach ($who in $fullAccessUsers) {
            if ($CopyOnly) { Write-Verbose "CopyOnly: would grant FullAccess to '$who'"; continue }
            if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Grant FullAccess to '{0}'" -f $who))) {
                Add-MailboxPermission -Identity $TargetMailboxName -AccessRights FullAccess -User $who -WarningAction SilentlyContinue | Out-Null
            }
        }
    }
    $traversal = New-Object System.Collections.Generic.List[string]
    $traversal.Add('\')

    # Collect pf addresses during loop
    [System.Collections.ArrayList]$pfAddresses = @()
    $primarySmtp = $null
    $mailFolders = 0

    # Endabrechnung: pro verarbeitetem Ordner ein Ergebnisobjekt + neu erstellte Elternordner
    $migrationResults = New-Object System.Collections.ArrayList
    $createdParents   = New-Object System.Collections.Generic.List[string]

    $stopped = $false
    foreach ($f in $folders) {
        if (Test-StopRequest) { $stopped = $true; break }
        $folderIndex++
        $fullPath = (($f.ParentPath + "\" + $f.Name).Replace("\\","\"))  # normalized
        $class    = $f.FolderClass

        Write-Verbose ("[{0}/{1}] Processing [{2}] - FolderClass [{3}]" -f $folderIndex, $folders.Count, $fullPath, $class)

        # Redetermine PF routing headers per iteration (prevents stale headers if folders in different PF mailboxes)
        foreach ($hdr in @('X-AnchorMailbox','X-PublicFolderMailbox')) {
            # [void]: .Remove() returns bool, suppress from output stream
            if ($service.HttpHeaders.ContainsKey($hdr)) { [void]$service.HttpHeaders.Remove($hdr) }
        }


        # Create parent folder chain; it is made visible after the last folder
        $parentPath = $f.ParentPath

        if ($parentPath -and $parentPath -ne '\') {
            # Split path safely. Explicit [string[]] typing prevents PS 5.1 scalar coercion
            # when Where-Object returns single element. Example: '\Folder1\Folder1.2' → @('Folder1','Folder1.2')
            [string[]]$segments = $parentPath.Trim('\').Split('\') | Where-Object { $_ -ne '' } | ForEach-Object { [string]$_ }

            $parentAgg = ''     # cumulated path: '\Folder1', then '\Folder1\Folder1.2'
            foreach ($seg in $segments) {
                # Create parent folder (idempotent) via targetService (no PF routing)
                $cfParent = Create-Folder -MailboxName $targetSmtp -Service $targetService -NewFolderName $seg -ParentFolder $(if ($parentAgg) { $parentAgg } else { '\' })
                $parentAgg = $parentAgg + "\" + $seg
                if (-not $traversal.Contains($parentAgg)) { $traversal.Add($parentAgg) }

                # Track newly created parent folders for final summary
                if ($cfParent -and $cfParent.Created -and -not $createdParents.Contains($parentAgg)) {
                    $createdParents.Add($parentAgg)
                }
            }
        }


        # Copy content (or just ensure folder exists) – Ergebnis fuer Endabrechnung erfassen
        $pfiResult = Get-PublicFolderItems -Service $service `
            -TargetService $targetService `
            -AdminMailboxSmtp $adminMbxSmtp `
            -PublicFolderPath $fullPath `
            -TargetMailboxSmtp $targetSmtp `
            -ParentPath $f.ParentPath `
            -FolderName $f.Name `
            -FolderClass $class `
            -AutodiscoverUrl $AutodiscoverUrl `
            -DoNotCopyItems:$DoNotCopyItems `
            -CopyLogPath $copyLog `
            -OldCopyLogPath $oldCopyLogs `
            -MaxItemSize $MaxItemSize
        # Defensive: nur echte Ergebnisobjekte aufnehmen (falls eine EWS-Methode wider
        # Erwarten doch einmal etwas in den Output-Stream leakt).
        $pfiResult = @($pfiResult) |
            Where-Object { $_ -and ($_.PSObject.Properties.Name -contains 'ItemsCopied') } |
            Select-Object -Last 1
        if ($pfiResult) {
            [void]$migrationResults.Add($pfiResult)

            # Quiet status line per folder. Color only on problem.
            $problem = ($pfiResult.ItemsFailed -gt 0) -or ($pfiResult.Status -notin @('OK','FolderOnly','Stopped'))
            $mark    = if ($problem) { '!' } else { 'ok' }
            $line = ((Get-ToolText "  [{0}/{1}] {2,-40} kopiert {3}, übersprungen {4}, fehlgeschlagen {5}  {6}" "  [{0}/{1}] {2,-40} copied {3}, skipped {4}, failed {5}  {6}") -f `
                        $folderIndex, $folders.Count, $fullPath, `
                        $pfiResult.ItemsCopied, $pfiResult.ItemsSkipped, $pfiResult.ItemsFailed, $mark)
            if ($WhatIfPreference) {
                $line = (Get-ToolText "  [{0}/{1}] {2,-40} würde {3} Elemente kopieren ({4}), schon kopiert {5}, über der Grenze {6}  {7}" "  [{0}/{1}] {2,-40} would copy {3} items ({4}), already copied {5}, over the limit {6}  {7}") -f `
                            $folderIndex, $folders.Count, $fullPath, $pfiResult.ItemsToCopy, (Format-ByteSize $pfiResult.BytesToCopy), `
                            $pfiResult.ItemsSkipped, $pfiResult.ItemsOversized, $mark
            }
            if ($problem) { Write-Host $line -ForegroundColor Yellow } else { Write-Host $line }
            # Permissions and mail flow of a folder that is not finished are left to the next run
            if ($pfiResult.Status -eq 'Stopped') { $stopped = $true; break }
        }

        # Mail-enabled PF?
        Write-Verbose "Collecting mail addresses..."
        try {
            $mailpf = Get-MailPublicFolder -Identity $fullPath -ErrorAction Stop
        } catch {
            $mailpf = $null
            Write-Verbose ("Get-MailPublicFolder: {0}" -f $_.Exception.Message)
        }

        if ($mailpf) {
            $asStrings = [string]::Join(';', ($mailpf.EmailAddresses.AddressString))
            Write-Verbose ("Folder [{0}] has these mail addresses: [{1}]" -f $fullPath,$asStrings)
            foreach ($smtp in $mailpf.EmailAddresses) { [void]$pfAddresses.Add("$smtp") }
            if ($mailpf.LegacyExchangeDN) { [void]$pfAddresses.Add("X500:$($mailpf.LegacyExchangeDN)") }
            # Die primaere Adresse der Zielmailbox bestimmt der erste (oberste) mailaktivierte Ordner,
            # nicht der zuletzt verarbeitete. Spaetere Ordner geben ihre Adressen als sekundaere ab.
            if (-not $primarySmtp) { $primarySmtp = $mailpf.WindowsEmailAddress.Address }

            # Send-As perms
            Write-Verbose "Reading and copying SendAs permissions..."
            $perms = $mailpf | Get-ADPermission
            $sendAs = $perms | Where-Object { $_.ExtendedRights -like "Send-As" }
            foreach ($p in $sendAs) {
                $user = $p.User
                Write-Verbose ("Copying Send-As permission for [{0}] to [{1}]" -f $user, $targetAlias)
                if ($CopyOnly) { continue }
                $mbxDn = (Get-Mailbox -Identity $TargetMailboxName).DistinguishedName
                if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Grant Send-As to '{0}'" -f $user))) {
                    Add-ADPermission -Identity $mbxDn -ExtendedRights 'Send-As' -User $user -WarningAction SilentlyContinue | Out-Null
                }
            }
        }

        # Folder permissions
        Write-Verbose "Migrating / Copying folder permissions..."
        foreach ($perm in $folderPerms[$fullPath]) {
            if ($CopyOnly) { continue }
            $user = $perm.User
            $rights = $perm.AccessRights

            # Default/Anonymous are set on folder (not mailbox)
            if ($user.DisplayName -in @('None','Default','Standard','Anonymous','Anonym')) {
                $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
                if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Set permission for '{0}'" -f $user))) {
                    try {
                        Set-MailboxFolderPermission -Identity $pathForCmd -User $user -AccessRights $rights -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null
                    } catch {
                        Write-Warning $_.Exception.Message
                    }
                }
            } else {
                # Named entries: whoever got FullAccess needs no folder permission
                $who = Get-PermissionAddress $user
                if ($who -and $fullAccessUsers -contains $who) { continue }
                $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
                if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Add folder permission for '{0}'" -f $user))) {
                    Grant-FolderRight -Identity $pathForCmd -User $user -AccessRights $rights
                }
            }
        }

        # Additional admin as Owner (optional)
        if ($AdditionalAdminSam -and -not $CopyOnly) {
            $pathForCmd = ('{0}:{1}' -f $targetAlias, $fullPath)
            if ($PSCmdlet.ShouldProcess(("Folder '{0}'" -f $pathForCmd),("Grant Owner to '{0}'" -f $AdditionalAdminSam))) {
                try {
                    Add-MailboxFolderPermission -Identity $pathForCmd -User $AdditionalAdminSam -AccessRights Owner -ErrorAction Stop -WarningAction SilentlyContinue | Out-Null
                } catch {
                    Write-Warning $_.Exception.Message
                }
            }
        }

        # Mailflow Cutover: disable the mail-enabled PF and move its addresses in one step
        if ($mailpf) {
            $mailFolders++
            if ($CutoverMailflow) {
                Write-Verbose ("Moving mail addresses of PF [{0}]..." -f $fullPath)
                if ($PSCmdlet.ShouldProcess(("Mail Public Folder '{0}'" -f $fullPath),("Disable and move its addresses to mailbox '{0}'" -f $TargetMailboxName))) {
                    Move-MailFolderAddress -MailFolder $mailpf -FolderPath $fullPath -MailboxName $TargetMailboxName -BackupPath $addressBackup
                }
            } else {
                Write-Verbose "WHATIF: would disable mail PF [$fullPath]"
            }
        }
    } # foreach folder

    # Parent folders: after all permissions are set, so that nothing overwrites it again
    if (-not $CopyOnly) { foreach ($path in $traversal) { Enable-FolderTraversal -Identity ('{0}:{1}' -f $targetAlias, $path) } }

    # The addresses are already on the mailbox (Move-MailFolderAddress); only the primary one is left
    if ($CutoverMailflow) {
        if ($primarySmtp) {
            if ($PSCmdlet.ShouldProcess(("Mailbox '{0}'" -f $TargetMailboxName),("Set primary SMTP '{0}'" -f $primarySmtp))) {
                Set-Mailbox -Identity $TargetMailboxName -WindowsEmailAddress $primarySmtp -ErrorAction Stop
            }
        }
    } else {
        if ($pfAddresses.Count -gt 0) {
            $sim = $pfAddresses -join '; '
            Write-Verbose ("WHATIF: would set EmailAddresses on [{0}] to: {1}" -f $TargetMailboxName,$sim)
        }
    }

    # ============================ SUMMARY ============================
    # Collect newly created folders (parents + leaf)
    $allCreated = New-Object System.Collections.Generic.List[string]
    foreach ($p in $createdParents) { if (-not $allCreated.Contains($p)) { $allCreated.Add($p) } }
    foreach ($r in $migrationResults) {
        if ($r.FolderCreated -and -not $allCreated.Contains($r.TargetPath)) { $allCreated.Add($r.TargetPath) }
    }

    # Calculate totals
    $sumCopied = 0; $sumSkipped = 0; $sumFailed = 0; $sumOversized = 0; $sumToCopy = 0; $sumBytes = [long]0
    $allOversizedItems = @()
    $allFailedItems = @()
    foreach ($r in $migrationResults) {
        if ($null -eq $r) { continue }
        $sumCopied     += [int]$r.ItemsCopied
        $sumSkipped    += [int]$r.ItemsSkipped
        $sumFailed     += [int]$r.ItemsFailed
        $sumOversized  += [int]$r.ItemsOversized
        $sumToCopy     += [int]$r.ItemsToCopy
        $sumBytes      += [long]$r.BytesToCopy
        if ($r.OversizedList -and $r.OversizedList.Count -gt 0) {
            $allOversizedItems += $r.OversizedList
        }
        if ($r.FailedList -and $r.FailedList.Count -gt 0) {
            $allFailedItems += $r.FailedList
        }
    }

    # Detail table only with -Verbose
    if ($migrationResults.Count -gt 0) {
        Write-Verbose (($migrationResults |
            Select-Object @{N='Source';E={$_.SourcePath}}, @{N='Target';E={$_.TargetPath}},
                          @{N='Created';E={$_.FolderCreated}}, @{N='Copied';E={$_.ItemsCopied}},
                          @{N='Skipped';E={$_.ItemsSkipped}}, @{N='Failed';E={$_.ItemsFailed}},
                          @{N='Status';E={$_.Status}} |
            Format-Table -AutoSize | Out-String))
    }

    Write-Host (Get-ToolText "`nZusammenfassung" "`nSummary")
    Write-Host ((Get-ToolText "  Ordner bearbeitet  : {0}" "  Folders processed  : {0}") -f $migrationResults.Count)
    if ($allCreated.Count -gt 0) {
        Write-Host ((Get-ToolText "  Neue Ordner        : {0}" "  New folders        : {0}") -f $allCreated.Count)
        foreach ($c in $allCreated) { Write-Host ("      + {0}" -f $c) }
    } else {
        Write-Host  (Get-ToolText "  Neue Ordner        : 0 (alle waren schon da)" "  New folders        : 0 (all already existed)")
    }
    if ($WhatIfPreference) { Write-Host ((Get-ToolText "  Zu kopieren        : {0} ({1}), schon kopiert {2}, über der Grenze {3}" "  Items to copy      : {0} ({1}), already copied {2}, over the limit {3}") -f $sumToCopy, (Format-ByteSize $sumBytes), $sumSkipped, $sumOversized) }
    else { Write-Host ((Get-ToolText "  Kopiert            : {0}  (übersprungen {1}, fehlgeschlagen {2}, zu groß {3})" "  Items copied       : {0}  (skipped {1}, failed {2}, oversized {3})") -f $sumCopied, $sumSkipped, $sumFailed, $sumOversized) `
        -ForegroundColor $(if ($sumFailed -gt 0 -or $sumOversized -gt 0) { 'Yellow' } else { 'Green' }) }

    if ($sumFailed -gt 0) {
        Write-Host ((Get-ToolText "  WARNUNG            : {0} Element(e) konnten nicht kopiert werden (EWS-Fehler)" "  WARNING            : {0} item(s) failed to copy (EWS errors)") -f $sumFailed) -ForegroundColor Red
        Write-Host ((Get-ToolText "                       Details gespeichert in: PFMig_{0:yyyyMMdd_HHmmss}_failed.csv. Der nächste Lauf versucht sie erneut." "                       Details saved to: PFMig_{0:yyyyMMdd_HHmmss}_failed.csv. The next run tries them again.") -f $start) -ForegroundColor Red
    }

    if ($sumOversized -gt 0) {
        Write-Host ((Get-ToolText "  WARNUNG            : {0} Element(e) über MaxItemSize ({1} MB) wurden übersprungen" "  WARNING            : {0} item(s) exceeding MaxItemSize ({1} MB) were skipped") -f $sumOversized, ($MaxItemSize / 1MB)) -ForegroundColor Yellow
        Write-Host ((Get-ToolText "                       Um sie einzuschließen, mit höherer Grenze erneut starten, z.B. -MaxItemSize {0}MB" "                       To include them, run again with a higher limit, e.g. -MaxItemSize {0}MB") -f ([math]::Ceiling($MaxItemSize / 1MB) * 2))
        Write-Host ((Get-ToolText "                       Details gespeichert in: PFMig_{0:yyyyMMdd_HHmmss}_oversized.csv" "                       Details saved to: PFMig_{0:yyyyMMdd_HHmmss}_oversized.csv") -f $start) -ForegroundColor Yellow
    }

    if ($stopped) {
        Write-Host ((Get-ToolText "  GESTOPPT           : nach {0} von {1} Ordnern. Erneut starten, um fortzusetzen; kopierte Elemente werden nicht doppelt kopiert." "  STOPPED            : after {0} of {1} folders. Run it again to continue; copied items are not copied twice.") -f $migrationResults.Count, $folders.Count) -ForegroundColor Yellow
    } elseif ($WhatIfPreference) {
        Write-Host (Get-ToolText "  Hinweis            : nur Vorschau, es wurde nichts geändert." "  Note               : preview only, nothing was changed.")
    } elseif ($DoNotCopyItems) {
        Write-Host (Get-ToolText "  Hinweis            : -DoNotCopyItems aktiv (nur Ordnerstruktur)." "  Note               : -DoNotCopyItems active (folder structure only).")
    } elseif ($sumCopied -eq 0 -and $sumSkipped -eq 0 -and $sumOversized -eq 0) {
        Write-Host (Get-ToolText "  WARNUNG            : NICHTS kopiert (0 Elemente). Zugriff/Rechte auf die Quelle prüfen, oder der Quellordner ist leer." "  WARNING            : NOTHING copied (0 items). Check source access/permissions, or source folder empty.") -ForegroundColor Red
    } elseif ($sumCopied -eq 0 -and $sumSkipped -gt 0) {
        Write-Host (Get-ToolText "  Hinweis            : 0 neu kopiert - laut Kopierliste gibt es schon alle Elemente." "  Note               : 0 newly copied - all items already exist per copy log.")
    }

    $failedFolders = @($migrationResults | Where-Object { $_.Status -notin @('OK','FolderOnly','PartiallyFailed','Stopped') })
    if ($failedFolders.Count -gt 0) {
        Write-Host ((Get-ToolText "  Ordner mit Fehlern : {0}" "  Folders with errors: {0}") -f $failedFolders.Count) -ForegroundColor Red
        foreach ($ff in $failedFolders) {
            Write-Host ("      ! {0}  [{1}] {2}" -f $ff.SourcePath, $ff.Status, $ff.Error) -ForegroundColor Red
        }
    }

    # 4) Report als CSV neben das Transcript schreiben
    $reportCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_report.csv" -f $start)
    $reportRows = New-Object System.Collections.ArrayList
    # neu erstellte Elternordner als eigene Zeilen aufnehmen (sonst nicht in den Ergebnissen)
    foreach ($p in $createdParents) {
        [void]$reportRows.Add([pscustomobject]@{
            SourcePath = '(parent folder)'; TargetPath = $p; FolderCreated = $true
            ItemsCopied = 0; ItemsSkipped = 0; ItemsFailed = 0
            Status = 'ParentCreated'; Error = $null
        })
    }
    foreach ($r in $migrationResults) { [void]$reportRows.Add($r) }

    if ($reportRows.Count -gt 0) {
        try {
            $reportRows |
                Select-Object SourcePath, TargetPath, FolderCreated, ItemsCopied, ItemsSkipped, ItemsFailed, Status, Error |
                Export-Csv -Path $reportCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ((Get-ToolText "  Bericht            : {0}" "  Report             : {0}") -f $reportCsv)
        } catch {
            Write-Warning ((Get-ToolText "Bericht '{0}' konnte nicht geschrieben werden: {1}" "Could not write report '{0}': {1}") -f $reportCsv, $_.Exception.Message)
        }
    }

    # Report for failed items (separate CSV)
    if ($allFailedItems.Count -gt 0) {
        $failedCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_failed.csv" -f $start)
        try {
            $allFailedItems |
                Select-Object Subject, Size, ErrorMessage, UID |
                Export-Csv -Path $failedCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ((Get-ToolText "  Fehlgeschlagen     : {0}" "  Failed items       : {0}") -f $failedCsv) -ForegroundColor Red
        } catch {
            Write-Warning ((Get-ToolText "Fehlerbericht '{0}' konnte nicht geschrieben werden: {1}" "Could not write failed report '{0}': {1}") -f $failedCsv, $_.Exception.Message)
        }
    }

    # Report for oversized items (separate CSV)
    if ($allOversizedItems.Count -gt 0) {
        $oversizedCsv = Join-Path $PSScriptRoot ("PFMig_{0:yyyyMMdd_HHmmss}_oversized.csv" -f $start)
        try {
            $allOversizedItems |
                Select-Object Subject, Size, MaxAllowed, UID |
                Export-Csv -Path $oversizedCsv -NoTypeInformation -Encoding $csvEncoding -ErrorAction Stop
            Write-Host ((Get-ToolText "  Zu groß            : {0}" "  Oversized items    : {0}") -f $oversizedCsv) -ForegroundColor Yellow
        } catch {
            Write-Warning ((Get-ToolText "Bericht über zu große Elemente '{0}' konnte nicht geschrieben werden: {1}" "Could not write oversized report '{0}': {1}") -f $oversizedCsv, $_.Exception.Message)
        }
    }
    # =======================================================================

    $end = Get-Date
    $dur = $end - $start
    Write-Host ((Get-ToolText "  Dauer              : {0:00}:{1:00}:{2:00}" "  Duration           : {0:00}:{1:00}:{2:00}") -f $dur.Hours,$dur.Minutes,$dur.Seconds)
    Write-Host (Get-ToolText "Fertig." "Done.") -ForegroundColor Green
    if ($mailFolders -and -not $WhatIfPreference -and -not $stopped) {
        Write-Host (Get-ToolText "`nNächster Schritt" "`nNext step") -ForegroundColor Cyan
        if ($CutoverMailflow) {
            Write-Host (Get-ToolText "  Neue Mail kommt jetzt im Postfach an. Um das rückgängig zu machen:" "  New mail now arrives in the mailbox. To undo that:")
            Write-Host ("  .\Migrate-PublicFolders.ps1 -RollbackCutover '{0}'" -f $addressBackup)
        } else {
            Write-Host ((Get-ToolText "  {0} Ordner sind noch mailaktiviert, neue Mail kommt weiter dort an." "  {0} folder(s) are still mail-enabled, new mail still arrives there.") -f $mailFolders)
            Write-Host (Get-ToolText "  Diesen Lauf wiederholen, um neue Elemente mitzunehmen. Wenn du umschalten willst, mit -CutoverMailflow ausführen:" "  Repeat this run to pick up new items. When you are ready to switch, run it with -CutoverMailflow:")
            Write-Host ("  .\Migrate-PublicFolders.ps1 -PublicFolderPath '{0}' -TargetMailboxName '{1}' -CutoverMailflow" -f ($PublicFolderPath -replace "'", "''"), ($TargetMailboxName -replace "'", "''"))
        }
    }
    if ($PassThru) {
        [pscustomobject]@{
            Status         = $(if ($stopped) { 'Stopped' } elseif ($sumFailed -or $sumOversized -or $failedFolders.Count) { 'Incomplete' } else { 'OK' })
            ItemsCopied    = $sumCopied
            ItemsSkipped   = $sumSkipped
            ItemsToCopy    = $sumToCopy
            BytesToCopy    = $sumBytes
            ItemsFailed    = $sumFailed
            ItemsOversized = $sumOversized
            FoldersFailed  = $failedFolders.Count
        }
    }
}
catch {
    # The first EWS call - wherever it happens - surfaces a certificate problem.
    if (-not $SkipCertificateCheck -and (Test-CertificateFailure $_)) {
        $hint = Get-ToolText `
                ("Dem Serverzertifikat des Exchange-Servers wird nicht vertraut ({0}). " +
                "Bei einem selbstsignierten Zertifikat, oder wenn das Zertifikat den Servernamen nicht enthält, erneut mit -SkipCertificateCheck ausführen " +
                "(gilt nur für den Exchange-Host).") `
                ("The server certificate of the Exchange server is not trusted ({0}). " +
                "For a self-signed certificate, or if the certificate does not contain the server name, run again with -SkipCertificateCheck " +
                "(accepted for the Exchange host only).")
        $runError = $hint -f $_.Exception.Message
        throw $runError
    }
    $runError = $_.Exception.Message
    throw
}
finally {
    # Der nur für die Migration vergebene Admin-Vollzugriff auf ein NEU erstelltes Zielpostfach
    # wird wieder entfernt - auch bei Abbruch. Der Kopiervorgang selbst laeuft ueber Impersonation,
    # nicht ueber diesen Vollzugriff; uebertragene Benutzerrechte bleiben unberuehrt.
    if ($adminFullAccessAdded) {
        try {
            Remove-MailboxPermission -Identity $TargetMailboxName -User $adminSam -AccessRights FullAccess -Confirm:$false -ErrorAction Stop | Out-Null
            Write-Verbose ("Temporary admin FullAccess for [{0}] removed from '{1}'." -f $adminSam, $TargetMailboxName)
        } catch {
            Write-Warning ((Get-ToolText "Der temporäre Admin-Vollzugriff für [{0}] auf '{1}' ließ sich nicht entfernen: {2}. Bitte von Hand entfernen." "Could not remove temporary admin FullAccess for [{0}] from '{1}': {2}. Remove it by hand.") -f $adminSam, $TargetMailboxName, $_.Exception.Message)
        }
    }
    Restore-CertificateValidation
    Stop-Transcript | Out-Null
    Wait-RunEnd $runError
}
