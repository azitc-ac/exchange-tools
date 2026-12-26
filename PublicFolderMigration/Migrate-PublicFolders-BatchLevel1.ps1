<#
.SYNOPSIS
    Migrates top-level public folders, each to its own shared mailbox.

.DESCRIPTION
    Runs Migrate-PublicFolders.ps1 once per folder directly below the root, with the same naming rules. A repeated
    run copies only new items. Mail flow is not changed.

    Without parameters you choose the folders from a list and confirm the plan. An unattended run without
    -PublicFolderPath takes all folders. Supports -WhatIf and -Confirm.

.PARAMETER Url
    EWS address. Default: the first of the local server and the internal URLs of Exchange that answers.

.PARAMETER AutodiscoverUrl
    Autodiscover address for the public folder routing.

.PARAMETER OUforMBX
    OU for the mailboxes that have to be created. Without it the script asks once.

.PARAMETER SkipCertificateCheck
    Accepts an invalid certificate, for the Exchange host only.

.PARAMETER PublicFolderPath
    Top-level folders to migrate, e.g. '\Sales','\HR'. Without it all of them.

.PARAMETER MaxItemSize
    Items larger than this are skipped and listed. Default: 48MB, as in Migrate-PublicFolders.ps1.

.PARAMETER CopyOnly
    Passed through to Migrate-PublicFolders.ps1: copies folders and items, but transfers no permissions.

.PARAMETER PermissionMode
    Passed through to Migrate-PublicFolders.ps1: FullMailbox (default) or FolderACL.

.PARAMETER AdditionalAdminSam
    Passed through to Migrate-PublicFolders.ps1: account that additionally becomes Owner of the target folders.

.EXAMPLE
    .\Migrate-PublicFolders-BatchLevel1.ps1
    Asks for the folders and shows the plan.

.EXAMPLE
    .\Migrate-PublicFolders-BatchLevel1.ps1 -PublicFolderPath '\Sales','\HR' -OUforMBX 'OU=Shared,DC=contoso,DC=com'
    Migrates two folders without a question.

.EXAMPLE
    .\Migrate-PublicFolders-BatchLevel1.ps1 -WhatIf
    Shows what would happen for all top-level folders.
#>

[CmdletBinding(SupportsShouldProcess=$true)]
param(
    [string]$Url,
    [string]$AutodiscoverUrl,
    [string]$OUforMBX,
    [switch]$SkipCertificateCheck,
    # Level-1 folders to migrate, e.g. '\Sales','\HR'. Without it all of them.
    [string[]]$PublicFolderPath,
    [long]$MaxItemSize = 48MB,
    [switch]$CopyOnly,
    [ValidateSet('FullMailbox','FolderACL')][string]$PermissionMode = 'FullMailbox',
    [string]$AdditionalAdminSam
)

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


# Source migration script
$scriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
$migrationScript = Join-Path $scriptRoot 'Migrate-PublicFolders.ps1'

if (-not (Test-Path $migrationScript)) {
    Write-Error ((Get-ToolText "Migrationsskript nicht gefunden: {0}" "Migration script not found: {0}") -f $migrationScript)
    Wait-ToolWindow
    exit 1
}
. (Join-Path $scriptRoot 'PFmig-Functions.ps1')

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Öffentliche Ordner stapelweise migrieren' 'Public folder batch migration') + "  -  $script:BlogUrl" } catch { }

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

# Get all Level-1 folders (direct children of root)
Set-ADServerSettings -ViewEntireForest:$true
Write-Host (Get-ToolText "`nLese die öffentlichen Ordner der ersten Ebene..." "`nFetching Level-1 public folders...") -ForegroundColor Green
$level1Folders = @(Get-PublicFolder -Recurse -ResultSize Unlimited -ErrorAction Stop |
    Where-Object { $_.ParentPath -eq "\" })
$unknown = @($PublicFolderPath | Where-Object { $_ -and @($level1Folders | ForEach-Object { "\$($_.Name)" }) -notcontains $_ })
if ($unknown.Count) { throw ((Get-ToolText "Kein öffentlicher Ordner der ersten Ebene: {0}" "Not a Level-1 public folder: {0}") -f ($unknown -join ', ')) }
if ($PublicFolderPath) { $level1Folders = @($level1Folders | Where-Object { $PublicFolderPath -contains "\$($_.Name)" }) }

if ($level1Folders.Count -eq 0) {
    Write-Host (Get-ToolText "Keine Ordner der ersten Ebene gefunden." "No Level-1 folders found.")
    Wait-RunEnd
    exit 0
}
} catch { Wait-RunEnd $_.Exception.Message; throw }

# Without parameters: choose the folders, see the plan, confirm. The run itself is a normal call with parameters.
if (-not $PSBoundParameters.Count -and (Test-ToolInteractive)) {
    $runError = ''
    $batchExit = 0
    try {
        $rows = foreach ($folder in $level1Folders) {
            $name = Get-TargetMailboxName "\$($folder.Name)"
            [pscustomobject]@{ Path = "\$($folder.Name)"; Mailbox = $name; MailboxExists = [bool](Get-Mailbox -Identity $name -ErrorAction SilentlyContinue); MailEnabled = [bool]$folder.MailEnabled }
        }
        $ews = $null
        $chosen = @($rows | Out-GridView -OutputMode Multiple -Title (Get-ToolText 'Zu migrierende Ordner wählen (ihre Unterordner sind eingeschlossen)' 'Select the folders to migrate (their subfolders are included)'))
        $call = [ordered]@{}
        if ($chosen.Count) {
            $call['PublicFolderPath'] = [string[]]@($chosen | ForEach-Object { $_.Path })
            if (@($chosen | Where-Object { -not $_.MailboxExists }).Count) { $call['OUforMBX'] = Get-TargetOU -ConfigPath (Join-Path $scriptRoot 'PFMig.OU.config') }
            $admin = Get-AdminMailboxSmtp -Identity "$env:USERDOMAIN\$env:USERNAME"
            Load-EWSManagedAPI
            $ews = Read-EwsUrl -MailboxSmtp $admin
        }
        if ($ews) {
            $call['Url'] = $ews.Url
            if ($ews.SkipCertificateCheck) { $call['SkipCertificateCheck'] = $true }
            Write-Host (Get-ToolText "`nPlan" "`nPlan") -ForegroundColor Cyan
            foreach ($row in $chosen) {
                $double = @($chosen | Where-Object { $_.Mailbox -eq $row.Mailbox }).Count -gt 1
                $note = if ($double) { Get-ToolText 'dasselbe Postfach wie ein anderer Ordner' 'same mailbox as another folder' } elseif ($row.MailboxExists) { Get-ToolText 'vorhanden, Ordner werden ergänzt' 'exists, folders are added' } else { Get-ToolText 'neu' 'new' }
                Write-Host ("  {0,-40} -> {1}  ({2})" -f $row.Path, $row.Mailbox, $note) -ForegroundColor $(if ($double) { 'Yellow' } else { 'Gray' })
                $below = @(Get-PublicFolder -Identity $row.Path -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath })
                $size = Get-MigrationSize -Folders $below -AdminMailboxSmtp $admin -Url $ews.Url -SkipCertificateCheck:$ews.SkipCertificateCheck -MaxItemSize $MaxItemSize `
                    -Mailbox (Get-Mailbox -Identity $row.Mailbox -ErrorAction SilentlyContinue)
                Format-MigrationSize $size | ForEach-Object { Write-Host "      $_" }
            }
            Write-Host (Get-ToolText '  Der Mailfluss wird nicht geändert.' '  Mail flow is not changed.')
        }
        if (-not $ews -or ($call.Contains('OUforMBX') -and -not $call['OUforMBX']) -or -not (Read-ToolYesNo -Prompt (Get-ToolText 'Kopieren starten?' 'Start copying?'))) {
            Write-Host (Get-ToolText 'Abgebrochen, es wurde nichts geändert.' 'Cancelled, nothing was changed.')
        } else {
            Write-Host ((Get-ToolText "`nNächstes Mal direkt:`n  {0}`n" "`nNext time directly:`n  {0}`n") -f (Format-ToolCommand -Script (Split-Path $PSCommandPath -Leaf) -Arguments $call)) -ForegroundColor Cyan
            $toolPrompted = $true
            $global:LASTEXITCODE = 0
            & $PSCommandPath @call
            $batchExit = $LASTEXITCODE
        }
    } catch { $runError = $_.Exception.Message; throw }
    finally { $toolPrompted = $false; Restore-CertificateValidation; Wait-RunEnd $runError }
    exit $batchExit
}

Write-Host ((Get-ToolText "{0} Ordner der ersten Ebene gefunden`n" "Found {0} Level-1 folder(s)`n") -f $level1Folders.Count) -ForegroundColor Green

# Asked once for the whole batch, only when a mailbox has to be created
if (-not $OUforMBX -and -not $WhatIfPreference) {
    $missing = @($level1Folders | Where-Object { -not (Get-Mailbox -Identity (Get-TargetMailboxName "\$($_.Name)") -ErrorAction SilentlyContinue) })
    if ($missing.Count) {
        try { $OUforMBX = Get-TargetOU -ConfigPath (Join-Path $scriptRoot 'PFMig.OU.config') }
        catch { Wait-RunEnd $_.Exception.Message; throw }
        if (-not $OUforMBX) {
            Write-Host (Get-ToolText 'Abgebrochen, es wurde nichts geändert.' 'Cancelled, nothing was changed.')
            Wait-RunEnd
            exit 1
        }
    }
}

# Which folders are mail-enabled, including all subfolders
Write-Host (Get-ToolText "Prüfe den Mailaktiv-Status (einschließlich Unterordner)..." "Checking mail-enabled status (including subfolders)...") -ForegroundColor Yellow
$mailEnabledCount = 0
Write-Host ""
Write-Host (Get-ToolText "Ordnerhierarchie (Mailaktiv-Status):" "Folder Hierarchy (mail-enabled status):") -ForegroundColor Cyan
$cutoverCmds = @()
foreach ($folder in $level1Folders) {
    $sourcePath = "\$($folder.Name)"
    $mbxForCutover = Get-TargetMailboxName -PublicFolderPath $sourcePath
    if ($folder.MailEnabled) { $mailEnabledCount++; $cutoverCmds += "  .\Migrate-PublicFolders.ps1 -PublicFolderPath '$sourcePath' -TargetMailboxName '$mbxForCutover' -CutoverMailflow" }
    Write-Host ("  {0,-50} {1}" -f $sourcePath, $(if ($folder.MailEnabled) { "[✓]" } else { "[ ]" })) -ForegroundColor $(if ($folder.MailEnabled) { 'Green' } else { 'Gray' })
    try {
        foreach ($subfolder in (Get-PublicFolder -Identity $sourcePath -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath -and $_.ParentPath -ne '\' })) {
            $subPath = $subfolder.ParentPath + "\" + $subfolder.Name
            if ($subfolder.MailEnabled) { $mailEnabledCount++; $cutoverCmds += "  .\Migrate-PublicFolders.ps1 -PublicFolderPath '$subPath' -TargetMailboxName '$mbxForCutover' -CutoverMailflow" }
            Write-Host ("    ├─ {0,-46} {1}" -f $subPath, $(if ($subfolder.MailEnabled) { "[✓]" } else { "[ ]" })) -ForegroundColor $(if ($subfolder.MailEnabled) { 'Yellow' } else { 'Gray' })
        }
    } catch {
        Write-Warning ((Get-ToolText "Unterordner von '{0}' sind nicht lesbar: {1}" "Subfolders of '{0}' cannot be read: {1}") -f $sourcePath, $_.Exception.Message)
    }
}
Write-Host ""
if ($mailEnabledCount -gt 0) {
    Write-Host ((Get-ToolText "Mailaktive Ordner erkannt: {0}" "Mail-enabled folders detected: {0}") -f $mailEnabledCount) -ForegroundColor Green
    Write-Host (Get-ToolText "Dieser Stapel ändert ihren Mailfluss nicht. Jeden mailaktiven Ordner in das Postfach umschalten, in das sein" "This batch does not change their mail flow. Switch each mail-enabled folder into the mailbox its top-level") -ForegroundColor Green
    Write-Host (Get-ToolText "oberster Ordner migriert wurde - ein Unterordner geht in das Postfach seines obersten Ordners, nicht in sein eigenes:" "folder was migrated into - a subfolder goes into the mailbox of its top-level folder, not into its own:") -ForegroundColor Green
    $cutoverCmds | ForEach-Object { Write-Host $_ -ForegroundColor Green }
    Write-Host ""
}
Write-Host ""

$successCount = 0
$failCount = 0
$incompleteCount = 0
$skippedCount = 0

# Batch migrate each Level-1 folder
foreach ($folder in $level1Folders) {
    $sourcePath = "\$($folder.Name)"
    $targetMailbox = Get-TargetMailboxName -PublicFolderPath $sourcePath
    $mailInfo = if ($folder.MailEnabled) { Get-ToolText " [MAILAKTIV]" " [MAIL-ENABLED]" } else { "" }

    Write-Host ("=" * 80) -ForegroundColor Cyan
    Write-Host ((Get-ToolText "Stapel: {0} → {1}{2}" "Batch: {0} → {1}{2}") -f $sourcePath, $targetMailbox, $mailInfo) -ForegroundColor $(if ($folder.MailEnabled) { 'Green' } else { 'Cyan' })
    Write-Host ("=" * 80) -ForegroundColor Cyan

    # Build parameters for child script
    $params = @{
        PublicFolderPath = $sourcePath
        TargetMailboxName = $targetMailbox
    }

    if ($Url) { $params['Url'] = $Url }
    if ($AutodiscoverUrl) { $params['AutodiscoverUrl'] = $AutodiscoverUrl }
    if ($OUforMBX) { $params['OUforMBX'] = $OUforMBX }
    if ($PSBoundParameters.ContainsKey('MaxItemSize')) { $params['MaxItemSize'] = $MaxItemSize }
    if ($SkipCertificateCheck) { $params['SkipCertificateCheck'] = $true }
    if ($CopyOnly) { $params['CopyOnly'] = $true }
    if ($PSBoundParameters.ContainsKey('PermissionMode')) { $params['PermissionMode'] = $PermissionMode }
    if ($AdditionalAdminSam) { $params['AdditionalAdminSam'] = $AdditionalAdminSam }
    if ($PSCmdlet.ShouldProcess($sourcePath, "Migrate to mailbox '$targetMailbox'")) {
        $params['Confirm'] = $false
    } elseif ($WhatIfPreference) {
        $params['WhatIf'] = $true
    } else {
        Write-Host ((Get-ToolText "Übersprungen: {0}`n" "Skipped: {0}`n") -f $sourcePath)
        $skippedCount++
        continue
    }

    # Call migration script
    $promptedBefore = $toolPrompted
    try {
        $toolPrompted = $true   # only this script waits at the end
        $outcome = & $migrationScript @params -PassThru | Where-Object { $_.Status } | Select-Object -Last 1
        if ($outcome.Status -in 'OK', 'Preview') { $successCount++ }
        else {
            $incompleteCount++
            $reason = if ($outcome.Status -eq 'Incomplete') {
                (Get-ToolText "{0} Element(e) fehlgeschlagen, {1} zu groß, {2} Ordner mit Fehlern" "{0} item(s) failed, {1} oversized, {2} folder(s) with errors") -f $outcome.ItemsFailed, $outcome.ItemsOversized, $outcome.FoldersFailed
            } else { Get-ToolText 'abgebrochen oder kein Ergebnis' 'cancelled or no result' }
            Write-Host ((Get-ToolText "Unvollständig: {0}: {1}" "Incomplete: {0}: {1}") -f $sourcePath, $reason) -ForegroundColor Yellow
        }
    } catch {
        Write-Host ((Get-ToolText "Fehler beim Migrieren von {0}: {1}" "Error migrating {0}: {1}") -f $sourcePath, $_.Exception.Message) -ForegroundColor Red
        $failCount++
    } finally { $toolPrompted = $promptedBefore }

    Write-Host ""
}

# Summary
Write-Host "`n" -ForegroundColor Green
Write-Host ("=" * 80) -ForegroundColor Green
Write-Host (Get-ToolText "Zusammenfassung der Stapelmigration" "Batch Migration Summary") -ForegroundColor Green
Write-Host ("=" * 80) -ForegroundColor Green
Write-Host ((Get-ToolText "  Erfolgreich  : {0}" "  Successful   : {0}") -f $successCount) -ForegroundColor $(if ($successCount -eq $level1Folders.Count) { 'Green' } else { 'Yellow' })
Write-Host ((Get-ToolText "  Unvollständig: {0}" "  Incomplete   : {0}") -f $incompleteCount) -ForegroundColor $(if ($incompleteCount -gt 0) { 'Yellow' } else { 'Green' })
Write-Host ((Get-ToolText "  Fehlgeschlag.: {0}" "  Failed       : {0}") -f $failCount) -ForegroundColor $(if ($failCount -gt 0) { 'Red' } else { 'Green' })
if ($skippedCount) { Write-Host ((Get-ToolText "  Übersprungen : {0}" "  Skipped      : {0}") -f $skippedCount) }
Write-Host ((Get-ToolText "  Gesamt       : {0}" "  Total        : {0}") -f $level1Folders.Count)
Write-Host ((Get-ToolText "  Berichte     : {0}" "  Reports      : {0}") -f (Join-Path $scriptRoot 'PFMig_*.csv'))
Write-Host ""

Wait-RunEnd
if ($failCount -gt 0 -or $incompleteCount -gt 0) {
    exit 1
}
