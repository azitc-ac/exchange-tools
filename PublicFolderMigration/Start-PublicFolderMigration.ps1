<#
.SYNOPSIS
    Window for the public folder migration: choose folders, see the plan, copy, switch the mail flow, undo.

.DESCRIPTION
    Calls Migrate-PublicFolders.ps1 with parameters, once per selected folder, and shows the command it runs.
    The migration itself is done by that script. Each run is a process of its own; its output appears in the
    window while it runs, and it can be stopped after the current item.

    Before anything is changed, the window shows the plan with number and size of the items and asks for
    confirmation. Switching the mail flow also asks for the name of the mailbox.

    It needs Windows PowerShell 5.1, the Exchange Management Shell and the other scripts of this folder.
    To run without a window, use Migrate-PublicFolders.ps1.

.EXAMPLE
    .\Start-PublicFolderMigration.ps1
    Opens the window.
#>

[CmdletBinding()]
param()

# Rückfragen und Modulinstallation: Block aus build/Prolog.Start.ps1, gepflegt von build/Sync-Prolog.ps1.
# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
$script:ToolIsGui    = $true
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

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

$script:RequiredCmdlets = @('Get-PublicFolder', 'Get-Mailbox', 'Get-OrganizationalUnit', 'Set-ADServerSettings')
Write-Host (Get-ToolText 'Lade die Exchange-Verwaltungsshell ...' 'Loading the Exchange Management Shell ...')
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

$script:root = $PSScriptRoot
$script:migrationScript = Join-Path $script:root 'Migrate-PublicFolders.ps1'
$functionFile = Join-Path $script:root 'PFmig-Functions.ps1'
foreach ($file in $script:migrationScript, $functionFile) {
    if (-not (Test-Path -LiteralPath $file)) {
        $text = Get-ToolText "$file fehlt. Die ZIP-Datei vollständig entpacken." "$file is missing. Extract the ZIP file completely."
        [void][System.Windows.Forms.MessageBox]::Show($text, (Get-ToolText 'Öffentliche Ordner migrieren' 'Public Folder Migration'), 'OK', 'Error')
        throw $text
    }
}
. $functionFile

$script:title     = Get-ToolText 'Öffentliche Ordner migrieren' 'Public Folder Migration'
# Blog-Adresse für die Titelzeile des Fensters und der Konsole.
$script:BlogUrl   = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = "$script:title  -  $script:BlogUrl" } catch { }
$script:defaultMB = 48          # default of -MaxItemSize
$script:folders   = @{}         # path -> folder object
$script:foundUrl  = ''          # EWS address that answered, for the settings in foundFor
$script:foundFor  = ''
$script:work      = $null       # query in the background
$script:run       = $null       # running migration process
$script:queue     = @()         # commands still to run
$script:results   = @()
$script:updating  = $false

#region Questions (each in a function of its own)
function Show-Message([string]$Text, [string]$Icon = 'Information') { [void][System.Windows.Forms.MessageBox]::Show($form, $Text, $script:title, 'OK', $Icon) }
function Show-Question([string]$Text) {
    # Yes/No, default No
    return [System.Windows.Forms.MessageBox]::Show($form, $Text, $script:title, 'YesNo', 'Warning', 'Button2') -eq 'Yes'
}
function New-PlanDialog {
    # Returns the dialog. DialogResult: Yes = start, Retry = preview, Cancel = nothing.
    param([string]$Text, [string]$StartText, [string]$TypeName)
    $dialog = New-Object System.Windows.Forms.Form -Property @{ Text = (Get-ToolText 'Plan' 'Plan'); ClientSize = '760,440'; StartPosition = 'CenterParent'; MinimizeBox = $false; MaximizeBox = $false; ShowInTaskbar = $false; MinimumSize = '560,320'; Font = $form.Font }
    $box = New-Object System.Windows.Forms.TextBox -Property @{ Name = 'plan'; Multiline = $true; ReadOnly = $true; ScrollBars = 'Vertical'; WordWrap = $true; Font = $fixedFont; Location = '12,12'; Size = '736,330'; Anchor = 'Top,Bottom,Left,Right'; BackColor = 'Window'; TabStop = $false }
    $box.Text = $Text -replace '\r?\n', "`r`n"
    $start = New-Object System.Windows.Forms.Button -Property @{ Name = 'start'; Text = $StartText; Size = '170,30'; Location = '308,398'; Anchor = 'Bottom,Right'; DialogResult = 'Yes' }
    $preview = New-Object System.Windows.Forms.Button -Property @{ Name = 'preview'; Text = (Get-ToolText 'Nur Vorschau' 'Preview only'); Size = '120,30'; Location = '486,398'; Anchor = 'Bottom,Right'; DialogResult = 'Retry' }
    $cancel = New-Object System.Windows.Forms.Button -Property @{ Name = 'cancel'; Text = (Get-ToolText 'Abbrechen' 'Cancel'); Size = '134,30'; Location = '614,398'; Anchor = 'Bottom,Right'; DialogResult = 'Cancel' }
    $dialog.Controls.AddRange(@($box, $start, $preview, $cancel))
    if ($TypeName) {
        $label = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText "Zum Bestätigen den Namen des Postfachs eingeben: $TypeName" "To confirm, type the name of the mailbox: $TypeName"); AutoSize = $true; UseMnemonic = $false; Location = '12,358'; Anchor = 'Bottom,Left' }
        $typed = New-Object System.Windows.Forms.TextBox -Property @{ Name = 'typed'; Size = '330,23'; Location = '418,355'; Anchor = 'Bottom,Right' }
        $start.Enabled = $false
        $dialog.Tag = $TypeName
        $typed.Add_TextChanged({ $f = $this.FindForm(); $f.Controls['start'].Enabled = $this.Text.Trim() -eq $f.Tag })
        $dialog.Controls.AddRange(@($label, $typed))
    }
    # Enter and Esc mean No
    $dialog.AcceptButton = $cancel; $dialog.CancelButton = $cancel; $dialog.ActiveControl = $cancel
    return $dialog
}
function Show-Plan([string]$Text, [string]$StartText, [string]$TypeName) {
    $dialog = New-PlanDialog -Text $Text -StartText $StartText -TypeName $TypeName
    try { return "$($dialog.ShowDialog($form))" } finally { $dialog.Dispose() }
}
#endregion

#region Queries in the background
# Exchange and EWS are asked in a second runspace, so that the window stays usable.
$script:runspace = [runspacefactory]::CreateRunspace()
$script:runspace.Open()

function Start-Work {
    # Runs $Body with $Data in the background, then $Done with its result. A failed query ends in $Failed.
    param([string]$Status, [scriptblock]$Body, [hashtable]$Data = @{}, [scriptblock]$Done, [scriptblock]$Failed)
    if ($script:work) { return }
    $shell = [powershell]::Create()
    $shell.Runspace = $script:runspace
    [void]$shell.AddScript(@'
param($file, $body, $data, $lang)
$ErrorActionPreference = 'Stop'
try {
    if (-not (Get-Command Get-MigrationSize -ErrorAction SilentlyContinue)) {
        function Test-ToolInteractive { $false }   # questions are asked by the window
        function Get-ToolText($De, $En) { if ($lang -eq 'en') { $En } else { $De } }
        . $file
        if (-not (Get-Command Get-PublicFolder -ErrorAction SilentlyContinue)) { Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn }
        Set-ADServerSettings -ViewEntireForest $true
    }
    @{ Value = (& ([scriptblock]::Create($body)) $data); Error = '' }
} catch {
    @{ Error = $_.Exception.Message; Certificate = [bool](Test-CertificateFailure $_); DllMissing = $_.Exception.Message -match 'EWS Managed API .*(not found|nicht gefunden)' }
} finally { Restore-CertificateValidation }
'@).AddArgument($functionFile).AddArgument("$Body").AddArgument($Data).AddArgument($script:ToolLanguage)
    $script:work = @{ Shell = $shell; Async = $shell.BeginInvoke(); Done = $Done; Failed = $Failed; Cancelled = $false }
    Set-Status $Status
    Update-Window
}

function Complete-Work {
    $w = $script:work
    $script:work = $null
    try { $answer = @($w.Shell.EndInvoke($w.Async)) | Select-Object -Last 1 }
    catch { $answer = @{ Error = $_.Exception.Message } }
    finally { $w.Shell.Dispose() }
    Update-Window
    if ($w.Cancelled) { Set-Status (Get-ToolText 'Abgebrochen, es wurde nichts geändert.' 'Cancelled, nothing was changed.'); return }
    if (-not $answer) { $answer = @{ Error = (Get-ToolText 'Die Abfrage lieferte keine Antwort.' 'The query returned no answer.') } }
    if (-not $answer.Error) { & $w.Done $answer.Value; return }
    Set-Status (Get-ToolText 'Abfrage gescheitert.' 'Query failed.') 'Error'
    if ($answer.DllMissing) {
        if (Show-Question (Get-ToolText "Die EWS Managed API (Microsoft.Exchange.WebServices.dll) fehlt.`n`nDas offizielle Paket jetzt von nuget.org nach '$(Join-Path $script:root 'lib')' laden? Die Datei wird nur verwendet, wenn sie eine gültige Signatur von Microsoft trägt." "The EWS Managed API (Microsoft.Exchange.WebServices.dll) is missing.`n`nDownload the official package from nuget.org to '$(Join-Path $script:root 'lib')' now? The file is only used if it has a valid Microsoft signature.")) {
            Start-Work -Status (Get-ToolText 'Lade die EWS Managed API ...' 'Downloading the EWS Managed API ...') -Data @{ Folder = (Join-Path $script:root 'lib') } -Body {
                param($d)
                function Test-ToolInteractive { $true }
                function Read-ToolYesNo { $true }   # confirmed in the window
                Install-EwsManagedApi -Folder $d.Folder
            } -Done { Set-Status (Get-ToolText 'Die EWS Managed API ist bereit. Bitte den letzten Schritt wiederholen.' 'The EWS Managed API is ready. Please repeat the last step.') 'Good' }
        }
        return
    }
    if ($answer.Certificate -and -not $skipCheck.Checked) {
        if (Show-Question (Get-ToolText "Dem Zertifikat des Exchange-Servers wird nicht vertraut oder es hat einen anderen Namen:`n`n$($answer.Error)`n`nFür diesen Server annehmen?" "The certificate of the Exchange server is not trusted or has another name:`n`n$($answer.Error)`n`nAccept it for this server?")) {
            $skipCheck.Checked = $true
            Set-Status (Get-ToolText 'Das Zertifikat wird für den Exchange-Server angenommen. Bitte den letzten Schritt wiederholen.' 'The certificate is accepted for the Exchange server. Please repeat the last step.') 'Good'
        }
        return
    }
    if ($w.Failed) { & $w.Failed $answer.Error } else { Show-Message $answer.Error 'Error' }
}
#endregion

#region State of the window
function Get-Task { foreach ($i in 0..3) { if ($taskButtons[$i].Checked) { return ('Preview', 'Copy', 'Switch', 'Undo')[$i] } } }

function Get-EwsKey { "$($urlBox.Text.Trim())|$($skipCheck.Checked)" }

function Get-MigrationCall {
    # The parameters of Migrate-PublicFolders.ps1 for the settings in the window, one set per run.
    param([switch]$Preview)
    $task = Get-Task
    if ($task -eq 'Preview') { $Preview = $true }
    if ($task -eq 'Undo') {
        $call = [ordered]@{ RollbackCutover = $undoFile.Text.Trim() }
        if ($undoMailbox.Text.Trim()) { $call['TargetMailboxName'] = $undoMailbox.Text.Trim() }
        if ($Preview) { $call['WhatIf'] = $true }
        return $call
    }
    foreach ($row in $grid.Rows) {
        $call = [ordered]@{ PublicFolderPath = "$($row.Cells['source'].Value)"; TargetMailboxName = "$($row.Cells['mailbox'].Value)".Trim() }
        if ($task -ne 'Switch' -and $ouBox.Text.Trim()) { $call['OUforMBX'] = $ouBox.Text.Trim() }
        $url = if ($script:foundFor -eq (Get-EwsKey) -and $script:foundUrl) { $script:foundUrl } else { $urlBox.Text.Trim() }
        if ($url) { $call['Url'] = $url }
        if ($skipCheck.Checked) { $call['SkipCertificateCheck'] = $true }
        if ($sizeBox.Value -ne $script:defaultMB) { $call['MaxItemSize'] = [long]$sizeBox.Value * 1MB }
        if ($rightsBox.SelectedIndex -eq 1) { $call['PermissionMode'] = 'FolderACL' }
        if ($rightsBox.SelectedIndex -eq 2) { $call['CopyOnly'] = $true }
        if ($task -eq 'Switch') { $call['CutoverMailflow'] = $true }
        if ($Preview) { $call['WhatIf'] = $true }
        $call
    }
}

function Format-MigrationCall($Call) {
    # The command as it is shown and run, the size limit in MB
    return [regex]::Replace((Format-ToolCommand -Script 'Migrate-PublicFolders.ps1' -Arguments $Call), ' -MaxItemSize (\d+)(?= |$)', { param($m) " -MaxItemSize $([long]$m.Groups[1].Value / 1MB)MB" })
}

function Get-InputProblem {
    # What is missing before a run can start, nothing if all is there.
    $task = Get-Task
    if ($task -eq 'Undo') {
        if (-not $undoFile.Text.Trim() -or -not (Test-Path -LiteralPath $undoFile.Text.Trim() -PathType Leaf)) { return (Get-ToolText 'Die Adressdatei wählen, die beim Umschalten des Mailflusses geschrieben wurde (PFMig_<Datum>_addresses.csv).' 'Select the address file that was written when the mail flow was switched (PFMig_<date>_addresses.csv).') }
        $rows = @(Import-Csv -LiteralPath $undoFile.Text.Trim())
        if (-not @($rows | Where-Object { $_.FolderPath -and $_.Address }).Count) { return (Get-ToolText 'Diese Datei enthält keine Mailadressen öffentlicher Ordner.' 'This file contains no mail addresses of public folders.') }
        if (@($rows | Where-Object { -not $_.Mailbox }).Count -and -not $undoMailbox.Text.Trim()) { return (Get-ToolText 'Die Datei nennt das Postfach nicht. Das Postfach eingeben, das die Adressen jetzt hat.' 'The file does not name the mailbox. Enter the mailbox that has the addresses now.') }
        return
    }
    if (-not $grid.Rows.Count) { return (Get-ToolText 'Links mindestens einen Quellordner anhaken.' 'Check at least one source folder on the left.') }
    if ($task -eq 'Switch' -and $grid.Rows.Count -gt 1) { return (Get-ToolText 'Nur einen Quellordner anhaken. Der Mailfluss wird für einen Ordner und seine Unterordner auf einmal umgeschaltet.' 'Check only one source folder. The mail flow is switched for one folder and its subfolders at a time.') }
    foreach ($row in $grid.Rows) {
        $name = "$($row.Cells['mailbox'].Value)".Trim()
        if (-not $name) { return (Get-ToolText "Das Zielpostfach für $($row.Cells['source'].Value) eingeben." "Enter the target mailbox for $($row.Cells['source'].Value).") }
        if ($name.Length -gt 64) { return (Get-ToolText "Der Postfachname für $($row.Cells['source'].Value) ist länger als 64 Zeichen." "The mailbox name for $($row.Cells['source'].Value) is longer than 64 characters.") }
    }
    $url = $urlBox.Text.Trim()
    if ($url -and $url -notmatch '^https://[^/\s]+/\S+$') { return (Get-ToolText 'Die EWS-Adresse beginnt mit https:// und enthält den Servernamen, z.B. https://ex01.contoso.com/EWS/Exchange.asmx. Leer lassen, um sie automatisch zu finden.' 'The EWS address starts with https:// and contains the server name, e.g. https://ex01.contoso.com/EWS/Exchange.asmx. Leave it empty to find it automatically.') }
}

function Set-Status([string]$Text, [string]$Kind = '') {
    $statusLabel.Text = $Text
    $statusLabel.ForeColor = switch ($Kind) { 'Error' { 'Firebrick' } 'Warning' { 'SaddleBrown' } 'Good' { 'DarkGreen' } default { 'ControlText' } }
}

function Update-Window {
    # Enables what can be used now and shows the command.
    if ($script:updating) { return }
    $task = Get-Task
    $busy = [bool]($script:work -or $script:run)
    $taskGroup.Enabled = -not $busy
    $split.Visible = $task -ne 'Undo'
    $undoPanel.Visible = $task -eq 'Undo'
    $split.Enabled = -not $busy; $undoPanel.Enabled = -not $busy
    $ouBox.Enabled = $task -ne 'Switch'
    $startButton.Enabled = -not $busy
    $startButton.Text = switch ($task) { 'Preview' { Get-ToolText 'Vorschau starten' 'Run preview' } 'Copy' { Get-ToolText 'Kopieren ...' 'Copy ...' } 'Switch' { Get-ToolText 'Mailfluss umschalten ...' 'Switch mail flow ...' } 'Undo' { Get-ToolText 'Umschalten rückgängig ...' 'Undo the switch ...' } }
    $stopButton.Enabled = $busy -and -not ($script:run -and $script:run.Stopping)
    $stopButton.Text = if ($script:run) { Get-ToolText 'Lauf stoppen' 'Stop run' } else { Get-ToolText 'Abbrechen' 'Cancel' }
    $progress.Visible = $busy
    $commandBox.Text = (@(Get-MigrationCall) | ForEach-Object { Format-MigrationCall $_ }) -join "`r`n"
    $copyButton.Enabled = [bool]$commandBox.Text
}

function Update-Selection {
    # Rows of the table follow the checked folders; a name that was changed is kept.
    $script:updating = $true
    $names = @{}
    foreach ($row in $grid.Rows) { $names["$($row.Cells['source'].Value)"] = "$($row.Cells['mailbox'].Value)" }
    $grid.Rows.Clear()
    $stack = New-Object System.Collections.Stack
    for ($i = $tree.Nodes.Count - 1; $i -ge 0; $i--) { $stack.Push($tree.Nodes[$i]) }
    while ($stack.Count) {
        $node = $stack.Pop()
        if ($node.Checked) {
            $name = if ($names.ContainsKey($node.Name)) { $names[$node.Name] } else { Get-TargetMailboxName $node.Name }
            [void]$grid.Rows.Add($node.Name, $name, '')
        } else { for ($i = $node.Nodes.Count - 1; $i -ge 0; $i--) { $stack.Push($node.Nodes[$i]) } }
    }
    $script:updating = $false
    Update-Window
}

function Set-FolderTree([object[]]$List) {
    $script:folders = @{}
    $tree.BeginUpdate()
    $tree.Nodes.Clear()
    $nodes = @{}
    foreach ($f in ($List | Sort-Object { $_.Path.Split('\').Count }, Path)) {
        $script:folders[$f.Path] = $f
        $parent = if ($nodes.ContainsKey($f.ParentPath)) { $nodes[$f.ParentPath] } else { $tree }
        $node = $parent.Nodes.Add($f.Path, $f.Name + $(if ($f.MailEnabled) { Get-ToolText '  (mailaktiv)' '  (mail-enabled)' }))
        $nodes[$f.Path] = $node
    }
    $tree.EndUpdate()
    Update-Selection
}

function Import-Folder {
    Start-Work -Status (Get-ToolText 'Lese öffentliche Ordner und OUs ...' 'Reading public folders and OUs ...') -Body {
        $list = @(Get-PublicFolder -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath } | ForEach-Object {
            [pscustomobject]@{ Path = "$($_.ParentPath)".TrimEnd('\') + '\' + $_.Name; Name = "$($_.Name)"; ParentPath = "$($_.ParentPath)"; MailEnabled = [bool]$_.MailEnabled }
        })
        $problem = ''
        try { $ous = @(Get-OrganizationalUnit -ResultSize Unlimited -ErrorAction Stop | ForEach-Object { "$($_.DistinguishedName)" } | Sort-Object) }
        catch { $ous = @(); $problem = $_.Exception.Message }
        @{ Folders = $list; OUs = $ous; Problem = $problem }
    } -Done {
        param($r)
        Set-FolderTree $r.Folders
        $text = $ouBox.Text
        $ouBox.Items.Clear(); $ouBox.Items.AddRange([object[]]@($r.OUs)); $ouBox.Text = $text
        if ($r.Problem) { Set-Status (Get-ToolText "Die OUs sind nicht lesbar, die OU von Hand eingeben: $($r.Problem)" "The OUs cannot be read, enter the OU by hand: $($r.Problem)") 'Warning' }
        elseif (-not $r.Folders.Count) { Set-Status (Get-ToolText 'Es gibt keine öffentlichen Ordner.' 'There are no public folders.') 'Warning' }
        else { Set-Status (Get-ToolText "$($r.Folders.Count) öffentliche Ordner. Die zu migrierenden anhaken; ihre Unterordner sind eingeschlossen." "$($r.Folders.Count) public folders. Check the ones to migrate; their subfolders are included.") }
    }
}
#endregion

#region Runs
function Add-Log([string]$Text) { if ($Text) { $logBox.AppendText($Text) } }

function Start-Run {
    # Starts the next command of the queue in a process of its own. Without a console of its own it shares ours.
    $call, $script:queue = $script:queue
    $script:queue = @($script:queue | Where-Object { $_ })
    $shown = Format-MigrationCall $call
    Add-Log "`r`n> $shown`r`n"
    $path = "'" + $script:migrationScript.Replace("'", "''") + "'"
    $command = "[Console]::OutputEncoding = [Text.Encoding]::UTF8; & $path" + $shown.Substring('.\Migrate-PublicFolders.ps1'.Length) +
        " -PassThru | Where-Object { `$_.Status } | ForEach-Object { 'PFMIG-RESULT ' + (ConvertTo-Json -InputObject `$_ -Compress) }"
    $stopFile = Join-Path ([IO.Path]::GetTempPath()) ('pfmig-stop-' + [guid]::NewGuid().ToString('N'))
    $info = New-Object System.Diagnostics.ProcessStartInfo
    $info.FileName = Join-Path $PSHOME 'powershell.exe'
    $info.Arguments = '-NoLogo -NoProfile -NonInteractive -OutputFormat Text -Command "' + ($command -replace '(\\*)"', '$1$1\"') + '"'
    $info.WorkingDirectory = $script:root
    $info.UseShellExecute = $false
    $info.RedirectStandardInput = $true; $info.RedirectStandardOutput = $true; $info.RedirectStandardError = $true
    $info.StandardOutputEncoding = [Text.Encoding]::UTF8; $info.StandardErrorEncoding = [Text.Encoding]::UTF8
    $info.EnvironmentVariables['PFMIG_STOP_FILE'] = $stopFile
    try { $process = [System.Diagnostics.Process]::Start($info) }
    catch { $script:queue = @(); Set-Status (Get-ToolText "Der Lauf konnte nicht gestartet werden: $($_.Exception.Message)" "The run could not be started: $($_.Exception.Message)") 'Error'; return }
    $process.StandardInput.Close()
    $script:run = @{
        Process = $process; Call = $call; StopFile = $stopFile; Stopping = $false; Result = $null
        Streams = @(@{ Reader = $process.StandardOutput; Task = $process.StandardOutput.ReadLineAsync() }, @{ Reader = $process.StandardError; Task = $process.StandardError.ReadLineAsync() })
    }
    $label = if ($call['PublicFolderPath']) { "$($call['PublicFolderPath']) -> $($call['TargetMailboxName'])" } else { Get-ToolText 'Mailadressen' 'mail addresses' }
    Set-Status ((Get-ToolText "{0} {1} von {2}: {3}" "{0} {1} of {2}: {3}") -f $(if ($call['WhatIf']) { Get-ToolText 'Vorschau' 'Preview' } else { Get-ToolText 'Lauf' 'Run' }), ($script:results.Count + 1), ($script:results.Count + 1 + $script:queue.Count), $label)
    Update-Window
}

function Receive-Output {
    # Takes over what the process has written since the last call. True when it has ended and nothing is left.
    $text = New-Object System.Text.StringBuilder
    $open = 0
    foreach ($stream in $script:run.Streams) {
        $lines = 0
        while ($stream.Task -and $stream.Task.IsCompleted -and $lines++ -lt 500) {
            $line = $stream.Task.Result
            if ($null -eq $line) { $stream.Task = $null; break }
            if ($line -match '^PFMIG-RESULT (\{.*\})$') { $script:run.Result = ConvertFrom-Json $Matches[1] }
            else { [void]$text.AppendLine($line) }
            $stream.Task = $stream.Reader.ReadLineAsync()
        }
        if ($stream.Task) { $open++ }
    }
    Add-Log $text.ToString()
    return ($open -eq 0 -and $script:run.Process.HasExited)
}

function Complete-Run {
    $r = $script:run
    $script:run = $null
    $status = if ($r.Result) { "$($r.Result.Status)" } elseif ($r.Stopping) { 'Stopped' } else { 'Failed' }
    $script:results += [pscustomobject]@{ Call = $r.Call; Status = $status; Result = $r.Result }
    Remove-Item -LiteralPath $r.StopFile -ErrorAction SilentlyContinue
    $r.Process.Dispose()
    foreach ($row in $grid.Rows) { if ("$($row.Cells['source'].Value)" -eq $r.Call['PublicFolderPath']) { $row.Cells['state'].Value = Get-StatusText $status } }
    if ($r.Stopping) { $script:queue = @() }
    if ($script:queue.Count) { Start-Run; if ($script:run) { return } }
    Show-Summary
    Update-Window
}

function Get-StatusText([string]$Status) {
    switch ($Status) {
        'OK'         { Get-ToolText 'fertig' 'done' }
        'Preview'    { Get-ToolText 'Vorschau' 'previewed' }
        'Incomplete' { Get-ToolText 'unvollständig, siehe Protokoll' 'incomplete, see log' }
        'Stopped'    { Get-ToolText 'gestoppt' 'stopped' }
        'Cancelled'  { Get-ToolText 'abgebrochen' 'cancelled' }
        default      { Get-ToolText 'fehlgeschlagen, siehe Protokoll' 'failed, see log' }
    }
}

function Show-Summary {
    $sum = @{ ItemsCopied = 0; ItemsToCopy = 0; ItemsFailed = 0; ItemsOversized = 0; ItemsSkipped = 0 }
    foreach ($entry in $script:results) { foreach ($n in @($sum.Keys)) { if ($entry.Result.$n) { $sum[$n] += $entry.Result.$n } } }
    $bad = @($script:results | Where-Object { $_.Status -notin 'OK', 'Preview' })
    $preview = [bool]$script:results[0].Call['WhatIf']
    $text = if ($script:results[0].Call['RollbackCutover']) {
        if ($bad.Count) { Get-ToolText "Rückgängig: $(Get-StatusText $bad[0].Status)." "Undo: $(Get-StatusText $bad[0].Status)." } elseif ($preview) { Get-ToolText 'Rückgängig als Vorschau, es wurde nichts geändert.' 'Undo previewed, nothing was changed.' } else { Get-ToolText 'Die öffentlichen Ordner haben ihre Adressen zurück.' 'The public folders have their addresses back.' }
    } else {
        $items = if ($preview) { Get-ToolText "Vorschau, es wurde nichts geändert: $($sum.ItemsToCopy) Elemente zu kopieren" "Preview, nothing was changed: $($sum.ItemsToCopy) items to copy" } else { Get-ToolText "$($sum.ItemsCopied) Elemente kopiert" "$($sum.ItemsCopied) items copied" }
        Get-ToolText "$items, $($sum.ItemsSkipped) früher kopiert, $($sum.ItemsFailed) fehlgeschlagen, $($sum.ItemsOversized) über der Größengrenze." "$items, $($sum.ItemsSkipped) copied earlier, $($sum.ItemsFailed) failed, $($sum.ItemsOversized) over the size limit."
    }
    if ($bad.Count) { $text += (Get-ToolText "  Nicht abgeschlossen: " "  Not finished: ") + (@($bad | ForEach-Object { "$($_.Call['PublicFolderPath']) $(Get-StatusText $_.Status)".Trim() }) -join '; ') + '.' }
    Add-Log "`r`n$text`r`n"
    Set-Status $text $(if (@($bad | Where-Object { $_.Status -eq 'Failed' }).Count) { 'Error' } elseif ($bad.Count) { 'Warning' } else { 'Good' })
}

function Start-Queue([switch]$Preview) {
    $script:results = @()
    foreach ($row in $grid.Rows) { $row.Cells['state'].Value = '' }
    $script:queue = @(Get-MigrationCall -Preview:$Preview)
    # The console way offers the same OU the next time
    $ou = $ouBox.Text.Trim()
    if ($ou -and (Get-Task) -eq 'Copy' -and -not $Preview) { try { Set-Content -LiteralPath (Join-Path $script:root 'PFMig.OU.config') -Value $ou -Encoding UTF8 -ErrorAction Stop } catch { Add-Log (Get-ToolText "Die OU konnte nicht gespeichert werden: $($_.Exception.Message)`r`n" "The OU could not be saved: $($_.Exception.Message)`r`n") } }
    Start-Run
}

function Stop-Activity {
    if ($script:run) {
        if ($script:run.Call['WhatIf']) {
            # A preview only reads and can be ended at any time
            try { $script:run.Process.Kill() } catch { Write-Verbose $_.Exception.Message }
            $script:run.Stopping = $true
        } else {
            try { [void](New-Item -ItemType File -Path $script:run.StopFile -Force -ErrorAction Stop); $script:run.Stopping = $true }
            catch { Show-Message (Get-ToolText "Der Lauf kann nicht zum Stoppen aufgefordert werden: $($_.Exception.Message)" "The run cannot be asked to stop: $($_.Exception.Message)") 'Error' }
        }
        if ($script:run.Stopping) { Set-Status (Get-ToolText 'Stoppe nach dem aktuellen Element oder Ordner ...' 'Stopping after the current item or folder ...') 'Warning' }
    } elseif ($script:work) {
        $script:work.Cancelled = $true
        [void]$script:work.Shell.BeginStop($null, $null)
        Set-Status (Get-ToolText 'Breche die Abfrage ab ...' 'Cancelling the query ...')
    }
    Update-Window
}
#endregion

#region Plan
function Start-Task {
    [void]$grid.EndEdit()
    $problem = Get-InputProblem
    if ($problem) { Set-Status $problem 'Warning'; Show-Message $problem; return }
    if ((Get-Task) -eq 'Undo') { Show-UndoPlan; return }
    $rows = @(Get-MigrationCall | ForEach-Object { @{ Path = $_['PublicFolderPath']; Mailbox = $_['TargetMailboxName'] } })
    Start-Work -Status $(if ((Get-Task) -eq 'Preview') { 'Checking mailboxes and EWS ...' } else { 'Reading number and size of the items for the plan ...' }) -Data @{
        Rows = $rows; Url = $urlBox.Text.Trim(); Skip = $skipCheck.Checked; Limit = [long]$sizeBox.Value * 1MB; Sizes = (Get-Task) -ne 'Preview'; Key = Get-EwsKey
    } -Body {
        param($d)
        $admin = Get-AdminMailboxSmtp -Identity "$env:USERDOMAIN\$env:USERNAME"
        Load-EWSManagedAPI
        $url = Find-EwsUrl -MailboxSmtp $admin -Url $d.Url -SkipCertificateCheck:$d.Skip
        $sources = foreach ($row in $d.Rows) {
            $mailbox = Get-Mailbox -Identity $row.Mailbox -ErrorAction SilentlyContinue
            $size = $null
            if ($d.Sizes) {
                $folders = @(Get-PublicFolder $row.Path -Recurse -ResultSize Unlimited -ErrorAction Stop | Where-Object { $_.ParentPath })
                $size = Get-MigrationSize -Folders $folders -AdminMailboxSmtp $admin -Url $url -SkipCertificateCheck:$d.Skip -MaxItemSize $d.Limit -Mailbox $mailbox
            }
            @{ Path = $row.Path; Mailbox = $row.Mailbox; Exists = [bool]$mailbox; Size = $size }
        }
        @{ Url = $url; Key = $d.Key; Sources = @($sources) }
    } -Done { param($r) Show-MigrationPlan $r }
}

function Get-MailFolder([string]$Path) { @($script:folders.Values | Where-Object { $_.MailEnabled -and ($_.Path -eq $Path -or $_.Path.StartsWith("$Path\", 'OrdinalIgnoreCase')) } | ForEach-Object { $_.Path } | Sort-Object) }

function Show-MigrationPlan($Answer) {
    $script:foundUrl = $Answer.Url; $script:foundFor = $Answer.Key
    $ewsResult.Text = Get-ToolText "nutzt $($Answer.Url)" "uses $($Answer.Url)"; $ewsResult.ForeColor = 'DarkGreen'
    $task = Get-Task
    foreach ($source in $Answer.Sources) {
        foreach ($row in $grid.Rows) { if ("$($row.Cells['source'].Value)" -eq $source.Path) { $row.Cells['state'].Value = $(if ($source.Exists) { Get-ToolText 'Postfach vorhanden' 'mailbox exists' } else { Get-ToolText 'neues Postfach' 'new mailbox' }) } }
    }
    Update-Window
    $new = @($Answer.Sources | Where-Object { -not $_.Exists })
    if ($task -eq 'Switch' -and $new.Count) { $text = Get-ToolText "Das Postfach '$($new[0].Mailbox)' existiert noch nicht. Erst kopieren, dann den Mailfluss umschalten." "The mailbox '$($new[0].Mailbox)' does not exist yet. Copy first, then switch the mail flow."; Set-Status $text 'Warning'; Show-Message $text; return }
    if ($task -eq 'Copy' -and $new.Count -and -not $ouBox.Text.Trim()) { $text = Get-ToolText "Das Postfach '$($new[0].Mailbox)' ist neu. Die OU wählen, in der es angelegt wird." "The mailbox '$($new[0].Mailbox)' is new. Select the OU in which it is created."; Set-Status $text 'Warning'; Show-Message $text; [void]$ouBox.Focus(); return }
    if ($task -eq 'Preview') { Start-Queue; return }

    $lines = foreach ($source in $Answer.Sources) {
        "$($source.Path)  ->  $($source.Mailbox)  ($(if ($source.Exists) { Get-ToolText 'vorhanden, Ordner werden ergänzt' 'exists, folders are added' } else { Get-ToolText 'neues freigegebenes Postfach' 'new shared mailbox' }))"
        if (@($Answer.Sources | Where-Object { $_.Mailbox -eq $source.Mailbox }).Count -gt 1) { Get-ToolText '    ACHTUNG      : ein anderer Ordner geht in dasselbe Postfach' '    ATTENTION    : another folder goes to the same mailbox' }
        Get-ToolText "    Ordner       : $($source.Size.Folders)" "    Folders      : $($source.Size.Folders)"
        Format-MigrationSize $source.Size | ForEach-Object { "    $_" }
        $mail = @(Get-MailFolder $source.Path)
        if ($task -eq 'Switch') {
            Get-ToolText "    Mailfluss    : $($mail.Count) mailaktive(r) Ordner werden deaktiviert, ihre Adressen wandern ins Postfach" "    Mail flow    : $($mail.Count) mail-enabled folder(s) are disabled, their addresses move to the mailbox"
            $mail | ForEach-Object { "                   $_" }
        } elseif ($mail.Count) { Get-ToolText "    Mailfluss    : nicht geändert, $($mail.Count) mailaktive(r) Ordner empfangen weiter" "    Mail flow    : not changed, $($mail.Count) mail-enabled folder(s) keep receiving" }
        ''
    }
    if ($new.Count) { $lines += Get-ToolText "Neue Postfächer in: $($ouBox.Text.Trim())" "New mailboxes in: $($ouBox.Text.Trim())" }
    $lines += Get-ToolText "Rechte           : $($rightsBox.Text)" "Permissions     : $($rightsBox.Text)"
    if ($task -eq 'Switch') { $lines += Get-ToolText 'Neue Elemente werden zuerst kopiert. Die Adressen werden in eine Datei gespeichert, damit lässt sich das Umschalten rückgängig machen.' 'New items are copied first. The addresses are saved to a file, with it the switch can be undone.' }
    $lines += @('', (Get-ToolText 'Befehl:' 'Command:')) + @(Get-MigrationCall | ForEach-Object { Format-MigrationCall $_ })
    $answerText = Show-Plan -Text ($lines -join "`n") -StartText $(if ($task -eq 'Switch') { Get-ToolText 'Mailfluss umschalten' 'Switch mail flow' } else { Get-ToolText 'Kopieren starten' 'Start copying' }) -TypeName $(if ($task -eq 'Switch') { $Answer.Sources[0].Mailbox })
    Invoke-PlanAnswer $answerText
}

function Show-UndoPlan {
    $file = $undoFile.Text.Trim()
    $rows = @(Import-Csv -LiteralPath $file | Where-Object { $_.FolderPath -and $_.Address })
    $lines = @((Get-ToolText "Mailadressen gehen an $(@($rows | Group-Object FolderPath).Count) öffentliche(n) Ordner zurück:" "Mail addresses go back to $(@($rows | Group-Object FolderPath).Count) public folder(s):"), '')
    foreach ($group in ($rows | Group-Object FolderPath)) { $lines += "$($group.Name)"; $lines += $group.Group | ForEach-Object { "    $($_.Address)" } }
    $lines += @('', (Get-ToolText 'Die Ordner werden wieder mailaktiv und die Adressen aus dem Postfach übernommen.' 'The folders are mail-enabled again and the addresses are taken from the mailbox.'), (Get-ToolText 'Mail, die im Postfach angekommen ist, bleibt dort. Send-As-Rechte werden nicht wiederhergestellt.' 'Mail that arrived in the mailbox stays there. Send-As rights are not restored.'), '', (Get-ToolText 'Befehl:' 'Command:'))
    $lines += @(Get-MigrationCall | ForEach-Object { Format-MigrationCall $_ })
    Invoke-PlanAnswer (Show-Plan -Text ($lines -join "`n") -StartText (Get-ToolText 'Umschalten rückgängig' 'Undo the switch'))
}

function Invoke-PlanAnswer([string]$Answer) {
    if ($Answer -eq 'Yes') { Start-Queue }
    elseif ($Answer -eq 'Retry') { Start-Queue -Preview }
    else { Set-Status (Get-ToolText 'Abgebrochen, es wurde nichts geändert.' 'Cancelled, nothing was changed.') }
}

function Start-EwsCheck {
    $ewsResult.Text = Get-ToolText 'prüfe ...' 'checking ...'; $ewsResult.ForeColor = 'ControlText'
    Start-Work -Status (Get-ToolText 'Prüfe EWS ...' 'Checking EWS ...') -Data @{ Url = $urlBox.Text.Trim(); Skip = $skipCheck.Checked; Key = Get-EwsKey } -Body {
        param($d)
        $admin = Get-AdminMailboxSmtp -Identity "$env:USERDOMAIN\$env:USERNAME"
        Load-EWSManagedAPI
        @{ Url = (Find-EwsUrl -MailboxSmtp $admin -Url $d.Url -SkipCertificateCheck:$d.Skip); Key = $d.Key }
    } -Done {
        param($r)
        $script:foundUrl = $r.Url; $script:foundFor = $r.Key
        $ewsResult.Text = Get-ToolText "antwortet: $($r.Url)" "answers: $($r.Url)"; $ewsResult.ForeColor = 'DarkGreen'
        Set-Status (Get-ToolText "EWS antwortet unter $($r.Url)." "EWS answers at $($r.Url).") 'Good'
        Update-Window
    } -Failed {
        param($m)
        $ewsResult.Text = Get-ToolText 'keine Antwort' 'no answer'; $ewsResult.ForeColor = 'Firebrick'
        Set-Status $m 'Error'
    }
}
#endregion

#region Window
$form = New-Object System.Windows.Forms.Form -Property @{ Text = "$script:title  -  $script:BlogUrl"; ClientSize = '1100,800'; MinimumSize = '900,680'; StartPosition = 'CenterScreen'; Font = (New-Object System.Drawing.Font('Segoe UI', 9)) }
$fixedFont = New-Object System.Drawing.Font('Consolas', 9)
$tips = New-Object System.Windows.Forms.ToolTip -Property @{ AutoPopDelay = 20000 }

$taskGroup = New-Object System.Windows.Forms.GroupBox -Property @{ Text = (Get-ToolText 'Was möchtest du tun?' 'What do you want to do?'); Location = '12,8'; Size = '1076,52'; Anchor = 'Top,Left,Right' }
$taskButtons = @()
$left = 12
foreach ($item in @(
        @((Get-ToolText 'Kopierlauf als Vorschau' 'Preview a copy run'), (Get-ToolText 'Zeigt, was ein Kopierlauf täte. Es wird nichts geändert.' 'Shows what a copy run would do. Nothing is changed.')),
        @((Get-ToolText 'Kopieren' 'Copy'), (Get-ToolText 'Legt bei Bedarf das Postfach an und kopiert Ordner, Elemente und Rechte. Für neue Elemente wiederholen.' 'Creates the mailbox if needed and copies folders, items and permissions. Repeat it for new items.')),
        @((Get-ToolText 'Mailfluss umschalten' 'Switch mail flow'), (Get-ToolText 'Deaktiviert die Ordner mailseitig und verschiebt ihre Adressen ins Postfach.' 'Mail-disables the folders and moves their addresses to the mailbox.')),
        @((Get-ToolText 'Umschalten rückgängig' 'Undo a switch'), (Get-ToolText 'Gibt den Ordnern ihre Adressen zurück, aus der beim Umschalten geschriebenen Datei.' 'Gives the folders their addresses back, from the file written during the switch.')))) {
    $button = New-Object System.Windows.Forms.RadioButton -Property @{ Text = $item[0]; AutoSize = $true; Location = "$left,22" }
    $tips.SetToolTip($button, $item[1])
    $taskGroup.Controls.Add($button)
    $left += $button.PreferredSize.Width + 26
    $taskButtons += $button
}
$taskButtons[0].Checked = $true

$split = New-Object System.Windows.Forms.SplitContainer -Property @{ Location = '12,68'; Size = '1076,382'; Anchor = 'Top,Left,Right' }
$split.SplitterDistance = 380
$treeLabel = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Quellordner (Unterordner sind eingeschlossen)' 'Source folders (subfolders are included)'); AutoSize = $true; Location = '0,4' }
$reloadButton = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Neu laden' 'Reload'); Size = '75,25'; Location = '305,0'; Anchor = 'Top,Right' }
$tree = New-Object System.Windows.Forms.TreeView -Property @{ CheckBoxes = $true; HideSelection = $false; PathSeparator = '\'; Location = '0,30'; Size = '380,352'; Anchor = 'Top,Bottom,Left,Right' }
$split.Panel1.Controls.AddRange(@($treeLabel, $reloadButton, $tree))

$gridLabel = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Zielpostfächer (der Name kann geändert werden)' 'Target mailboxes (the name can be changed)'); AutoSize = $true; Location = '4,4' }
$grid = New-Object System.Windows.Forms.DataGridView -Property @{ Location = '4,30'; Size = '688,152'; Anchor = 'Top,Bottom,Left,Right'; AllowUserToAddRows = $false; AllowUserToDeleteRows = $false; AllowUserToResizeRows = $false; RowHeadersVisible = $false; AutoSizeColumnsMode = 'Fill'; BackgroundColor = 'Window'; SelectionMode = 'CellSelect'; EditMode = 'EditOnEnter'; ColumnHeadersHeightSizeMode = 'DisableResizing' }
foreach ($c in @(@('source', (Get-ToolText 'Quellordner' 'Source folder'), 45, $true), @('mailbox', (Get-ToolText 'Zielpostfach' 'Target mailbox'), 35, $false), @('state', (Get-ToolText 'Status' 'State'), 20, $true))) {
    $column = New-Object System.Windows.Forms.DataGridViewTextBoxColumn -Property @{ Name = $c[0]; HeaderText = $c[1]; FillWeight = $c[2]; ReadOnly = $c[3]; SortMode = 'NotSortable' }
    [void]$grid.Columns.Add($column)
}
function New-Label([string]$Text, [int]$Top) { New-Object System.Windows.Forms.Label -Property @{ Text = $Text; AutoSize = $true; Location = "4,$($Top + 3)"; Anchor = 'Bottom,Left' } }
$ouBox = New-Object System.Windows.Forms.ComboBox -Property @{ Location = '150,192'; Size = '542,23'; Anchor = 'Bottom,Left,Right'; AutoCompleteMode = 'SuggestAppend'; AutoCompleteSource = 'ListItems' }
$tips.SetToolTip($ouBox, (Get-ToolText 'OU, in der ein neues freigegebenes Postfach angelegt wird. Für ein vorhandenes Postfach nicht verwendet.' 'OU in which a new shared mailbox is created. Not used for a mailbox that exists.'))
$urlBox = New-Object System.Windows.Forms.TextBox -Property @{ Location = '150,224'; Size = '444,23'; Anchor = 'Bottom,Left,Right' }
$tips.SetToolTip($urlBox, (Get-ToolText "Leer: automatisch gefunden (zuerst dieser Server, dann die in Exchange hinterlegten internen Adressen).`nBeispiel: https://ex01.contoso.com/EWS/Exchange.asmx" "Empty: found automatically (this server first, then the internal addresses set in Exchange).`nExample: https://ex01.contoso.com/EWS/Exchange.asmx"))
$checkButton = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Prüfen' 'Check'); Size = '90,25'; Location = '602,223'; Anchor = 'Bottom,Right' }
$ewsResult = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'leer = automatisch gefunden' 'empty = found automatically'); AutoEllipsis = $true; Size = '542,18'; Location = '150,250'; Anchor = 'Bottom,Left,Right'; UseMnemonic = $false }
$skipCheck = New-Object System.Windows.Forms.CheckBox -Property @{ Text = (Get-ToolText 'Ein ungültiges Zertifikat des Exchange-Servers annehmen' 'Accept an invalid certificate of the Exchange server'); AutoSize = $true; Location = '150,270'; Anchor = 'Bottom,Left' }
$sizeBox = New-Object System.Windows.Forms.NumericUpDown -Property @{ Minimum = 1; Maximum = 2047; Value = $script:defaultMB; Location = '150,300'; Size = '70,23'; Anchor = 'Bottom,Left' }
$sizeHint = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'MB. Sie werden im Bericht aufgeführt.' 'MB. They are listed in the report.'); AutoSize = $true; Location = '226,303'; Anchor = 'Bottom,Left' }
$rightsBox = New-Object System.Windows.Forms.ComboBox -Property @{ DropDownStyle = 'DropDownList'; Location = '150,332'; Size = '542,23'; Anchor = 'Bottom,Left,Right' }
[void]$rightsBox.Items.AddRange(@((Get-ToolText 'Vollzugriff für Benutzer mit Schreibrecht auf jedem Ordner, andere je Ordner' 'Full access for users with write rights on every folder, others per folder'), (Get-ToolText 'Je Ordner für alle' 'Per folder for everyone'), (Get-ToolText 'Rechte nicht übertragen' 'Do not transfer permissions')))
$rightsBox.SelectedIndex = 0
$split.Panel2.Controls.AddRange(@($gridLabel, $grid, (New-Label (Get-ToolText 'OU für neue Postfächer' 'OU for new mailboxes') 192), $ouBox, (New-Label (Get-ToolText 'EWS-Adresse' 'EWS address') 224), $urlBox, $checkButton, $ewsResult, $skipCheck, (New-Label (Get-ToolText 'Elemente überspringen über' 'Skip items over') 300), $sizeBox, $sizeHint, (New-Label (Get-ToolText 'Rechte' 'Permissions') 332), $rightsBox))

$undoPanel = New-Object System.Windows.Forms.Panel -Property @{ Location = '12,68'; Size = '1076,382'; Anchor = 'Top,Left,Right'; Visible = $false }
$undoText = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Beim Umschalten des Mailflusses werden die Adressen der Ordner in PFMig_<Datum>_addresses.csv im Ordner der Skripte gespeichert. Die Datei des rückgängig zu machenden Umschaltens wählen.' 'When the mail flow is switched, the addresses of the folders are saved to PFMig_<date>_addresses.csv in the folder of the scripts. Select the file of the switch to undo.'); Location = '0,8'; Size = '1060,34'; Anchor = 'Top,Left,Right' }
$undoFileLabel = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Adressdatei' 'Address file'); AutoSize = $true; Location = '0,55' }
$undoFile = New-Object System.Windows.Forms.TextBox -Property @{ Location = '160,52'; Size = '790,23'; Anchor = 'Top,Left,Right' }
$browseButton = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Durchsuchen ...' 'Browse ...'); Size = '110,25'; Location = '958,51'; Anchor = 'Top,Right' }
$undoMailboxLabel = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Postfach (optional)' 'Mailbox (optional)'); AutoSize = $true; Location = '0,87' }
$undoMailbox = New-Object System.Windows.Forms.TextBox -Property @{ Location = '160,84'; Size = '330,23' }
$undoMailboxHint = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'nur nötig für Dateien, die das Postfach nicht nennen (Version 1.1.0)' 'only needed for files that do not name the mailbox (version 1.1.0)'); AutoSize = $true; Location = '498,87' }
$undoPanel.Controls.AddRange(@($undoText, $undoFileLabel, $undoFile, $browseButton, $undoMailboxLabel, $undoMailbox, $undoMailboxHint))

$commandLabel = New-Object System.Windows.Forms.Label -Property @{ Text = (Get-ToolText 'Befehl' 'Command'); AutoSize = $true; Location = '12,460' }
$commandBox = New-Object System.Windows.Forms.TextBox -Property @{ Multiline = $true; ReadOnly = $true; ScrollBars = 'Both'; WordWrap = $false; Font = $fixedFont; TabStop = $false; Location = '92,458'; Size = '904,52'; Anchor = 'Top,Left,Right' }
$copyButton = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'In die Zwischenablage' 'To clipboard'); Size = '84,27'; Location = '1004,458'; Anchor = 'Top,Right' }
$tips.SetToolTip($copyButton, (Get-ToolText 'Kopiert den Befehl in die Zwischenablage' 'Copies the command to the clipboard'))
$startButton = New-Object System.Windows.Forms.Button -Property @{ Size = '180,32'; Location = '12,520' }
$stopButton = New-Object System.Windows.Forms.Button -Property @{ Size = '110,32'; Location = '200,520' }
$tips.SetToolTip($stopButton, (Get-ToolText 'Ein Lauf endet nach dem aktuellen Element. Der nächste Lauf setzt dort fort.' 'A run ends after the current item. The next run continues there.'))
$reportButton = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Berichte öffnen' 'Open reports'); Size = '110,32'; Location = '318,520' }
$tips.SetToolTip($reportButton, (Get-ToolText 'Öffnet den Ordner mit Protokollen und CSV-Berichten (PFMig_<Datum>_...)' 'Opens the folder with logs and CSV reports (PFMig_<date>_...)'))
$progress = New-Object System.Windows.Forms.ProgressBar -Property @{ Style = 'Marquee'; Location = '440,529'; Size = '648,14'; Anchor = 'Top,Left,Right'; Visible = $false }
$statusLabel = New-Object System.Windows.Forms.Label -Property @{ Location = '12,560'; Size = '1076,34'; Anchor = 'Top,Left,Right'; BorderStyle = 'FixedSingle'; TextAlign = 'MiddleLeft'; Padding = '4,0,4,0'; UseMnemonic = $false; AutoEllipsis = $true }
$logBox = New-Object System.Windows.Forms.TextBox -Property @{ Multiline = $true; ReadOnly = $true; ScrollBars = 'Both'; WordWrap = $false; MaxLength = 0; Font = $fixedFont; Location = '12,602'; Size = '1076,186'; Anchor = 'Top,Bottom,Left,Right'; BackColor = 'Window' }
$form.Controls.AddRange(@($taskGroup, $split, $undoPanel, $commandLabel, $commandBox, $copyButton, $startButton, $stopButton, $reportButton, $progress, $statusLabel, $logBox))

foreach ($button in $taskButtons) { $button.Add_CheckedChanged({ if ($this.Checked) { Set-Status $tips.GetToolTip($this); Update-Window } }) }
$tree.Add_BeforeCheck({
    # A folder below a checked one is migrated with it and cannot be chosen a second time
    for ($node = $_.Node.Parent; $node -and -not $_.Node.Checked; $node = $node.Parent) {
        if ($node.Checked) { $_.Cancel = $true; Set-Status (Get-ToolText "$($_.Node.Name) ist in $($node.Name) enthalten." "$($_.Node.Name) is included in $($node.Name)."); return }
    }
})
$tree.Add_AfterCheck({
    if ($script:updating) { return }
    if ($_.Node.Checked) {
        $script:updating = $true
        $stack = New-Object System.Collections.Stack
        foreach ($child in $_.Node.Nodes) { $stack.Push($child) }
        while ($stack.Count) { $node = $stack.Pop(); if ($node.Checked) { $node.Checked = $false }; foreach ($child in $node.Nodes) { $stack.Push($child) } }
        $script:updating = $false
    }
    Update-Selection
})
$grid.Add_CellValueChanged({ if ($_.RowIndex -ge 0 -and $_.ColumnIndex -eq 1 -and -not $script:updating) { $grid.Rows[$_.RowIndex].Cells['state'].Value = ''; Update-Window } })
foreach ($box in $ouBox, $urlBox, $undoFile, $undoMailbox) { $box.Add_TextChanged({ Update-Window }) }
$urlBox.Add_TextChanged({ $ewsResult.Text = if ($urlBox.Text.Trim()) { Get-ToolText 'nicht geprüft' 'not checked' } else { Get-ToolText 'leer = automatisch gefunden' 'empty = found automatically' }; $ewsResult.ForeColor = 'ControlText' })
$skipCheck.Add_CheckedChanged({ Update-Window })
$sizeBox.Add_ValueChanged({ Update-Window })
$rightsBox.Add_SelectedIndexChanged({ Update-Window })
$reloadButton.Add_Click({ Import-Folder })
$checkButton.Add_Click({ Start-EwsCheck })
$startButton.Add_Click({ Start-Task })
$stopButton.Add_Click({ Stop-Activity })
$copyButton.Add_Click({ try { [System.Windows.Forms.Clipboard]::SetText($commandBox.Text); Set-Status (Get-ToolText 'Der Befehl ist in der Zwischenablage.' 'The command is on the clipboard.') } catch { Set-Status (Get-ToolText "Die Zwischenablage ist nicht verfügbar: $($_.Exception.Message)" "The clipboard is not available: $($_.Exception.Message)") 'Error' } })
$reportButton.Add_Click({ Invoke-Item -LiteralPath $script:root })
$browseButton.Add_Click({
    $pick = New-Object System.Windows.Forms.OpenFileDialog -Property @{ Filter = (Get-ToolText 'Adressdateien|PFMig_*_addresses.csv|CSV-Dateien|*.csv' 'Address files|PFMig_*_addresses.csv|CSV files|*.csv'); InitialDirectory = $script:root }
    if ($pick.ShowDialog($form) -eq 'OK') { $undoFile.Text = $pick.FileName }
    $pick.Dispose()
})

$timer = New-Object System.Windows.Forms.Timer -Property @{ Interval = 200 }
$timer.Add_Tick({
    # A dialog opened from here keeps the timer running; the next tick must not start a second step
    $timer.Stop()
    try {
        if ($script:work -and $script:work.Async.IsCompleted) { Complete-Work }
        elseif ($script:run -and (Receive-Output)) { Complete-Run }
    } catch { Set-Status (Get-ToolText "Interner Fehler: $($_.Exception.Message)" "Internal error: $($_.Exception.Message)") 'Error' }
    finally { $timer.Start() }
})
$form.Add_FormClosing({
    if ($script:run) { $_.Cancel = $true; Show-Message (Get-ToolText 'Ein Lauf ist noch aktiv. Stoppe ihn zuerst und warte, bis er beendet ist.' 'A run is still active. Stop it first and wait until it has ended.') 'Warning' }
    elseif ($script:work) { $script:work.Cancelled = $true; [void]$script:work.Shell.BeginStop($null, $null) }
})

$savedOu = Join-Path $script:root 'PFMig.OU.config'
if (Test-Path -LiteralPath $savedOu) { $ouBox.Text = "$(Get-Content -LiteralPath $savedOu -Raw)".Trim() }
$newest = Get-ChildItem -LiteralPath $script:root -Filter 'PFMig_*_addresses.csv' | Sort-Object Name -Descending | Select-Object -First 1
if ($newest) { $undoFile.Text = $newest.FullName }

$form.Add_Shown({ $timer.Start(); Import-Folder })
Update-Window
#endregion

# The runs share this console and set it to UTF-8
$consoleEncoding = try { [Console]::OutputEncoding } catch { $null }
[void]$form.ShowDialog()
if ($consoleEncoding) { try { [Console]::OutputEncoding = $consoleEncoding } catch { Write-Verbose $_.Exception.Message } }
$timer.Dispose()
$script:runspace.Dispose()
$form.Dispose()
