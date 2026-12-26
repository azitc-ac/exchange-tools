<#
.SYNOPSIS
    Shows the transport queues and messages of Exchange servers in a window and manages them.

.DESCRIPTION
    Replacement for the Queue Viewer of the Exchange Toolbox. Needs the Exchange Management Shell on
    this computer; it is loaded automatically.

.EXAMPLE
    & '.\Exchange Queue Viewer replacement.ps1'
#>

# Voraussetzungen. Vor dem ersten Get-Queue/Get-Message wird geprüft, ob die
# Exchange-Verwaltungsshell geladen ist - sonst bräche das Skript außerhalb der EMS
# mit "Get-Queue wird nicht erkannt" ab. Der Block zwischen den Markern stammt
# aus build/Prolog.OnPrem.ps1 und wird von build/Sync-Prolog.ps1 gepflegt.
# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.3.0'

$script:RequiredCmdlets = @('Get-Queue', 'Get-Message')
$script:ToolIsGui       = $true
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

# Blog-Adresse für die Titelzeile des Hauptfensters.
$script:BlogUrl = 'https://blog.zarenko.net'

# ===========================
# EML-Export
# ===========================
function Invoke-QueueCommand {
    # Führt ein Exchange-Cmdlet hier aus oder in der übergebenen Exchange-Sitzung.
    # Der Exchange-Endpunkt lässt keine Skriptblöcke mit Variablen zu, einzelne Befehle mit
    # Parametern schon - deshalb AddCommand statt Invoke-Command.
    param([string]$Name, [hashtable]$Parameter, $Session)
    if (-not $Session) { return (& $Name @Parameter -ErrorAction Stop) }
    $ps = [PowerShell]::Create()
    try {
        $ps.Runspace = $Session.Runspace
        [void]$ps.AddCommand($Name)
        foreach ($k in $Parameter.Keys) { [void]$ps.AddParameter($k, $Parameter[$k]) }
        $ergebnis = $ps.Invoke()
        if ($ps.Streams.Error.Count) { throw $ps.Streams.Error[0].Exception.Message }
        return $ergebnis
    } finally { $ps.Dispose() }
}

function Export-QueueMessage {
    <#
      Schreibt eine Nachricht aus der Warteschlange als EML-Datei auf diesen Rechner. Liegt sie auf
      einem anderen Server, läuft der Export dort über die Exchange-Remote-PowerShell; auf dem
      Server entsteht keine Datei.
      Exportieren lassen sich nur angehaltene Nachrichten. War die Nachricht vorher schon
      angehalten, bleibt sie es - sonst würde der Export eine zurückgehaltene Mail zustellen.
      Rückgabe: leer oder ein Hinweis, falls das Fortsetzen danach scheiterte.
    #>
    param([Parameter(Mandatory)][string]$Identity, [Parameter(Mandatory)][string]$Path)
    $server  = $Identity.Split('\')[0]
    $session = $null
    $selbstAngehalten = $false
    $hinweis = ''
    $fehler  = ''
    try {
        if ($server -ine $env:COMPUTERNAME) {
            $session = New-PSSession -ConfigurationName Microsoft.Exchange -ConnectionUri "http://$server/PowerShell/" `
                                     -Authentication Kerberos -ErrorAction Stop `
                                     -SessionOption (New-PSSessionOption -OpenTimeout 15000 -OperationTimeout 60000)
        }
        $msg = @(Invoke-QueueCommand 'Get-Message' @{ Identity = $Identity } $session)
        if ($msg.Count -ne 1) { throw (Get-ToolText "Nachricht nicht gefunden (sie wurde möglicherweise schon zugestellt): $Identity" "Message not found (it may have been delivered already): $Identity") }
        if ("$($msg[0].Status)" -notin 'Suspended', 'PendingSuspend') {
            [void](Invoke-QueueCommand 'Suspend-Message' @{ Identity = $Identity; Confirm = $false } $session)
            $selbstAngehalten = $true
        }
        $puffer = New-Object System.IO.MemoryStream
        foreach ($teil in @(Invoke-QueueCommand 'Export-Message' @{ Identity = $Identity } $session)) {
            $bytes = [byte[]]$teil.FileData
            if ($bytes) { $puffer.Write($bytes, 0, $bytes.Length) }
        }
        if (-not $puffer.Length) { throw (Get-ToolText 'Export-Message hat keine Daten geliefert.' 'Export-Message returned no data.') }
        [System.IO.File]::WriteAllBytes($Path, $puffer.ToArray())
    } catch { $fehler = $_.Exception.Message }
    finally {
        if ($selbstAngehalten) {
            try { [void](Invoke-QueueCommand 'Resume-Message' @{ Identity = $Identity; Confirm = $false } $session) }
            catch { $hinweis = Get-ToolText "Die Nachricht ist noch angehalten, das Fortsetzen ist gescheitert: $($_.Exception.Message)" "The message is still suspended, resuming it failed: $($_.Exception.Message)" }
        }
        if ($session) { Remove-PSSession $session }
    }
    if ($fehler) { throw (@($fehler, $hinweis) -ne '' -join "`n") }
    return $hinweis
}

# ===========================
# Dialog: Delete All Messages
# ===========================
function New-DeleteAllDialog {
    # Eigener Dialog, damit Löschen und NDR getrennte Entscheidungen sind.
    # Gelöscht wird nur nach Klick auf "Delete"; das Ergebnis steht dann in Tag, sonst $null.
    param([string[]]$Queue, $Count)
    $win = New-Object Windows.Window
    $win.Title = Get-ToolText 'Alle Nachrichten löschen' 'Delete All Messages'
    $win.SizeToContent = 'WidthAndHeight'; $win.MinWidth = 420; $win.MaxWidth = 640
    $win.ResizeMode = 'NoResize'; $win.ShowInTaskbar = $false
    $win.WindowStartupLocation = 'CenterOwner'

    $panel = New-Object Windows.Controls.StackPanel
    $panel.Margin = '16'
    $frage = New-Object Windows.Controls.TextBlock
    $ziel = if ($Queue.Count -eq 1) { Get-ToolText 'dieser Warteschlange' 'this queue' } else { Get-ToolText "diesen $($Queue.Count) Warteschlangen" "these $($Queue.Count) queues" }
    $frage.Text = Get-ToolText "Alle Nachrichten in $ziel löschen? ($Count beim letzten Aktualisieren)" "Delete all messages in $ziel`? ($Count at the last refresh)"
    $frage.TextWrapping = 'Wrap'
    $name = New-Object Windows.Controls.TextBlock
    # Höchstens zehn Namen, sonst wächst der Dialog über den Bildschirm hinaus.
    $zeilen = @($Queue | Select-Object -First 10)
    if ($Queue.Count -gt 10) { $zeilen += Get-ToolText "... und $($Queue.Count - 10) weitere" "... and $($Queue.Count - 10) more" }
    $name.Text = $zeilen -join "`n"; $name.FontWeight = 'SemiBold'; $name.TextWrapping = 'Wrap'; $name.Margin = '0,8,0,12'
    $ndr = New-Object Windows.Controls.CheckBox
    $ndr.Content = Get-ToolText 'Eine Unzustellbarkeitsbenachrichtigung (NDR) an die Absender senden' 'Send a non-delivery report (NDR) to the senders'; $ndr.IsChecked = $true
    $hinweis = New-Object Windows.Controls.TextBlock
    $hinweis.Text = Get-ToolText 'Gelöschte Nachrichten lassen sich nicht wiederherstellen.' 'Deleted messages cannot be restored.'; $hinweis.Margin = '0,12,0,16'

    $knoepfe = New-Object Windows.Controls.StackPanel
    $knoepfe.Orientation = 'Horizontal'; $knoepfe.HorizontalAlignment = 'Right'
    $loeschen = New-Object Windows.Controls.Button
    $loeschen.Content = Get-ToolText 'Löschen' 'Delete'; $loeschen.MinWidth = 90; $loeschen.Height = 26; $loeschen.Margin = '0,0,8,0'
    $abbrechen = New-Object Windows.Controls.Button
    $abbrechen.Content = Get-ToolText 'Abbrechen' 'Cancel'; $abbrechen.MinWidth = 90; $abbrechen.Height = 26
    $abbrechen.IsCancel = $true; $abbrechen.IsDefault = $true
    $loeschen.Add_Click({ $win.Tag = @{ WithNdr = [bool]$ndr.IsChecked }; $win.Close() }.GetNewClosure())
    $abbrechen.Add_Click({ $win.Close() }.GetNewClosure())

    foreach ($k in $loeschen, $abbrechen) { [void]$knoepfe.Children.Add($k) }
    foreach ($e in $frage, $name, $ndr, $hinweis, $knoepfe) { [void]$panel.Children.Add($e) }
    $win.Content = $panel
    return $win
}

function Show-DeleteAllDialog {
    # Rückgabe: @{ WithNdr = $true/$false } oder $null, wenn nicht gelöscht werden soll.
    param([string[]]$Queue, $Count, $Owner)
    $win = New-DeleteAllDialog -Queue $Queue -Count $Count
    if ($Owner) { $win.Owner = $Owner }
    [void]$win.ShowDialog()
    return $win.Tag
}

# ===========================
# Dialog: Suspend Queue
# ===========================
function New-SuspendQueueDialog {
    # Angehalten wird nur nach Klick auf "Suspend", dann steht $true in Tag. Enter und Esc brechen ab.
    param([string[]]$Queue)
    $win = New-Object Windows.Window
    $win.Title = Get-ToolText 'Warteschlange anhalten' 'Suspend Queue'
    $win.SizeToContent = 'WidthAndHeight'; $win.MinWidth = 420; $win.MaxWidth = 640
    $win.ResizeMode = 'NoResize'; $win.ShowInTaskbar = $false
    $win.WindowStartupLocation = 'CenterOwner'

    $panel = New-Object Windows.Controls.StackPanel
    $panel.Margin = '16'
    $frage = New-Object Windows.Controls.TextBlock
    $frage.Text = if ($Queue.Count -eq 1) { Get-ToolText 'Diese Warteschlange anhalten?' 'Suspend this queue?' } else { Get-ToolText "Diese $($Queue.Count) Warteschlangen anhalten?" "Suspend these $($Queue.Count) queues?" }
    $name = New-Object Windows.Controls.TextBlock
    # Höchstens zehn Namen, sonst wächst der Dialog über den Bildschirm hinaus.
    $zeilen = @($Queue | Select-Object -First 10)
    if ($Queue.Count -gt 10) { $zeilen += Get-ToolText "... und $($Queue.Count - 10) weitere" "... and $($Queue.Count - 10) more" }
    $name.Text = $zeilen -join "`n"; $name.FontWeight = 'SemiBold'; $name.TextWrapping = 'Wrap'; $name.Margin = '0,8,0,12'
    $hinweis = New-Object Windows.Controls.TextBlock
    $hinweis.Text = Get-ToolText 'Nachrichten bleiben in einer angehaltenen Warteschlange und werden erst zugestellt, wenn jemand "Warteschlange fortsetzen" wählt.' 'Messages stay in a suspended queue and are not delivered until someone selects "Resume Queue".'
    $hinweis.TextWrapping = 'Wrap'; $hinweis.Margin = '0,0,0,16'

    $knoepfe = New-Object Windows.Controls.StackPanel
    $knoepfe.Orientation = 'Horizontal'; $knoepfe.HorizontalAlignment = 'Right'
    $anhalten = New-Object Windows.Controls.Button
    $anhalten.Content = Get-ToolText 'Anhalten' 'Suspend'; $anhalten.MinWidth = 90; $anhalten.Height = 26; $anhalten.Margin = '0,0,8,0'
    $abbrechen = New-Object Windows.Controls.Button
    $abbrechen.Content = Get-ToolText 'Abbrechen' 'Cancel'; $abbrechen.MinWidth = 90; $abbrechen.Height = 26
    $abbrechen.IsCancel = $true; $abbrechen.IsDefault = $true
    $anhalten.Add_Click({ $win.Tag = $true; $win.Close() }.GetNewClosure())
    $abbrechen.Add_Click({ $win.Close() }.GetNewClosure())

    foreach ($k in $anhalten, $abbrechen) { [void]$knoepfe.Children.Add($k) }
    foreach ($e in $frage, $name, $hinweis, $knoepfe) { [void]$panel.Children.Add($e) }
    $win.Content = $panel
    return $win
}

function Show-SuspendQueueDialog {
    # Rückgabe: $true nur, wenn angehalten werden soll.
    param([string[]]$Queue, $Owner)
    $win = New-SuspendQueueDialog -Queue $Queue
    if ($Owner) { $win.Owner = $Owner }
    [void]$win.ShowDialog()
    return ($win.Tag -eq $true)
}

function Invoke-ForEachItem {
    # Führt die Aktion je Eintrag aus. Rückgabe: je Fehlschlag eine Zeile mit Eintrag und Grund.
    param([string[]]$Identity, [scriptblock]$Action)
    foreach ($id in $Identity) {
        try { $null = & $Action $id } catch { "$id`: $($_.Exception.Message)" }
    }
}

function Show-ItemError {
    # Meldet Fehlschläge gesammelt in einem Fenster, statt je Eintrag eines zu öffnen.
    param([string]$Verb, [int]$Total, [string[]]$Failed, [string]$Kind)
    if (-not $Failed.Count) { return }
    $zeilen = @($Failed | Select-Object -First 10)
    if ($Failed.Count -gt 10) { $zeilen += Get-ToolText "... und $($Failed.Count - 10) weitere" "... and $($Failed.Count - 10) more" }
    [System.Windows.MessageBox]::Show(
        (Get-ToolText "$Verb`: $($Failed.Count) Fehler bei $Total $Kind.`n`n$($zeilen -join "`n")" "$Verb`: $($Failed.Count) error(s) for $Total $Kind(s).`n`n$($zeilen -join "`n")"),
        (Get-ToolText "$Verb unvollständig" "$Verb incomplete"), 'OK', 'Warning') | Out-Null
}

function Get-DefaultServerIndex {
    # Dieser Server, wenn er in der Liste steht, sonst der erste.
    param([string[]]$Names, [string]$Local = $env:COMPUTERNAME)
    for ($i = 0; $i -lt $Names.Count; $i++) { if ($Names[$i] -eq $Local) { return $i } }
    return 0
}

function Get-RecipientText {
    # Empfängeradressen einer Nachricht als eine Zeile. Ein Eintrag ist ein Objekt mit Address oder
    # ein Text, in dem die Adresse vor dem ersten Semikolon steht.
    param($Recipients)
    @($Recipients | Where-Object { $_ } | ForEach-Object { if ($_.Address) { "$($_.Address)" } else { "$_".Split(';')[0] } }) -join '; '
}

function Update-GridRows {
    # Tauscht die Zeilen aus und behält Sortierung und Auswahl. Das DataGrid verwirft beides,
    # sobald es eine neue Liste bekommt.
    param($Grid, [object[]]$Rows)
    $sortierung = @($Grid.Items.SortDescriptions)
    $richtung = @($Grid.Columns | Where-Object { $null -ne $_.SortDirection } | ForEach-Object { @{ Spalte = $_; Wert = $_.SortDirection } })
    $gewaehlt = @($Grid.SelectedItems | ForEach-Object { "$($_.Identity)" })
    $Grid.ItemsSource = @($Rows)
    foreach ($s in $sortierung) { $Grid.Items.SortDescriptions.Add($s) }
    foreach ($r in $richtung) { $r.Spalte.SortDirection = $r.Wert }
    if ($gewaehlt.Count) {
        foreach ($zeile in @($Grid.Items)) { if ($gewaehlt -contains "$($zeile.Identity)") { [void]$Grid.SelectedItems.Add($zeile) } }
    }
}

function Get-ErrorText {
    # Fehlertexte der markierten Einträge, jeder nur einmal.
    param($Rows)
    @($Rows | ForEach-Object { "$($_.LastError)" } | Where-Object { $_ } | Select-Object -Unique) -join "`r`n"
}

function Get-RowText {
    # Markierte Zeilen in der Reihenfolge der Liste, sichtbare Spalten mit Tabulator getrennt - wie Strg+C.
    param($Grid)
    $spalten = @($Grid.Columns | Where-Object { "$($_.Visibility)" -eq 'Visible' } | Sort-Object DisplayIndex | ForEach-Object { "$($_.Header)" })
    @(foreach ($zeile in $Grid.Items) {
        if ($Grid.SelectedItems.Contains($zeile)) { @($spalten | ForEach-Object { "$($zeile.$_)" -replace '\s*[\r\n]+\s*', ' ' }) -join "`t" }
    }) -join "`r`n"
}

function Copy-Text {
    param([string]$Text)
    if (-not $Text) { return }
    # Ein anderes Programm kann die Zwischenablage kurz sperren.
    try { [System.Windows.Clipboard]::SetDataObject($Text, $true) }
    catch { [System.Windows.MessageBox]::Show((Get-ToolText "Die Zwischenablage wird gerade von einem anderen Programm benutzt. Bitte erneut versuchen.`n$($_.Exception.Message)" "The clipboard is in use by another program. Try again.`n$($_.Exception.Message)"), (Get-ToolText 'Kopieren' 'Copy'), 'OK', 'Warning') | Out-Null }
}

function Set-ErrorColumn {
    # Zeigt den ganzen Fehlertext als Tooltip, sobald die Maus auf der Zelle steht.
    param($Column)
    $stil = New-Object Windows.Style ([Windows.Controls.TextBlock]), $Column.ElementStyle
    $stil.Setters.Add((New-Object Windows.Setter ([Windows.FrameworkElement]::ToolTipProperty), (New-Object Windows.Data.Binding 'LastError')))
    $stil.Setters.Add((New-Object Windows.Setter ([Windows.Controls.TextBlock]::TextTrimmingProperty), ([Windows.TextTrimming]::CharacterEllipsis)))
    $Column.ElementStyle = $stil
}

function Add-CopySupport {
    # Kopierbefehle im Kontextmenü, Tooltips mit Umbruch, und Rechtsklick markiert die Zeile unter der Maus.
    param($Grid)
    $Grid.Resources.Add([Windows.Controls.ToolTip], [Windows.Markup.XamlReader]::Parse('<Style xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" TargetType="ToolTip"><Setter Property="ContentTemplate"><Setter.Value><DataTemplate><TextBlock Text="{Binding}" TextWrapping="Wrap" MaxWidth="700"/></DataTemplate></Setter.Value></Setter></Style>'))
    $menue = $Grid.ContextMenu
    [void]$menue.Items.Add((New-Object Windows.Controls.Separator))
    $fehler = New-Object Windows.Controls.MenuItem; $fehler.Header = (Get-ToolText 'Letzten Fehler kopieren' 'Copy Last Error'); $fehler.Tag = $Grid
    $zeile = New-Object Windows.Controls.MenuItem; $zeile.Header = (Get-ToolText 'Zeile kopieren' 'Copy Row'); $zeile.InputGestureText = 'Ctrl+C'; $zeile.Tag = $Grid
    [void]$menue.Items.Add($fehler); [void]$menue.Items.Add($zeile)
    $fehler.Add_Click({ Copy-Text (Get-ErrorText $this.Tag.SelectedItems) })
    $zeile.Add_Click({ Copy-Text (Get-RowText $this.Tag) })
    $menue.Tag = @{ Grid = $Grid; Fehler = $fehler; Zeile = $zeile }
    $menue.Add_Opened({
        $this.Tag.Fehler.IsEnabled = [bool](Get-ErrorText $this.Tag.Grid.SelectedItems)
        $this.Tag.Zeile.IsEnabled = $this.Tag.Grid.SelectedItems.Count -gt 0
    })
    $Grid.Add_PreviewMouseRightButtonDown({
        $el = $_.OriginalSource -as [Windows.DependencyObject]
        while ($null -ne $el -and $el -isnot [Windows.Controls.DataGridRow]) {
            $el = if ($el -is [Windows.Media.Visual]) { [Windows.Media.VisualTreeHelper]::GetParent($el) } else { $null }
        }
        if ($el -and -not $this.SelectedItems.Contains($el.Item)) { $this.SelectedItem = $el.Item }
    })
}

function Open-QueueViewerDialog {
    param (
        [string]$Title
    )

    Add-Type -AssemblyName PresentationFramework
    Add-Type -AssemblyName PresentationCore

    # ---------- Window ----------
    # Titelzeile: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
    if (-not $Title) { $Title = (Get-ToolText 'Exchange-Warteschlangen' 'Exchange Queue Viewer') + "  -  $script:BlogUrl" }
    $window = New-Object Windows.Window
    $window.Title  = $Title
    $window.Width  = 1100
    $window.Height = 650
    $window.MinWidth  = 800
    $window.MinHeight = 400
    $window.WindowStartupLocation = 'CenterScreen'

    # ---------- Root Grid: Row 0 = Toolbar (Auto), Row 1 = Action Bar (Auto), Row 2 = DataGrid (*), Row 3 = Last error (Auto) ----------
    $root = New-Object Windows.Controls.Grid
    $rowTop = New-Object Windows.Controls.RowDefinition
    $rowTop.Height = [Windows.GridLength]::Auto
    $root.RowDefinitions.Add($rowTop)
    $rowAction = New-Object Windows.Controls.RowDefinition
    $rowAction.Height = [Windows.GridLength]::Auto
    $root.RowDefinitions.Add($rowAction)
    $rowMain = New-Object Windows.Controls.RowDefinition
    $rowMain.Height = New-Object Windows.GridLength(1, [Windows.GridUnitType]::Star)
    $root.RowDefinitions.Add($rowMain)
    $rowError = New-Object Windows.Controls.RowDefinition
    $rowError.Height = [Windows.GridLength]::Auto
    $root.RowDefinitions.Add($rowError)

    # ===========================
    # Toolbar
    # Col: 0=Label | 1=ComboBox(200) | 2=Spacer(12) | 3=Connect | 4=Refresh |
    #      5=Spacer(12) | 6=AutoRefreshChk | 7=IntervalTxt(44) | 8="s" | 9=Status(*)
    # ===========================
    $toolbar = New-Object Windows.Controls.Grid
    $toolbar.Margin = "10,8,10,6"

    foreach ($w in @('Auto', 200, 12, 'Auto', 'Auto', 12, 'Auto', 44, 'Auto', 'Star')) {
        $col = New-Object Windows.Controls.ColumnDefinition
        switch ($w) {
            'Auto' { $col.Width = [Windows.GridLength]::Auto }
            'Star' { $col.Width = New-Object Windows.GridLength(1, [Windows.GridUnitType]::Star) }
            default { $col.Width = New-Object Windows.GridLength($w) }
        }
        $toolbar.ColumnDefinitions.Add($col) | Out-Null
    }

    $lbl = New-Object Windows.Controls.TextBlock
    $lbl.Text = Get-ToolText "Server:" "Server:"
    $lbl.VerticalAlignment = 'Center'
    $lbl.Margin = "0,0,6,0"
    $toolbar.Children.Add($lbl) | Out-Null
    [Windows.Controls.Grid]::SetColumn($lbl, 0)

    $combo = New-Object Windows.Controls.ComboBox
    $combo.IsEditable = $true
    $combo.VerticalAlignment = 'Center'
    $combo.MinHeight = 24
    $combo.MaxDropDownHeight = 300
    $toolbar.Children.Add($combo) | Out-Null
    [Windows.Controls.Grid]::SetColumn($combo, 1)

    $btnConnect = New-Object Windows.Controls.Button
    $btnConnect.Content = Get-ToolText "Verbinden" "Connect"
    $btnConnect.MinWidth = 100; $btnConnect.Height = 26; $btnConnect.Margin = "0,0,8,0"
    $toolbar.Children.Add($btnConnect) | Out-Null
    [Windows.Controls.Grid]::SetColumn($btnConnect, 3)

    $btnRefresh = New-Object Windows.Controls.Button
    $btnRefresh.Content = Get-ToolText "Aktualisieren" "Refresh"
    $btnRefresh.MinWidth = 90; $btnRefresh.Height = 26
    $toolbar.Children.Add($btnRefresh) | Out-Null
    [Windows.Controls.Grid]::SetColumn($btnRefresh, 4)

    $chkAutoRefresh = New-Object Windows.Controls.CheckBox
    $chkAutoRefresh.Content = Get-ToolText "Automatisch aktualisieren" "Auto-Refresh"
    $chkAutoRefresh.VerticalAlignment = 'Center'
    $chkAutoRefresh.Margin = "0,0,4,0"
    $toolbar.Children.Add($chkAutoRefresh) | Out-Null
    [Windows.Controls.Grid]::SetColumn($chkAutoRefresh, 6)

    $txtInterval = New-Object Windows.Controls.TextBox
    $txtInterval.Text = "30"
    $txtInterval.Height = 24
    $txtInterval.VerticalAlignment = 'Center'
    $txtInterval.TextAlignment = 'Center'
    $txtInterval.Margin = "0,0,2,0"
    $toolbar.Children.Add($txtInterval) | Out-Null
    [Windows.Controls.Grid]::SetColumn($txtInterval, 7)

    $lblSec = New-Object Windows.Controls.TextBlock
    $lblSec.Text = "s"
    $lblSec.VerticalAlignment = 'Center'
    $lblSec.Margin = "2,0,0,0"
    $toolbar.Children.Add($lblSec) | Out-Null
    [Windows.Controls.Grid]::SetColumn($lblSec, 8)

    $txtStatus = New-Object Windows.Controls.TextBlock
    $txtStatus.Margin = "12,0,0,0"
    $txtStatus.VerticalAlignment = 'Center'
    $txtStatus.Opacity = 0.8
    $txtStatus.Text = ""
    $txtStatus.TextTrimming = 'CharacterEllipsis'
    $toolbar.Children.Add($txtStatus) | Out-Null
    [Windows.Controls.Grid]::SetColumn($txtStatus, 9)

    # ===========================
    # Queue Action Bar
    # ===========================
    $actionBar = New-Object Windows.Controls.StackPanel
    $actionBar.Orientation = 'Horizontal'
    $actionBar.Margin = "10,0,10,6"

    $btnSuspendQueue = New-Object Windows.Controls.Button
    $btnSuspendQueue.Content = Get-ToolText "Warteschlange anhalten" "Suspend Queue"
    $btnSuspendQueue.MinWidth = 100; $btnSuspendQueue.Height = 26; $btnSuspendQueue.Margin = "0,0,6,0"
    $btnSuspendQueue.IsEnabled = $false
    $actionBar.Children.Add($btnSuspendQueue) | Out-Null

    $btnResumeQueue = New-Object Windows.Controls.Button
    $btnResumeQueue.Content = Get-ToolText "Warteschlange fortsetzen" "Resume Queue"
    $btnResumeQueue.MinWidth = 100; $btnResumeQueue.Height = 26; $btnResumeQueue.Margin = "0,0,6,0"
    $btnResumeQueue.IsEnabled = $false
    $actionBar.Children.Add($btnResumeQueue) | Out-Null

    $btnRetryQueue = New-Object Windows.Controls.Button
    $btnRetryQueue.Content = Get-ToolText "Warteschlange wiederholen" "Retry Queue"
    $btnRetryQueue.MinWidth = 90; $btnRetryQueue.Height = 26; $btnRetryQueue.Margin = "0,0,14,0"
    $btnRetryQueue.IsEnabled = $false
    $actionBar.Children.Add($btnRetryQueue) | Out-Null

    $btnViewMsgs = New-Object Windows.Controls.Button
    $btnViewMsgs.Content = Get-ToolText "Nachrichten anzeigen..." "View Messages..."
    $btnViewMsgs.MinWidth = 110; $btnViewMsgs.Height = 26; $btnViewMsgs.Margin = "0,0,14,0"
    $btnViewMsgs.IsEnabled = $false
    $actionBar.Children.Add($btnViewMsgs) | Out-Null

    $btnDeleteAllMsgs = New-Object Windows.Controls.Button
    $btnDeleteAllMsgs.Content = Get-ToolText "Alle Nachrichten löschen..." "Delete All Messages..."
    $btnDeleteAllMsgs.MinWidth = 140; $btnDeleteAllMsgs.Height = 26
    $btnDeleteAllMsgs.IsEnabled = $false
    $actionBar.Children.Add($btnDeleteAllMsgs) | Out-Null

    # ===========================
    # DataGrid
    # ===========================
    $dataGrid = New-Object Windows.Controls.DataGrid
    $dataGrid.Margin = "10,0,10,10"
    $dataGrid.AutoGenerateColumns = $false
    $dataGrid.CanUserSortColumns  = $true
    $dataGrid.IsReadOnly = $true
    $dataGrid.HeadersVisibility = 'Column'
    $dataGrid.GridLinesVisibility = 'Horizontal'
    $dataGrid.RowHeaderWidth = 0
    $dataGrid.AlternationCount = 2
    $dataGrid.SelectionMode = 'Extended'
    $dataGrid.SelectionUnit = 'FullRow'
    $dataGrid.EnableRowVirtualization = $true
    $dataGrid.EnableColumnVirtualization = $true
    $dataGrid.ColumnWidth = 'SizeToCells'
    $dataGrid.MinColumnWidth = 80
    $dataGrid.ItemsSource = @()

    # ===========================
    # Context Menu
    # ===========================
    $contextMenu = New-Object System.Windows.Controls.ContextMenu

    $miSuspend = New-Object System.Windows.Controls.MenuItem
    $miSuspend.Header = Get-ToolText "Warteschlange anhalten" "Suspend Queue"; $miSuspend.IsEnabled = $false
    $contextMenu.Items.Add($miSuspend) | Out-Null

    $miResume = New-Object System.Windows.Controls.MenuItem
    $miResume.Header = Get-ToolText "Warteschlange fortsetzen" "Resume Queue"; $miResume.IsEnabled = $false
    $contextMenu.Items.Add($miResume) | Out-Null

    $miRetry = New-Object System.Windows.Controls.MenuItem
    $miRetry.Header = Get-ToolText "Warteschlange wiederholen" "Retry Queue"; $miRetry.IsEnabled = $false
    $contextMenu.Items.Add($miRetry) | Out-Null

    $contextMenu.Items.Add((New-Object System.Windows.Controls.Separator)) | Out-Null

    $miView = New-Object System.Windows.Controls.MenuItem
    $miView.Header = Get-ToolText "Nachrichten anzeigen..." "View Messages..."
    $miView.IsEnabled = $false
    $contextMenu.Items.Add($miView) | Out-Null

    $contextMenu.Items.Add((New-Object System.Windows.Controls.Separator)) | Out-Null

    $miDelete = New-Object System.Windows.Controls.MenuItem
    $miDelete.Header = Get-ToolText "Alle Nachrichten löschen..." "Delete All Messages..."; $miDelete.IsEnabled = $false
    $contextMenu.Items.Add($miDelete) | Out-Null

    $dataGrid.ContextMenu = $contextMenu
    Add-CopySupport $dataGrid

    # ===========================
    # Last error of the selected queues, complete and selectable
    # ===========================
    $errorPanel = New-Object Windows.Controls.DockPanel
    $errorPanel.Margin = "10,0,10,10"
    $lblError = New-Object Windows.Controls.TextBlock
    $lblError.Text = Get-ToolText "Letzter Fehler:" "Last error:"
    $lblError.Margin = "0,4,8,0"
    [Windows.Controls.DockPanel]::SetDock($lblError, 'Left')
    [void]$errorPanel.Children.Add($lblError)
    $txtError = New-Object Windows.Controls.TextBox
    $txtError.Name = 'LastErrorBox'
    $txtError.IsReadOnly = $true
    $txtError.TextWrapping = 'Wrap'
    $txtError.VerticalScrollBarVisibility = 'Auto'
    $txtError.Height = 58
    [void]$errorPanel.Children.Add($txtError)

    $dataGrid.Add_SelectionChanged({
        $count  = $dataGrid.SelectedItems.Count
        $any    = $count -gt 0
        $single = $count -eq 1
        $btnSuspendQueue.IsEnabled  = $any
        $btnResumeQueue.IsEnabled   = $any
        $btnRetryQueue.IsEnabled    = $any
        $btnViewMsgs.IsEnabled      = $single
        $btnDeleteAllMsgs.IsEnabled = $any
        $miSuspend.IsEnabled  = $any
        $miResume.IsEnabled   = $any
        $miRetry.IsEnabled    = $any
        $miView.IsEnabled     = $single
        $miDelete.IsEnabled   = $any
        $txtError.Text = Get-ErrorText $dataGrid.SelectedItems
    })

    # ===========================
    # Column helper
    # ===========================
    $createColumns = {
        param($sample)
        # Vorhandene Spalten bleiben stehen, sonst gingen Breite und Sortierung verloren.
        if ($null -eq $sample -or $dataGrid.Columns.Count) { return }
        foreach ($prop in $sample.PSObject.Properties.Name) {
            $col = New-Object Windows.Controls.DataGridTextColumn
            $col.Header  = $prop
            $col.Binding = New-Object Windows.Data.Binding($prop)
            $col.CanUserSort = $true

            if ($prop -eq "Identity") { $col.Visibility = "Collapsed" }

            switch ($prop) {
                'NextHopDomain' { $col.Width = 220 }
                'DeliveryType'  { $col.Width = 140 }
                'Status'        { $col.Width = 110 }
                'MessageCount'  { $col.Width = 100 }
                'NextRetryTime' { $col.Width = 160 }
                'LastError'     { $col.Width = New-Object Windows.Controls.DataGridLength(1, [Windows.Controls.DataGridLengthUnitType]::Star) }
                default         { $col.Width = [Windows.Controls.DataGridLength]::Auto }
            }
            if ($prop -eq 'LastError') { Set-ErrorColumn $col }
            [void]$dataGrid.Columns.Add($col)
        }
    }

    # ===========================
    # Load queues helper
    # ===========================
    $flushUI = { $window.Dispatcher.Invoke([System.Windows.Threading.DispatcherPriority]::Background, [Action]{}) }

    $loadQueues = {
        param([string]$server, [switch]$Quiet)
        $txtStatus.Text = Get-ToolText "Verbindung zu $server..." "Connecting to $server..."
        & $flushUI
        $window.Cursor = [System.Windows.Input.Cursors]::Wait
        try {
            $txtStatus.Text = Get-ToolText "Warteschlangen auf $server werden geladen..." "Loading queues on $server..."
            & $flushUI
            $localFQDN = "$($env:COMPUTERNAME).$((Get-WmiObject Win32_ComputerSystem).Domain)"
            if ($server -and ($server -eq $env:COMPUTERNAME -or $server -eq $localFQDN)) {
                $qs = Get-Queue -ResultSize Unlimited -ErrorAction Stop
            } else {
                $qs = Get-Queue -Server $server -ResultSize Unlimited -ErrorAction Stop
            }

            $txtStatus.Text = Get-ToolText "Daten werden aufbereitet..." "Processing data..."
            & $flushUI
            $data = @($qs | Select-Object Identity, NextHopDomain, DeliveryType, Status, MessageCount, NextRetryTime, @{ n = 'LastError'; e = { if ("$($_.LastError)") { "$($_.LastError)" } } })   # ohne Fehler $null: kein leerer Tooltip

            if ($data.Count -gt 0) { & $createColumns $data[0] }
            Update-GridRows -Grid $dataGrid -Rows $data
            $txtStatus.Text = Get-ToolText "$(Get-Date -Format 'HH:mm:ss')  |  Warteschlangen: $($data.Count)  |  Server: $server" "$(Get-Date -Format 'HH:mm:ss')  |  Queues: $($data.Count)  |  Server: $server"
        }
        catch {
            $grund = $_.Exception.Message
            Update-GridRows -Grid $dataGrid -Rows @()
            $txtStatus.Text = Get-ToolText "$(Get-Date -Format 'HH:mm:ss')  |  Fehler: $grund" "$(Get-Date -Format 'HH:mm:ss')  |  Error: $grund"
            # Die automatische Aktualisierung meldet nur in der Statuszeile, sonst käme je Takt ein Fenster.
            if (-not $Quiet) {
                [System.Windows.MessageBox]::Show(
                    (Get-ToolText "Warteschlangen auf $server ließen sich nicht laden`n$grund" "Failed to load queues on $server`n$grund"),
                    (Get-ToolText 'Fehler beim Laden der Warteschlangen' 'Get-Queue Error'), 'OK', 'Error'
                ) | Out-Null
            }
        }
        finally {
            $window.Cursor = [System.Windows.Input.Cursors]::Arrow
        }
    }

    # ===========================
    # Auto-Refresh Timer
    # ===========================
    $timer = New-Object System.Windows.Threading.DispatcherTimer
    $timer.Interval = [TimeSpan]::FromSeconds(30)
    $timer.Add_Tick({
        $server = if ($combo.SelectedItem) { $combo.SelectedItem } else { $combo.Text }
        if ($server) { & $loadQueues $server -Quiet }
    })

    $chkAutoRefresh.Add_Checked({
        $interval = 30
        if ([int]::TryParse($txtInterval.Text, [ref]$interval) -and $interval -ge 5) {
            $timer.Interval = [TimeSpan]::FromSeconds($interval)
        }
        $timer.Start()
    })
    $chkAutoRefresh.Add_Unchecked({ $timer.Stop() })

    $txtInterval.Add_TextChanged({
        if ($chkAutoRefresh.IsChecked -ne $true) { return }
        $interval = 30
        if ([int]::TryParse($txtInterval.Text, [ref]$interval) -and $interval -ge 5) {
            $timer.Interval = [TimeSpan]::FromSeconds($interval)
        }
    })

    # ===========================
    # Queue Action Handlers (shared by toolbar buttons + context menu)
    # ===========================
    # Runs one action on every given queue, then shows the current state. The caller passes the
    # names: auto-refresh can change the selection while a dialog is open.
    $runOnQueues = {
        param([string]$Verb, [string]$Done, [string[]]$Ids, [scriptblock]$Action)
        if (-not $Ids.Count) { return }
        $errors = @(Invoke-ForEachItem -Identity $Ids -Action $Action)
        $server = if ($combo.SelectedItem) { $combo.SelectedItem } else { $combo.Text }
        & $loadQueues $server
        $txtStatus.Text = Get-ToolText "$Done $($Ids.Count - $errors.Count) von $($Ids.Count) Warteschlange(n)  |  $($txtStatus.Text)" "$Done $($Ids.Count - $errors.Count) of $($Ids.Count) queue(s)  |  $($txtStatus.Text)"
        Show-ItemError -Verb $Verb -Total $Ids.Count -Failed $errors -Kind (Get-ToolText 'Warteschlangen' 'queue')
    }
    $selectedQueues = { $dataGrid.SelectedItems | ForEach-Object { $_.Identity.ToString() } }

    # Die Namen stehen vor der Rückfrage fest: angehalten wird, was der Dialog nennt.
    $doSuspendQueue = {
        $names = @(& $selectedQueues)
        if (-not $names.Count) { return }
        if (-not (Show-SuspendQueueDialog -Queue $names -Owner $window)) { return }
        & $runOnQueues (Get-ToolText 'Anhalten' 'Suspend') (Get-ToolText 'Angehalten' 'Suspended') $names { param($id) Suspend-Queue -Identity $id -Confirm:$false -ErrorAction Stop }
    }
    $miSuspend.Add_Click({ & $doSuspendQueue })
    $btnSuspendQueue.Add_Click({ & $doSuspendQueue })

    $doResumeQueue = { & $runOnQueues (Get-ToolText 'Fortsetzen' 'Resume') (Get-ToolText 'Fortgesetzt' 'Resumed') @(& $selectedQueues) { param($id) Resume-Queue -Identity $id -Confirm:$false -ErrorAction Stop } }
    $miResume.Add_Click({ & $doResumeQueue })
    $btnResumeQueue.Add_Click({ & $doResumeQueue })

    $doRetryQueue = { & $runOnQueues (Get-ToolText 'Wiederholen' 'Retry') (Get-ToolText 'Wiederholung ausgelöst für' 'Retry triggered for') @(& $selectedQueues) { param($id) Retry-Queue -Identity $id -Resubmit $false -Confirm:$false -ErrorAction Stop } }
    $miRetry.Add_Click({ & $doRetryQueue })
    $btnRetryQueue.Add_Click({ & $doRetryQueue })

    # Shared: open message window (context menu + double-click)
    $doViewMessages = {
        $row = $dataGrid.SelectedItem
        if ($null -eq $row) { return }
        $queueId = $row.Identity.ToString()
        $messageColumns = 'Identity', 'Subject', 'FromAddress', @{ n = 'Recipients'; e = { Get-RecipientText $_.Recipients } },
                          'Status', 'Size', 'MessageLatency', @{ n = 'LastError'; e = { if ("$($_.LastError)") { "$($_.LastError)" } } }, 'DateReceived'

        try {
            $messages = @(Get-Message -Queue $queueId -IncludeRecipientInfo -ResultSize Unlimited -ErrorAction Stop |
                Select-Object $messageColumns)

            $msgWin = New-Object Windows.Window
            $msgWin.Title = Get-ToolText "Nachrichten in $queueId  ($($messages.Count))" "Messages in $queueId  ($($messages.Count))"
            $msgWin.Width = 980
            $msgWin.Height = 600
            $msgWin.MinWidth = 600
            $msgWin.MinHeight = 300
            $msgWin.WindowStartupLocation = "CenterOwner"
            $msgWin.Owner = $window

            $msgRoot = New-Object Windows.Controls.Grid
            $msgRoot.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition)) | Out-Null
            $msgRoot.RowDefinitions[0].Height = [Windows.GridLength]::Auto
            $msgRoot.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition)) | Out-Null
            $msgRoot.RowDefinitions[1].Height = New-Object Windows.GridLength(1, [Windows.GridUnitType]::Star)

            $msgBar = New-Object Windows.Controls.StackPanel
            $msgBar.Orientation = 'Horizontal'
            $msgBar.Margin = "10,8,10,6"

            $btnSuspendMsg = New-Object Windows.Controls.Button
            $btnSuspendMsg.Content = Get-ToolText "Anhalten" "Suspend"
            $btnSuspendMsg.MinWidth = 80; $btnSuspendMsg.Height = 26; $btnSuspendMsg.Margin = "0,0,6,0"
            $btnSuspendMsg.IsEnabled = $false
            $msgBar.Children.Add($btnSuspendMsg) | Out-Null

            $btnResumeMsg = New-Object Windows.Controls.Button
            $btnResumeMsg.Content = Get-ToolText "Fortsetzen" "Resume"
            $btnResumeMsg.MinWidth = 80; $btnResumeMsg.Height = 26; $btnResumeMsg.Margin = "0,0,14,0"
            $btnResumeMsg.IsEnabled = $false
            $msgBar.Children.Add($btnResumeMsg) | Out-Null

            $btnViewDetails = New-Object Windows.Controls.Button
            $btnViewDetails.Content = Get-ToolText "Details anzeigen..." "View Details..."
            $btnViewDetails.MinWidth = 100; $btnViewDetails.Height = 26; $btnViewDetails.Margin = "0,0,14,0"
            $msgBar.Children.Add($btnViewDetails) | Out-Null

            $btnDeleteNdr = New-Object Windows.Controls.Button
            $btnDeleteNdr.Content = Get-ToolText "Mit NDR löschen..." "Delete with NDR..."
            $btnDeleteNdr.MinWidth = 110; $btnDeleteNdr.Height = 26; $btnDeleteNdr.Margin = "0,0,6,0"
            $btnDeleteNdr.IsEnabled = $false
            $msgBar.Children.Add($btnDeleteNdr) | Out-Null

            $btnDeleteNoNdr = New-Object Windows.Controls.Button
            $btnDeleteNoNdr.Content = Get-ToolText "Ohne NDR löschen..." "Delete without NDR..."
            $btnDeleteNoNdr.MinWidth = 130; $btnDeleteNoNdr.Height = 26; $btnDeleteNoNdr.Margin = "0,0,14,0"
            $btnDeleteNoNdr.IsEnabled = $false
            $msgBar.Children.Add($btnDeleteNoNdr) | Out-Null

            $btnExportCsv = New-Object Windows.Controls.Button
            $btnExportCsv.Content = Get-ToolText "CSV exportieren..." "Export CSV..."
            $btnExportCsv.MinWidth = 90; $btnExportCsv.Height = 26
            $msgBar.Children.Add($btnExportCsv) | Out-Null

            $msgRoot.Children.Add($msgBar) | Out-Null
            [Windows.Controls.Grid]::SetRow($msgBar, 0)

            $msgGrid = New-Object Windows.Controls.DataGrid
            $msgGrid.AutoGenerateColumns = $true
            $msgGrid.IsReadOnly = $true
            $msgGrid.Margin = "10,0,10,10"
            $msgGrid.SelectionMode = 'Extended'
            $msgGrid.SelectionUnit = 'FullRow'
            $msgGrid.EnableRowVirtualization = $true
            $msgGrid.Add_AutoGeneratingColumn({ if ($_.PropertyName -eq 'LastError') { Set-ErrorColumn $_.Column; $_.Column.Width = 260 } })
            $msgGrid.ItemsSource = $messages

            $msgRoot.Children.Add($msgGrid) | Out-Null
            [Windows.Controls.Grid]::SetRow($msgGrid, 1)

            $reloadMessages = {
                $updated = @(Get-Message -Queue $queueId -IncludeRecipientInfo -ResultSize Unlimited -ErrorAction Stop |
                    Select-Object $messageColumns)
                $msgGrid.ItemsSource = $updated
                $msgWin.Title = Get-ToolText "Nachrichten in $queueId  ($($updated.Count))" "Messages in $queueId  ($($updated.Count))"
            }

            $btnViewDetails.IsEnabled = $false

            $msgGrid.Add_SelectionChanged({
                $count  = $msgGrid.SelectedItems.Count
                $any    = $count -gt 0
                $single = $count -eq 1
                $btnViewDetails.IsEnabled   = $single
                $btnSuspendMsg.IsEnabled    = $any
                $btnResumeMsg.IsEnabled     = $any
                $btnDeleteNdr.IsEnabled     = $any
                $btnDeleteNoNdr.IsEnabled   = $any
                $miMsgViewDetails.IsEnabled = $single
                $miMsgSuspend.IsEnabled     = $any
                $miMsgResume.IsEnabled      = $any
                $miMsgDelNdr.IsEnabled      = $any
                $miMsgDelNoNdr.IsEnabled    = $any
            })

            # Shared: open detail window (button + context menu + double-click)
            $doViewDetails = {
                $msg = $msgGrid.SelectedItem
                if ($null -eq $msg) { return }

                        $detailWin = New-Object Windows.Window
                        $detailWin.Title = Get-ToolText "Nachrichtendetails" "Message Details"
                        $detailWin.Width = 660
                        $detailWin.Height = 460
                        $detailWin.MinWidth = 400
                        $detailWin.MinHeight = 300
                        $detailWin.WindowStartupLocation = "CenterOwner"
                        $detailWin.Owner = $msgWin

                        $detailRoot = New-Object Windows.Controls.Grid
                        $detailRoot.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition)) | Out-Null
                        $detailRoot.RowDefinitions[0].Height = [Windows.GridLength]::Auto
                        $detailRoot.RowDefinitions.Add((New-Object Windows.Controls.RowDefinition)) | Out-Null
                        $detailRoot.RowDefinitions[1].Height = New-Object Windows.GridLength(1, [Windows.GridUnitType]::Star)

                        $detailBar = New-Object Windows.Controls.StackPanel
                        $detailBar.Orientation = 'Horizontal'
                        $detailBar.Margin = "10,8,10,6"
                        $btnExportEml = New-Object Windows.Controls.Button
                        $btnExportEml.Content = Get-ToolText "Als .eml exportieren..." "Export as .eml..."
                        $btnExportEml.MinWidth = 150; $btnExportEml.Height = 26
                        $detailBar.Children.Add($btnExportEml) | Out-Null
                        $detailRoot.Children.Add($detailBar) | Out-Null
                        [Windows.Controls.Grid]::SetRow($detailBar, 0)

                        $scroll = New-Object Windows.Controls.ScrollViewer
                        $scroll.Margin = "10,0,10,10"
                        $scroll.VerticalScrollBarVisibility = 'Auto'

                        $propGrid = New-Object Windows.Controls.Grid
                        $propGrid.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition)) | Out-Null
                        $propGrid.ColumnDefinitions[0].Width = New-Object Windows.GridLength(150)
                        $propGrid.ColumnDefinitions.Add((New-Object Windows.Controls.ColumnDefinition)) | Out-Null
                        $propGrid.ColumnDefinitions[1].Width = New-Object Windows.GridLength(1, [Windows.GridUnitType]::Star)

                        $rowIdx = 0
                        foreach ($prop in $msg.PSObject.Properties) {
                            $rdef = New-Object Windows.Controls.RowDefinition
                            $rdef.Height = [Windows.GridLength]::Auto
                            $propGrid.RowDefinitions.Add($rdef) | Out-Null

                            $lblP = New-Object Windows.Controls.TextBlock
                            $lblP.Text = "$($prop.Name):"
                            $lblP.FontWeight = 'SemiBold'
                            $lblP.Margin = "4,4,8,4"
                            $lblP.VerticalAlignment = 'Top'
                            $propGrid.Children.Add($lblP) | Out-Null
                            [Windows.Controls.Grid]::SetRow($lblP, $rowIdx)
                            [Windows.Controls.Grid]::SetColumn($lblP, 0)

                            # Ein Textfeld statt eines TextBlocks: der Text lässt sich markieren und kopieren.
                            $valP = New-Object Windows.Controls.TextBox
                            $valP.IsReadOnly = $true
                            $valP.BorderThickness = 0
                            $valP.Background = [Windows.Media.Brushes]::Transparent
                            $valP.Text = "$($prop.Value)"
                            $valP.TextWrapping = 'Wrap'
                            $valP.Margin = "0,4,4,4"
                            $propGrid.Children.Add($valP) | Out-Null
                            [Windows.Controls.Grid]::SetRow($valP, $rowIdx)
                            [Windows.Controls.Grid]::SetColumn($valP, 1)

                            $rowIdx++
                        }

                        $scroll.Content = $propGrid
                        $detailRoot.Children.Add($scroll) | Out-Null
                        [Windows.Controls.Grid]::SetRow($scroll, 1)

                        $msgIdentity = $msg.Identity.ToString()
                        $btnExportEml.Add_Click({
                            $dlg = New-Object Microsoft.Win32.SaveFileDialog
                            $dlg.Filter = Get-ToolText "EML-Dateien|*.eml|Alle Dateien|*.*" "EML Files|*.eml|All Files|*.*"
                            $dlg.FileName = "message_$(Get-Date -Format 'yyyyMMdd_HHmmss').eml"
                            if ($dlg.ShowDialog() -ne $true) { return }
                            try {
                                $hinweis = Export-QueueMessage -Identity $msgIdentity -Path $dlg.FileName
                                $text = Get-ToolText "Exportiert nach:`n$($dlg.FileName)" "Exported to:`n$($dlg.FileName)"
                                if ($hinweis) {
                                    [System.Windows.MessageBox]::Show("$text`n`n$hinweis", (Get-ToolText "Mit Warnung exportiert" "Exported with warning"), 'OK', 'Warning') | Out-Null
                                } else {
                                    [System.Windows.MessageBox]::Show($text, (Get-ToolText "Export erfolgreich" "Export Successful"), 'OK', 'Information') | Out-Null
                                }
                            }
                            catch {
                                [System.Windows.MessageBox]::Show(
                                    (Get-ToolText "Export gescheitert:`n$($_.Exception.Message)" "Export failed:`n$($_.Exception.Message)"),
                                    (Get-ToolText "Fehler" "Error"), 'OK', 'Error') | Out-Null
                            }
                        })

                $detailWin.Content = $detailRoot
                $detailWin.ShowDialog() | Out-Null
            }

            # Double-click on message row -> detail window
            $msgGrid.Add_MouseDoubleClick({
                $el = $_.OriginalSource -as [Windows.DependencyObject]
                while ($null -ne $el) {
                    if ($el -is [System.Windows.Controls.Primitives.DataGridColumnHeader]) { return }
                    if ($el -is [Windows.Controls.DataGridRow]) { & $doViewDetails; return }
                    $el = [Windows.Media.VisualTreeHelper]::GetParent($el) -as [Windows.DependencyObject]
                }
            })

            $btnViewDetails.Add_Click({ & $doViewDetails })

            # Runs one action on every selected message, then reloads the list.
            $runOnMessages = {
                param([string]$Verb, [scriptblock]$Action)
                $ids = @($msgGrid.SelectedItems | ForEach-Object { $_.Identity.ToString() })
                if (-not $ids.Count) { return }
                $errors = @(Invoke-ForEachItem -Identity $ids -Action $Action)
                try { & $reloadMessages }
                catch { $errors += Get-ToolText "Die Liste ließ sich nicht neu laden: $($_.Exception.Message)" "The list could not be reloaded: $($_.Exception.Message)" }
                Show-ItemError -Verb $Verb -Total $ids.Count -Failed $errors -Kind 'message'
            }
            $confirmDelete = {
                param([string]$Ndr)
                $n = $msgGrid.SelectedItems.Count
                if ($n -eq 0) { return $false }
                return ([System.Windows.MessageBox]::Show((Get-ToolText "$n Nachricht(en) $Ndr NDR löschen?" "Delete $n message(s) $Ndr NDR?"), (Get-ToolText "Nachrichten löschen" "Delete Messages"), 'YesNo', 'Warning') -eq 'Yes')
            }
            $doSuspendMsg = { & $runOnMessages (Get-ToolText 'Anhalten' 'Suspend') { param($id) Suspend-Message -Identity $id -Confirm:$false -ErrorAction Stop } }
            $doResumeMsg  = { & $runOnMessages (Get-ToolText 'Fortsetzen' 'Resume')  { param($id) Resume-Message -Identity $id -Confirm:$false -ErrorAction Stop } }
            $doDeleteNdr  = {
                if (& $confirmDelete (Get-ToolText 'mit' 'with')) { & $runOnMessages (Get-ToolText 'Löschen' 'Delete') { param($id) Remove-Message -Identity $id -WithNDR $true -Confirm:$false -ErrorAction Stop } }
            }
            $doDeleteNoNdr = {
                if (& $confirmDelete (Get-ToolText 'ohne' 'without')) { & $runOnMessages (Get-ToolText 'Löschen' 'Delete') { param($id) Remove-Message -Identity $id -WithNDR $false -Confirm:$false -ErrorAction Stop } }
            }
            $btnSuspendMsg.Add_Click({ & $doSuspendMsg })
            $btnResumeMsg.Add_Click({ & $doResumeMsg })
            $btnDeleteNdr.Add_Click({ & $doDeleteNdr })
            $btnDeleteNoNdr.Add_Click({ & $doDeleteNoNdr })
            $btnExportCsv.Add_Click({
                $dlg = New-Object Microsoft.Win32.SaveFileDialog
                $dlg.Filter = Get-ToolText "CSV-Dateien|*.csv" "CSV Files|*.csv"
                $dlg.FileName = "messages_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv"
                if ($dlg.ShowDialog() -eq $true) {
                    try {
                        $msgGrid.ItemsSource | Export-Csv -Path $dlg.FileName -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
                        [System.Windows.MessageBox]::Show((Get-ToolText "Exportiert nach:`n$($dlg.FileName)" "Exported to:`n$($dlg.FileName)"), (Get-ToolText "Export erfolgreich" "Export Successful"), 'OK', 'Information') | Out-Null
                    } catch {
                        [System.Windows.MessageBox]::Show((Get-ToolText "Export gescheitert:`n$($_.Exception.Message)" "Export failed:`n$($_.Exception.Message)"), (Get-ToolText "Fehler" "Error"), 'OK', 'Error') | Out-Null
                    }
                }
            })

            # Context menu mirrors toolbar buttons
            $msgCtx = New-Object System.Windows.Controls.ContextMenu
            $miMsgViewDetails = New-Object System.Windows.Controls.MenuItem; $miMsgViewDetails.Header = (Get-ToolText "Details anzeigen..." "View Details..."); $miMsgViewDetails.IsEnabled = $false
            $miMsgSuspend    = New-Object System.Windows.Controls.MenuItem; $miMsgSuspend.Header    = (Get-ToolText "Anhalten" "Suspend");               $miMsgSuspend.IsEnabled    = $false
            $miMsgResume     = New-Object System.Windows.Controls.MenuItem; $miMsgResume.Header     = (Get-ToolText "Fortsetzen" "Resume");                $miMsgResume.IsEnabled     = $false
            $miMsgDelNdr     = New-Object System.Windows.Controls.MenuItem; $miMsgDelNdr.Header     = (Get-ToolText "Mit NDR löschen..." "Delete with NDR...");    $miMsgDelNdr.IsEnabled     = $false
            $miMsgDelNoNdr   = New-Object System.Windows.Controls.MenuItem; $miMsgDelNoNdr.Header   = (Get-ToolText "Ohne NDR löschen..." "Delete without NDR..."); $miMsgDelNoNdr.IsEnabled   = $false
            $msgCtx.Items.Add($miMsgViewDetails) | Out-Null
            $msgCtx.Items.Add((New-Object System.Windows.Controls.Separator)) | Out-Null
            $msgCtx.Items.Add($miMsgSuspend)     | Out-Null
            $msgCtx.Items.Add($miMsgResume)      | Out-Null
            $msgCtx.Items.Add((New-Object System.Windows.Controls.Separator)) | Out-Null
            $msgCtx.Items.Add($miMsgDelNdr)      | Out-Null
            $msgCtx.Items.Add($miMsgDelNoNdr)    | Out-Null
            $msgGrid.ContextMenu = $msgCtx
            Add-CopySupport $msgGrid

            $miMsgViewDetails.Add_Click({ & $doViewDetails })

            $miMsgSuspend.Add_Click({ & $doSuspendMsg })
            $miMsgResume.Add_Click({ & $doResumeMsg })
            $miMsgDelNdr.Add_Click({ & $doDeleteNdr })
            $miMsgDelNoNdr.Add_Click({ & $doDeleteNoNdr })

            $msgWin.Content = $msgRoot
            $msgWin.ShowDialog() | Out-Null
        }
        catch {
            [System.Windows.MessageBox]::Show((Get-ToolText "Fehler bei der Nachrichtenansicht: $($_.Exception.Message)" "Message view error: $($_.Exception.Message)"), (Get-ToolText "Fehler" "Error"), 'OK', 'Error') | Out-Null
        }
    }

    $miView.Add_Click({ & $doViewMessages })
    $btnViewMsgs.Add_Click({ & $doViewMessages })

    # "Delete All Messages" on the queue: only the Delete button deletes
    $doDeleteAllMessages = {
        $rows = @($dataGrid.SelectedItems)
        if (-not $rows.Count) { return }
        $names = @($rows | ForEach-Object { $_.Identity.ToString() })
        $sum = ($rows | Measure-Object -Property MessageCount -Sum).Sum
        $wahl = Show-DeleteAllDialog -Queue $names -Count $sum -Owner $window
        if (-not $wahl) { return }
        & $runOnQueues (Get-ToolText 'Leeren' 'Empty') (Get-ToolText 'Geleert' 'Emptied') $names {
            param($id)
            # Ohne -ResultSize liefert Get-Message höchstens 1000 Nachrichten. Scheitert eine, etwa weil
            # sie gerade zugestellt wurde, werden die übrigen trotzdem gelöscht.
            $offen = @(Get-Message -Queue $id -ResultSize Unlimited -ErrorAction Stop |
                Remove-Message -WithNDR $wahl.WithNdr -Confirm:$false -ErrorAction Continue 2>&1 |
                Where-Object { $_ -is [System.Management.Automation.ErrorRecord] })
            if ($offen.Count) { throw (Get-ToolText "$($offen.Count) Nachricht(en) nicht gelöscht, erster Fehler: $($offen[0].Exception.Message)" "$($offen.Count) message(s) not deleted, first error: $($offen[0].Exception.Message)") }
        }
    }
    $miDelete.Add_Click({ & $doDeleteAllMessages })
    $btnDeleteAllMsgs.Add_Click({ & $doDeleteAllMessages })

    # ===========================
    # Button Events
    # ===========================
    $btnConnect.Add_Click({
        $server = if ($combo.SelectedItem) { $combo.SelectedItem } else { $combo.Text }
        if ($server) { & $loadQueues $server }
    })

    $btnRefresh.Add_Click({
        $server = if ($combo.SelectedItem) { $combo.SelectedItem } else { $combo.Text }
        if ($server) { & $loadQueues $server }
    })

    # Double-click on queue row -> View Messages
    $dataGrid.Add_MouseDoubleClick({
        $el = $_.OriginalSource -as [Windows.DependencyObject]
        while ($null -ne $el) {
            if ($el -is [System.Windows.Controls.Primitives.DataGridColumnHeader]) { return }
            if ($el -is [Windows.Controls.DataGridRow]) { & $doViewMessages; return }
            $el = [Windows.Media.VisualTreeHelper]::GetParent($el) -as [Windows.DependencyObject]
        }
    })

    # Stop timer on close
    $window.Add_Closed({ $timer.Stop() })

    # ===========================
    # Compose & Show
    # ===========================
    $root.Children.Add($toolbar) | Out-Null
    [Windows.Controls.Grid]::SetRow($toolbar, 0)

    $root.Children.Add($actionBar) | Out-Null
    [Windows.Controls.Grid]::SetRow($actionBar, 1)

    $root.Children.Add($dataGrid) | Out-Null
    [Windows.Controls.Grid]::SetRow($dataGrid, 2)

    $root.Children.Add($errorPanel) | Out-Null
    [Windows.Controls.Grid]::SetRow($errorPanel, 3)

    $window.Content = $root

    # Deferred init: let window render before blocking Exchange cmdlets run
    $window.Add_Loaded({
        $initTimer = New-Object System.Windows.Threading.DispatcherTimer
        $initTimer.Interval = [TimeSpan]::FromMilliseconds(150)
        $initTimer.Add_Tick({
            $this.Stop()

            $txtStatus.Text = Get-ToolText "Exchange-Server werden abgefragt..." "Querying Exchange servers..."
            & $flushUI
            try {
                $servers = @(Get-ExchangeServer -ErrorAction Stop |
                    Where-Object { $_.IsHubTransportServer -or $_.IsMailboxServer } |
                    Sort-Object Name |
                    Select-Object -ExpandProperty Name)

                $txtStatus.Text = Get-ToolText "$($servers.Count) Server gefunden, Liste wird gefüllt..." "Found $($servers.Count) server(s), populating list..."
                & $flushUI
                $combo.Items.Clear()
                foreach ($s in $servers) { [void]$combo.Items.Add($s) }

                if ($combo.Items.Count -gt 0) {
                    $combo.SelectedIndex = Get-DefaultServerIndex -Names $servers
                    & $loadQueues ($combo.SelectedItem)
                } else {
                    $txtStatus.Text = Get-ToolText "Keine Exchange-Server gefunden - Servernamen von Hand eingeben" "No Exchange servers found - enter server name manually"
                }
            }
            catch {
                $txtStatus.Text = Get-ToolText "Get-ExchangeServer gescheitert ($($_.Exception.Message)) - Servernamen von Hand eingeben und auf Verbinden klicken" "Get-ExchangeServer failed ($($_.Exception.Message)) - enter server name manually and click Connect"
            }
        })
        $initTimer.Start()
    })

    $null = $window.ShowDialog()
}

# Das Snap-in laedt der Prolog ganz oben - samt Pruefung, ob die benoetigten Cmdlets
# nach dem Laden wirklich da sind; eine zweite Ladelogik ist hier nicht noetig.
# Auf dem Startpfad steht bewusst kein Write-Host: ps2exe leitet ihn in der mit
# -noConsole gebauten EXE auf eine MessageBox um, der Anwender saehe sonst bei jedem
# Start einen Dialog.

Open-QueueViewerDialog
