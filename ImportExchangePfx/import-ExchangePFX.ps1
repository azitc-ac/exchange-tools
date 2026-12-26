<#
.SYNOPSIS
    PFX auswählen, Kennwort eingeben, Zertifikat auf dem lokalen Exchange-Server importieren.

.DESCRIPTION
    Zeigt vor dem Import Name, Ablauf und Fingerabdruck und fragt nach. Danach steht der Befehl für
    die Zuweisung an die Dienste bereit. Dienste weist das Skript nicht selbst zu.

    Die Dialoge erscheinen auf Deutsch oder Englisch, je nach Windows-Anzeigesprache.

.PARAMETER PfxPath
    Pfad der PFX-Datei. Ohne Angabe erscheint ein Dateidialog.

.EXAMPLE
    .\import-ExchangePFX.ps1
#>
[CmdletBinding()]
param([string]$PfxPath)

# Voraussetzungen. Der Block zwischen den Markern stammt aus build/Prolog.OnPrem.ps1
# und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand ändern.
# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.2.0'

$script:RequiredCmdlets = @('Import-ExchangeCertificate')
$script:ToolIsGui       = $true
# Sprache automatisch aus der Windows-Anzeigesprache: Deutsch auf deutschem Windows, sonst Englisch.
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

# Alle Meldungen sind Dialoge: Die EXE hat keine Konsole.
Add-Type -AssemblyName System.Windows.Forms

# Titelzeile aller Dialoge: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
$script:Caption = (Get-ToolText 'PFX importieren' 'Import PFX') + "  -  $script:BlogUrl"

function Show-Message([string]$Text, [string]$Icon = 'Information') {
    [void][System.Windows.Forms.MessageBox]::Show($Text, $script:Caption, 'OK', $Icon)
}

function Confirm-Import([string]$Text) {
    # Die Vorgabe ist Nein: Ein versehentliches Enter importiert nichts.
    [System.Windows.Forms.MessageBox]::Show($Text, $script:Caption, 'YesNo', 'Question', 'Button2') -eq 'Yes'
}

function Select-PfxFile {
    $ofd = New-Object System.Windows.Forms.OpenFileDialog
    $ofd.Title = Get-ToolText "PFX für den Import auf $env:COMPUTERNAME wählen" "Choose a PFX to import on $env:COMPUTERNAME"
    $ofd.Filter = Get-ToolText 'PFX-Datei (*.pfx;*.p12)|*.pfx;*.p12|Alle Dateien (*.*)|*.*' 'PFX file (*.pfx;*.p12)|*.pfx;*.p12|All files (*.*)|*.*'
    $ofd.CheckFileExists = $true
    if ($ofd.ShowDialog() -eq [System.Windows.Forms.DialogResult]::OK) { $ofd.FileName }
}

function Read-PfxPassword([string]$File) {
    # Der Benutzername im Dialog wird nicht verwendet. Abbrechen liefert nichts.
    $cred = $Host.UI.PromptForCredential($script:Caption, (Get-ToolText "Kennwort für $(Split-Path $File -Leaf) (Benutzername wird nicht verwendet)" "Password for $(Split-Path $File -Leaf) (user name is not used)"), 'PFX', '')
    if ($cred) { $cred.Password }
}

function Get-PfxInfo {
    <#
        Öffnet das PFX zur Prüfung und nennt das Zertifikat mit privatem Schlüssel. $null, wenn das
        Kennwort nicht passt. Ohne PersistKeySet entfernt Dispose den Schlüssel gleich wieder.
    #>
    param([byte[]]$Bytes, [securestring]$Password)
    $plain = (New-Object System.Management.Automation.PSCredential('pfx', $Password)).GetNetworkCredential().Password
    $coll = New-Object System.Security.Cryptography.X509Certificates.X509Certificate2Collection
    try { $coll.Import($Bytes, $plain, 'DefaultKeySet') }
    catch {
        $grund = $_.Exception
        while ($grund.InnerException) { $grund = $grund.InnerException }
        if ($grund.HResult -eq 0x80070056) { return $null }   # ERROR_INVALID_PASSWORD
        throw (Get-ToolText "Die Datei ist kein lesbares PFX: $($grund.Message)" "The file is not a readable PFX: $($grund.Message)")
    }
    finally { $plain = $null }
    try {
        $mitSchluessel = @($coll | Where-Object { $_.HasPrivateKey })
        $cert = @($(if ($mitSchluessel) { $mitSchluessel } else { $coll }) | Sort-Object NotAfter -Descending)[0]
        [pscustomobject]@{ Subject = $cert.Subject; NotAfter = $cert.NotAfter; Thumbprint = $cert.Thumbprint; HasPrivateKey = [bool]$mitSchluessel }
    }
    finally { foreach ($c in $coll) { $c.Dispose() } }
}

function Invoke-PfxImportDialog {
    <# Ablauf vom Dateidialog bis zum fertigen Folgebefehl. Liefert das importierte Zertifikat. #>
    param([string]$Path)
    if (-not $Path) { $Path = Select-PfxFile }
    if (-not $Path) { return }
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw (Get-ToolText "Datei nicht gefunden: $Path" "File not found: $Path") }
    $bytes = [System.IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $Path).ProviderPath)

    $info = $null
    while (-not $info) {
        $password = Read-PfxPassword $Path
        if (-not $password) { return }
        $info = Get-PfxInfo -Bytes $bytes -Password $password
        if (-not $info) { Show-Message (Get-ToolText 'Das Kennwort passt nicht zu dieser Datei. Bitte noch einmal eingeben.' 'The password does not match this file. Please enter it again.') 'Warning' }
    }
    if (-not $info.HasPrivateKey) {
        Show-Message (Get-ToolText ("Diese Datei enthält keinen privaten Schlüssel. Exchange kann das Zertifikat damit nicht verwenden.`n`n" +
                      'Bitte das PFX mit privatem Schlüssel exportieren. Es wurde nichts importiert.') `
                     ("This file contains no private key. Exchange cannot use the certificate without it.`n`n" +
                      'Please export the PFX with its private key. Nothing was imported.')) 'Warning'
        return
    }

    $ablauf = $info.NotAfter.ToString((Get-ToolText 'dd.MM.yyyy' 'yyyy-MM-dd'))
    if ($info.NotAfter -lt (Get-Date)) { $ablauf += (Get-ToolText '  (ABGELAUFEN)' '  (EXPIRED)') }
    $frage = Get-ToolText `
        "Name: $($info.Subject)`nGültig bis: $ablauf`nFingerabdruck: $($info.Thumbprint)`nPrivater Schlüssel: vorhanden, bleibt exportierbar`n`nAuf $env:COMPUTERNAME importieren? Dienste werden noch nicht zugewiesen." `
        "Name: $($info.Subject)`nValid until: $ablauf`nThumbprint: $($info.Thumbprint)`nPrivate key: present, stays exportable`n`nImport on $env:COMPUTERNAME? Services are not assigned yet."
    if (-not (Confirm-Import $frage)) { return }

    $neu = Import-ExchangeCertificate -Server $env:COMPUTERNAME -FileData $bytes -Password $password -PrivateKeyExportable $true -ErrorAction Stop
    $befehl = "Enable-ExchangeCertificate -Thumbprint $($info.Thumbprint) -Services IIS,SMTP"
    $kopiert = try { [System.Windows.Forms.Clipboard]::SetText($befehl); (Get-ToolText "`n`nDer Befehl liegt in der Zwischenablage." "`n`nThe command is on the clipboard.") } catch { '' }
    Show-Message (Get-ToolText `
        ("Importiert. Das Zertifikat ist noch keinem Dienst zugewiesen.`n`nNächster Schritt in der Exchange Management Shell:`n$befehl$kopiert`n`n" +
                  'Fragt Exchange, ob das Standard-SMTP-Zertifikat überschrieben werden soll, ist Nein meist richtig.') `
        ("Imported. The certificate is not assigned to any service yet.`n`nNext step in the Exchange Management Shell:`n$befehl$kopiert`n`n" +
                  'If Exchange asks whether to overwrite the default SMTP certificate, No is usually right.'))
    if ($PSCommandPath) { $neu }   # für die Konsole; die EXE hat schon alles gezeigt
}

# Die EXE fordert Administratorrechte selbst an, das Skript startet sich dafür neu.
$ich = New-Object Security.Principal.WindowsPrincipal ([Security.Principal.WindowsIdentity]::GetCurrent())
if (-not $ich.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)) {
    # In der EXE ist $PSCommandPath leer, dort startet der Prozess sich selbst neu.
    $programm = 'powershell.exe'; $argumente = @()
    if ($PSCommandPath) { $argumente += @('-NoProfile', '-STA', '-ExecutionPolicy', 'Bypass', '-File', "`"$PSCommandPath`"") }
    else { $programm = [System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName }
    if ($PfxPath) { $argumente += @('-PfxPath', "`"$PfxPath`"") }
    $start = @{ FilePath = $programm; Verb = 'RunAs' }
    if ($argumente) { $start.ArgumentList = $argumente }
    Start-Process @start
    return
}
if (-not [Environment]::UserInteractive) { throw (Get-ToolText 'Der Import braucht jemanden, der Datei, Kennwort und Rückfrage beantwortet. Unbeaufsichtigt: AcmeExchange mit -ImportPfx.' 'The import needs someone to answer file, password and prompt. Unattended: AcmeExchange with -ImportPfx.') }
try { Invoke-PfxImportDialog -Path $PfxPath }
catch {
    Show-Message (Get-ToolText "Der Import ist gescheitert:`n`n$($_.Exception.Message)" "The import failed:`n`n$($_.Exception.Message)") 'Error'
    throw
}
