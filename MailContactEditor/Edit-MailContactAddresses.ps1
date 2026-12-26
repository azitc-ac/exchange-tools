<#
.SYNOPSIS
    Adressen von E-Mail-Kontakten in Exchange Online in einem Fenster bearbeiten.

.DESCRIPTION
    Zeigt alle E-Mail-Kontakte zum Filtern und Bearbeiten: primäre Adresse, externe Adresse und
    weitere Adressen. Vor dem Speichern zeigt ein Fenster Vorher und Nachher, die bisherigen Werte
    gehen in eine CSV-Datei unter Dokumente\MailContactEditor. Aus dem lokalen Active Directory
    synchronisierte Kontakte sind nur lesbar. Fehlt das Modul ExchangeOnlineManagement, wird es für
    den angemeldeten Benutzer installiert.

.PARAMETER UserPrincipalName
    Konto für die Anmeldung. Ohne Angabe fragt die Anmeldung danach.

.EXAMPLE
    .\Edit-MailContactAddresses.ps1
#>
param(
    # Konto für Connect-ExchangeOnline; ohne Angabe fragt die Anmeldung nach
    [string]$UserPrincipalName
)

# Einzige Stelle für die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.3.0'

# Voraussetzungen und Anmeldung. Der Block zwischen den Markern stammt aus
# build/Prolog.Exo.ps1 und wird von build/Sync-Prolog.ps1 gepflegt - nicht von Hand ändern.
$script:RequiredModuleVersion = '3.6.0'
$script:RequiredCmdlets       = @('Get-MailContact', 'Set-MailContact')
$script:ToolIsGui             = $true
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

Add-Type -AssemblyName System.Windows.Forms, System.Drawing
[System.Windows.Forms.Application]::EnableVisualStyles()

# Blog-Adresse für die Titelzeile des Hauptfensters.
$script:BlogUrl = 'https://blog.zarenko.net'

# Hinweisfenster für Installation, Anmeldung und Laden. Es steht oben am Bildschirm, damit das
# Anmeldefenster in der Mitte frei bleibt, und wird nach jeder Textänderung sofort gezeichnet.
function New-LoadingForm {
    $f = New-Object System.Windows.Forms.Form -Property @{
        Text = (Get-ToolText 'E-Mail-Kontakte' 'Mail contacts'); ClientSize = New-Object System.Drawing.Size(420, 70)
        FormBorderStyle = 'FixedDialog'; ControlBox = $false; StartPosition = 'Manual'
        Font = New-Object System.Drawing.Font('Segoe UI', 9)
    }
    $f.Controls.Add((New-Object System.Windows.Forms.Label -Property @{ Name = 'Hinweis'; Dock = 'Fill'; TextAlign = 'MiddleCenter' }))
    $b = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $f.Location = New-Object System.Drawing.Point(($b.X + [int](($b.Width - $f.Width) / 2)), ($b.Y + 60))
    $f
}
function Set-LoadingText($Form, [string]$Text) {
    $Form.Controls['Hinweis'].Text = $Text
    if (-not $Form.Visible) { $Form.Show() }
    $Form.Refresh()
    [System.Windows.Forms.Application]::DoEvents()
}

$ladeFenster = New-LoadingForm
Set-LoadingText $ladeFenster (Get-ToolText "Anmeldung an Exchange Online...`nFehlt das Modul, wird es zuerst installiert (etwa eine Minute)." `
                                           "Signing in to Exchange Online...`nIf the module is missing, it is installed first (about a minute).")
try {
# <prolog:exo v2 - Quelle: build/Prolog.Exo.ps1, eingefügt von build/Sync-Prolog.ps1.
#                  NICHT von Hand ändern - build/Test-Prolog.ps1 meldet jede Abweichung.>
# Erwartet davor gesetzt:
#   $script:RequiredModuleVersion = '3.6.0'            (Mindestversion ExchangeOnlineManagement)
#   $script:RequiredCmdlets       = @('Get-MailContact')  (Cmdlets, die das Werkzeug wirklich braucht)
#   $script:ToolIsGui             = $true|$false       (bei $true kommen Fehler als MessageBox)
#   Start-Prolog                                        (liefert Install-ToolModule)
#   $UserPrincipalName                                  (optional, aus dem param-Block)
function Initialize-ExoPrerequisite {
    [CmdletBinding()]
    param(
        [string]$MinimumVersion = $script:RequiredModuleVersion,
        [string[]]$Cmdlets      = $script:RequiredCmdlets,
        [string]$Upn            = $UserPrincipalName,
        [bool]$Gui              = [bool]$script:ToolIsGui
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

    # 1. Windows PowerShell 5.1 oder PowerShell 7+ - dazwischen gibt es nichts Brauchbares.
    if ($PSVersionTable.PSVersion -lt [Version]'5.1') {
        Stop-WithReason (Get-ToolText "Dieses Werkzeug braucht mindestens Windows PowerShell 5.1, gefunden: $($PSVersionTable.PSVersion)." `
                                      "This tool needs at least Windows PowerShell 5.1, found: $($PSVersionTable.PSVersion).")
    }

    # 2. PowerShell 5.1 spricht ohne Zutun noch TLS 1.0 - die PowerShell Gallery und
    #    Exchange Online nehmen das nicht mehr an.
    if ($PSVersionTable.PSEdition -ne 'Core') {
        [Net.ServicePointManager]::SecurityProtocol =
            [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    }

    # 3. Modul vorhanden und neu genug? Sonst installieren (Install-ToolModule aus dem Start-Prolog).
    $min = [Version]$MinimumVersion
    try { $null = Install-ToolModule -Name ExchangeOnlineManagement -MinimumVersion $MinimumVersion }
    catch { Stop-WithReason $_.Exception.Message }
    $loaded = Get-Module ExchangeOnlineManagement | Sort-Object Version -Descending | Select-Object -First 1
    if ($loaded -and $loaded.Version -lt $min) {
        Stop-WithReason (Get-ToolText "In diesem Fenster ist noch ExchangeOnlineManagement $($loaded.Version) geladen, gebraucht wird $MinimumVersion. Bitte ein neues PowerShell-Fenster öffnen und erneut starten." `
                                      "This window still has ExchangeOnlineManagement $($loaded.Version) loaded, $MinimumVersion is needed. Please open a new PowerShell window and start again.")
    }
    # Gezielt die passende Version laden - sonst greift bei mehreren installierten
    # Fassungen die zuerst gefundene, die auch die alte sein kann.
    if (-not (Get-Module ExchangeOnlineManagement)) {
        Import-Module ExchangeOnlineManagement -MinimumVersion $MinimumVersion -ErrorAction Stop
    }

    # 4. Besteht schon eine brauchbare Verbindung? Dann nicht erneut anmelden.
    $live = Get-ConnectionInformation -ErrorAction SilentlyContinue |
            Where-Object { $_.State -eq 'Connected' -and $_.TokenStatus -eq 'Active' }
    if (-not $live) {
        $p = @{ ShowBanner = $false; ErrorAction = 'Stop' }
        if ($Upn) { $p.UserPrincipalName = $Upn }
        Connect-ExchangeOnline @p
        $live = Get-ConnectionInformation -ErrorAction SilentlyContinue |
                Where-Object { $_.State -eq 'Connected' -and $_.TokenStatus -eq 'Active' }
        if (-not $live) { Stop-WithReason (Get-ToolText 'Die Anmeldung an Exchange Online ist nicht zustande gekommen.' 'The sign-in to Exchange Online did not succeed.') }
    }

    # 5. Modul geladen heißt noch nicht berechtigt: in Exchange Online bringt RBAC nur die
    #    Cmdlets mit, für die die Rolle reicht. Fehlt eines, ist die Rolle das Problem -
    #    das soll hier stehen und nicht später als "Begriff wird nicht erkannt".
    $fehlt = @($Cmdlets | Where-Object { -not (Get-Command $_ -ErrorAction SilentlyContinue) })
    if ($fehlt) {
        Stop-WithReason ((Get-ToolText "Angemeldet als $($live.UserPrincipalName) an $($live.Organization), aber diese Cmdlets fehlen:`n" `
                                        "Signed in as $($live.UserPrincipalName) to $($live.Organization), but these cmdlets are missing:`n") +
                         ("    " + ($fehlt -join "`n    ")) +
                         (Get-ToolText "`n`nDas ist eine Frage der RBAC-Rolle, nicht der Installation." `
                                       "`n`nThis is a matter of the RBAC role, not of the installation."))
    }

    $live | Select-Object -First 1
}
$script:ExoConnection = Initialize-ExoPrerequisite
# </prolog:exo>
}
catch {
    $ladeFenster.Close()
    # Fehlende Voraussetzungen zeigt der Prolog selbst an, andere Fehler (etwa eine abgebrochene
    # Anmeldung) blieben in der EXE ohne dieses Fenster unsichtbar.
    if ("$($_.TargetObject)" -ne $_.Exception.Message) {
        [void][System.Windows.Forms.MessageBox]::Show((Get-ToolText "Die Anmeldung an Exchange Online ist gescheitert:`n`n$($_.Exception.Message)" "Signing in to Exchange Online failed:`n`n$($_.Exception.Message)"), (Get-ToolText 'Fehler' 'Error'), 'OK', 'Error')
    }
    throw
}

$font    = New-Object System.Drawing.Font('Segoe UI', 9)
$columns = 'Name', 'Alias', 'PrimarySmtpAddress', 'ExternalEmailAddress', 'Herkunft'

# Eine Sicherungsdatei je Sitzung; angelegt wird sie erst beim ersten Speichern.
$dokumente = [Environment]::GetFolderPath('MyDocuments')
if (-not $dokumente) { $dokumente = $env:USERPROFILE }
$script:BackupPath = Join-Path $dokumente "MailContactEditor\Sicherung_$(Get-Date -Format 'yyyy-MM-dd_HHmmss').csv"

function ConvertTo-PlainAddress($address) {
    "$address" -replace '^smtp:', ''
}

# --- EmailAddresses: Zerlegen und Zusammensetzen ---------------------------------
# Eine Proxy-Adresse ist "<Praefix>:<Wert>". Gross geschriebenes SMTP markiert die
# primaere Adresse; davon darf es genau eine geben. X500 und SIP stammen meist aus
# Migrationen - sie gehoeren nicht angefasst, sonst brechen alte Antwortadressen
# und die Lync/Teams-Zuordnung.
function ConvertFrom-ProxyAddress([string]$Proxy) {
    $i = $Proxy.IndexOf(':')
    if ($i -lt 1) {
        # Ohne Praefix behandelt Exchange den Wert als sekundaere SMTP-Adresse.
        return [pscustomobject]@{ Prefix = 'smtp'; Address = $Proxy; IsPrimary = $false; IsSmtp = $true }
    }
    $p = $Proxy.Substring(0, $i)
    $a = $Proxy.Substring($i + 1)
    [pscustomobject]@{
        Prefix    = $p
        Address   = $a
        IsPrimary = ($p -ceq 'SMTP')
        IsSmtp    = ($p -ieq 'smtp')
    }
}

function ConvertTo-ProxyAddress($Entry) {
    if ($Entry.IsSmtp) { "$(if ($Entry.IsPrimary) { 'SMTP' } else { 'smtp' }):$($Entry.Address)" }
    else               { "$($Entry.Prefix):$($Entry.Address)" }
}

function Test-SmtpAddress([string]$Address) {
    if ([string]::IsNullOrWhiteSpace($Address)) { return $false }
    try { $null = [System.Net.Mail.MailAddress]::new($Address); $true } catch { $false }
}

# Macht $Address zur primären Adresse der Liste. Steht sie schon als sekundäre darin, wird sie
# befördert statt doppelt angelegt. Gibt bei einer unbrauchbaren Adresse den Hinweistext zurück.
function Set-PrimaryEntry([System.Collections.ArrayList]$Entries, [string]$Address) {
    $wert = $Address.Trim()
    if (-not (Test-SmtpAddress $wert)) { return (Get-ToolText "Ungültige primäre Adresse: '$wert'" "Invalid primary address: '$wert'") }
    $prim = @($Entries | Where-Object { $_.IsPrimary }) | Select-Object -First 1
    if ($prim -and $prim.Address -ieq $wert) { return }
    $treffer = @($Entries | Where-Object { $_.IsSmtp -and $_.Address -ieq $wert }) | Select-Object -First 1
    foreach ($a in $Entries) { if ($a.IsSmtp) { $a.IsPrimary = $false } }
    if ($treffer) { $treffer.IsPrimary = $true }
    else { [void]$Entries.Add([pscustomobject]@{ Prefix = 'SMTP'; Address = $wert; IsPrimary = $true; IsSmtp = $true }) }
}

# Trägt eine geänderte externe Adresse als sekundäre in die Liste ein, falls sie dort fehlt.
function Add-ExternalEntry([System.Collections.ArrayList]$Entries, [string]$Address, [string]$Previous) {
    $wert = $Address.Trim()
    if ($wert -ieq $Previous -or -not (Test-SmtpAddress $wert)) { return }
    if (@($Entries | Where-Object { $_.IsSmtp -and $_.Address -ieq $wert }).Count) { return }
    [void]$Entries.Add([pscustomobject]@{ Prefix = 'smtp'; Address = $wert; IsPrimary = $false; IsSmtp = $true })
}

# In Exchange Online gelten Kontakte aus dem lokalen Active Directory als synchronisiert; geändert
# werden sie dort, wo sie herkommen.
function Test-SyncedContact($Contact) { "$($Contact.IsDirSynced)" -eq 'True' }

# Vergleicht alte und neue Werte und liefert je Änderung eine Zeile mit Feld, Vorher und Nachher.
function Get-ContactChange([string[]]$OldAddresses, [string[]]$NewAddresses, [string]$OldExternal, [string]$NewExternal) {
    $zeile = { param($Feld, $Vorher, $Nachher) [pscustomobject]@{ Feld = $Feld; Vorher = $Vorher; Nachher = $Nachher } }
    $altPrimaer = ConvertTo-PlainAddress ($OldAddresses -clike 'SMTP:*' | Select-Object -First 1)
    $neuPrimaer = ConvertTo-PlainAddress ($NewAddresses -clike 'SMTP:*' | Select-Object -First 1)
    if ($altPrimaer -cne $neuPrimaer)   { & $zeile 'PrimarySmtpAddress' $altPrimaer $neuPrimaer }
    if ($OldExternal -cne $NewExternal) { & $zeile 'ExternalEmailAddress' $OldExternal $NewExternal }
    foreach ($alt in $OldAddresses) {
        $neu = $NewAddresses | Where-Object { $_ -ieq $alt } | Select-Object -First 1
        if (-not $neu)          { & $zeile 'EmailAddresses' $alt '(entfernt)' }
        elseif ($neu -cne $alt) { & $zeile 'EmailAddresses' $alt $neu }
    }
    foreach ($neu in $NewAddresses) { if ($OldAddresses -notcontains $neu) { & $zeile 'EmailAddresses' '(nicht vorhanden)' $neu } }
}

# Hängt die Adressfelder eines Kontakts an die Sicherungsdatei an. Trennzeichen in EmailAddresses ist
# der senkrechte Strich, weil X400-Adressen Semikolons enthalten.
function Save-ContactBackup($Contact) {
    $null = New-Item -ItemType Directory -Path (Split-Path $script:BackupPath -Parent) -Force -ErrorAction Stop
    [pscustomobject]@{
        Zeit                 = Get-Date -Format 'yyyy-MM-dd HH:mm:ss'
        Guid                 = "$($Contact.Guid)"
        Name                 = "$($Contact.Name)"
        PrimarySmtpAddress   = "$($Contact.PrimarySmtpAddress)"
        WindowsEmailAddress  = "$($Contact.WindowsEmailAddress)"
        ExternalEmailAddress = "$($Contact.ExternalEmailAddress)"
        EmailAddresses       = @($Contact.EmailAddresses | ForEach-Object { "$_" }) -join '|'
    } | Export-Csv -LiteralPath $script:BackupPath -Append -Delimiter ';' -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
}

function Set-ContactRow([System.Data.DataRow]$Row, $Contact) {
    $Row['Name']                 = $Contact.Name
    $Row['Alias']                = $Contact.Alias
    $Row['PrimarySmtpAddress']   = "$($Contact.PrimarySmtpAddress)"
    $Row['ExternalEmailAddress'] = ConvertTo-PlainAddress $Contact.ExternalEmailAddress
    $Row['Herkunft']             = if (Test-SyncedContact $Contact) { 'Synchronisiert' } else { 'Cloud' }
}

function ConvertTo-LikeLiteral([string]$Text) {
    # Sonderzeichen für DataView.RowFilter (LIKE) maskieren
    $Text -replace '([\[\]\*%])', '[$1]' -replace "'", "''"
}

#region Adress-Eingabe
# Kleiner Prompt für Hinzufügen und Ändern einer SMTP-Adresse. Prüft schon hier,
# damit eine unbrauchbare Eingabe gar nicht erst in die Liste gelangt.
function Show-AddressPrompt {
    param([string]$Title, [string]$Value = '', [string[]]$Vorhanden = @())

    $dlg = New-Object System.Windows.Forms.Form -Property @{
        Text            = $Title
        ClientSize      = New-Object System.Drawing.Size(430, 108)
        StartPosition   = 'CenterParent'
        FormBorderStyle = 'FixedDialog'
        MaximizeBox     = $false
        MinimizeBox     = $false
        Font            = $font
        AutoScaleMode   = 'Font'
    }
    $dlg.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
                Text = (Get-ToolText 'SMTP-Adresse:' 'SMTP address:'); Location = New-Object System.Drawing.Point(12, 18); AutoSize = $true }))
    $tb = New-Object System.Windows.Forms.TextBox -Property @{
        Text = $Value; Location = New-Object System.Drawing.Point(110, 15); Width = 308 }
    $dlg.Controls.Add($tb)

    $lblHint = New-Object System.Windows.Forms.Label -Property @{
        Location = New-Object System.Drawing.Point(110, 44); AutoSize = $true
        ForeColor = [System.Drawing.Color]::Firebrick }
    $dlg.Controls.Add($lblHint)

    $ok = New-Object System.Windows.Forms.Button -Property @{
        Text = 'OK'; Location = New-Object System.Drawing.Point(243, 70); Width = 85 }
    $ab = New-Object System.Windows.Forms.Button -Property @{
        Text = (Get-ToolText 'Abbrechen' 'Cancel'); Location = New-Object System.Drawing.Point(333, 70); Width = 85; DialogResult = 'Cancel' }
    $dlg.Controls.AddRange(@($ok, $ab))
    $dlg.AcceptButton = $ok
    $dlg.CancelButton = $ab

    $ergebnis = $null
    $ok.Add_Click({
            $wert = $tb.Text.Trim()
            if (-not (Test-SmtpAddress $wert)) { $lblHint.Text = (Get-ToolText 'Keine gültige SMTP-Adresse.' 'Not a valid SMTP address.'); return }
            # Gross-/Kleinschreibung ist bei Adressen unerheblich - Dubletten lehnt Exchange ab.
            if ($Vorhanden -contains $wert.ToLowerInvariant()) { $lblHint.Text = (Get-ToolText 'Diese Adresse ist bereits eingetragen.' 'This address is already present.'); return }
            $script:promptErgebnis = $wert
            $dlg.DialogResult = 'OK'
        })

    # Groesse aus dem Inhalt, gleicher Grund wie im Bearbeiten-Dialog.
    $rand   = 12
    $rechts = ($dlg.Controls | ForEach-Object { $_.Right }  | Measure-Object -Maximum).Maximum
    $unten  = ($dlg.Controls | ForEach-Object { $_.Bottom } | Measure-Object -Maximum).Maximum
    $dlg.ClientSize = New-Object System.Drawing.Size(($rechts + $rand), ($unten + $rand))

    $script:promptErgebnis = $null
    $r = $dlg.ShowDialog()
    $ergebnis = $script:promptErgebnis
    $dlg.Dispose()
    if ($r -eq 'OK') { $ergebnis } else { $null }
}
#endregion

#region Vorher/Nachher
# Zeigt die Änderungen und den Ort der Sicherung. Liefert $true nur nach "Speichern".
function Show-ChangePreview([string]$Name, [object[]]$Changes) {
    $dlg = New-Object System.Windows.Forms.Form -Property @{
        Text            = (Get-ToolText 'Änderungen speichern' 'Save changes') + " - $Name"
        ClientSize      = New-Object System.Drawing.Size(860, 300)
        StartPosition   = 'CenterParent'
        FormBorderStyle = 'FixedDialog'
        MaximizeBox     = $false
        MinimizeBox     = $false
        Font            = $font
        AutoScaleMode   = 'Font'
    }
    $dlg.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
                Text = (Get-ToolText "Das ändert sich am Kontakt '$Name':" "These changes will be made to contact '$Name':"); UseMnemonic = $false
                Location = New-Object System.Drawing.Point(12, 12); AutoSize = $true }))

    $liste = New-Object System.Windows.Forms.ListView -Property @{
        Location         = New-Object System.Drawing.Point(12, 38)
        Size             = New-Object System.Drawing.Size(836, 160)
        View             = 'Details'
        FullRowSelect    = $true
        GridLines        = $true
        ShowItemToolTips = $true
    }
    [void]$liste.Columns.Add((Get-ToolText 'Feld' 'Field'), 150)
    [void]$liste.Columns.Add((Get-ToolText 'Vorher' 'Before'), 330)
    [void]$liste.Columns.Add((Get-ToolText 'Nachher' 'After'), 330)
    foreach ($c in $Changes) {
        $it = New-Object System.Windows.Forms.ListViewItem($c.Feld)
        [void]$it.SubItems.Add($c.Vorher)
        [void]$it.SubItems.Add($c.Nachher)
        $it.ToolTipText = "$($c.Vorher)`n$($c.Nachher)"
        [void]$liste.Items.Add($it)
    }
    $dlg.Controls.Add($liste)

    $dlg.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
                Text = (Get-ToolText 'Die bisherigen Werte werden vorher gesichert in:' 'The previous values are backed up first to:')
                Location = New-Object System.Drawing.Point(12, 208); AutoSize = $true }))
    # Textfeld statt Label: Der Pfad lässt sich markieren und kopieren.
    $dlg.Controls.Add((New-Object System.Windows.Forms.TextBox -Property @{
                Text = $script:BackupPath; ReadOnly = $true; TabStop = $false
                Location = New-Object System.Drawing.Point(12, 230); Width = 836 }))

    $ja   = New-Object System.Windows.Forms.Button -Property @{
        Text = (Get-ToolText 'Speichern' 'Save'); Location = New-Object System.Drawing.Point(670, 264); Width = 85; DialogResult = 'OK' }
    $nein = New-Object System.Windows.Forms.Button -Property @{
        Text = (Get-ToolText 'Abbrechen' 'Cancel'); Location = New-Object System.Drawing.Point(763, 264); Width = 85; DialogResult = 'Cancel' }
    $dlg.Controls.AddRange(@($ja, $nein))
    $dlg.AcceptButton  = $ja
    $dlg.CancelButton  = $nein
    $dlg.ActiveControl = $ja

    # Größe aus dem Inhalt, gleicher Grund wie im Bearbeiten-Dialog.
    $rechts = ($dlg.Controls | ForEach-Object { $_.Right }  | Measure-Object -Maximum).Maximum
    $unten  = ($dlg.Controls | ForEach-Object { $_.Bottom } | Measure-Object -Maximum).Maximum
    $dlg.ClientSize = New-Object System.Drawing.Size(($rechts + 12), ($unten + 12))

    $r = $dlg.ShowDialog()
    $dlg.Dispose()
    $r -eq 'OK'
}
#endregion

#region Bearbeiten-Dialog
function Show-ContactEditDialog([System.Data.DataRow]$Row) {
    # Frisch lesen statt aus der Tabelle: die Adressliste kann sich seit dem Laden
    # geändert haben, und sie ist hier die Arbeitsgrundlage.
    try { $kontakt = Get-MailContact -Identity $Row['Guid'] -ErrorAction Stop }
    catch {
        [System.Windows.Forms.MessageBox]::Show((Get-ToolText "Kontakt konnte nicht gelesen werden:`n`n$($_.Exception.Message)" "The contact could not be read:`n`n$($_.Exception.Message)"),
            (Get-ToolText 'Fehler' 'Error'), 'OK', 'Error') | Out-Null
        return $false
    }
    # Die Felder unten zeigen die Zeile; sie soll denselben Stand haben wie $kontakt.
    Set-ContactRow $Row $kontakt
    $nurLesen = Test-SyncedContact $kontakt

    # Arbeitskopie der Adressen; das Original wird erst beim Speichern angefasst.
    $adressen = New-Object System.Collections.ArrayList
    foreach ($p in $kontakt.EmailAddresses) { [void]$adressen.Add((ConvertFrom-ProxyAddress "$p")) }

    $form = New-Object System.Windows.Forms.Form -Property @{
        Text            = "$(if ($nurLesen) { Get-ToolText 'Kontakt ansehen' 'View contact' } else { Get-ToolText 'Kontakt bearbeiten' 'Edit contact' }) - $($Row['Name'])"
        ClientSize      = New-Object System.Drawing.Size(620, 466)
        StartPosition   = 'CenterParent'
        FormBorderStyle = 'FixedDialog'
        MaximizeBox     = $false
        MinimizeBox     = $false
        Font            = $font
        AutoScaleMode   = 'Font'
    }

    $y = 15
    if ($nurLesen) {
        $lblSync = New-Object System.Windows.Forms.Label -Property @{
            Text        = Get-ToolText ("Nur lesbar: Dieser Kontakt wird aus dem lokalen Active Directory synchronisiert. Ändere ihn dort, " +
                          "am besten auf dem lokalen Exchange-Server mit Set-MailContact oder im Exchange Admin Center. " +
                          "Die nächste Synchronisierung überträgt die Änderung nach Exchange Online.") `
                          ("Read-only: This contact is synchronized from the local Active Directory. Change it there, " +
                          "preferably on the local Exchange server with Set-MailContact or in the Exchange admin center. " +
                          "The next synchronization transfers the change to Exchange Online.")
            Location    = New-Object System.Drawing.Point(12, 12)
            MaximumSize = New-Object System.Drawing.Size(596, 0)
            AutoSize    = $true
            ForeColor   = [System.Drawing.Color]::Firebrick
        }
        $form.Controls.Add($lblSync)
        $y = $lblSync.Bottom + 12
    }
    $fields = @{}
    foreach ($f in @(
            @{ Key = 'Name';                 Label = 'Name:';                 ReadOnly = $true  }
            @{ Key = 'PrimarySmtpAddress';   Label = 'PrimarySmtpAddress:';   ReadOnly = $false }
            @{ Key = 'ExternalEmailAddress'; Label = 'ExternalEmailAddress:'; ReadOnly = $false })) {
        $form.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
                    Text = $f.Label; Location = New-Object System.Drawing.Point(12, ($y + 3)); AutoSize = $true }))
        $tb = New-Object System.Windows.Forms.TextBox -Property @{
            Text     = $Row[$f.Key]
            ReadOnly = $f.ReadOnly -or $nurLesen
            Location = New-Object System.Drawing.Point(160, $y)
            Width    = 448
        }
        $form.Controls.Add($tb)
        $fields[$f.Key] = $tb
        $y += 32
    }

    $chkAddProxy = New-Object System.Windows.Forms.CheckBox -Property @{
        Text     = (Get-ToolText 'Neue externe Adresse auch in EmailAddresses eintragen' 'Also add the new external address to EmailAddresses')
        Checked  = -not $nurLesen
        Enabled  = -not $nurLesen
        Location = New-Object System.Drawing.Point(160, $y)
        AutoSize = $true
    }
    $form.Controls.Add($chkAddProxy)
    $y += 30

    $form.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
                Text = 'EmailAddresses:'; Location = New-Object System.Drawing.Point(12, $y); AutoSize = $true }))
    $y += 23   # Labelhöhe 21 plus Luft, damit die Liste das Label nicht überlappt

    $lv = New-Object System.Windows.Forms.ListView -Property @{
        Location      = New-Object System.Drawing.Point(12, $y)
        Size          = New-Object System.Drawing.Size(596, 196)
        View          = 'Details'
        FullRowSelect = $true
        MultiSelect   = $false
        HideSelection = $false
        GridLines     = $true
    }
    [void]$lv.Columns.Add((Get-ToolText 'Typ' 'Type'), 70)
    [void]$lv.Columns.Add((Get-ToolText 'Adresse' 'Address'), 500)
    $form.Controls.Add($lv)
    $y += 204

    $btnAdd     = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Hinzufügen' 'Add');         Location = New-Object System.Drawing.Point(12, $y);  Width = 95 }
    $btnEdit    = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Ändern' 'Change');         Location = New-Object System.Drawing.Point(113, $y); Width = 95 }
    $btnDel     = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Entfernen' 'Remove');      Location = New-Object System.Drawing.Point(214, $y); Width = 95 }
    $btnPrimary = New-Object System.Windows.Forms.Button -Property @{ Text = (Get-ToolText 'Als primär' 'Set primary'); Location = New-Object System.Drawing.Point(315, $y); Width = 105 }
    $form.Controls.AddRange(@($btnAdd, $btnEdit, $btnDel, $btnPrimary))
    $y += 34

    # +2 statt +6: sonst sitzt das Label tiefer als die Schaltflaechen daneben und
    # verschiebt den unteren Rand des Dialogs.
    $lblInfo = New-Object System.Windows.Forms.Label -Property @{
        Location = New-Object System.Drawing.Point(12, ($y + 2)); AutoSize = $true
        ForeColor = [System.Drawing.SystemColors]::GrayText }
    $form.Controls.Add($lblInfo)

    $btnSave = New-Object System.Windows.Forms.Button -Property @{
        Text = (Get-ToolText 'Speichern...' 'Save...'); Location = New-Object System.Drawing.Point(430, $y); Width = 85 }
    $btnCancel = New-Object System.Windows.Forms.Button -Property @{
        Text = (Get-ToolText 'Abbrechen' 'Cancel'); Location = New-Object System.Drawing.Point(523, $y); Width = 85; DialogResult = 'Cancel' }
    $form.Controls.AddRange(@($btnSave, $btnCancel))
    $form.AcceptButton = $btnSave
    $form.CancelButton = $btnCancel
    if ($nurLesen) {
        $btnSave.Visible   = $false
        $btnCancel.Text    = (Get-ToolText 'Schließen' 'Close')
        $form.AcceptButton = $btnCancel
    }

    # --- Liste und Primärfeld halten sich gegenseitig aktuell ---------------------
    function Update-AddressList([switch]$KeepPrimaryField) {
        $lv.BeginUpdate()
        $lv.Items.Clear()
        foreach ($e in $adressen) {
            $typ = if ($e.IsSmtp) { if ($e.IsPrimary) { 'SMTP' } else { 'smtp' } } else { $e.Prefix }
            $it = New-Object System.Windows.Forms.ListViewItem($typ)
            [void]$it.SubItems.Add($e.Address)
            $it.Tag = $e
            if ($e.IsPrimary) { $it.Font = New-Object System.Drawing.Font($font, [System.Drawing.FontStyle]::Bold) }
            if (-not $e.IsSmtp) { $it.ForeColor = [System.Drawing.SystemColors]::GrayText }
            [void]$lv.Items.Add($it)
        }
        $lv.EndUpdate()

        $prim = @($adressen | Where-Object { $_.IsPrimary }) | Select-Object -First 1
        if ($prim -and -not $KeepPrimaryField) { $fields['PrimarySmtpAddress'].Text = $prim.Address }

        $andere = @($adressen | Where-Object { -not $_.IsSmtp }).Count
        $lblInfo.Text = (Get-ToolText "$($adressen.Count) Adressen" "$($adressen.Count) addresses") +
            $(if ($andere) { Get-ToolText ", davon $andere nicht bearbeitbar (X500/SIP)" ", $andere of them not editable (X500/SIP)" } else { '' })
    }

    function Get-SelectedEntry {
        if ($lv.SelectedItems.Count -eq 0) { return $null }
        $lv.SelectedItems[0].Tag
    }

    function Update-ButtonState {
        $e = Get-SelectedEntry
        $istSmtp = ($null -ne $e -and $e.IsSmtp -and -not $nurLesen)
        $btnAdd.Enabled     = -not $nurLesen
        $btnEdit.Enabled    = $istSmtp
        $btnDel.Enabled     = ($istSmtp -and -not $e.IsPrimary)   # die primäre nie ersatzlos entfernen
        $btnPrimary.Enabled = ($istSmtp -and -not $e.IsPrimary)
    }

    $lv.Add_SelectedIndexChanged({ Update-ButtonState })

    $btnAdd.Add_Click({
            $vorhanden = @($adressen | ForEach-Object { $_.Address.ToLowerInvariant() })
            $neu = Show-AddressPrompt -Title (Get-ToolText 'Adresse hinzufügen' 'Add address') -Vorhanden $vorhanden
            if (-not $neu) { return }
            [void]$adressen.Add([pscustomobject]@{ Prefix = 'smtp'; Address = $neu; IsPrimary = $false; IsSmtp = $true })
            Update-AddressList; Update-ButtonState
        })

    $btnEdit.Add_Click({
            $e = Get-SelectedEntry
            if (-not $e -or -not $e.IsSmtp) { return }
            $vorhanden = @($adressen | Where-Object { $_ -ne $e } | ForEach-Object { $_.Address.ToLowerInvariant() })
            $neu = Show-AddressPrompt -Title (Get-ToolText 'Adresse ändern' 'Change address') -Value $e.Address -Vorhanden $vorhanden
            if (-not $neu) { return }
            $e.Address = $neu
            Update-AddressList; Update-ButtonState
        })

    $btnDel.Add_Click({
            $e = Get-SelectedEntry
            if (-not $e -or -not $e.IsSmtp -or $e.IsPrimary) { return }
            $adressen.Remove($e)
            Update-AddressList; Update-ButtonState
        })

    $btnPrimary.Add_Click({
            $e = Get-SelectedEntry
            if (-not $e -or -not $e.IsSmtp) { return }
            foreach ($a in $adressen) { if ($a.IsSmtp) { $a.IsPrimary = $false } }
            $e.IsPrimary = $true
            Update-AddressList; Update-ButtonState
        })

    # Primärfeld geändert -> die primäre Adresse in der Liste zieht nach.
    $fields['PrimarySmtpAddress'].Add_Leave({
            # Ungültiges bleibt im Feld stehen, die Meldung kommt beim Speichern.
            if (Set-PrimaryEntry $adressen $fields['PrimarySmtpAddress'].Text) { return }
            Update-AddressList; Update-ButtonState
        })

    # Externe Adresse geändert -> auf Wunsch gleich sichtbar in die Liste, statt
    # sie nach dem Speichern unbemerkt nachzutragen.
    $fields['ExternalEmailAddress'].Add_Leave({
            if (-not $chkAddProxy.Checked) { return }
            Add-ExternalEntry $adressen $fields['ExternalEmailAddress'].Text (ConvertTo-PlainAddress $kontakt.ExternalEmailAddress)
            Update-AddressList -KeepPrimaryField; Update-ButtonState
        })

    $btnSave.Add_Click({
            $newExternal = $fields['ExternalEmailAddress'].Text.Trim()
            if (-not (Test-SmtpAddress $newExternal)) {
                [System.Windows.Forms.MessageBox]::Show((Get-ToolText "Ungültige Adresse: '$newExternal'" "Invalid address: '$newExternal'"), (Get-ToolText 'Fehler' 'Error'), 'OK', 'Warning') | Out-Null
                return
            }
            # Enter speichert, ohne dass das Feld den Fokus verliert. Deshalb beide Felder hier übernehmen.
            $problem = Set-PrimaryEntry $adressen $fields['PrimarySmtpAddress'].Text
            if ($problem) {
                [System.Windows.Forms.MessageBox]::Show($problem, (Get-ToolText 'Fehler' 'Error'), 'OK', 'Warning') | Out-Null
                [void]$fields['PrimarySmtpAddress'].Focus()
                return
            }
            if ($chkAddProxy.Checked) {
                Add-ExternalEntry $adressen $newExternal (ConvertTo-PlainAddress $kontakt.ExternalEmailAddress)
            }
            Update-AddressList; Update-ButtonState
            $prim = @($adressen | Where-Object { $_.IsPrimary })
            if ($prim.Count -ne 1) {
                [System.Windows.Forms.MessageBox]::Show(
                    (Get-ToolText "Es muss genau eine primäre Adresse geben, gefunden: $($prim.Count)." "There must be exactly one primary address, found: $($prim.Count)."), (Get-ToolText 'Fehler' 'Error'), 'OK', 'Warning') | Out-Null
                return
            }

            $neueListe = @($adressen | ForEach-Object { ConvertTo-ProxyAddress $_ })
            $alteListe = @($kontakt.EmailAddresses | ForEach-Object { "$_" })
            $alteExterne = ConvertTo-PlainAddress $kontakt.ExternalEmailAddress
            $adressenGeaendert = @(Compare-Object $alteListe $neueListe -CaseSensitive).Count -gt 0
            $externalChanged   = $newExternal -cne $alteExterne

            if (-not ($adressenGeaendert -or $externalChanged)) { $form.DialogResult = 'Cancel'; return }

            $aenderungen = @(Get-ContactChange $alteListe $neueListe $alteExterne $newExternal)
            if (-not (Show-ChangePreview $Row['Name'] $aenderungen)) { return }
            # Ohne Sicherung kein Speichern: Die alten Adressen stünden sonst nirgends mehr.
            try { Save-ContactBackup $kontakt }
            catch {
                [System.Windows.Forms.MessageBox]::Show(
                    (Get-ToolText "Die Sicherung ließ sich nicht schreiben, deshalb wurde nichts gespeichert:`n`n$($script:BackupPath)`n`n$($_.Exception.Message)" "The backup could not be written, so nothing was saved:`n`n$($script:BackupPath)`n`n$($_.Exception.Message)"),
                    (Get-ToolText 'Fehler' 'Error'), 'OK', 'Error') | Out-Null
                return
            }

            # EXO kennt bei Set-MailContact kein -PrimarySmtpAddress. Die vollständige
            # Sammlung mit genau einem gross geschriebenen SMTP: setzt sie mit - und
            # bildet zugleich Hinzufügen, Ändern und Entfernen in einem Schritt ab.
            $params = @{ Identity = $Row['Guid']; ErrorAction = 'Stop' }
            if ($externalChanged)   { $params.ExternalEmailAddress = $newExternal }
            if ($adressenGeaendert) { $params.EmailAddresses       = $neueListe }

            $form.Cursor = 'WaitCursor'
            try {
                Set-MailContact @params
                # neu einlesen, da Exchange ggf. abhängige Werte mitändert
                $current = Get-MailContact -Identity $Row['Guid'] -ErrorAction Stop
                Set-ContactRow $Row $current
                $form.DialogResult = 'OK'
            }
            catch {
                [System.Windows.Forms.MessageBox]::Show((Get-ToolText "Speichern fehlgeschlagen:`n`n$($_.Exception.Message)" "Save failed:`n`n$($_.Exception.Message)"), (Get-ToolText 'Fehler' 'Error'), 'OK', 'Error') | Out-Null
            }
            finally { $form.Cursor = 'Default' }
        })

    # Fenstergroesse aus dem Inhalt ableiten statt sie zu raten: mit
    # AutoScaleMode='Font' skaliert WinForms die Form, nicht aber fest
    # positionierte Controls - eine fest gesetzte ClientSize laesst je nach
    # Bildschirmskalierung einen breiten leeren Streifen rechts und unten stehen.
    # So bleibt ringsum derselbe Rand, unabhaengig von DPI und Schriftgroesse.
    $rand   = 12
    $rechts = ($form.Controls | ForEach-Object { $_.Right }  | Measure-Object -Maximum).Maximum
    $unten  = ($form.Controls | ForEach-Object { $_.Bottom } | Measure-Object -Maximum).Maximum
    $form.ClientSize = New-Object System.Drawing.Size(($rechts + $rand), ($unten + $rand))

    $form.Add_Shown({ Update-AddressList; Update-ButtonState })

    $result = $form.ShowDialog()
    $form.Dispose()
    $result -eq 'OK'
}
#endregion

#region Daten laden
$table = New-Object System.Data.DataTable
$columns + 'Guid' | ForEach-Object { [void]$table.Columns.Add($_) }

Set-LoadingText $ladeFenster (Get-ToolText "Kontakte aus $($script:ExoConnection.Organization) werden geladen..." "Loading contacts from $($script:ExoConnection.Organization)...")
# Importierte Cmdlets richten sich nicht nach der Fehlervorgabe des Skripts, daher -ErrorAction Stop.
# Eine leere oder halbe Liste sähe sonst aus, als gäbe es nicht mehr Kontakte.
try { $kontakte = @(Get-MailContact -ResultSize Unlimited -ErrorAction Stop) }
catch {
    $ladeFenster.Close()
    [System.Windows.Forms.MessageBox]::Show((Get-ToolText "Die Kontakte ließen sich nicht vollständig lesen:`n`n$($_.Exception.Message)" "The contacts could not be read in full:`n`n$($_.Exception.Message)"), (Get-ToolText 'Fehler' 'Error'), 'OK', 'Error') | Out-Null
    exit 1
}
foreach ($contact in $kontakte) {
    $row = $table.NewRow()
    $row['Guid'] = "$($contact.Guid)"
    Set-ContactRow $row $contact
    $table.Rows.Add($row)
}
#endregion

#region Auswahl-Dialog
$mainForm = New-Object System.Windows.Forms.Form -Property @{
    Text          = (Get-ToolText 'E-Mail-Kontakte' 'Mail contacts') + " - $($script:ExoConnection.Organization)  -  $script:BlogUrl"
    ClientSize    = New-Object System.Drawing.Size(1100, 600)
    MinimumSize   = New-Object System.Drawing.Size(600, 300)
    StartPosition = 'CenterScreen'
    Font          = $font
    AutoScaleMode = 'Font'
}

$grid = New-Object System.Windows.Forms.DataGridView -Property @{
    Dock                  = 'Fill'
    DataSource            = $table.DefaultView
    ReadOnly              = $true
    AllowUserToAddRows    = $false
    AllowUserToDeleteRows = $false
    SelectionMode         = 'FullRowSelect'
    MultiSelect           = $false
    RowHeadersVisible     = $false
    AutoSizeColumnsMode   = 'Fill'
    BackgroundColor       = [System.Drawing.SystemColors]::Window
}

$topPanel = New-Object System.Windows.Forms.Panel -Property @{ Dock = 'Top'; Size = New-Object System.Drawing.Size(1100, 38) }
$topPanel.Controls.Add((New-Object System.Windows.Forms.Label -Property @{
            Text = (Get-ToolText 'Filter:' 'Filter:'); Location = New-Object System.Drawing.Point(10, 11); AutoSize = $true }))
$txtFilter = New-Object System.Windows.Forms.TextBox -Property @{
    Location = New-Object System.Drawing.Point(60, 8)
    Width    = 1000
    Anchor   = 'Top, Left, Right'
}
$btnClearFilter = New-Object System.Windows.Forms.Button -Property @{
    Text     = '✕'
    Location = New-Object System.Drawing.Point(1064, 7)
    Size     = New-Object System.Drawing.Size(26, 25)
    Anchor   = 'Top, Right'
    TabStop  = $false
}
$topPanel.Controls.AddRange(@($txtFilter, $btnClearFilter))

# Synchronisierte Kontakte grau: Sie lassen sich hier nur ansehen.
$grid.Add_CellFormatting({
        if ($_.RowIndex -ge 0 -and $grid.Rows[$_.RowIndex].Cells['Herkunft'].Value -eq 'Synchronisiert') {
            $_.CellStyle.ForeColor = [System.Drawing.SystemColors]::GrayText
        }
    })

$bottomPanel = New-Object System.Windows.Forms.Panel -Property @{ Dock = 'Bottom'; Size = New-Object System.Drawing.Size(1100, 42) }
$lblCount = New-Object System.Windows.Forms.Label -Property @{
    Location = New-Object System.Drawing.Point(10, 14); AutoSize = $true }
$lblStatus = New-Object System.Windows.Forms.Label -Property @{
    Location  = New-Object System.Drawing.Point(220, 14)
    AutoSize  = $true
    ForeColor = [System.Drawing.Color]::Green
    Font      = New-Object System.Drawing.Font($font, [System.Drawing.FontStyle]::Bold)
}
$statusTimer = New-Object System.Windows.Forms.Timer -Property @{ Interval = 5000 }
$statusTimer.Add_Tick({ $statusTimer.Stop(); $lblStatus.Text = '' })
$btnEdit = New-Object System.Windows.Forms.Button -Property @{
    Text = (Get-ToolText 'Bearbeiten...' 'Edit...'); Width = 100; Location = New-Object System.Drawing.Point(885, 8); Anchor = 'Bottom, Right' }
$btnClose = New-Object System.Windows.Forms.Button -Property @{
    Text = (Get-ToolText 'Schließen' 'Close'); Width = 100; Location = New-Object System.Drawing.Point(990, 8); Anchor = 'Bottom, Right'; DialogResult = 'Cancel' }
$bottomPanel.Controls.AddRange(@($lblCount, $lblStatus, $btnEdit, $btnClose))

# Reihenfolge wichtig: Fill-Control zuerst hinzufügen, damit Top/Bottom korrekt docken
$mainForm.Controls.AddRange(@($grid, $topPanel, $bottomPanel))
$mainForm.CancelButton = $btnClose

function Update-Count {
    $lblCount.Text = Get-ToolText "$($table.DefaultView.Count) von $($table.Rows.Count) Kontakten" "$($table.DefaultView.Count) of $($table.Rows.Count) contacts"
}

function Edit-SelectedContact {
    if ($null -eq $grid.CurrentRow) { return }
    $dataRow = $grid.CurrentRow.DataBoundItem.Row
    if (Show-ContactEditDialog $dataRow) {
        Update-Count
        # kurzes, nicht-blockierendes Erfolgs-Feedback; Fehler kommen als MessageBox aus dem Dialog
        $lblStatus.Text = Get-ToolText "✔ Kontakt '$($dataRow['Name'])' gespeichert" "✔ Contact '$($dataRow['Name'])' saved"
        $statusTimer.Stop()
        $statusTimer.Start()
    }
}

$txtFilter.Add_TextChanged({
        $t = ConvertTo-LikeLiteral $txtFilter.Text
        $table.DefaultView.RowFilter = if ($t) { ($columns | ForEach-Object { "[$_] LIKE '%$t%'" }) -join ' OR ' } else { '' }
        Update-Count
    })
$txtFilter.Add_KeyDown({
        if ($_.KeyCode -eq 'Escape' -and $txtFilter.Text) { $txtFilter.Clear(); $_.SuppressKeyPress = $true }
        elseif ($_.KeyCode -eq 'Down') { $grid.Focus(); $_.Handled = $true }
        elseif ($_.KeyCode -eq 'Enter') { Edit-SelectedContact; $_.SuppressKeyPress = $true }
    })
$btnClearFilter.Add_Click({ $txtFilter.Clear(); $txtFilter.Focus() })
$grid.Add_CellDoubleClick({ if ($_.RowIndex -ge 0) { Edit-SelectedContact } })
$grid.Add_KeyDown({ if ($_.KeyCode -eq 'Enter') { Edit-SelectedContact; $_.Handled = $true } })
$btnEdit.Add_Click({ Edit-SelectedContact })

$mainForm.Add_Shown({
        $grid.Columns['Guid'].Visible = $false
        # Nur die Anzeige-Beschriftung wechselt die Sprache; der Spaltenname 'Herkunft' bleibt
        # als Datenschlüssel stehen (RowFilter, CellFormatting, Tests greifen darauf zu).
        $grid.Columns['Herkunft'].HeaderText = Get-ToolText 'Herkunft' 'Source'
        Update-Count
        $mainForm.Activate()
        $txtFilter.Focus()
    })

# Vor ShowDialog schließen: Das aktive Fenster wird Besitzer der Liste und nähme sie sonst mit.
$ladeFenster.Close()
[void]$mainForm.ShowDialog()
$statusTimer.Dispose()
$mainForm.Dispose()
#endregion
