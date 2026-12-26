#Requires -Version 5.1

<#
.SYNOPSIS
    Read-only check: do the Exchange attributes in on-premises AD match Exchange Online?
    Explains every finding and ends with one verdict: GREEN, YELLOW, RED or INCOMPLETE.

.DESCRIPTION
    After moving Exchange-attribute management to the cloud (IsExchangeCloudManaged), the Cloud Sync
    job "EXO to AD attribute sync" writes values back to AD. Microsoft warns: if a mailbox is switched
    too early after a move, stale recipient-type values from the cloud can overwrite the correct
    remote-mailbox values in AD.

    For every directory-synced mailbox the script compares:
      - msExchRecipientTypeDetails in AD with the expected value for the mailbox type in Exchange Online
      - mail in AD with the primary address in Exchange Online
      - the primary SMTP address in proxyAddresses with the primary address in Exchange Online

    Mailboxes are matched to AD objects in this order (column "MatchedBy"):
      1. Exchange GUID     (EXO: ExchangeGuid, AD: msExchMailboxGuid). Often missing in AD for mailboxes
                           that were created in the cloud with New-RemoteMailbox.
      2. Entra object ID   (EXO: ExternalDirectoryObjectId, AD: msDS-ExternalDirectoryObjectId, written
                           by Entra Connect's Exchange hybrid writeback as "User_<id>").
      3. UPN               (userPrincipalName), as a last resort.

    Weighting: addresses decide the verdict, because local applications read them. The recipient type
    in AD only matters while an on-premises Exchange server still runs or if management is switched
    back. Exception: a cloud-managed mailbox with a wrong type AFTER writeback is exactly Microsoft's
    warning case and turns the verdict RED.

    The script changes nothing, neither in AD nor in Exchange Online.

    Output and prompts appear in German or English, depending on the Windows display language.

.PARAMETER BeforeWriteback
    Run BEFORE setting up the writeback. Without any parameter the script asks for it; use
    -BeforeWriteback:$false to say "already set up" without being asked. Findings are worded as a preview ("the writeback would change
    this in AD") instead of a result. Limit: the writeback reads its source values from Entra ID; a
    stale recipient type there is not visible from outside. As a last check before "Start provisioning",
    run "Provision on demand" for one or two test users (this really writes for those users).

.PARAMETER AdServer
    Domains or DCs to search. Default: all domains of the current forest.

.PARAMETER ExtraServer
    Additional domains/DCs, e.g. from another forest. Queried with -Credential.

.PARAMETER Credential
    Credentials for -ExtraServer.

.PARAMETER OutFile
    Result as CSV. Default: .\Writeback-Check_<timestamp>.csv

.PARAMETER UserPrincipalName
    Optional: admin account for the Exchange Online sign-in.

.EXAMPLE
    .\Test-ExchangeAttributeWriteback.ps1
    .\Test-ExchangeAttributeWriteback.ps1 -BeforeWriteback
    .\Test-ExchangeAttributeWriteback.ps1 -BeforeWriteback:$false
    .\Test-ExchangeAttributeWriteback.ps1 -ExtraServer dc01.fabrikam.com -Credential (Get-Credential)

.NOTES
    Windows PowerShell 5.1 or PowerShell 7, ExchangeOnlineManagement >= 3.6.0, RSAT ActiveDirectory module.
    Exit code: 0 = green, 1 = yellow, 2 = red, 3 = incomplete or not evaluable.
#>
[CmdletBinding()]
param(
    [switch]       $BeforeWriteback,
    [string[]]     $AdServer,
    [string[]]     $ExtraServer,
    [pscredential] $Credential,
    [string]       $OutFile = ".\Writeback-Check_$(Get-Date -Format 'yyyyMMdd_HHmmss').csv",
    [string]       $UserPrincipalName
)

$script:Version = '1.2.0'
$ErrorActionPreference = 'Stop'
# Keep the window open after "Run with PowerShell", so that the reason can be read.
trap { Write-Host "$_" -ForegroundColor Red; Wait-ToolWindow; break }

# Prerequisites. The block between the markers comes from build/Prolog.Exo.ps1
# and is maintained by build/Sync-Prolog.ps1 - do not edit by hand.
$script:RequiredModuleVersion = '3.6.0'
$script:RequiredCmdlets       = @('Get-Mailbox')
$script:ToolIsGui             = $false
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

# --- Before the sign-in -----------------------------------------------------------------------

function Test-ElevatedSession {
    $me = New-Object Security.Principal.WindowsPrincipal ([Security.Principal.WindowsIdentity]::GetCurrent())
    $me.IsInRole([Security.Principal.WindowsBuiltInRole]::Administrator)
}

function Test-ServerSystem { (Get-CimInstance Win32_OperatingSystem -ErrorAction Stop).ProductType -ne 1 }

# The ActiveDirectory module is a Windows feature, not a gallery module. With elevated rights the
# script offers to install it, otherwise it names the command.
function Initialize-AdModule {
    if (Get-Command Get-ADUser -ErrorAction SilentlyContinue) { return }
    if (Get-Module -ListAvailable ActiveDirectory) { Import-Module ActiveDirectory -ErrorAction Stop; return }

    $server  = Test-ServerSystem
    $command = if ($server) { 'Install-WindowsFeature RSAT-AD-PowerShell' }
               else { 'Add-WindowsCapability -Online -Name Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0' }
    if ((Test-ElevatedSession) -and (Read-ToolYesNo -Prompt (Get-ToolText "Das ActiveDirectory-Modul (RSAT) fehlt. Jetzt installieren? Das dauert ein paar Minuten.`n  $command`n" `
                                                                           "The ActiveDirectory module (RSAT) is missing. Install it now? This takes a few minutes.`n  $command`n"))) {
        try {
            if ($server) { $null = Install-WindowsFeature RSAT-AD-PowerShell -ErrorAction Stop }
            else { $null = Add-WindowsCapability -Online -Name 'Rsat.ActiveDirectory.DS-LDS.Tools~~~~0.0.1.0' -ErrorAction Stop }
            Import-Module ActiveDirectory -ErrorAction Stop
        } catch { throw (Get-ToolText "Das ActiveDirectory-Modul ließ sich nicht installieren: $($_.Exception.Message)`nVon Hand, in einem PowerShell-Fenster als Administrator: $command" `
                                      "The ActiveDirectory module could not be installed: $($_.Exception.Message)`nBy hand, in an elevated PowerShell window: $command") }
        return
    }
    throw (Get-ToolText "Das ActiveDirectory-Modul (RSAT) fehlt. In einem PowerShell-Fenster als Administrator installieren, dann erneut starten:`n    $command" `
                        "The ActiveDirectory module (RSAT) is missing. Install it in an elevated PowerShell window, then start again:`n    $command")
}
Initialize-AdModule

# The wrong mode turns a normal finding into a wrong RED, so it is asked for and always shown.
if ($PSBoundParameters.Count -eq 0 -and (Test-ToolInteractive)) {
    $BeforeWriteback = -not (Read-ToolYesNo -Prompt (Get-ToolText 'Ist der Writeback (Auftrag "EXO to AD attribute sync") schon eingerichtet?' 'Is the writeback ("EXO to AD attribute sync" job) already set up?'))
    Write-Host "$(Get-ToolText 'Nächstes Mal direkt' 'Next time directly'): .\Test-ExchangeAttributeWriteback.ps1 -BeforeWriteback$(if (-not $BeforeWriteback) { ':$false' })" -ForegroundColor DarkGray
}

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

# --- Lookup tables --------------------------------------------------------------------------

# Expected msExchRecipientTypeDetails in AD for a mailbox that lives in Exchange Online.
function Get-ExpectedAdType {
    param([string]$ExoType)
    switch ($ExoType) {
        'UserMailbox'      { [int64]2147483648 }    # RemoteUserMailbox
        'SharedMailbox'    { [int64]34359738368 }   # RemoteSharedMailbox
        'RoomMailbox'      { [int64]8589934592 }    # RemoteRoomMailbox
        'EquipmentMailbox' { [int64]17179869184 }   # RemoteEquipmentMailbox
        default            { $null }
    }
}

function Get-AdTypeName {
    param($Value)
    if ($null -eq $Value) { return '' }
    $name = switch ([int64]$Value) {
        1           { Get-ToolText 'UserMailbox, also Postfach on-premises!' 'UserMailbox, i.e. mailbox on-premises!' }
        4           { 'SharedMailbox on-premises!' }
        16          { 'RoomMailbox on-premises!' }
        32          { 'EquipmentMailbox on-premises!' }
        128         { 'MailUser' }
        2147483648  { 'RemoteUserMailbox' }
        8589934592  { 'RemoteRoomMailbox' }
        17179869184 { 'RemoteEquipmentMailbox' }
        34359738368 { 'RemoteSharedMailbox' }
        default     { Get-ToolText 'unbekannt' 'unknown' }
    }
    "$Value ($name)"
}

# One entry per finding code: severity and what it means / what to do.
# Severity: OK | INFO (shown, does not affect the verdict) | WARN | FAIL | NOMATCH
function Get-FindingCatalog {
    param([switch]$BeforeWriteback)
    $c = [ordered]@{
        'OK-Cloud' = @{ Severity = 'OK'; Text = Get-ToolText `
            ('Cloud-verwaltet; AD hat den richtigen Remote-Typ, mail und die primäre Adresse. ' +
             'Der Writeback hat nichts Falsches ins AD geschrieben.') `
            ('Cloud-managed; AD has the right remote type, mail and primary address. ' +
             'The writeback has not written anything wrong to AD.') }
        'OK-OnPrem' = @{ Severity = 'OK'; Text = Get-ToolText `
            ('Noch on-premises verwaltet (IsExchangeCloudManaged = False) und die Werte stimmen überein. ' +
             'Der Writeback betrifft dieses Postfach erst nach dem Umschalten.') `
            ('Still managed on-premises (IsExchangeCloudManaged = False) and the values match. ' +
             'The writeback only affects this mailbox after it is switched.') }
        'TYPE-WRONG-Cloud' = @{ Severity = 'FAIL'; Text = Get-ToolText `
            ('Cloud-verwaltet, aber das AD trägt nicht den Remote-Typ, der zum Postfach in Exchange Online passt. ' +
             'Das ist der Fall, vor dem Microsoft warnt: veraltete Cloud-Werte haben die Remote-Postfach-Werte im AD überschrieben. ' +
             'Wichtig, solange noch ein on-premises Exchange-Server läuft (er behandelt das Objekt als lokal) und falls die Verwaltung je zurückgeschaltet wird. ' +
             'Zu tun: herausfinden, wann das Postfach verschoben und wann es umgeschaltet wurde, die AD-Werte korrigieren, erst dann weitere Postfächer umschalten.') `
            ('Cloud-managed, but AD does not hold the remote type that matches the mailbox in Exchange Online. ' +
             'This is the case Microsoft warns about: stale cloud values overwrote the remote-mailbox values in AD. ' +
             'Matters while an on-premises Exchange server still runs (it treats the object as local) and if management is ever switched back. ' +
             'To do: find out when the mailbox was moved and when it was switched, correct the AD values, only then switch further mailboxes.') }
        'TYPE-MISMATCH-OnPrem' = @{ Severity = 'INFO'; Text = Get-ToolText `
            ('Noch on-premises verwaltet, und der Typ im AD passt nicht zu Exchange Online, z.B. in der Cloud in ein Shared-Postfach ' +
             'umgewandelt, ohne on-premises nachzuziehen. Kein Writeback-Problem und für den Mailfluss ohne Belang. ' +
             'Aufräum-Empfehlung, solange Exchange noch läuft: z.B. Set-RemoteMailbox -Type Shared on-premises.') `
            ('Still managed on-premises, and the type in AD does not match Exchange Online, e.g. converted to a shared mailbox ' +
             'in the cloud without updating on-premises. Not a writeback problem and irrelevant for mail flow. ' +
             'Clean-up recommendation while Exchange still runs: e.g. Set-RemoteMailbox -Type Shared on-premises.') }
        'TYPE-NO-TARGET' = @{ Severity = 'INFO'; Text = Get-ToolText `
            'Das Skript hat für diesen Exchange-Online-Postfachtyp keinen erwarteten AD-Wert. Nicht bewertet.' `
            'The script has no expected AD value for this Exchange Online mailbox type. Not evaluated.' }
        'MAIL-DIFF' = @{ Severity = 'WARN'; Text = Get-ToolText `
            ('Der Typ passt, aber mail im AD weicht von der primären Adresse in Exchange Online ab (die primäre proxyAddress passt). ' +
             'Bei cloud-verwalteten Postfächern typisch, wenn der Writeback-Auftrag vor dem 2026-08-03 angelegt wurde: ' +
             'Microsoft zufolge fehlt dann das Mapping Mail -> mail ("Restore default mappings" ergänzt es, setzt aber eigene Anpassungen zurück).') `
            ('Type is fine, but mail in AD differs from the primary address in Exchange Online (primary proxyAddress matches). ' +
             'For cloud-managed mailboxes this is typical when the writeback job was created before 2026-08-03: ' +
             'Microsoft says the Mail -> mail mapping is missing then ("Restore default mappings" adds it, but resets your own customizations).') }
        'ADDRESS-DIFF' = @{ Severity = 'WARN'; Text = Get-ToolText `
            ('Die primäre SMTP-Adresse in proxyAddresses weicht von Exchange Online ab. Lokale Anwendungen, die das AD lesen, sehen die alte Adresse. ' +
             'Cloud-verwaltet: den Writeback prüfen (Provisioning-Protokoll des Auftrags). On-premises verwaltet: die Adresse wurde vermutlich ' +
             'direkt in der Cloud geändert, oder die Synchronisierung hängt.') `
            ('The primary SMTP address in proxyAddresses differs from Exchange Online. Local applications that read AD see the old address. ' +
             'Cloud-managed: check the writeback (provisioning log of the job). On-premises managed: the address was probably changed ' +
             'directly in the cloud, or synchronization is stuck.') }
        'NOT-IN-AD' = @{ Severity = 'NOMATCH'; Text = Get-ToolText `
            ('Kein AD-Objekt mit einem Exchange-Empfängertyp passt über Exchange-GUID, Entra-Objekt-ID oder UPN in den durchsuchten Domänen. Nicht bewertbar. ' +
             'Häufige Gründe: Das Objekt liegt in einer Domäne oder einem Forest, der nicht durchsucht wurde (-ExtraServer); ' +
             'das Konto wurde im AD ohne Exchange-Attribute angelegt, und das Postfach existiert nur über eine Lizenz in der Cloud.') `
            ('No AD object with an Exchange recipient type matches by Exchange GUID, Entra object ID or UPN in the searched domains. Not evaluable. ' +
             'Common reasons: the object lives in a domain or forest that was not searched (-ExtraServer); ' +
             'the account was created in AD without Exchange attributes and the mailbox only exists through a license in the cloud.') }
    }
    if ($BeforeWriteback) {
        $c['OK-Cloud'].Text = Get-ToolText `
            'Cloud-verwaltet; Empfängertyp, mail und primäre Adresse stimmen bereits überein. Weitere Attribute wurden nicht verglichen.' `
            'Cloud-managed; recipient type, mail and primary address already match. Other attributes were not compared.'
        $c['TYPE-WRONG-Cloud'].Severity = 'WARN'
        $c['TYPE-WRONG-Cloud'].Text = Get-ToolText `
            ('Cloud-verwaltet, aber das AD trägt noch nicht den Remote-Typ, der zu Exchange Online passt. Ohne Writeback bleibt es so; ' +
             'mit Writeback wird es überschrieben, und mit welchem Wert lässt sich von außen nicht zuverlässig vorhersagen. ' +
             'Zu tun: klären, warum das AD abweicht, und "Provision on demand" für dieses Postfach als erste Probe verwenden.') `
            ('Cloud-managed, but AD does not yet hold the remote type that matches Exchange Online. Without writeback it stays like this; ' +
             'with writeback it is overwritten, and with which value cannot be predicted reliably from outside. ' +
             'To do: clarify why AD differs and use "Provision on demand" for this mailbox as the first check.')
        $c['MAIL-DIFF'].Text = Get-ToolText `
            ('mail im AD weicht von der primären Adresse in Exchange Online ab. Bei cloud-verwalteten Postfächern setzt der Writeback mail ' +
             'im AD auf den Cloud-Wert (Aufträge ab dem 2026-08-03). Prüfen, ob das gewollt ist, z.B. wenn lokale Anwendungen mail lesen.') `
            ('mail in AD differs from the primary address in Exchange Online. For cloud-managed mailboxes the writeback will set mail ' +
             'in AD to the cloud value (jobs created from 2026-08-03). Check whether that is wanted, e.g. if local applications read mail.')
        $c['ADDRESS-DIFF'].Text = Get-ToolText `
            ('Die primäre SMTP-Adresse in proxyAddresses weicht von Exchange Online ab. Bei cloud-verwalteten Postfächern bringt der Writeback ' +
             'proxyAddresses im AD auf den Cloud-Stand. Adressen, die nur im AD existieren, sind danach weg. Prüfen, ob das gewollt ist.') `
            ('The primary SMTP address in proxyAddresses differs from Exchange Online. For cloud-managed mailboxes the writeback will bring ' +
             'proxyAddresses in AD to the cloud state. Addresses that exist only in AD will be gone afterwards. Check whether that is wanted.')
    }
    $c
}

# --- AD index -------------------------------------------------------------------------------

function New-AdIndex {
    # Builds three lookup tables from AD user objects. Keys: Guid, Entra object ID (lower case, without
    # the "User_" prefix), UPN (lower case).
    param([object[]]$AdUser)
    $ix = @{ Guid = @{}; Ext = @{}; Upn = @{} }
    foreach ($u in $AdUser) {
        if ($u.msExchMailboxGuid) { $ix.Guid[[guid][byte[]]$u.msExchMailboxGuid] = $u }
        $ext = [string]$u.'msDS-ExternalDirectoryObjectId'
        if ($ext) { $ix.Ext[($ext -replace '^User_').ToLower()] = $u }
        if ($u.userPrincipalName) { $ix.Upn[([string]$u.userPrincipalName).ToLower()] = $u }
    }
    $ix
}

function Find-AdUser {
    param($Mailbox, $Index)
    if ($Mailbox.ExchangeGuid) {
        $u = $Index.Guid[[guid]$Mailbox.ExchangeGuid]
        if ($u) { return @{ User = $u; MatchedBy = 'ExchangeGuid' } }
    }
    if ($Mailbox.ExternalDirectoryObjectId) {
        $u = $Index.Ext[([string]$Mailbox.ExternalDirectoryObjectId).ToLower()]
        if ($u) { return @{ User = $u; MatchedBy = 'EntraObjectId' } }
    }
    if ($Mailbox.UserPrincipalName) {
        $u = $Index.Upn[([string]$Mailbox.UserPrincipalName).ToLower()]
        if ($u) { return @{ User = $u; MatchedBy = 'UPN' } }
    }
    @{ User = $null; MatchedBy = '' }
}

# --- Comparison -----------------------------------------------------------------------------

function Get-MailboxFinding {
    param($Mailbox, $Index, $Catalog)
    $cloud = [string]$Mailbox.IsExchangeCloudManaged -eq 'True'
    $hit = Find-AdUser -Mailbox $Mailbox -Index $Index
    $u = $hit.User
    $expected = Get-ExpectedAdType -ExoType ([string]$Mailbox.RecipientTypeDetails)
    $actual = if ($u -and $null -ne $u.msExchRecipientTypeDetails) { [int64]$u.msExchRecipientTypeDetails } else { $null }
    $primary = [string]$Mailbox.PrimarySmtpAddress
    $proxyPrimary = if ($u) { [string](@($u.proxyAddresses) | Where-Object { $_ -cmatch '^SMTP:' } | Select-Object -First 1) -replace '^SMTP:' } else { '' }
    $mail = if ($u) { [string]$u.mail } else { '' }

    # Microsoft's warning case wins over everything else; then addresses (they matter for operation);
    # an on-premises type mismatch is only a clean-up note.
    $typeKnown = $null -ne $expected
    $code = if (-not $u) { 'NOT-IN-AD' }
        elseif ($cloud -and $typeKnown -and $actual -ne $expected) { 'TYPE-WRONG-Cloud' }
        elseif ($proxyPrimary -ne $primary) { 'ADDRESS-DIFF' }
        elseif ($mail -ne $primary) { 'MAIL-DIFF' }
        elseif (-not $typeKnown) { 'TYPE-NO-TARGET' }
        elseif ($actual -ne $expected) { 'TYPE-MISMATCH-OnPrem' }
        elseif ($cloud) { 'OK-Cloud' } else { 'OK-OnPrem' }

    [pscustomobject]@{
        Finding         = $code
        Severity        = $Catalog[$code].Severity
        UPN             = [string]$Mailbox.UserPrincipalName
        MatchedBy       = $hit.MatchedBy
        CloudManaged    = $cloud
        ExoType         = [string]$Mailbox.RecipientTypeDetails
        AdTypeActual    = Get-AdTypeName $actual
        AdTypeExpected  = Get-AdTypeName $expected
        PrimaryExo      = $primary
        MailAd          = $mail
        PrimaryProxyAd  = $proxyPrimary
        Meaning         = $Catalog[$code].Text
    }
}

function Get-OverallVerdict {
    # Returns verdict, exit code and the sentence to print.
    param([object[]]$Finding, [int]$SearchedServers, [switch]$BeforeWriteback, [string]$Organization)
    $all       = @($Finding)
    $fail      = @($all | Where-Object Severity -eq 'FAIL').Count
    $warn      = @($all | Where-Object Severity -eq 'WARN').Count
    $nomatch   = @($all | Where-Object Severity -eq 'NOMATCH').Count
    $evaluated = @($all | Where-Object { $_.Severity -ne 'NOMATCH' -and $_.Finding -ne 'TYPE-NO-TARGET' }).Count
    $cloudOk   = @($all | Where-Object Finding -eq 'OK-Cloud').Count
    $total     = $all.Count

    if (-not $total) {
        return @{ Verdict = 'NOT EVALUABLE'; ExitCode = 3; Text = Get-ToolText `
            "Exchange Online hat kein verzeichnissynchronisiertes Postfach zurückgegeben. Verbunden mit $Organization - der richtige Tenant?" `
            "Exchange Online returned no directory-synced mailbox. Connected to $Organization - right tenant?" }
    }
    if (-not $SearchedServers -or -not $evaluated) {
        return @{ Verdict = 'NOT EVALUABLE'; ExitCode = 3; Text = Get-ToolText `
            'Es konnte kein einziges Postfach mit dem AD verglichen werden (AD nicht lesbar oder keine Treffer). Das ist NICHT grün.' `
            'Not a single mailbox could be compared with AD (AD not readable or no matches). This is NOT green.' }
    }
    if ($fail) {
        return @{ Verdict = 'RED'; ExitCode = 2; Text = Get-ToolText `
            "$fail cloud-verwaltete(s) Postfach/Postfächer mit falschem Empfängertyp im AD. Siehe TYPE-WRONG-Cloud." `
            "$fail cloud-managed mailbox(es) with a wrong recipient type in AD. See TYPE-WRONG-Cloud." }
    }
    if ($warn) {
        $t = Get-ToolText `
            "$warn Adressabweichung(en), kein Fehlschlag. Jede Warnung oben nennt ihre Bedeutung und was zu tun ist." `
            "$warn address difference(s), no failure. Each warning above says what it means and what to do."
        if ($nomatch) { $t += Get-ToolText " Zusätzlich konnten $nomatch von $total Postfächern nicht zugeordnet werden (NOT-IN-AD)." " In addition, $nomatch of $total mailboxes could not be matched (NOT-IN-AD)." }
        return @{ Verdict = 'YELLOW'; ExitCode = 1; Text = $t }
    }
    if ($nomatch) {
        return @{ Verdict = 'INCOMPLETE'; ExitCode = 3; Text = Get-ToolText `
            ("Nur $evaluated von $total Postfächern bewertet, ohne Fehlschläge oder Warnungen. $nomatch konnten nicht zugeordnet werden (NOT-IN-AD). " +
             'Das ist NICHT grün: zuerst die fehlenden Domänen/Forests (-ExtraServer) ergänzen oder den Grund klären.') `
            ("Only $evaluated of $total mailboxes evaluated, without failures or warnings. $nomatch could not be matched (NOT-IN-AD). " +
             'This is NOT green: add the missing domains/forests (-ExtraServer) or clarify the reason first.') }
    }
    $t = if ($BeforeWriteback) {
        Get-ToolText `
            "Alle $cloudOk cloud-verwalteten Postfächer passen im AD schon zu Exchange Online; die Adressen passen für alle $evaluated bewerteten Postfächer. Weitere Attribute wurden nicht verglichen. Letzte Probe vor 'Start provisioning': 'Provision on demand' für ein oder zwei Testbenutzer." `
            "All $cloudOk cloud-managed mailboxes already match Exchange Online in AD; addresses match for all $evaluated evaluated mailboxes. Other attributes were not compared. Last check before 'Start provisioning': 'Provision on demand' for one or two test users."
    } else {
        Get-ToolText `
            "Alle $cloudOk cloud-verwalteten Postfächer haben im AD den richtigen Remote-Typ und passende Adressen; die Adressen passen für alle $evaluated bewerteten Postfächer." `
            "All $cloudOk cloud-managed mailboxes have the right remote type and matching addresses in AD; addresses match for all $evaluated evaluated mailboxes."
    }
    @{ Verdict = 'GREEN'; ExitCode = 0; Text = $t }
}

# --- Main -----------------------------------------------------------------------------------

# Titelzeile der Konsole: Werkzeugname in der gewählten Sprache plus Blog-Adresse.
$script:BlogUrl = 'https://blog.zarenko.net'
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'Attribut-Rückschreibung prüfen' 'Exchange attribute writeback check') + "  -  $script:BlogUrl" } catch { }

Write-Host (Get-ToolText "Mit Exchange Online verbunden: $($script:ExoConnection.Organization) als $($script:ExoConnection.UserPrincipalName)" `
                         "Connected to Exchange Online: $($script:ExoConnection.Organization) as $($script:ExoConnection.UserPrincipalName)") -ForegroundColor Cyan

$catalog = Get-FindingCatalog -BeforeWriteback:$BeforeWriteback

# -ErrorAction Stop: Exchange Online cmdlets ignore $ErrorActionPreference of this script. A query that
# breaks off would otherwise leave a shorter list, and the verdict would cover only that part.
$exo = @(Get-Mailbox -ResultSize Unlimited -Filter "IsDirSynced -eq `$true" -ErrorAction Stop |
    Select-Object UserPrincipalName, ExchangeGuid, ExternalDirectoryObjectId, RecipientTypeDetails, IsExchangeCloudManaged, PrimarySmtpAddress)
Write-Host (Get-ToolText "Exchange Online: $($exo.Count) verzeichnissynchronisierte Postfächer gelesen" "Exchange Online: $($exo.Count) directory-synced mailboxes read")

if (-not $AdServer) { $AdServer = @((Get-ADForest -ErrorAction Stop).Domains) }
$props = 'msExchMailboxGuid', 'msExchRecipientTypeDetails', 'mail', 'proxyAddresses', 'msDS-ExternalDirectoryObjectId', 'userPrincipalName'
$adUsers = New-Object System.Collections.Generic.List[object]
$searched = @()
foreach ($srv in @($AdServer) + @($ExtraServer)) {
    if (-not $srv) { continue }
    $p = @{ Server = $srv; Filter = 'msExchRecipientTypeDetails -like "*"'; Properties = $props }
    if ($ExtraServer -contains $srv -and $Credential) { $p.Credential = $Credential }
    try {
        $found = @(Get-ADUser @p -ErrorAction Stop)
        $nGuid = @($found | Where-Object { $_.msExchMailboxGuid }).Count
        $nExt  = @($found | Where-Object { $_.'msDS-ExternalDirectoryObjectId' }).Count
        Write-Host (Get-ToolText "AD $srv : $($found.Count) Benutzer mit einem Exchange-Empfängertyp ($nGuid mit Exchange-GUID, $nExt mit Entra-Objekt-ID)" `
                                 "AD $srv : $($found.Count) users with an Exchange recipient type ($nGuid with Exchange GUID, $nExt with Entra object ID)")
        $found | ForEach-Object { $adUsers.Add($_) }
        $searched += $srv
    } catch {
        Write-Warning (Get-ToolText "AD $srv nicht lesbar: $($_.Exception.Message)" "AD $srv not readable: $($_.Exception.Message)")
    }
}
$index = New-AdIndex -AdUser $adUsers.ToArray()

$result = @(foreach ($m in $exo) { Get-MailboxFinding -Mailbox $m -Index $index -Catalog $catalog })
# A folder without write access must not cost the report, so the error is shown at the end.
$csvError = $null
try {
    $OutFile = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutFile)
    $result | Export-Csv -LiteralPath $OutFile -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
} catch { $csvError = $_.Exception.Message }

# --- Report ---------------------------------------------------------------------------------
$color = @{ OK = 'Green'; INFO = 'Cyan'; WARN = 'Yellow'; FAIL = 'Red'; NOMATCH = 'Magenta' }
Write-Host ''
Write-Host (Get-ToolText "Durchsuchte AD-Domänen/Server: $($searched -join ', ')" "Searched AD domains/servers: $($searched -join ', ')")
if ($BeforeWriteback) { Write-Host (Get-ToolText 'Modus: Vorschau VOR dem Einrichten des Writebacks' 'Mode: preview BEFORE setting up the writeback') }
else { Write-Host (Get-ToolText 'Modus: Prüfung NACH dem Einrichten des Writebacks (noch nicht eingerichtet? -BeforeWriteback verwenden)' 'Mode: check AFTER setting up the writeback (not set up yet? Use -BeforeWriteback)') }
Write-Host ''
foreach ($code in $catalog.Keys) {
    $hits = @($result | Where-Object Finding -eq $code)
    if (-not $hits) { continue }
    $e = $catalog[$code]
    Write-Host ((Get-ToolText "[{0}] {1}: {2} Postfach/Postfächer" "[{0}] {1}: {2} mailbox(es)") -f $e.Severity, $code, $hits.Count) -ForegroundColor $color[$e.Severity]
    Write-Host ((Get-ToolText "  Bedeutung: {0}" "  Meaning: {0}") -f $e.Text)
    if ($e.Severity -ne 'OK') {
        $hits | Select-Object -First 20 | ForEach-Object {
            Write-Host ((Get-ToolText "    - {0}  (EXO: {1}, AD ist: {2}, AD soll: {3}, mail: {4}, primäre proxy: {5}, zugeordnet über: {6})" `
                                      "    - {0}  (EXO: {1}, AD actual: {2}, AD expected: {3}, mail: {4}, primary proxy: {5}, matched by: {6})") -f
                $_.UPN, $_.ExoType, $_.AdTypeActual, $_.AdTypeExpected, $_.MailAd, $_.PrimaryProxyAd, $(if ($_.MatchedBy) { $_.MatchedBy } else { '-' }))
        }
        if ($hits.Count -gt 20) { Write-Host (Get-ToolText "    ... $($hits.Count - 20) weitere$(if (-not $csvError) { " in $OutFile" })" "    ... $($hits.Count - 20) more$(if (-not $csvError) { " in $OutFile" })") }
    }
    Write-Host ''
}

$verdict = Get-OverallVerdict -Finding $result -SearchedServers $searched.Count -BeforeWriteback:$BeforeWriteback -Organization "$($script:ExoConnection.Organization)"
$vColor = @{ GREEN = 'Green'; YELLOW = 'Yellow'; RED = 'Red'; INCOMPLETE = 'Magenta'; 'NOT EVALUABLE' = 'Magenta' }
Write-Host (Get-ToolText '=== Urteil ===' '=== Verdict ===')
Write-Host ("{0}: {1}" -f $verdict.Verdict, $verdict.Text) -ForegroundColor $vColor[$verdict.Verdict]
$cleanup = @($result | Where-Object Finding -eq 'TYPE-MISMATCH-OnPrem').Count
if ($cleanup) {
    Write-Host (Get-ToolText "Hinweis: $cleanup Postfach/Postfächer mit einem Typ-Unterschied, der das Urteil nicht beeinflusst (TYPE-MISMATCH-OnPrem, Aufräum-Empfehlung)." `
                             "Note: $cleanup mailbox(es) with a type mismatch that does not affect the verdict (TYPE-MISMATCH-OnPrem, clean-up recommendation).") -ForegroundColor Cyan
}
Write-Host (Get-ToolText ('Grenze dieser Prüfung: sie zeigt den aktuellen Stand. Ob der Writeback mail aktiv schreibt, ist nur belegt, ' +
                          'wenn sich die Adresse nach dem Umschalten geändert hat.') `
                         ('Limit of this check: it shows the current state. Whether the writeback actively writes mail is only proven ' +
                          'if the address changed after the switch.'))
if ($csvError) { Write-Warning (Get-ToolText "Die CSV-Datei konnte nicht geschrieben werden: $csvError Mit -OutFile einen anderen Ordner wählen." "The CSV file could not be written: $csvError Choose another folder with -OutFile.") }
else { Write-Host (Get-ToolText "Details: $OutFile" "Details: $OutFile") }
Wait-ToolWindow
exit $verdict.ExitCode
