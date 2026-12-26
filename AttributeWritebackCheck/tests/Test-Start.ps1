<#
.SYNOPSIS
    Prüft den Ablauf von Test-ExchangeAttributeWriteback.ps1 mit Attrappen: Frage nach dem Writeback,
    AD-Modul vor der Anmeldung, leere Antwort von Exchange Online und eine nicht schreibbare CSV.
.DESCRIPTION
    Der Prolog mit der Anmeldung wird aus einer Kopie herausgeschnitten, alle Exchange- und AD-Cmdlets
    sind Funktionen dieses Skripts. Es entsteht keine Verbindung, installiert wird nichts.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit eingebautem Fehler).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Source) { $Source = Join-Path (Split-Path $hier -Parent) 'Test-ExchangeAttributeWriteback.ps1' }

$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, [bool]$Bedingung) {
    if ($Bedingung) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}

$text = [IO.File]::ReadAllText($Source)
$i = $text.IndexOf('# <prolog:exo '); $j = $text.IndexOf('# </prolog:exo>')
if ($i -lt 0 -or $j -lt 0) { throw 'Prolog nicht gefunden' }
# Die Ausgabe ist jetzt zweisprachig und richtet sich sonst nach der Anzeigesprache des Testrechners.
# Die Prüftexte unten sind englisch, darum hier fest auf Englisch - sonst schlüge der Test auf
# deutschem Windows fehl, ohne dass am Werkzeug etwas falsch wäre.
$text = $text.Substring(0, $i) + '$script:ToolLanguage = ''en''; $global:Ablauf += "Anmeldung"; $script:ExoConnection = [pscustomobject]@{ Organization = "contoso.onmicrosoft.com"; UserPrincipalName = "admin@contoso.com" }' + "`n" + $text.Substring($j)
$kopf = 'function Test-ToolInteractive {'
if (-not $text.Contains($kopf)) { throw 'Test-ToolInteractive nicht gefunden' }
$text = $text.Replace($kopf, "$kopf`n    return `$global:Bediener")
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('awc-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
[void](New-Item -ItemType Directory $ordner)
$kopie = Join-Path $ordner 'kopie.ps1'
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

function Read-Host($Prompt) { $global:Fragen += "$Prompt"; if ($global:Antworten.Count) { $a = $global:Antworten[0]; $global:Antworten = @($global:Antworten | Select-Object -Skip 1); $a } else { throw "unerwartete Frage: $Prompt" } }
function Get-Mailbox { [CmdletBinding()] param($ResultSize, $Filter) $global:Postfaecher }
function Get-ADForest { [CmdletBinding()] param() [pscustomobject]@{ Domains = @('contoso.com') } }
function Get-ADUser { [CmdletBinding()] param($Server, $Filter, $Properties, $Credential) $global:Benutzer }

$g = [guid]'11111111-1111-1111-1111-111111111111'
$postfach = [pscustomobject]@{ UserPrincipalName = 'a@contoso.com'; ExchangeGuid = $g; ExternalDirectoryObjectId = ''; RecipientTypeDetails = 'UserMailbox'; IsExchangeCloudManaged = $true; PrimarySmtpAddress = 'a@contoso.com' }
# Typ im AD steht auf "UserMailbox on-premises": Vorschau GELB, nach dem Writeback ROT
$global:Benutzer = @([pscustomobject]@{ msExchMailboxGuid = $g.ToByteArray(); msExchRecipientTypeDetails = [int64]1; mail = 'a@contoso.com'; proxyAddresses = @('SMTP:a@contoso.com'); userPrincipalName = 'a@contoso.com'; 'msDS-ExternalDirectoryObjectId' = '' })

function Lauf([string[]]$Antworten = @(), [bool]$Bediener = $true, [hashtable]$Parameter = @{}) {
    $global:Antworten = $Antworten; $global:Bediener = $Bediener; $global:Fragen = @(); $global:Ablauf = @(); $global:LASTEXITCODE = -1
    $aus = try { & $kopie @Parameter *>&1 | Out-String -Width 400 } catch { "ABBRUCH $($_.Exception.Message)" }
    [pscustomobject]@{ Text = $aus; Code = $global:LASTEXITCODE; Fragen = @($global:Fragen); Ablauf = @($global:Ablauf) }
}

Push-Location $ordner
try {
    '--- Frage nach dem Writeback ---'
    $global:Postfaecher = @($postfach)
    $r = Lauf @('')
    Pruefe 'Enter: Vorschau, kein ROT'                      ($r.Code -eq 1 -and $r.Text -match 'YELLOW' -and $r.Text -match 'preview BEFORE')
    Pruefe 'fertiger Befehl mit -BeforeWriteback'           ($r.Text -match 'ps1 -BeforeWriteback\s')
    Pruefe 'genau eine Frage'                               ($r.Fragen.Count -eq 1)
    $r = Lauf @('y')
    Pruefe 'y: Prüfung nach dem Einrichten, ROT'            ($r.Code -eq 2 -and $r.Text -match 'check AFTER' -and $r.Text -match '-BeforeWriteback:\$false')
    $r = Lauf @() $true @{ BeforeWriteback = $false }
    Pruefe 'mit Parameter keine Frage'                      ($r.Code -eq 2 -and $r.Fragen.Count -eq 0)
    $r = Lauf @() $false
    Pruefe 'ohne Bediener keine Frage, Modus unverändert'   ($r.Code -eq 2 -and $r.Fragen.Count -eq 0)
    Pruefe 'verbundene Organisation wird genannt'           ($r.Text -match 'Connected to Exchange Online: contoso\.onmicrosoft\.com as admin@contoso\.com')

    '--- CSV ---'
    $csv = [regex]::Match($r.Text, 'Details: (.+)').Groups[1].Value.Trim()
    Pruefe 'voller Pfad zur CSV, Datei vorhanden'           ([IO.Path]::IsPathRooted($csv) -and (Test-Path -LiteralPath $csv))
    $r = Lauf @() $false @{ OutFile = (Join-Path $ordner 'fehlt\x.csv') }
    Pruefe 'CSV nicht schreibbar: Urteil und Exitcode bleiben, Warnung dazu' ($r.Code -eq 2 -and $r.Text -match 'Verdict' -and $r.Text -match 'could not be written' -and $r.Text -notmatch 'Details:')

    '--- kein Postfach ---'
    $global:Postfaecher = @()
    $r = Lauf @() $false
    Pruefe 'leere Antwort: Organisation nennen, nicht das AD beschuldigen' ($r.Code -eq 3 -and $r.Text -match 'no directory-synced mailbox\. Connected to contoso' -and $r.Text -notmatch 'AD not readable')

    '--- AD-Modul ---'
    Remove-Item Function:\Get-ADUser
    $ast = [System.Management.Automation.Language.Parser]::ParseFile($Source, [ref]$null, [ref]$null)
    $def = $ast.Find({ $args[0] -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $args[0].Name -eq 'Initialize-AdModule' }, $false)
    if ($def) { . ([scriptblock]::Create($def.Extent.Text)) } else { function Initialize-AdModule { } }
    # Ab hier nur noch Attrappen: Get-Command kennt Get-ADUser nicht, installiert wird nur auf dem Papier.
    # Initialize-AdModule ist jetzt zweisprachig und ruft Get-ToolText; der Prolog wird hier nicht geladen,
    # darum die gleiche Attrappe. Die Prüfungen unten treffen auf die (sprachunabhängigen) Befehlsnamen.
    function Get-ToolText([string]$De, [string]$En) { $En }
    function Get-Command { [CmdletBinding()] param($Name) }
    function Get-Module { [CmdletBinding()] param([switch]$ListAvailable, $Name) }
    function Import-Module { [CmdletBinding()] param($Name) $script:spur += "Import $Name" }
    function Install-WindowsFeature { [CmdletBinding()] param($Name) $script:spur += "Feature $Name" }
    function Add-WindowsCapability { [CmdletBinding()] param([switch]$Online, $Name) $script:spur += "Capability $Name" }
    function Read-ToolYesNo { param($Prompt) $script:spur += 'Frage'; $script:ja }
    function Test-ServerSystem { $script:server }
    function Test-ElevatedSession { $script:erhoeht }
    function Modul([bool]$Server, [bool]$Erhoeht, [bool]$Ja) {
        $script:server = $Server; $script:erhoeht = $Erhoeht; $script:ja = $Ja; $script:spur = @()
        try { Initialize-AdModule } catch { $script:spur += "ABBRUCH $($_.Exception.Message)" }
        $script:spur -join ' | '
    }
    Pruefe 'Server, erhöht, ja: Feature installiert'        ((Modul $true $true $true) -eq 'Frage | Feature RSAT-AD-PowerShell | Import ActiveDirectory')
    Pruefe 'Client, erhöht, ja: Capability installiert'     ((Modul $false $true $true) -match '^Frage \| Capability Rsat\.ActiveDirectory\S+ \| Import ActiveDirectory$')
    Pruefe 'Nein: nichts installiert, Befehl genannt'       ((Modul $true $true $false) -match '^Frage \| ABBRUCH [\s\S]*Install-WindowsFeature RSAT-AD-PowerShell$')
    Pruefe 'nicht erhöht: keine Frage, Befehl genannt'      ((Modul $false $false $true) -match '^ABBRUCH [\s\S]*Add-WindowsCapability -Online')
    Remove-Item Function:\Get-Command, Function:\Get-Module, Function:\Import-Module
    $aufruf = $text.IndexOf("`nInitialize-AdModule"); $anmeldung = $text.IndexOf('$global:Ablauf += "Anmeldung"')
    Pruefe 'AD-Modul wird vor der Anmeldung geprüft'        ($aufruf -gt 0 -and $aufruf -lt $anmeldung)
} finally {
    Pop-Location
    Remove-Item -LiteralPath $ordner -Recurse -Force
}

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 } else { exit 0 }
