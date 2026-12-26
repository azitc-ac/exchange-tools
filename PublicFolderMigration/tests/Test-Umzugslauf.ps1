<#
.SYNOPSIS
    Lässt den ganzen Umzug gegen nachgebildete Exchange- und EWS-Aufrufe laufen.

.DESCRIPTION
    Hauptskript, Stapelskript und Funktionen werden in einen Temp-Ordner kopiert. Jedes
    Exchange-Cmdlet darin ist durch eine Attrappe ersetzt, die EWS-Klassen durch einen kleinen
    Nachbau. Geprüft wird:
      - Kopierliste: Gescheitertes und zu Großes wird beim nächsten Lauf erneut versucht, Kopiertes
        nie doppelt, auch nicht nach einem Wechsel der Adresse oder mit Listen älterer Versionen,
      - Rechte: Vollzugriff nur bei vollen Rechten in jedem Ordner, sonst Rechte je Ordner,
      - übergeordnete Ordner werden sichtbar, aber nicht lesbar; vorhandene Rechte bleiben,
      - Vorschau: ändert nichts und endet; ein Postfach, das nie erscheint, führt zu einem Fehler,
      - Stapel: ein Lauf mit gescheiterten Elementen zählt nicht als erfolgreich,
      - Rückweg eines Cutovers über das Hauptskript,
      - Ordnerabfragen ohne Mengengrenze,
      - Voraussetzungen werden geprüft, bevor das Postfach angelegt wird,
      - Start ohne Parameter: Abfrage mit Plan, ohne Ja geschieht nichts, umgeschaltet wird nie;
        ohne Bediener bricht der Lauf ab und nennt den Parameter,
      - Hinweis auf Ordner, die nach dem Kopieren weiter Mail bekommen,
      - Größen im Plan: größtes Element und Anzahl über der Grenze über alle Seiten; Unlesbares wird
        genannt statt als 0 gezählt; Grenze des Zielpostfachs,
      - Vorschau: eine Zeile je Ordner mit Anzahl und Größe, keine je Element,
      - Stoppwunsch der Oberfläche: das laufende Element wird fertig, der nächste Lauf macht weiter.

.PARAMETER Quelle
    Anderer Ordner mit den drei Skripten, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

# EWS-Klassen als PowerShell-Klassen. In den Kopien der Skripte wird der Namensraum durch "Ews"
# ersetzt, aus Microsoft.Exchange.WebServices.Data.Item wird EwsItem.
enum EwsConnectingIdType { SmtpAddress }
enum EwsBasePropertySet { FirstClassProperties; IdOnly }
class EwsItemSchema { static [string]$Size = 'Size' }
class EwsPropertySet { EwsPropertySet([object]$b) { }
    [void] Add([object]$p) { } }
class EwsImpersonatedUserId { EwsImpersonatedUserId([object]$t, [string]$s) { } }
class EwsItemId { [string]$UniqueId }
class EwsFolderId { [string]$Id; EwsFolderId([string]$s) { $this.Id = $s } }
class EwsItemView { [int]$Offset; [object]$PropertySet; EwsItemView([int]$n) { } }
class EwsItem {
    [EwsItemId]$Id; [string]$Subject; [long]$Size
    EwsItem([string]$name, [long]$groesse) { $this.Id = [EwsItemId]@{ UniqueId = $name }; $this.Subject = $name; $this.Size = $groesse }
    [object] Copy([object]$ziel) {
        if ($global:EwsKaputt -contains $this.Subject) { throw 'Kopierfehler' }
        if ($this.Subject -eq $global:EwsStoppBei) { $null = New-Item -ItemType File $env:PFMIG_STOP_FILE }
        $global:EwsKopiert += $this.Subject; return $this
    }
    static [object] Bind([object]$s, [object]$id, [object]$p) { return ($global:EwsInhalt.Values | ForEach-Object { $_ } | Where-Object { $_.Subject -eq $id.UniqueId }) }
}
class EwsExchangeService {
    [hashtable]$HttpHeaders = @{}; [object]$ImpersonatedUserId
    [object] FindItems([object]$f, [object]$v) {
        if ($global:EwsUnlesbar -contains $f.Id) { throw 'kein Leserecht' }
        $alle = @($global:EwsInhalt[$f.Id] | Where-Object { $_ })
        return [pscustomobject]@{ Items = @($alle | Select-Object -Skip $v.Offset -First $global:EwsSeite); MoreAvailable = ($alle.Count -gt $v.Offset + $global:EwsSeite) }
    }
}
$ziel = Join-Path ([IO.Path]::GetTempPath()) ("pfmig-lauf-{0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ziel
# Die Sprache sonst automatisch nach der Windows-Anzeigesprache; für den Lauf fest aus
# PFMIG_TESTLANG (Vorgabe en), damit die Erwartungen unabhängig vom Rechner gelten.
$autoSprache = '$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq ''de'') { ''de'' } else { ''en'' })'
$testSprache = '$script:ToolLanguage = $(if ($env:PFMIG_TESTLANG) { $env:PFMIG_TESTLANG } else { ''en'' })'
$script:langErsetzt = 0
foreach ($n in 'Migrate-PublicFolders.ps1', 'Migrate-PublicFolders-BatchLevel1.ps1', 'PFmig-Functions.ps1') {
    $text = [IO.File]::ReadAllText((Join-Path $Quelle $n)).Replace('Microsoft.Exchange.WebServices.Data.', 'Ews')
    # Ob ein Bediener da ist, bestimmt der Test
    $text = $text.Replace('function Test-ToolInteractive {', 'function Test-ToolInteractive { return [bool]$global:PfBediener')
    $vorher = $text; $text = $text.Replace($autoSprache, $testSprache)
    if ($text -ne $vorher) { $script:langErsetzt++ }
    [IO.File]::WriteAllText((Join-Path $ziel $n), $text, (New-Object Text.UTF8Encoding $true))
}
# Nach den echten Funktionen geladen: ersetzt nur, was EWS oder das Netz braucht.
Add-Content (Join-Path $ziel 'PFmig-Functions.ps1') -Encoding UTF8 -Value @'

function Load-EWSManagedAPI { }
function Find-EwsUrl { param($MailboxSmtp, $Url) if ($global:Pf.EwsKaputt) { throw $global:Pf.EwsKaputt }; if ($Url) { $Url } else { 'https://ex01.example.test/EWS/Exchange.asmx' } }
function Connect-Exchange { New-Object EwsExchangeService }
function Resolve-AutodiscoverUrl { 'https://ex01.example.test/autodiscover' }
function Test-EwsMailboxAccess { }
function Get-PublicFolderRoutingHeader { }
function PublicFolderIdFromPath { param($Service, $FolderPath, $SmtpAddress, $AutodiscoverUrl) $FolderPath }
function Get-FolderFromPath { param($FolderPath, $MailboxName, $Service) [pscustomobject]@{ Id = $FolderPath; DisplayName = $FolderPath } }
function Restore-CertificateValidation { }
$echtesCreateFolder = ${function:Create-Folder}
function Create-Folder {
    param($MailboxName, $Service, $NewFolderName, $ParentFolder, $FolderClass)
    if ($WhatIfPreference) { return (& $echtesCreateFolder @PSBoundParameters) }
    $global:PfOrdner += $NewFolderName
    [pscustomobject]@{ FolderName = $NewFolderName; Parent = $ParentFolder; Created = $true }
}
function Move-MailFolderAddress { param($MailFolder, $FolderPath, $MailboxName, $BackupPath, $Attempts, $WaitSeconds) $global:Pf.Verschoben += $FolderPath }
'@

# Exchange-Cmdlets: eine Welt in $global:Pf. Nichts Echtes darf erreichbar sein.
$attrappen = @{
    'Get-PSSnapin' = { 'geladen' }; 'Add-PSSnapin' = { throw 'echtes Snap-in' }; 'Start-Transcript' = { }; 'Stop-Transcript' = { }
    'Set-ADServerSettings' = { }; 'Get-ManagementRoleAssignment' = { }; 'Get-ADPermission' = { [pscustomobject]@{ ExtendedRights = 'Send-As'; User = 'CONTOSO\eva' } }; 'Add-ADPermission' = { $global:Pf.Schreibend += 'Send-As' }; 'Get-MailPublicFolder' = { throw 'nicht mailaktiviert' }
    'Start-Sleep' = { $global:Pf.Pausen++; if ($global:Pf.Pausen -gt 200) { throw 'ENDLOS' } }
    'Get-User' = { [pscustomobject]@{ Name = 'admin'; UserPrincipalName = 'admin@example.test' } }
    'New-Mailbox' = { $global:Pf.Schreibend += 'New-Mailbox'; if ($global:Pf.NeuErscheint) { $global:Pf.Postfach = $true } }
    'Add-MailboxPermission' = { param($Identity, $AccessRights, $User) $global:Pf.Schreibend += 'Vollzugriff'; $global:Pf.Voll += "$User" }
    'Remove-MailboxPermission' = { param($Identity, $AccessRights, $User) $global:Pf.Schreibend += 'VollzugriffWeg'; $global:Pf.VollWeg += "$User" }
    'Get-PublicFolderClientPermission' = { param($Identity) $global:Pf.Rechte[$Identity] }
}
# Antworten auf Rückfragen und Auswahl in der Liste kommen der Reihe nach aus der Welt
$attrappen['Read-Host'] = { param($Prompt) $global:Pf.Fragen += "$Prompt"; if ($global:Pf.Fragen.Count -gt 30) { throw 'ENDLOS' }; if ($global:Pf.Antworten.Count) { $a, $global:Pf.Antworten = $global:Pf.Antworten; $a } }
$attrappen['Out-GridView'] = { param([Parameter(ValueFromPipeline)]$InputObject, $OutputMode, $Title) process { $k = if ($InputObject.Path) { $InputObject.Path } else { $InputObject.ParentPath.TrimEnd('\') + '\' + $InputObject.Name }; if ($global:Pf.Auswahl -contains $k) { $InputObject } } }
foreach ($k in $attrappen.Keys) { Set-Item "function:global:$k" $attrappen[$k] }
function global:Get-Mailbox {
    [CmdletBinding()] param($Identity)
    if ("$Identity" -notlike 'PF_*') { return [pscustomobject]@{ PrimarySmtpAddress = 'admin@example.test' } }
    if ($global:Pf.Postfach) { [pscustomobject]@{ Alias = 'PF'; MaxSendSize = 'Unlimited'; MaxReceiveSize = $global:Pf.Postfachgrenze; Guid = $global:Pf.Guid; PrimarySmtpAddress = $global:Pf.Adresse; EmailAddresses = @("SMTP:$($global:Pf.Adresse)", 'smtp:alt@example.test', 'X500:/o=x') } }
}
function global:Get-PublicFolder {
    [CmdletBinding()] param($Identity, [switch]$Recurse, $ResultSize)
    $alle = @($global:Pf.Ordner); if ("$ResultSize" -ne 'Unlimited') { $alle = @($alle | Select-Object -First 1) }
    foreach ($p in $alle) {
        if ($Identity -and $p -ne $Identity -and $p -notlike "$Identity\*") { continue }
        $i = $p.LastIndexOf('\'); [pscustomobject]@{ Name = $p.Substring($i + 1); ParentPath = $(if ($i) { $p.Substring(0, $i) } else { '\' }); FolderClass = 'IPF.Note'; MailEnabled = ($global:Pf.Mail -contains $p) }
    }
}
function global:Add-MailboxFolderPermission {
    [CmdletBinding()] param($Identity, $User, $AccessRights)
    $name = if ($User.DisplayName) { $User.DisplayName } else { "$User" }
    $global:Pf.Schreibend += 'Ordnerrecht'; $k = "$Identity|$name"
    if ($global:Pf.Ziel.ContainsKey($k)) { Write-Error 'Eintrag vorhanden'; return }
    $global:Pf.Ziel[$k] = @($AccessRights)
}
function global:Set-MailboxFolderPermission {
    [CmdletBinding()] param($Identity, $User, $AccessRights)
    $name = if ($User.DisplayName) { $User.DisplayName } else { "$User" }
    $global:Pf.Schreibend += 'Ordnerrecht'; $global:Pf.Ziel["$Identity|$name"] = @($AccessRights)
}
function global:Get-MailboxFolderPermission {
    [CmdletBinding()] param($Identity, $User)
    $r = $global:Pf.Ziel["$Identity|$User"]; [pscustomobject]@{ AccessRights = $(if ($r) { $r } else { @('None') }) }
}
function Eintrag($Name, $Rechte) {
    [pscustomobject]@{ AccessRights = @($Rechte); User = [pscustomobject]@{ DisplayName = $Name; ADRecipient = $(if ($Name -ne 'Default') { [pscustomobject]@{ WindowsEmailAddress = [pscustomobject]@{ Address = "$Name@example.test" } } }) } }
}
function Reset-Welt {
    Get-ChildItem $ziel -Filter *.csv | Remove-Item
    $global:PfOrdner = @(); $global:PfBediener = $false
    $global:Pf = @{ Postfachgrenze = 'Unlimited'; EwsKaputt = ''; Fragen = @(); Antworten = @(); Auswahl = @(); Postfach = $true; NeuErscheint = $true; Guid = [guid]'11111111-2222-3333-4444-555555555555'; Adresse = 'pf@example.test'; Pausen = 0; Schreibend = @(); Voll = @(); VollWeg = @(); Ziel = @{}; Mail = @()
        Ordner = @('\V', '\V\A', '\V\A\B')
        Rechte = @{
            '\V'     = @((Eintrag 'Default' 'None'), (Eintrag 'eva' 'Owner'), (Eintrag 'leo' 'Reviewer'), (Eintrag 'uwe' 'Editor'))
            '\V\A'   = @((Eintrag 'Default' 'Author'), (Eintrag 'eva' 'PublishingEditor'), (Eintrag 'leo' 'Reviewer'), (Eintrag 'uwe' 'Reviewer'))
            '\V\A\B' = @((Eintrag 'Default' 'None'), (Eintrag 'eva' @('ReadItems', 'CreateItems', 'EditAllItems', 'DeleteAllItems')), (Eintrag 'uwe' 'Editor')) } }
    $global:EwsKopiert = @(); $global:EwsKaputt = @(); $global:EwsUnlesbar = @(); $global:EwsSeite = 1000; $global:EwsStoppBei = ''
    $global:EwsInhalt = @{ '\V' = @([EwsItem]::new('eins', 10), [EwsItem]::new('zwei', 10), [EwsItem]::new('gross', 60MB)) }
}
function Umzug([hashtable]$P = @{}) {
    $script:fehler = ''
    try { @(& (Join-Path $ziel 'Migrate-PublicFolders.ps1') -PublicFolderPath '\V' -TargetMailboxName 'PF_V' -OUforMBX 'OU=x' @P 3>$null 6>$null) } catch { $script:fehler = $_.Exception.Message }
}
$kopiert = { $global:EwsKopiert -join ' ' }
$ort = Get-Location
try {
    # Kopierliste
    Reset-Welt; $global:EwsKaputt = @('zwei'); $r = Umzug @{ PassThru = $true }
    Check "Lauf mit Fehlern läuft durch ($script:fehler)" ($script:fehler -eq '')
    Check 'Ergebnis: unvollständig, 1 gescheitert, 1 zu groß' ("$($r.Status) $($r.ItemsFailed) $($r.ItemsOversized)" -eq 'Incomplete 1 1')
    $global:EwsKaputt = @(); $global:Pf.Adresse = 'neu@example.test'; $null = Umzug
    Check 'zweiter Lauf nach Adresswechsel: Gescheitertes nachgeholt, nichts doppelt' ((& $kopiert) -eq 'eins zwei')
    $null = Umzug @{ MaxItemSize = 70MB }
    Check 'höhere Grenze: zu Großes wird nachgeholt' ((& $kopiert) -eq 'eins zwei gross')
    Reset-Welt; [pscustomobject]@{ UniqueId = 'eins' } | Export-Csv (Join-Path $ziel 'alt_example.test.csv') -NoTypeInformation
    [pscustomobject]@{ UniqueId = 'zwei'; Status = 'Failed' } | Export-Csv (Join-Path $ziel 'pf_example.test.csv') -NoTypeInformation; $null = Umzug
    Check 'Listen älterer Versionen: Kopiertes übersprungen, Gescheitertes nachgeholt' ((& $kopiert) -eq 'zwei')

    # Rechte
    Reset-Welt; $null = Umzug; $z = $global:Pf.Ziel
    Check 'Vollzugriff nur mit vollen Rechten in jedem Ordner' (($global:Pf.Voll -join ' ') -eq 'eva@example.test')
    Check 'Leser behält Leserecht je Ordner' ("$($z['PF:\V|leo']) $($z['PF:\V\A|leo'])" -eq 'Reviewer Reviewer' -and -not $z.ContainsKey('PF:\V\A\B|leo'))
    Check 'gemischte Rechte: je Ordner' ("$($z['PF:\V|uwe']) $($z['PF:\V\A|uwe']) $($z['PF:\V\A\B|uwe'])" -eq 'Editor Reviewer Editor')
    Check 'übergeordnete Ordner: sichtbar, nicht lesbar' ("$($z['PF:\|Default']) $($z['PF:\V|Default'])" -eq 'FolderVisible FolderVisible')
    Check 'vorhandenes Recht für Default bleibt' ("$($z['PF:\V\A|Default'])" -eq 'Author')
    Check 'unterster Ordner bleibt verborgen' ("$($z['PF:\V\A\B|Default'])" -eq 'None')
    $global:Pf.Rechte['\V'][2].AccessRights = @('Author'); $null = Umzug
    Check 'zweiter Lauf aktualisiert ein Ordnerrecht' ("$($z['PF:\V|leo'])" -eq 'Author')
    Reset-Welt; $null = Umzug @{ PermissionMode = 'FolderACL' }
    Check 'FolderACL: kein Vollzugriff, Rechte je Ordner' ($global:Pf.Voll.Count -eq 0 -and "$($global:Pf.Ziel['PF:\V|eva'])" -eq 'Owner')
    Reset-Welt; $null = Umzug @{ CopyOnly = $true }
    Check 'CopyOnly: keine Rechte für Benutzer' ($global:Pf.Voll.Count -eq 0 -and -not @($global:Pf.Ziel.Keys | Where-Object { $_ -match 'eva|leo|uwe' }))

    # Vorschau und Postfach
    Reset-Welt; $global:Pf.Postfach = $false; $r = Umzug @{ WhatIf = $true; PassThru = $true }
    Check "Vorschau ohne Postfach endet ohne Änderung ($script:fehler)" ($script:fehler -eq '' -and $r.Status -eq 'Preview' -and $global:Pf.Schreibend.Count -eq 0 -and $global:Pf.Pausen -eq 0)
    Reset-Welt; $r = Umzug @{ WhatIf = $true }
    Check "Vorschau mit Postfach ändert nichts ($script:fehler)" ($script:fehler -eq '' -and $global:Pf.Schreibend.Count -eq 0 -and $global:PfOrdner.Count -eq 0 -and (& $kopiert) -eq '' -and -not (Get-ChildItem $ziel -Filter PFMig_copied*))
    Reset-Welt; $global:Pf.Postfach = $false; $null = Umzug
    Check 'neues Postfach: Umzug läuft weiter' ($script:fehler -eq '' -and (& $kopiert) -eq 'eins zwei')
    Check 'neues Postfach: Admin-Vollzugriff am Ende wieder entfernt' ($global:Pf.VollWeg.Count -eq 1 -and ($global:Pf.Voll -contains $global:Pf.VollWeg[0]) -and $global:Pf.VollWeg[0] -notmatch 'eva')
    Reset-Welt; $global:Pf.Postfach = $false; $global:Pf.NeuErscheint = $false; $null = Umzug
    Check 'Postfach erscheint nie: Fehler statt Endlosschleife' ($script:fehler -match 'PF_V.*not available')

    Reset-Welt; $global:Pf.Postfach = $false; $global:Pf.EwsKaputt = 'kein EWS'; $null = Umzug
    Check 'EWS nicht erreichbar: Abbruch, bevor ein Postfach entsteht' ($script:fehler -eq 'kein EWS' -and $global:Pf.Schreibend.Count -eq 0)

    # Nächster Schritt und CopyOnly mit einem mailaktivierten Ordner
    function Ausgabe([hashtable]$P) { $script:fehler = ''; try { @(& (Join-Path $ziel 'Migrate-PublicFolders.ps1') @P 3>$null 6>&1) -join "`n" } catch { $script:fehler = $_.Exception.Message } }
    $satz = @{ PublicFolderPath = '\V'; TargetMailboxName = 'PF_V'; OUforMBX = 'OU=x' }
    Reset-Welt; $aus = Ausgabe $satz
    Check 'ohne mailaktivierten Ordner kein Hinweis' ($aus -match 'Done\.' -and $aus -notmatch 'still mail-enabled')

    # Zweisprachig: die Sprachzeile ist in beiden startbaren Skripten ersetzt; mit PFMIG_TESTLANG=de
    # kommt dieselbe Ausgabe auf Deutsch (die englische Vorgabe trägt den Rest des Tests).
    Check 'Sprachzeile in beiden startbaren Skripten ersetzt' ($script:langErsetzt -eq 2)
    Reset-Welt; $env:PFMIG_TESTLANG = 'de'; $aus = Ausgabe $satz; $env:PFMIG_TESTLANG = $null
    Check "Deutsch: Lauf endet mit 'Fertig.' ($script:fehler)" ($aus -match 'Fertig\.' -and $aus -notmatch 'Done\.')
    function global:Get-MailPublicFolder { param($Identity) if ($Identity -eq '\V') { [pscustomobject]@{ EmailAddresses = @([pscustomobject]@{ AddressString = 'v@example.test' }) } } else { throw 'nicht mailaktiviert' } }
    Reset-Welt; $aus = Ausgabe $satz
    Check "nach dem Kopieren: Hinweis auf 1 Ordner und Befehl zum Umschalten ($script:fehler)" ($aus -match '1 folder\(s\) are still mail-enabled' -and $aus -match "-PublicFolderPath '\\V' -TargetMailboxName 'PF_V' -CutoverMailflow")
    Check 'Send-As wird übertragen' ($global:Pf.Schreibend -contains 'Send-As')
    Reset-Welt; $null = Umzug @{ CopyOnly = $true; AdditionalAdminSam = 'CONTOSO\leo' }
    Check "CopyOnly: überhaupt keine Rechte ($($global:Pf.Schreibend -join ' '))" ($script:fehler -eq '' -and $global:Pf.Schreibend.Count -eq 0 -and (& $kopiert) -eq 'eins zwei')
    function global:Get-MailPublicFolder { throw 'nicht mailaktiviert' }

    # Start ohne Parameter
    Reset-Welt; $null = Ausgabe @{}
    Check "ohne Bediener: Abbruch nennt den Parameter ($script:fehler)" ($script:fehler -match '-PublicFolderPath' -and $global:Pf.Fragen.Count -eq 0 -and $global:Pf.Schreibend.Count -eq 0)
    Reset-Welt; $global:PfBediener = $true; $global:Pf.Auswahl = '\V'; $global:Pf.Antworten = '2', '', ''; $aus = Ausgabe @{}
    Check "Abfrage, Enter bei der Bestätigung: nichts geschieht ($script:fehler)" ($aus -match 'Cancelled' -and $global:Pf.Schreibend.Count -eq 0 -and (& $kopiert) -eq '')
    Check 'Plan nennt Ordner, Elemente und vorhandenes Postfach' ($aus -match '3 folders' -and $aus -match 'Items +: 3, 60\.0 MB' -and $aus -match 'PF_V already exists')
    $global:Pf.Antworten = '2', '', 'y'; $aus = Ausgabe @{}
    Check "Abfrage mit Ja: kopiert und zeigt den Befehl ($script:fehler)" ((& $kopiert) -eq 'eins zwei' -and $aus -match "Next time directly:\s+\.\\Migrate-PublicFolders\.ps1 -PublicFolderPath '\\V' -TargetMailboxName 'PF_V' -Url 'https://ex01")
    Reset-Welt; $global:PfBediener = $true; $global:Pf.Auswahl = '\V'; $global:Pf.Antworten = '', ''; $aus = Ausgabe @{}
    Check 'Abfrage, nur Enter: Vorschau, nichts geschieht' ($script:fehler -eq '' -and $aus -match 'This was a preview' -and $global:Pf.Schreibend.Count -eq 0 -and $global:PfOrdner.Count -eq 0 -and (& $kopiert) -eq '')
    $global:Pf.Umgeschaltet = 0
    function global:Get-MailPublicFolder { param($Identity) [pscustomobject]@{ EmailAddresses = @([pscustomobject]@{ AddressString = 'v@example.test' }); WindowsEmailAddress = [pscustomobject]@{ Address = 'v@example.test' } } }
    function global:Disable-MailPublicFolder { $global:Pf.Umgeschaltet++ }
    function global:Set-Mailbox { $global:Pf.Umgeschaltet++ }
    $global:Pf.Antworten = '3', '', 'y'; $aus = Ausgabe @{}
    Check "Umschalten aus der Abfrage: nur Vorschau und Befehl ($script:fehler)" ($global:Pf.Umgeschaltet -eq 0 -and (& $kopiert) -eq '' -and $aus -match 'To really do it:\s+.*-CutoverMailflow *(\n|$)')
    function global:Get-MailPublicFolder { throw 'nicht mailaktiviert' }

    # Größen im Plan und in der Vorschau
    function Plan { $global:PfBediener = $true; $global:Pf.Auswahl = '\V'; $global:Pf.Antworten = '2', '', ''; $global:Pf.Fragen = @(); Ausgabe @{} }
    Reset-Welt; $global:EwsSeite = 1; $global:EwsInhalt['\V\A'] = @([EwsItem]::new('noch', 90MB)); $aus = Plan
    Check "Plan: größtes Element und Anzahl über der Grenze, alle Seiten und Ordner ($script:fehler)" ($aus -match 'Largest item: 90\.0 MB' -and $aus -match 'Over limit +: 2 item\(s\) over 48\.0 MB' -and $aus -notmatch 'Mailbox limit')
    $global:Pf.Postfachgrenze = '70 MB (73,400,320 bytes)'; $aus = Plan
    Check 'Plan: Grenze des Zielpostfachs und Zahl der größeren Elemente' ($aus -match 'Mailbox limit: 70\.0 MB .*, 1 item\(s\) are larger')
    $global:EwsUnlesbar = @('\V\A'); $aus = Plan
    Check 'Plan: nicht lesbarer Ordner macht die Angabe unvollständig' ($aus -match 'INCOMPLETE +: 1 of 3 folders.*\\V\\A: .*kein Leserecht')
    $global:EwsUnlesbar = @($global:Pf.Ordner); $aus = Plan
    Check 'Plan: nichts lesbar heißt nicht ermittelt, nicht 0' ($aus -match 'Items +: could not be determined' -and $aus -notmatch 'Items +: 0|Largest item')
    Reset-Welt; $aus = Ausgabe ($satz + @{ WhatIf = $true })
    Check "Vorschau: eine Zeile je Ordner mit Anzahl und Größe ($script:fehler)" ($aus -match '\\V +would copy 2 items \(1 KB\), already copied 0, over the limit 1' -and @($aus -split "`n" | Where-Object { $_ -match 'would copy' }).Count -eq 3 -and $aus -match 'Items to copy +: 2')
    $einzeln = (Get-Content (Join-Path $ziel 'PFmig-Functions.ps1') -Raw)
    $sitzung = [powershell]::Create(); $null = $sitzung.AddScript('param($t) $a = [Management.Automation.Language.Parser]::ParseInput($t, [ref]$null, [ref]$null); $a.Find({ param($x) $x -is [Management.Automation.Language.IfStatementAst] -and $x.Extent.Text -match "ItemsOversized\+\+" -and $x.Clauses.Count -gt 1 }, $true).Clauses[1].Item1.Extent.Text').AddArgument($einzeln)
    Check 'Vorschau fragt ShouldProcess nicht je Element' ("$($sitzung.Invoke())" -eq '$WhatIfPreference'); $sitzung.Dispose()
    Reset-Welt; $global:Pf.Postfach = $false; $aus = Ausgabe ($satz + @{ WhatIf = $true })
    Check "Vorschau ohne Postfach: Größe je Ordner ($script:fehler)" ($aus -match '\\V +3 items, 60\.0 MB, 1 of them over the limit')
    $grenzen = foreach ($n in 'Migrate-PublicFolders.ps1', 'Migrate-PublicFolders-BatchLevel1.ps1', 'PFmig-Functions.ps1') { [regex]::Match((Get-Content (Join-Path $ziel $n) -Raw), '\[long\]\$MaxItemSize = (\w+)').Groups[1].Value }
    Check "Vorgabe von -MaxItemSize ist überall gleich ($grenzen)" (@($grenzen | Sort-Object -Unique).Count -eq 1)

    # Stoppwunsch der Oberfläche
    $env:PFMIG_STOP_FILE = Join-Path $ziel 'stop'
    Reset-Welt; $global:EwsStoppBei = 'eins'; $r = Umzug @{ PassThru = $true; CutoverMailflow = $true }
    Check "Stopp: laufendes Element fertig, danach nichts mehr ($script:fehler)" ((& $kopiert) -eq 'eins' -and $r.Status -eq 'Stopped' -and $global:PfOrdner.Count -eq 1)
    Remove-Item $env:PFMIG_STOP_FILE; $global:EwsStoppBei = ''; $null = Umzug
    Check 'nach dem Stopp macht der nächste Lauf weiter, nichts doppelt' ((& $kopiert) -eq 'eins zwei')
    $env:PFMIG_STOP_FILE = $null

    # Rückweg über das Hauptskript: Pfad relativ zum Ordner des Aufrufers, sonst läuft nichts
    Reset-Welt; $csv = Join-Path $ziel 'rueckweg.csv'
    [pscustomobject]@{ FolderPath = '\V'; Address = 'SMTP:v@example.test'; Mailbox = 'PF_V'; MailboxPrimary = ''; OnMailboxBefore = $false; LegacyExchangeDN = '' } | Export-Csv $csv -NoTypeInformation
    $global:Pf.Zurueck = @()
    function global:Enable-MailPublicFolder { [CmdletBinding()] param($Identity) }
    function global:Set-Mailbox { [CmdletBinding()] param($Identity, $EmailAddresses, $WindowsEmailAddress, [switch]$EmailAddressPolicyEnabled) }
    function global:Set-MailPublicFolder { [CmdletBinding()] param($Identity, $EmailAddresses, $EmailAddressPolicyEnabled) $global:Pf.Zurueck += "$Identity $EmailAddresses" }
    function global:Get-MailPublicFolder { [CmdletBinding()] param($Identity) if (-not $global:Pf.Zurueck.Count) { throw 'nicht mailaktiviert' }; [pscustomobject]@{ EmailAddresses = @('SMTP:v@example.test') } }
    Set-Location $ziel; $r = Umzug @{ RollbackCutover = '.\rueckweg.csv'; WhatIf = $true; PassThru = $true }
    Check "Rückweg als Vorschau ändert nichts ($script:fehler)" ($script:fehler -eq '' -and $r.Status -eq 'Preview' -and $global:Pf.Zurueck.Count -eq 0)
    $r = Umzug @{ RollbackCutover = '.\rueckweg.csv'; PassThru = $true }
    Check "Rückweg stellt nur Adressen her ($script:fehler)" ($script:fehler -eq '' -and $r.Status -eq 'OK' -and ($global:Pf.Zurueck -join ',') -eq '\V SMTP:v@example.test' -and (& $kopiert) -eq '' -and $global:PfOrdner.Count -eq 0 -and $global:Pf.Schreibend.Count -eq 0)
    $global:Pf.Zurueck = @(); $global:PfBediener = $true; $global:Pf.Antworten = '4', $csv; $aus = Ausgabe @{}
    Check "Rückgängig aus der Abfrage: nur Vorschau und Befehl ($script:fehler)" ($script:fehler -eq '' -and $global:Pf.Zurueck.Count -eq 0 -and $aus -match "To really do it:\s+.*-RollbackCutover")
    # Cutover eines Unterordners ohne -TargetMailboxName darf den Mailfluss nicht in eine neue, falsche Mailbox schalten
    Reset-Welt; $global:Pf.Postfach = $false; $null = Ausgabe @{ PublicFolderPath = '\V\A'; CutoverMailflow = $true }
    Check "Cutover-Unterordner ohne Zielmailbox: Abbruch, kein neues Postfach ($script:fehler)" ($script:fehler -match 'subfolder' -and $global:Pf.Schreibend -notcontains 'New-Mailbox')

    # Mehrere mailaktivierte Ordner in dieselbe Mailbox: die primaere Adresse ist die des obersten, nicht des letzten
    function global:Set-Mailbox { [CmdletBinding()] param($Identity, $EmailAddresses, $WindowsEmailAddress, [switch]$EmailAddressPolicyEnabled) if ($WindowsEmailAddress) { $global:Pf.PrimaerGesetzt = "$WindowsEmailAddress" } }
    function global:Get-MailPublicFolder { param($Identity)
        if ($Identity -eq '\V')      { [pscustomobject]@{ EmailAddresses = @([pscustomobject]@{ AddressString = 'v@example.test' }); LegacyExchangeDN = ''; WindowsEmailAddress = [pscustomobject]@{ Address = 'v@example.test' } } }
        elseif ($Identity -eq '\V\A\B') { [pscustomobject]@{ EmailAddresses = @([pscustomobject]@{ AddressString = 'b@example.test' }); LegacyExchangeDN = ''; WindowsEmailAddress = [pscustomobject]@{ Address = 'b@example.test' } } }
        else { throw 'nicht mailaktiviert' } }
    Reset-Welt; $global:Pf.PrimaerGesetzt = ''; $null = Ausgabe @{ PublicFolderPath = '\V'; TargetMailboxName = 'PF_V'; OUforMBX = 'OU=x'; CutoverMailflow = $true }
    Check "Cutover: primaere Adresse ist die des obersten Ordners, nicht des letzten ($($global:Pf.PrimaerGesetzt))" ($global:Pf.PrimaerGesetzt -eq 'v@example.test')
    function global:Get-MailPublicFolder { throw 'nicht mailaktiviert' }

    # Stapel, in eigener Sitzung nicht möglich (Attrappen): exit wird durch return ersetzt
    $stapel = Join-Path $ziel 'Migrate-PublicFolders-BatchLevel1.ps1'
    $text = [IO.File]::ReadAllText($stapel) -replace '(?m)^(\s*)exit (\d)', '$1$global:PfEnde = $2; return'
    [IO.File]::WriteAllText($stapel, $text, (New-Object Text.UTF8Encoding $true))
    function Stapel([hashtable]$P = @{ OUforMBX = 'OU=x' }) { $global:PfEnde = 0; $script:fehler = ''; try { @(& $stapel @P 3>$null 6>&1) -join "`n" } catch { $script:fehler = $_.Exception.Message } }
    Reset-Welt; $global:Pf.Ordner = '\V', '\W'; $global:Pf.Rechte = @{ '\V' = @(); '\W' = @() }; $aus = Stapel
    Check 'Stapel: zu Großes zählt nicht als erfolgreich' ($aus -match 'Successful\s+: 1' -and $aus -match 'Incomplete\s+: 1' -and $global:PfEnde -eq 1)
    $global:EwsInhalt = @{}; $aus = Stapel
    Check 'Stapel: alles in Ordnung' ($aus -match 'Successful\s+: 2' -and $global:PfEnde -eq 0)
    $global:Pf.Ordner = '\V', '\V\A', '\V\A\B', '\V\A\C'; $global:Pf.Rechte = @{}; $global:Pf.Mail = @('\V', '\V\A\B'); $aus = Stapel
    Check 'Stapel: nur mailaktivierte Ordner sind markiert' ($aus -match 'V\\A\\B +\[✓\]' -and $aus -match 'V\\A\\C +\[ \]')
    Check 'Stapel: Umschalt-Befehl nennt fuer den Unterordner die Level-1-Mailbox, nicht die des Unterordners' ($aus -match "-PublicFolderPath '\\V\\A\\B' -TargetMailboxName 'PF_V' -CutoverMailflow" -and $aus -notmatch "TargetMailboxName 'PF_B'")
    $global:Pf.Mail = @('\V\A'); $aus = Stapel
    Check 'Stapel: mailaktivierter Ordner der zweiten Ebene steht in Liste und Zählung' ($aus -match 'V\\A +\[✓\]' -and $aus -match 'folders detected: 1')
    Reset-Welt; $global:Pf.Ordner = '\V', '\W'; $global:Pf.Rechte = @{}; $aus = Stapel @{ OUforMBX = 'OU=x'; PublicFolderPath = '\V' }
    Check 'Stapel: nur die genannten Ordner' ($aus -match 'Total +: 1' -and $aus -notmatch 'Batch: \\W')
    $null = Stapel @{ PublicFolderPath = '\X' }
    Check 'Stapel: unbekannter Ordner wird gemeldet' ($script:fehler -match 'Not a Level-1.*\\X')
    Reset-Welt; $global:Pf.Postfach = $false; $null = Stapel @{ Url = 'https://ex01.example.test/EWS/Exchange.asmx' }
    Check 'Stapel ohne Bediener und OU: Abbruch nennt den Parameter' ($script:fehler -match '-OUforMBX' -and $global:Pf.Schreibend.Count -eq 0)
    Reset-Welt; $global:Pf.Postfach = $false; $aus = Stapel @{ WhatIf = $true }
    Check "Stapel als Vorschau ändert nichts und fragt nichts ($script:fehler)" ($script:fehler -eq '' -and $global:Pf.Schreibend.Count -eq 0 -and $global:Pf.Fragen.Count -eq 0 -and $aus -match 'Successful +: 1')
    Reset-Welt; $global:PfBediener = $true; $global:Pf.Auswahl = '\V'; $aus = Stapel @{}
    Check "Stapel, Abfrage, Enter bei der Bestätigung: nichts geschieht ($script:fehler)" ($aus -match 'Cancelled' -and $global:Pf.Schreibend.Count -eq 0 -and (& $kopiert) -eq '')
    Check 'Stapel: Plan nennt die Größen' ($aus -match 'Largest item : 60\.0 MB' -and $aus -match 'Over limit   : 1 item')
    # Durchreichen von CopyOnly / PermissionMode / AdditionalAdminSam an das Einzelskript
    Reset-Welt; $null = Stapel @{ OUforMBX = 'OU=x'; PublicFolderPath = '\V'; CopyOnly = $true }
    Check "Stapel reicht CopyOnly durch: keine Benutzerrechte ($script:fehler)" ($script:fehler -eq '' -and $global:Pf.Voll.Count -eq 0 -and -not @($global:Pf.Ziel.Keys | Where-Object { $_ -match 'eva|leo|uwe' }))
    Reset-Welt; $null = Stapel @{ OUforMBX = 'OU=x'; PublicFolderPath = '\V'; PermissionMode = 'FolderACL' }
    Check "Stapel reicht PermissionMode durch: FolderACL statt Vollzugriff ($script:fehler)" ($script:fehler -eq '' -and $global:Pf.Voll.Count -eq 0 -and "$($global:Pf.Ziel['PF:\V|eva'])" -eq 'Owner')
    Reset-Welt; $null = Stapel @{ OUforMBX = 'OU=x'; PublicFolderPath = '\V'; AdditionalAdminSam = 'CONTOSO\leo' }
    Check "Stapel reicht AdditionalAdminSam durch: Owner für den Zusatz-Admin ($script:fehler)" ($script:fehler -eq '' -and @($global:Pf.Ziel.Keys | Where-Object { $_ -match 'CONTOSO\\leo' }).Count -gt 0)
    # Rückfrage von -Confirm lässt sich nicht beantworten: Nein wird am Skripttext eingesetzt
    $nein = [IO.File]::ReadAllText($stapel); $neinText = $nein.Replace('$PSCmdlet.ShouldProcess($sourcePath, "Migrate to mailbox ''$targetMailbox''")', '$false')
    [IO.File]::WriteAllText($stapel, $neinText, (New-Object Text.UTF8Encoding $true))
    Reset-Welt; $aus = Stapel
    Check 'Stapel mit -Confirm und Nein: Ordner wird übersprungen' ($neinText -ne $nein -and $aus -match 'Skipped +: 1' -and $global:Pf.Schreibend.Count -eq 0 -and (& $kopiert) -eq '')
} finally { $env:PFMIG_STOP_FILE = $null; Set-Location $ort; Remove-Item $ziel -Recurse -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
