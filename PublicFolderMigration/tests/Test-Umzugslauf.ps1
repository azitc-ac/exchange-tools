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
      - Ordnerabfragen ohne Mengengrenze.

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

Add-Type -TypeDefinition @"
using System; using System.Collections; using System.Collections.Generic;
namespace Microsoft.Exchange.WebServices.Data {
  public enum ConnectingIdType { SmtpAddress }
  public enum BasePropertySet { FirstClassProperties }
  public class PropertySet { public PropertySet(BasePropertySet b) {} }
  public class ImpersonatedUserId { public ImpersonatedUserId(ConnectingIdType t, string s) {} }
  public class ItemId { public string UniqueId; }
  public class FolderId { public string Id; public FolderId(string s) { Id = s; } }
  public class ItemView { public int Offset; public PropertySet PropertySet; public ItemView(int n) {} }
  public class Item {
    public ItemId Id; public string Subject; public long Size;
    public static List<string> Kopiert = new List<string>(); public static HashSet<string> Kaputt = new HashSet<string>();
    public static Dictionary<string, Item> Alle = new Dictionary<string, Item>();
    public Item(string id, long size) { Id = new ItemId { UniqueId = id }; Subject = id; Size = size; Alle[id] = this; }
    public Item Copy(object ziel) { if (Kaputt.Contains(Id.UniqueId)) throw new Exception("Kopierfehler"); Kopiert.Add(Id.UniqueId); return this; }
    public static Item Bind(ExchangeService s, ItemId id, PropertySet p) { return Alle[id.UniqueId]; }
  }
  public class Folder {
    public string DisplayName, FolderClass;
    public Folder(ExchangeService s) {}
  }
  public class Ergebnis { public Item[] Items; public bool MoreAvailable; }
  public class ExchangeService {
    public Dictionary<string, string> HttpHeaders = new Dictionary<string, string>(); public ImpersonatedUserId ImpersonatedUserId;
    public static Dictionary<string, Item[]> Inhalt = new Dictionary<string, Item[]>();
    public Ergebnis FindItems(FolderId f, ItemView v) { Item[] i; if (v.Offset > 0 || !Inhalt.TryGetValue(f.Id, out i)) i = new Item[0]; return new Ergebnis { Items = i }; }
  }
}
"@
$ews = 'Microsoft.Exchange.WebServices.Data'
$ziel = Join-Path ([IO.Path]::GetTempPath()) ("pfmig-lauf-{0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ziel
foreach ($n in 'Migrate-PublicFolders.ps1', 'Migrate-PublicFolders-BatchLevel1.ps1', 'PFmig-Functions.ps1') { Copy-Item (Join-Path $Quelle $n) $ziel }
# Nach den echten Funktionen geladen: ersetzt nur, was EWS oder das Netz braucht.
Add-Content (Join-Path $ziel 'PFmig-Functions.ps1') -Encoding UTF8 -Value @'

function Connect-Exchange { New-Object Microsoft.Exchange.WebServices.Data.ExchangeService }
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
'@

# Exchange-Cmdlets: eine Welt in $global:Pf. Nichts Echtes darf erreichbar sein.
$attrappen = @{
    'Get-PSSnapin' = { }; 'Add-PSSnapin' = { throw 'echtes Snap-in' }; 'Start-Transcript' = { }; 'Stop-Transcript' = { }
    'Set-ADServerSettings' = { }; 'Get-ManagementRoleAssignment' = { }; 'Get-ADPermission' = { }; 'Get-MailPublicFolder' = { throw 'nicht mailaktiviert' }
    'Start-Sleep' = { $global:Pf.Pausen++; if ($global:Pf.Pausen -gt 200) { throw 'ENDLOS' } }
    'Get-User' = { [pscustomobject]@{ Name = 'admin'; UserPrincipalName = 'admin@example.test' } }
    'New-Mailbox' = { $global:Pf.Schreibend += 'New-Mailbox'; if ($global:Pf.NeuErscheint) { $global:Pf.Postfach = $true } }
    'Add-MailboxPermission' = { param($Identity, $AccessRights, $User) $global:Pf.Schreibend += 'Vollzugriff'; $global:Pf.Voll += "$User" }
    'Get-PublicFolderClientPermission' = { param($Identity) $global:Pf.Rechte[$Identity] }
}
foreach ($k in $attrappen.Keys) { Set-Item "function:global:$k" $attrappen[$k] }
function global:Get-Mailbox {
    [CmdletBinding()] param($Identity)
    if ("$Identity" -notlike 'PF_*') { return [pscustomobject]@{ PrimarySmtpAddress = 'admin@example.test' } }
    if ($global:Pf.Postfach) { [pscustomobject]@{ Alias = 'PF'; Guid = $global:Pf.Guid; PrimarySmtpAddress = $global:Pf.Adresse; EmailAddresses = @("SMTP:$($global:Pf.Adresse)", 'smtp:alt@example.test', 'X500:/o=x') } }
}
function global:Get-PublicFolder {
    [CmdletBinding()] param($Identity, [switch]$Recurse, $ResultSize)
    $alle = @($global:Pf.Ordner); if ("$ResultSize" -ne 'Unlimited') { $alle = @($alle | Select-Object -First 1) }
    foreach ($p in $alle) {
        if ($Identity -and $p -ne $Identity -and $p -notlike "$Identity\*") { continue }
        $i = $p.LastIndexOf('\'); [pscustomobject]@{ Name = $p.Substring($i + 1); ParentPath = $(if ($i) { $p.Substring(0, $i) } else { '\' }); FolderClass = 'IPF.Note' }
    }
}
function global:Add-MailboxFolderPermission {
    [CmdletBinding()] param($Identity, $User, $AccessRights)
    $global:Pf.Schreibend += 'Ordnerrecht'; $k = "$Identity|$($User.DisplayName)"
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
    $global:PfOrdner = @()
    $global:Pf = @{ Postfach = $true; NeuErscheint = $true; Guid = [guid]'11111111-2222-3333-4444-555555555555'; Adresse = 'pf@example.test'; Pausen = 0; Schreibend = @(); Voll = @(); Ziel = @{}
        Ordner = @('\V', '\V\A', '\V\A\B')
        Rechte = @{
            '\V'     = @((Eintrag 'Default' 'None'), (Eintrag 'eva' 'Owner'), (Eintrag 'leo' 'Reviewer'), (Eintrag 'uwe' 'Editor'))
            '\V\A'   = @((Eintrag 'Default' 'Author'), (Eintrag 'eva' 'PublishingEditor'), (Eintrag 'leo' 'Reviewer'), (Eintrag 'uwe' 'Reviewer'))
            '\V\A\B' = @((Eintrag 'Default' 'None'), (Eintrag 'eva' @('ReadItems', 'CreateItems', 'EditAllItems', 'DeleteAllItems')), (Eintrag 'uwe' 'Editor')) } }
    ("$ews.Item" -as [type])::Kopiert.Clear(); ("$ews.Item" -as [type])::Kaputt.Clear()
    $inhalt = ("$ews.ExchangeService" -as [type])::Inhalt; $inhalt.Clear()
    $inhalt['\V'] = [Microsoft.Exchange.WebServices.Data.Item[]]@((New-Object "$ews.Item" 'eins', 10), (New-Object "$ews.Item" 'zwei', 10), (New-Object "$ews.Item" 'gross', 20MB))
}
function Umzug([hashtable]$P = @{}) {
    $script:fehler = ''
    try { @(& (Join-Path $ziel 'Migrate-PublicFolders.ps1') -PublicFolderPath '\V' -TargetMailboxName 'PF_V' -OUforMBX 'OU=x' @P 3>$null 6>$null) } catch { $script:fehler = $_.Exception.Message }
}
$kopiert = { @(("$ews.Item" -as [type])::Kopiert) -join ' ' }
$ort = Get-Location
try {
    # Kopierliste
    Reset-Welt; [void]("$ews.Item" -as [type])::Kaputt.Add('zwei'); $r = Umzug @{ PassThru = $true }
    Check "Lauf mit Fehlern läuft durch ($script:fehler)" ($script:fehler -eq '')
    Check 'Ergebnis: unvollständig, 1 gescheitert, 1 zu groß' ("$($r.Status) $($r.ItemsFailed) $($r.ItemsOversized)" -eq 'Incomplete 1 1')
    ("$ews.Item" -as [type])::Kaputt.Clear(); $global:Pf.Adresse = 'neu@example.test'; $null = Umzug
    Check 'zweiter Lauf nach Adresswechsel: Gescheitertes nachgeholt, nichts doppelt' ((& $kopiert) -eq 'eins zwei')
    $null = Umzug @{ MaxItemSize = 30MB }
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
    Reset-Welt; $global:Pf.Postfach = $false; $global:Pf.NeuErscheint = $false; $null = Umzug
    Check 'Postfach erscheint nie: Fehler statt Endlosschleife' ($script:fehler -match 'PF_V.*not available')

    # Stapel, in eigener Sitzung nicht möglich (Attrappen): exit wird durch return ersetzt
    $stapel = Join-Path $ziel 'Migrate-PublicFolders-BatchLevel1.ps1'
    $text = [IO.File]::ReadAllText($stapel) -replace '(?m)^(\s*)exit (\d)', '$1$global:PfEnde = $2; return'
    [IO.File]::WriteAllText($stapel, $text, (New-Object Text.UTF8Encoding $true))
    function Stapel { $global:PfEnde = 0; @(& $stapel -OUforMBX 'OU=x' 3>$null 6>&1) -join "`n" }
    Reset-Welt; $global:Pf.Ordner = '\V', '\W'; $global:Pf.Rechte = @{ '\V' = @(); '\W' = @() }; $aus = Stapel
    Check 'Stapel: zu Großes zählt nicht als erfolgreich' ($aus -match 'Successful\s+: 1' -and $aus -match 'Incomplete\s+: 1' -and $global:PfEnde -eq 1)
    ("$ews.ExchangeService" -as [type])::Inhalt.Clear(); $aus = Stapel
    Check 'Stapel: alles in Ordnung' ($aus -match 'Successful\s+: 2' -and $global:PfEnde -eq 0)
} finally { Set-Location $ort; Remove-Item $ziel -Recurse -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
