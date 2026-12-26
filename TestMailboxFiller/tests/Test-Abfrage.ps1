<#
.SYNOPSIS
    Prüft den Start ohne Parameter, die Bestätigungen und die Hinweise des Füllskripts.

.DESCRIPTION
    Es gibt keine Verbindung: eine Kopie des Skripts läuft mit nachgebildeten Rückfragen, Graph-Aufrufen
    und EWS-Klassen. Geprüft wird:
      - ohne Ja wird weder gefüllt noch gelöscht,
      - ein Aufruf mit Parametern läuft ohne Frage,
      - ohne Bediener bricht der Lauf ab und nennt den fehlenden Parameter,
      - der ausgegebene Befehl enthält kein Geheimnis,
      - ohne Treffer beim Löschen steht der Hinweis auf -Folder da,
      - scheitert Autodiscover, nennt die Meldung -EwsUrl; in der Abfrage wird die Adresse nachgefragt,
      - Install-EwsManagedApi und Format-ToolCommand gleichen der Fassung in PublicFolderMigration.

.PARAMETER Skript
    Anderes Hauptskript, für die Gegenprobe.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Populate-TestMailbox.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$klassen = @'
enum EwsExchangeVersion { Exchange2013_SP1 }
enum EwsWellKnownFolderName { Inbox; SentItems }
class EwsExchangeService { EwsExchangeService([object]$v) { }
    [Uri]$Url; [bool]$UseDefaultCredentials
    [void] AutodiscoverUrl([string]$a, [object]$b) { throw 'nicht gefunden' } }
class EwsFolderId { EwsFolderId([object]$a, [object]$b) { } }
class EwsFolder { static [object] Bind([object]$s, [object]$id) { throw $global:Tm.EwsFehler } }
'@
$text = [IO.File]::ReadAllText($Skript, [Text.Encoding]::UTF8)
$kopietext = $text.Replace('function Test-ToolInteractive {', 'function Test-ToolInteractive { return [bool]$global:Tm.Bediener').
    Replace('$null = Install-ToolModule -Name Microsoft.Graph.Authentication', '$global:Tm.Modul++').
    Replace('Add-Type -Path $dll', '').Replace('if (-not $dll) { $dll = Install-EwsManagedApi', 'if (-not $dll) { $dll = "attrappe" }; if ($false) { $dll = Install-EwsManagedApi').
    Replace('Microsoft.Exchange.WebServices.Data.', 'Ews').Replace('# <prolog:start v1', "$klassen`n# <prolog:start v1").
    Replace('$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq ''de'') { ''de'' } else { ''en'' })', '$script:ToolLanguage = ''de''')
$ordner = Join-Path ([IO.Path]::GetTempPath()) ('tmf-{0}' -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ordner
$kopie = Join-Path $ordner 'Populate-TestMailbox.ps1'
[IO.File]::WriteAllText($kopie, $kopietext, (New-Object Text.UTF8Encoding $true))

function global:Import-Module { }
function global:Get-MgContext { [pscustomobject]@{ Account = 'eva@contoso.example'; Scopes = @('Mail.ReadWrite') } }
function global:Read-Host { param($Prompt, [switch]$AsSecureString)
    $global:Tm.Fragen += "$Prompt"; if ($global:Tm.Fragen.Count -gt 30) { throw 'ENDLOS' }
    if ($AsSecureString) { $s = New-Object securestring; 'geheim99'.ToCharArray() | ForEach-Object { $s.AppendChar($_) }; return $s }
    if ($global:Tm.Antworten.Count) { $a, $global:Tm.Antworten = $global:Tm.Antworten; $a } }
function global:Invoke-MgGraphRequest { param($Method, $Uri, $Body, $ErrorAction)
    if ($Method -eq 'POST') { $global:Tm.Angelegt++ } elseif ($Method -eq 'DELETE') { $global:Tm.Geloescht++ }
    else { @{ value = @($global:Tm.Da) } } }
function global:Invoke-RestMethod { param($Method, $Uri, $Body, $Headers, $ErrorAction)
    if ($Uri -match 'oauth2') { [pscustomobject]@{ access_token = 't' } } elseif ("$Method" -eq 'Post') { $global:Tm.Angelegt++; $global:Tm.Ziel = $Uri } else { @{ value = @($global:Tm.Da) } } }

function Lauf([hashtable]$P, [string[]]$Antworten, [switch]$Bediener) {
    $global:Tm = @{ Bediener = [bool]$Bediener; Antworten = $Antworten; Fragen = @(); Angelegt = 0; Geloescht = 0; Modul = 0; Da = @(@{ id = '1'; subject = 'Date / Time Test Day #1 / 1' }); EwsFehler = 'GEBUNDEN' }
    if ($script:leer) { $global:Tm.Da = @() }
    $script:fehler = ''
    $script:aus = "$(try { & $kopie @P 3>$null 6>&1 | Out-String -Width 400 } catch { $script:fehler = $_.Exception.Message })"
}
$menge = @{ Delegated = $true; NumDaysBack = 2; MsgsPerDay = 2; MsgSize = '1KB' }
$guid = '11111111-1111-1111-1111-111111111111'
try {
    # Aufruf mit Parametern
    Lauf $menge -Bediener
    Check "mit Parametern: gefüllt ohne Frage ($fehler)" ($global:Tm.Angelegt -eq 4 -and $global:Tm.Fragen.Count -eq 0 -and $fehler -eq '')
    Check 'eigenes Postfach aus der Anmeldung, Modul wird sichergestellt' ($aus -match 'Ziel: eva@contoso\.example' -and $global:Tm.Modul -eq 1)
    Check 'Befehl zum Löschen steht am Ende' ($aus -match "Wieder löschen mit:\s+\.\\Populate-TestMailbox\.ps1 -TargetMailbox 'eva@contoso\.example' -Folder 'Inbox' -Delegated -Remove")
    Lauf @{ Delegated = $true; Remove = $true } -Bediener
    Check 'mit Parametern: gelöscht ohne Frage' ($global:Tm.Geloescht -eq 1 -and $global:Tm.Fragen.Count -eq 0)
    $leer = $true; Lauf @{ Delegated = $true; Remove = $true; Folder = 'SentItems' }; $leer = $false
    Check 'nichts gefunden: Hinweis auf -Folder' ($fehler -eq '' -and $aus -match 'Keine Testnachrichten in SentItems.*-Folder')

    # Ohne Bediener
    Lauf @{}; Check "ohne Bediener: nennt -TargetMailbox ($fehler)" ($fehler -match '-TargetMailbox' -and $global:Tm.Fragen.Count -eq 0)
    Lauf @{ Online = $true; TargetMailbox = 'a@contoso.example' }; Check 'ohne Bediener: nennt -TenantId' ($fehler -match '-TenantId')
    Lauf @{ Online = $true; TargetMailbox = 'a@contoso.example'; TenantId = $guid; ClientId = $guid }
    Check 'ohne Bediener: nennt -ClientSecret, fragt nicht' ($fehler -match '-ClientSecret' -and $global:Tm.Fragen.Count -eq 0)

    # Abfrage
    Lauf @{} -Bediener -Antworten '1', '2', '1', '1', ''
    Check "Abfrage, Enter bei der Bestätigung: nichts angelegt ($fehler)" ($aus -match 'nichts angelegt' -and $global:Tm.Angelegt -eq 0 -and $aus -match 'Plan: 21 ')
    Lauf @{} -Bediener -Antworten '1', '2', '1', '1', 'j'
    Check "Abfrage mit Ja: angelegt ($fehler)" ($global:Tm.Angelegt -eq 21 -and $aus -match "nächsten Mal direkt:\s+.*-Delegated -NumDaysBack 7 -MsgsPerDay 3 -MsgSize '100KB' -Folder 'Inbox'")
    Lauf @{} -Bediener -Antworten '2', '2', '1', ''
    Check 'Abfrage zum Löschen, Enter: nichts gelöscht' ($aus -match 'nichts gelöscht' -and $global:Tm.Geloescht -eq 0)
    Lauf @{} -Bediener -Antworten '2', '2', '1', 'j'
    Check 'Abfrage zum Löschen, Ja: gelöscht' ($global:Tm.Geloescht -eq 1)
    Lauf @{} -Bediener -Antworten '1', '3', 'kein', 'a@contoso.example', 'x', $guid, $guid, '4', '1', '2', '9MB', '1KB', '1', 'j'
    Check "Abfrage Exchange Online: falsche Angaben werden nachgefragt ($fehler)" ($global:Tm.Angelegt -eq 2 -and $global:Tm.Ziel -match 'users/a@contoso\.example/' -and $aus -match 'höchstens 3MB' -and $aus -match 'Bitte eine GUID')
    Check 'kein Geheimnis in der Ausgabe' ($aus -notmatch 'geheim99|ClientSecret')
    Lauf @{} -Bediener -Antworten '1', '2', '3', '2', '1', ''
    Check 'Kontingent: die Menge erreicht das Ziel' ($aus -match 'Plan: 840 Nachrichten à 2.560 KB = 2[.,]00|Plan: 840 .* = 2[.,]05')

    # Autodiscover
    Lauf @{ TargetMailbox = 'a@contoso.example'; MsgSize = '1KB' } -Bediener
    Check "Autodiscover scheitert: Meldung nennt -EwsUrl, keine Frage ($fehler)" ($fehler -match '-EwsUrl' -and $global:Tm.Fragen.Count -eq 0)
    Lauf @{} -Bediener -Antworten '1', '1', 'a@contoso.example', '1', '1', 'https://ex01.contoso.example/EWS/Exchange.asmx'
    Check "Autodiscover scheitert in der Abfrage: Adresse wird erfragt ($fehler)" ($fehler -eq 'GEBUNDEN')

    # Zweisprachigkeit: auf englischer Anzeigesprache wechselt die ganze Ausgabe mit. Dieselbe
    # Kopie, nur die Sprachzeile auf 'en' umgestellt - der Hauptlauf muss dann englisch melden.
    $kopieEn = Join-Path $ordner 'Populate-TestMailbox.en.ps1'
    [IO.File]::WriteAllText($kopieEn, $kopietext.Replace("`$script:ToolLanguage = 'de'", "`$script:ToolLanguage = 'en'"), (New-Object Text.UTF8Encoding $true))
    $kopieDe = $kopie; $kopie = $kopieEn
    Lauf $menge -Bediener
    $kopie = $kopieDe
    Check "Englisch: der Hauptlauf meldet englisch, nicht deutsch ($fehler)" (
        $global:Tm.Angelegt -eq 4 -and $aus -match 'Target: eva@contoso\.example' -and $aus -match 'Mode: Graph, delegated' -and
        $aus -match 'Delete again with:' -and $aus -notmatch 'Ziel:' -and $aus -notmatch 'Wieder löschen mit:')
} finally {
    'Import-Module', 'Get-MgContext', 'Read-Host', 'Invoke-MgGraphRequest', 'Invoke-RestMethod' | ForEach-Object { Remove-Item "function:global:$_" -ErrorAction SilentlyContinue }
    Remove-Item $ordner -Recurse -Force
}

# Gleiche Funktionen in beiden Werkzeugen
function Rumpf([string]$Pfad, [string]$Name) {
    $baum = [System.Management.Automation.Language.Parser]::ParseFile($Pfad, [ref]$null, [ref]$null)
    $f = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $Name }, $true)
    ($f.Extent.Text -split '\r?\n' | Where-Object { $_ -notmatch '^\s*#' }) -join "`n"
}
$andere = Join-Path $hier '..\..\PublicFolderMigration\PFmig-Functions.ps1'
foreach ($n in 'Install-EwsManagedApi', 'Format-ToolCommand') { Check "$n gleicht der Fassung in PublicFolderMigration" ((Rumpf $Skript $n) -and (Rumpf $Skript $n) -ceq (Rumpf $andere $n)) }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
