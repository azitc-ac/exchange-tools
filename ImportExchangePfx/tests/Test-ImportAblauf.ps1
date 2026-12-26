<#
.SYNOPSIS
    Prüft den Ablauf von import-ExchangePFX.ps1: Ohne ausdrückliches Ja wird nichts importiert.

.DESCRIPTION
    Die Funktion mit dem Ablauf wird aus dem Skript gelöst. Dialoge, das Öffnen des PFX und der Import
    sind nachgebildet: Es entsteht kein Zertifikat und kein Zertifikatspeicher wird berührt.

.PARAMETER Quelle
    Anderer Ordner mit dem Skript, für die Gegenprobe mit zurückgebautem Schutz.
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
# Der Prolog (mit Get-ToolText) wird hier nicht geladen - nur einzelne Funktionen. Darum die
# gleiche Zweisprachigkeits-Attrappe wie im Prolog, umschaltbar über $script:TestLang.
$script:TestLang = 'de'
function Get-ToolText([string]$De, [string]$En) { if ($script:TestLang -eq 'en') { $En } else { $De } }
$baum = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle 'import-ExchangePFX.ps1'), [ref]$null, [ref]$null)
foreach ($fn in 'Get-PfxInfo', 'Invoke-PfxImportDialog') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    . ([scriptblock]::Create($def.Extent.Text))
}
$pw = ConvertTo-SecureString 'x' -AsPlainText -Force
$datei = [IO.Path]::GetTempFileName()
[IO.File]::WriteAllText($datei, 'kein PFX')
try {
    $fehler = try { $null = Get-PfxInfo -Bytes ([IO.File]::ReadAllBytes($datei)) -Password $pw; '' } catch { $_.Exception.Message }
    Check "keine PFX-Datei: verständlicher Fehler ($fehler)" ($fehler -match 'kein lesbares PFX')

    # Attrappen
    function Select-PfxFile { $script:W.Datei }
    function Read-PfxPassword { param($File) $script:W.Kennwort++; if ($script:W.Kennwort -le $script:W.Eingaben) { $pw } }
    function Get-PfxInfo { param($Bytes, $Password) if ($script:W.Kennwort -ge $script:W.RichtigAb) {
        [pscustomobject]@{ Subject = 'CN=mail.contoso.example'; NotAfter = $script:W.Ablauf; Thumbprint = 'ABC'; HasPrivateKey = $script:W.Schluessel } } }
    function Show-Message { param($Text, $Icon) $script:W.Meldungen += $Text }
    function Confirm-Import { param($Text) $script:W.Frage = $Text; $script:W.Ja }
    function Import-ExchangeCertificate { [CmdletBinding()] param($Server, $FileData, $Password, $PrivateKeyExportable)
        if ($script:W.Scheitert) { throw 'RPC-Fehler' }; $script:W.Import++ }
    function Lauf([hashtable]$Neu) {
        $script:W = @{ Datei = $datei; Kennwort = 0; Eingaben = 9; RichtigAb = 1; Schluessel = $true; Ablauf = (Get-Date).AddDays(90); Ja = $true; Meldungen = @(); Import = 0; Frage = ''; Scheitert = $false }
        foreach ($k in $Neu.Keys) { $script:W[$k] = $Neu[$k] }
        $script:fehler = try { $null = Invoke-PfxImportDialog; '' } catch { $_.Exception.Message }
    }
    # Die Zwischenablage gehört dem Anwender, der Test lässt sie in Ruhe.
    $text = (Get-Command Invoke-PfxImportDialog).Definition -replace '\[System\.Windows\.Forms\.Clipboard\]::SetText\(\$befehl\)', '$script:W.Kopiert = $befehl'
    Set-Item function:Invoke-PfxImportDialog ([scriptblock]::Create($text))

    Lauf @{}
    Check 'Ja: ein Import, danach der fertige Befehl' ($W.Import -eq 1 -and "$($W.Meldungen)" -match 'Enable-ExchangeCertificate -Thumbprint ABC' -and $W.Kopiert -match 'ABC')
    Check 'die Frage nennt Server, Name und Ablauf' ($W.Frage -match [regex]::Escape($env:COMPUTERNAME) -and $W.Frage -match 'mail\.contoso' -and $W.Frage -match $W.Ablauf.ToString('dd\.MM\.yyyy'))
    Lauf @{ Ja = $false }
    Check 'Nein: kein Import' ($W.Import -eq 0 -and -not $fehler)
    Lauf @{ Datei = $null }
    Check 'Abbruch im Dateidialog: kein Fehler, kein Import' ($W.Import -eq 0 -and -not $fehler -and $W.Kennwort -eq 0)
    Lauf @{ Eingaben = 0 }
    Check 'Abbruch beim Kennwort: kein Fehler, kein Import' ($W.Import -eq 0 -and -not $fehler)
    Lauf @{ RichtigAb = 3 }
    Check 'falsches Kennwort: Hinweis und neue Frage' ($W.Import -eq 1 -and @($W.Meldungen -match 'Kennwort passt nicht').Count -eq 2)
    Lauf @{ Schluessel = $false }
    Check 'ohne privaten Schlüssel: kein Import' ($W.Import -eq 0 -and "$($W.Meldungen)" -match 'keinen privaten Schlüssel')
    Lauf @{ Ablauf = (Get-Date).AddDays(-1) }
    Check 'abgelaufen: steht in der Frage' ($W.Frage -match 'ABGELAUFEN')
    Lauf @{ Scheitert = $true }
    Check 'Import scheitert: keine Erfolgsmeldung' ($fehler -match 'RPC-Fehler' -and -not $W.Meldungen.Count)

    # Zweisprachigkeit: bei englischer Anzeigesprache wechseln Frage und Meldung mit.
    $script:TestLang = 'en'
    Lauf @{}
    Check 'Englisch: Frage und Meldung wechseln mit der Anzeigesprache' (
        $W.Frage -match 'Import on' -and $W.Frage -notmatch 'importieren' -and "$($W.Meldungen)" -match 'not assigned to any service')
    $script:TestLang = 'de'
} finally { Remove-Item $datei -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
