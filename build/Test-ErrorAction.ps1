<#
.SYNOPSIS
    Prüft, dass Exchange-Aufrufe ausdrücklich sagen, was bei einem Fehler geschieht.

.DESCRIPTION
    Importierte Cmdlets (Exchange-Verwaltungsshell, Exchange Online) richten sich nicht nach
    $ErrorActionPreference des Skripts. Ohne -ErrorAction am Aufruf liefert eine gescheiterte Abfrage
    einfach nichts und sieht aus wie "nicht vorhanden". Der Test liest den Syntaxbaum und meldet jeden
    solchen Aufruf in den Skripten der Liste.

.PARAMETER Quelle
    Ordner, der die Skripte ohne Unterordner enthält, für die Gegenprobe.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$repo = Split-Path $hier -Parent

$skripte = 'ExchangeCertFix\Remove-SupersededExchangeCertificate.ps1', 'HybridFreeBusyCheck\Test-HybridFreeBusy.ps1',
    'AcmeExchange\Invoke-AcmeExchangeCert.ps1', 'AcmeExchange\AcmeExchange.ps1',
    'AttributeWritebackCheck\Test-ExchangeAttributeWriteback.ps1', 'MailContactEditor\Edit-MailContactAddresses.ps1',
    'MailboxDatabaseCheck\Test-MailboxDatabaseEmpty.ps1', 'ExtensionAttributeSync\Sync-ExtensionAttributeToExo.ps1'
$muster = '^(Get|Set|New|Remove|Enable|Disable|Import|Test)-(Exchange(Server|Certificate)|SendConnector|ReceiveConnector|TransportService|IntraOrganizationConnector|SettingOverride|AuthServer|AuthConfig|OAuthConnectivity|Mailbox|RemoteMailbox|MailboxDatabase|MailboxStatistics|MailContact|ADUser|ADForest)$'

$fehler = 0; $geprueft = 0
foreach ($s in $skripte) {
    $pfad = if ($Quelle) { Join-Path $Quelle (Split-Path $s -Leaf) } else { Join-Path $repo $s }
    if (-not (Test-Path $pfad)) { if (-not $Quelle) { Write-Output "  FEHL $s fehlt"; $fehler++ }; continue }
    $baum = [System.Management.Automation.Language.Parser]::ParseFile($pfad, [ref]$null, [ref]$null)
    $aufrufe = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -match $muster }, $true))
    $geprueft += $aufrufe.Count
    foreach ($a in $aufrufe) {
        $teile = @($a.CommandElements)
        if ($teile | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -in 'ErrorAction', 'EA' }) { continue }
        # Übergabe per Splatting: die Hashtable muss ErrorAction enthalten
        $splat = @($teile | Where-Object { $_ -is [System.Management.Automation.Language.VariableExpressionAst] -and $_.Splatted } | ForEach-Object { $_.VariablePath.UserPath })
        if ($splat -and $baum.Extent.Text -match ('\$' + [regex]::Escape($splat[0]) + '\s*=\s*@\{[^}]*ErrorAction')) { continue }
        Write-Output ("  FEHL {0}:{1} {2} ohne -ErrorAction" -f $s, $a.Extent.StartLineNumber, $a.GetCommandName())
        $fehler++
    }
}
if (-not $geprueft) { Write-Output '  FEHL kein Aufruf gefunden, die Prüfung greift nicht'; $fehler++ }
Write-Output "  $geprueft Aufrufe geprüft, $fehler Fehler"
if ($fehler) { exit 1 }
