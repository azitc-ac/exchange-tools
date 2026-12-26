<#
.SYNOPSIS
    Prüft Auswahl, Urteil und Vorschläge von Test-MailboxDatabaseEmpty.ps1.

.DESCRIPTION
    Das ganze Skript läuft gegen nachgebildete Cmdlets. Gibt es eine zweite Datenbank, heißt der
    Vorschlag Umzug statt Löschen. Jede ausgegebene Zeile muss gültiges PowerShell oder ein Kommentar
    sein, weil sie zum Kopieren gedacht ist.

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
# Anzeigesprache fest auf Deutsch; die deutschen Erwartungen unten greifen so unabhängig von der
# Anzeigesprache des Rechners (ein EN-Prüfpunkt am Ende schaltet kurz auf Englisch).
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
# Ob jemand antworten kann und ob es Out-GridView gibt, bestimmt der Test.
$text = [IO.File]::ReadAllText((Join-Path $Quelle 'Test-MailboxDatabaseEmpty.ps1'))
$text = $text.Replace('# </prolog:start>', "# </prolog:start>`nfunction Test-ToolInteractive { -not `$global:Mdb.OhneBediener }`nfunction Wait-ToolWindow { }")
$text = $text.Replace('Get-Command Out-GridView -ErrorAction SilentlyContinue', '$false')
$kopie = Join-Path ([IO.Path]::GetTempPath()) ("mdb-{0}.ps1" -f [guid]::NewGuid())
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

$global:Mdb = @{}
$modul = New-Module -Name MdbVorschlag {
    function Get-PSSnapin { [CmdletBinding()] param($Name, [switch]$Registered) 'vorhanden' }
    function Set-ADServerSettings { [CmdletBinding()] param($ViewEntireForest) }
    function Get-MailboxDatabase { [CmdletBinding()] param([switch]$Status)
        foreach ($n in $global:Mdb.Dbs) { [pscustomobject]@{ Name = $n; Server = 'EX01'; Mounted = $true; Recovery = ($n -like 'RDB*') } } }
    function Get-Mailbox {
        [CmdletBinding()] param($Database, $ResultSize, [switch]$Arbitration, [switch]$AuditLog, [switch]$Monitoring, [switch]$PublicFolder, [switch]$Archive)
        $art = @(@('Arbitration', 'AuditLog', 'Monitoring', 'PublicFolder', 'Archive' | Where-Object { $PSBoundParameters.ContainsKey($_) }) + 'Postfach')[0]
        if ($Database -eq 'DB1' -and $art -in $global:Mdb.Arten) { [pscustomobject]@{ DisplayName = "x-$art"; Identity = $(if ($art -eq 'Archive') { "contoso/x-$($global:Mdb.ArchivVon)" } else { "contoso/x-$art" }); RecipientTypeDetails = "$art" } } }
    function Get-MailboxStatistics { [CmdletBinding()] param($Database) }
    function Read-Host { param($Prompt) $global:Mdb.Fragen += $Prompt; $a = $global:Mdb.Antwort; if ($a) { $global:Mdb.Antwort = $null }; "$a" }
    Export-ModuleMember -Function *
}
Import-Module $modul -Global -Force
function Lauf([hashtable]$Welt, [string[]]$Db = 'DB1') {
    $global:Mdb = @{ Dbs = @('DB1', 'RDB1', 'DB2'); Arten = @(); ArchivVon = 'Fremd'; Fragen = @(); Antwort = $null; OhneBediener = $false }
    foreach ($k in $Welt.Keys) { $global:Mdb[$k] = $Welt[$k] }
    $global:LASTEXITCODE = 0
    $p = @{}; if ($Db) { $p.Database = $Db }
    $script:aus = (& $kopie @p 3>&1 6>&1 | Out-String -Width 400)
    $script:code = $LASTEXITCODE
    $script:zeilen = @($aus -split "`r?`n" | Where-Object { $_ -match '^    \S' } | ForEach-Object { $_.Trim() })
}
function Ausfuehrbar { @($script:zeilen | Where-Object { $_ -notlike '#*' }) }
$alle = 'Postfach', 'Arbitration', 'AuditLog', 'PublicFolder', 'Monitoring', 'Archive'
try {
    Lauf @{ Arten = $alle }
    Check 'zweite Datenbank vorhanden: Umzug, kein Entfernen' (@(Ausfuehrbar | Where-Object { $_ -match 'New-MoveRequest.*DB2' }).Count -eq 5 -and $aus -notmatch 'Remove-Mailbox')
    Check 'Wiederherstellungsdatenbank ist nie das Ziel' ($aus -notmatch 'RDB1')
    Check 'jede Zeile ist gültig: Cmdlet oder Kommentar' ($zeilen.Count -gt 5 -and -not @(Ausfuehrbar | Where-Object {
        $e = $null; $b = [System.Management.Automation.Language.Parser]::ParseInput($_, [ref]$null, [ref]$e)
        $e.Count -or @($b.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true) | Where-Object { $_.GetCommandName() -notmatch '^(Get|New|Remove|Disable)-(Mailbox|MoveRequest)$' }).Count }).Count)
    Lauf @{ Arten = $alle; Dbs = @('DB1') }
    Check 'einzige Datenbank: Entfernen mit Hinweis auf den letzten Server' ($aus -match 'RemoveLastArbitrationMailboxAllowed' -and $aus -match '# x-Arbitration: nur beim Entfernen des letzten')
    Check 'einzige Datenbank: Benutzerpostfach nicht als fertiger Befehl' (-not @(Ausfuehrbar | Where-Object { $_ -match 'x-Postfach' }).Count -and $aus -match '# x-Postfach: nach Exchange Online')
    Check 'Hinweise stehen nie in der Befehlszeile' (-not @(Ausfuehrbar | Where-Object { $_ -match 'erst nach|Health|verzichtbar' }).Count)
    Lauf @{ Arten = 'Postfach', 'Archive'; ArchivVon = 'Postfach' }
    Check 'Archiv am selben Postfach: ein Umzug, nicht zwei' (@(Ausfuehrbar).Count -eq 1)
    Lauf @{ Arten = 'Monitoring' }
    Check 'nur Health-Postfächer: 0 blockierend, unklar, Exitcode 1' ($aus -match '0 blockierend, 1 unklar' -and $code -eq 1)
    Lauf @{} @()
    Check 'ohne Parameter: Enter prüft alle, der Befehl steht da' ($aus -match "Prüfe Datenbank: DB1" -and $aus -match 'Prüfe Datenbank: DB2' -and $aus -match "-Database 'DB1', 'RDB1', 'DB2'" -and $code -eq 0)
    Lauf @{ Antwort = '3' } @()
    Check 'ohne Parameter: Auswahl per Nummer' ($aus -match 'Prüfe Datenbank: DB2' -and $aus -notmatch 'Prüfe Datenbank: DB1')
    Lauf @{ OhneBediener = $true } @()
    Check 'ohne Bediener: keine Frage, Exitcode 2, Parameter genannt' ($Mdb.Fragen.Count -eq 0 -and $code -eq 2 -and $aus -match '-Database')
    # Sprachwahl: unter englischer Anzeigesprache erscheinen die Statuszeilen englisch.
    [Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'en-US'
    Lauf @{ Arten = @() } 'DB1'
    Check 'Sprachwahl Englisch: leere Datenbank englisch gemeldet' ($aus -match 'can be removed' -and $aus -notmatch 'kann entfernt werden')
    [Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
} finally { Remove-Module MdbVorschlag; Remove-Item $kopie -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
