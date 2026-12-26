<#
.SYNOPSIS
    Prüft, dass eine gescheiterte Abfrage nie als leere Datenbank gemeldet wird.

.DESCRIPTION
    Das ganze Skript läuft gegen nachgebildete Cmdlets aus einem Modul. Wie die importierten Cmdlets
    der Exchange-Verwaltungsshell richten sie sich nicht nach $ErrorActionPreference des Skripts,
    sondern melden Fehler ohne Abbruch, solange kein -ErrorAction Stop dabeisteht.

.PARAMETER Quelle
    Anderer Ordner mit den Skripten, für die Gegenprobe mit zurückgebautem Schutz.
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

$global:Mdb = @{}
$modul = New-Module -Name MdbAttrappe {
    function Get-PSSnapin { [CmdletBinding()] param($Name, [switch]$Registered) 'vorhanden' }
    function Set-ADServerSettings { [CmdletBinding()] param($ViewEntireForest) if ($global:Mdb.Kaputt -eq 'AD') { Write-Error 'RPC-Fehler' } }
    function Get-MailboxDatabase {
        [CmdletBinding()] param([switch]$Status)
        if ($global:Mdb.Kaputt -eq 'DB') { Write-Error 'RPC-Fehler'; return }
        foreach ($n in 'DB1', 'DB2') { [pscustomobject]@{ Name = $n; Server = 'EX01'; Mounted = $global:Mdb.Mounted } }
    }
    function Get-Mailbox {
        [CmdletBinding()] param($Database, $ResultSize, [switch]$Arbitration, [switch]$AuditLog, [switch]$Monitoring, [switch]$PublicFolder, [switch]$Archive)
        $art = @('Arbitration', 'AuditLog', 'Monitoring', 'PublicFolder', 'Archive' | Where-Object { $PSBoundParameters.ContainsKey($_) }) + 'Postfach'
        if (-not $Database) { $art = @('Alle') }
        if ($global:Mdb.Kaputt -eq $art[0] -and $Database -in $null, 'DB1') { Write-Error 'RPC-Fehler'; return }
        if ($Database -eq 'DB2' -and $global:Mdb.Voll -and $art[0] -eq 'Postfach') { [pscustomobject]@{ DisplayName = 'Erika'; Identity = 'x/Erika'; RecipientTypeDetails = 'UserMailbox' } }
    }
    function Get-MailboxStatistics { [CmdletBinding()] param($Database) if ($global:Mdb.Kaputt -eq 'Statistik' -and $Database -eq 'DB1') { Write-Error 'RPC-Fehler' } }
    Export-ModuleMember -Function *
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
# Anzeigesprache fest auf Deutsch, damit die deutschen Erwartungen unten unabhängig von der
# Anzeigesprache des Rechners greifen (das Skript wählt die Sprache sonst automatisch).
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
function Lauf($Kaputt, [string[]]$Db = 'DB1', $Voll = $false, $Mounted = $true) {
    $global:Mdb = @{ Kaputt = $Kaputt; Voll = $Voll; Mounted = $Mounted }
    $global:LASTEXITCODE = 0
    $script:aus = (& (Join-Path $Quelle 'Test-MailboxDatabaseEmpty.ps1') -Database $Db 2>$null 3>&1 6>&1 | Out-String -Width 400)
    $script:code = $LASTEXITCODE
}
Lauf ''
Check 'leere Datenbank: leer, Exitcode 0' ($aus -match 'Leer\. Die Datenbank kann entfernt werden' -and $code -eq 0)
foreach ($k in 'Postfach', 'Arbitration', 'AuditLog', 'PublicFolder', 'Monitoring', 'Archive', 'Statistik') {
    Lauf $k
    Check "Abfrage $k scheitert: nicht prüfbar mit Grund, Exitcode 3" ($aus -match 'NICHT PRÜFBAR: .*RPC-Fehler' -and $aus -notmatch 'kann entfernt werden' -and $code -eq 3)
}
foreach ($k in 'Alle', 'DB', 'AD') {
    Lauf $k
    Check "Abfrage der Organisation ($k) scheitert: Abbruch, Exitcode 3" ($aus -match 'Nicht prüfbar.*RPC-Fehler' -and $aus -notmatch 'kann entfernt werden' -and $code -eq 3)
}
Lauf 'Postfach' 'DB1', 'DB2' $true
Check 'die nächste Datenbank wird trotzdem geprüft' ($aus -match 'NICHT PRÜFBAR' -and $aus -match 'Erika' -and $code -eq 1)
Lauf '' 'DB1' $false $false
Check 'nicht eingehängt: nicht als leer gemeldet' ($aus -notmatch 'kann entfernt werden' -and $aus -match 'nicht eingehängt ist')
Remove-Module MdbAttrappe

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
