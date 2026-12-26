<#
.SYNOPSIS
    Prüft die Aktionen des Queue Viewers auf Warteschlangen und Nachrichten.

.DESCRIPTION
    Die Skriptblöcke werden aus dem Syntaxbaum gelesen und gegen nachgebildete Cmdlets ausgeführt.
    Diese melden Fehler wie in einer Exchange-Sitzung, ohne abzubrechen.
      - jede Aktion trifft alle markierten Einträge,
      - scheitert einer, laufen die übrigen weiter und der Fehler wird genannt,
      - keine Abfrage ohne -ResultSize Unlimited und -ErrorAction Stop,
      - kein leerer catch-Block im ganzen Skript.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Queue Viewer replacement.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Get-ToolText lebt im Prolog, der hier nicht mitläuft; Sprache festnageln (Englisch hält die
# bisherigen englischen Erwartungen grün).
$script:ToolLanguage = 'en'
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
function Get-Block([string]$Name) {
    $z = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and $a.Left.Extent.Text -eq "`$$Name" }, $true)
    if (-not $z) { return { } }
    $text = $z.Right.Extent.Text
    [scriptblock]::Create($text.Substring(1, $text.Length - 2))
}
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Invoke-ForEachItem' }, $true)
if ($def) { . ([scriptblock]::Create($def.Extent.Text)) }
function Show-ItemError { param($Verb, $Total, $Failed, $Kind) $script:gemeldet = @($Failed) }

foreach ($c in 'Suspend-Queue', 'Resume-Queue', 'Retry-Queue', 'Suspend-Message', 'Resume-Message', 'Remove-Message') {
    Set-Item "function:$c" ([scriptblock]::Create("[CmdletBinding()] param(`$Identity, `$Resubmit, `$WithNDR, [switch]`$Confirm)
        if (`$Identity -eq 'EX01\2') { Write-Error 'Zugriff verweigert'; return }
        `$script:getroffen += `"$c `$Identity `$WithNDR`".Trim()"))
}
$drei = @(1..3 | ForEach-Object { [pscustomobject]@{ Identity = "EX01\$_" } })
$dataGrid = [pscustomobject]@{ SelectedItems = $drei; SelectedItem = $drei[0] }
$msgGrid = $dataGrid
$combo = [pscustomobject]@{ SelectedItem = 'EX01'; Text = '' }
$txtStatus = [pscustomobject]@{ Text = '' }
$loadQueues = { $txtStatus.Text = 'Queues: 3' }
$reloadMessages = { $script:neugeladen = $true }
$confirmDelete = { $true }
$window = $null
function Show-SuspendQueueDialog { param($Queue, $Owner) $true }
foreach ($n in 'runOnQueues', 'selectedQueues', 'runOnMessages') { Set-Variable $n (Get-Block $n) }

foreach ($f in @(
    @('doSuspendQueue', 'Suspend-Queue EX01\1|Suspend-Queue EX01\3'), @('doResumeQueue', 'Resume-Queue EX01\1|Resume-Queue EX01\3'),
    @('doRetryQueue', 'Retry-Queue EX01\1|Retry-Queue EX01\3'), @('doSuspendMsg', 'Suspend-Message EX01\1|Suspend-Message EX01\3'),
    @('doResumeMsg', 'Resume-Message EX01\1|Resume-Message EX01\3'), @('doDeleteNdr', 'Remove-Message EX01\1 True|Remove-Message EX01\3 True'),
    @('doDeleteNoNdr', 'Remove-Message EX01\1 False|Remove-Message EX01\3 False'))) {
    $script:getroffen = @(); $script:gemeldet = @()
    try { & (Get-Block $f[0]) } catch { }
    Check "$($f[0]): alle markierten, Fehler genannt" (($script:getroffen -join '|') -eq $f[1] -and $script:gemeldet.Count -eq 1 -and $script:gemeldet[0] -match 'EX01\\2.*verweigert')
}
Check 'Status nennt erfolgreiche und alle' ((& { $script:getroffen = @(); & (Get-Block 'doRetryQueue'); $txtStatus.Text }) -match '2 of 3 queue')
$confirmDelete = { $false }; $script:getroffen = @(); & (Get-Block 'doDeleteNdr'); & (Get-Block 'doDeleteNoNdr')
Check 'ohne Bestätigung wird nichts gelöscht' ($script:getroffen.Count -eq 0)

$abfragen = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -in 'Get-Queue', 'Get-Message' }, $true))
$offen = @($abfragen | Where-Object { $_.Extent.Text -notmatch '-ResultSize Unlimited' -or $_.Extent.Text -notmatch '-ErrorAction Stop' })
Check "Abfragen ohne Mengengrenze und mit Fehlerabbruch ($($abfragen.Count))" ($abfragen.Count -ge 5 -and $offen.Count -eq 0)
$leer = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CatchClauseAst] -and $a.Body.Statements.Count -eq 0 }, $true))
Check 'kein leerer catch-Block' ($leer.Count -eq 0)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
