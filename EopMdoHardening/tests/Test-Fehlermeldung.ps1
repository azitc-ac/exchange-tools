<#
.SYNOPSIS
    Prüft, dass Invoke-Change eine gescheiterte Änderung nie als "OK" meldet.

.DESCRIPTION
    Invoke-Change wird aus dem Syntaxbaum gelesen. Das nachgebildete Cmdlet steht in einem
    eigenen Modul, denn dort wirkt ein ErrorActionPreference des Aufrufers nicht - genau so
    verhalten sich die Cmdlets von ExchangeOnlineManagement.
      - Fehler ohne Abbruch, abbrechender Fehler: FEHLER, zählt als gescheitert,
      - Erfolg, auch mit Warnung und Ausgabe: OK,
      - Vorschau: es wird nichts ausgeführt,
      - QUA-03 ohne gefundene globale Policy: FEHLER statt OK.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Invoke-EopHardening.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

# Invoke-Change und der QUA-03-Block rufen Get-ToolText aus dem Prolog auf; deutscher Zweig für die Prüfung.
function Get-ToolText($De, $En) { $De }
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Invoke-Change' }, $true)
. ([scriptblock]::Create($def.Extent.Text))
function Write-Log { param([string]$Text, [string]$Color) $script:log += $Text }

$modul = New-Module -Name EopTestCmdlets -ScriptBlock {
    function Set-Probe {
        [CmdletBinding()] param([string]$Art)
        switch ($Art) {
            'fehler'  { Write-Error 'Policy nicht gefunden' }
            'abbruch' { throw 'Verbindung getrennt' }
            'warnung' { Write-Warning 'keine Änderung'; 'Ausgabe' }
        }
    }
}
Import-Module $modul

# Wie im Skript: Vorgabe ist "Continue".
$ErrorActionPreference = 'Continue'
function Invoke-Probe([scriptblock]$Action, [bool]$Ausfuehren = $true) {
    $script:Planned = New-Object System.Collections.ArrayList
    $script:Applied = 0; $script:Failed = 0; $script:Skipped = 0; $script:log = @()
    $script:Execute = $Ausfuehren
    Invoke-Change -Id 'T' -Description 'Probe' -CommandText 'x' -Action $Action 3>$null
    "$($script:Applied)/$($script:Failed)"
}

Check 'Fehler ohne Abbruch zählt als Fehler' ((Invoke-Probe { Set-Probe fehler }) -eq '0/1')
$null = Invoke-Probe { Set-Probe fehler }
Check 'Meldung nennt den Grund, kein OK' (($script:log -join '|') -match 'FEHLER: Policy nicht gefunden' -and ($script:log -join '|') -notmatch '\bOK\b')
Check 'abbrechender Fehler zählt als Fehler' ((Invoke-Probe { Set-Probe abbruch }) -eq '0/1')
Check 'Erfolg mit Warnung und Ausgabe ist OK' ((Invoke-Probe { Set-Probe warnung }) -eq '1/0')
$script:lief = $false
Check 'Vorschau führt nichts aus' ((Invoke-Probe { $script:lief = $true } $false) -eq '0/0' -and -not $script:lief)

# QUA-03: der echte Aktionsblock, ohne vorhandene globale Policy
$aufruf = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Invoke-Setting' -and $a.Extent.Text -match "-Id 'QUA-03'" }, $true)
$aktion = $aufruf.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.ScriptBlockExpressionAst] } | Select-Object -Last 1
$text = $aktion.Extent.Text
function Get-QuarantinePolicy { param($QuarantinePolicyType) $script:policies }
function Set-QuarantinePolicy { param([Parameter(ValueFromPipeline)]$Policy, $EndUserSpamNotificationFrequency) process { } }
$B = @{ NotificationFrequency = '1.00:00:00' }
$block = [scriptblock]::Create($text.Substring(1, $text.Length - 2))
$script:policies = @()
Check 'QUA-03 ohne globale Policy zählt als Fehler' ((Invoke-Probe $block) -eq '0/1')
$script:policies = @([pscustomobject]@{ Name = 'DefaultGlobalTag' })
Check 'QUA-03 mit globaler Policy ist OK' ((Invoke-Probe $block) -eq '1/0')

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
