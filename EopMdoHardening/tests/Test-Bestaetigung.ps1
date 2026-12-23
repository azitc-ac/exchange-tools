<#
.SYNOPSIS
    Prüft, dass Invoke-EopHardening nur nach Bestätigung mit Angabe der Organisation etwas ändert.

.DESCRIPTION
    Das ganze Skript läuft gegen nachgebildete Cmdlets, ohne Verbindung. Jedes Set-Cmdlet schreibt nur
    mit, dass es aufgerufen wurde. Read-Host liefert vorbereitete Antworten.
      - ohne Bediener, ohne Verbindung, bei Nein oder Enter: keine Änderung,
      - bei Ja: erst Vorschau, dann die Frage, dann die Änderungen,
      - ohne Parameter: Abfrage und Vorschau, nie eine Änderung, am Ende der fertige Aufruf.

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

$ordner = Join-Path ([IO.Path]::GetTempPath()) ('eop-best-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory $ordner
$global:EopGesetzt = New-Object Collections.ArrayList
$global:EopFragen = New-Object Collections.ArrayList
$global:EopAntworten = New-Object Collections.Queue
$global:EopVerbunden = $true

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$setzer = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -like 'Set-*' }, $true) | ForEach-Object { $_.GetCommandName() } | Sort-Object -Unique)
foreach ($c in $setzer) { Set-Item "function:global:$c" ([scriptblock]::Create("`$null = `$global:EopGesetzt.Add('$c')")) }
function global:Get-ConnectionInformation { if ($global:EopVerbunden) { [pscustomobject]@{ Organization = 'contoso.onmicrosoft.com'; UserPrincipalName = 'admin@contoso.com'; State = 'Connected'; TokenStatus = 'Active'; IsEopSession = $false } } }
function global:Get-AntiPhishPolicy {
    [CmdletBinding()] param($Identity)
    'Office365 AntiPhish Default', "Eigene d'Or", 'Standard Preset Security Policy1' | Where-Object { -not $Identity -or $_ -eq $Identity } |
        ForEach-Object { [pscustomobject]@{ Name = $_; PhishThresholdLevel = 1 } }
}
function global:Get-SafeLinksPolicy { [CmdletBinding()] param() [pscustomobject]@{ Name = 'Links A' } }
function global:Get-SafeAttachmentPolicy { [CmdletBinding()] param() }
function global:Get-QuarantinePolicy { [pscustomobject]@{ Name = 'DefaultGlobalTag' } }
function global:Read-Host {
    param($Prompt)
    $null = $global:EopFragen.Add([pscustomobject]@{ Text = "$Prompt"; Gesetzt = $global:EopGesetzt.Count })
    if ($global:EopFragen.Count -gt 30) { throw 'zu viele Fragen' }
    if ($global:EopAntworten.Count) { $global:EopAntworten.Dequeue() } else { '' }
}

# Kopie, in der feststeht, ob jemand antworten kann.
function New-Kopie([bool]$Bediener) {
    $ziel = Join-Path $ordner "bediener-$Bediener.ps1"
    $text = [IO.File]::ReadAllText($Skript, [Text.Encoding]::UTF8)
    $text = $text.Replace('# </prolog:start>', "# </prolog:start>`nfunction Test-ToolInteractive { `$$Bediener }`nfunction Wait-ToolWindow { }")
    [IO.File]::WriteAllText($ziel, $text, (New-Object Text.UTF8Encoding $true)); $ziel
}
$mit = New-Kopie $true; $ohne = New-Kopie $false

function Start-Lauf([string]$Datei, [hashtable]$Param = @{}, [string[]]$Antworten = @(), [bool]$Verbunden = $true) {
    $global:EopGesetzt.Clear(); $global:EopFragen.Clear(); $global:EopAntworten.Clear(); $global:EopVerbunden = $Verbunden
    foreach ($a in $Antworten) { $global:EopAntworten.Enqueue($a) }
    $script:fehler = ''; $script:text = ''; $script:objekte = @()
    Push-Location $ordner
    try {
        $alles = @(& $Datei @Param 3>&1 6>&1)
        $script:text = ($alles | ForEach-Object { "$_" }) -join "`n"
        $script:objekte = @($alles | Where-Object { $_ -is [pscustomobject] -and $_.PSObject.Properties['Befehl'] })
    } catch { $script:fehler = "$_" } finally { Pop-Location }
}

try {
    Check "Set-Cmdlets sind nachgebildet ($($setzer.Count))" ($setzer.Count -ge 10)

    Start-Lauf $ohne @{ Execute = $true }
    Check 'ohne Bediener: Abbruch, keine Frage, keine Änderung' ($script:fehler -match 'Bestätigung' -and $global:EopGesetzt.Count -eq 0 -and $global:EopFragen.Count -eq 0)
    Start-Lauf $mit @{ Execute = $true; SkipConnect = $true } @('j', 'j') $false
    Check 'ohne Verbindung: Abbruch, keine Änderung' ($script:fehler -match 'Keine Verbindung' -and $global:EopGesetzt.Count -eq 0)
    Start-Lauf $mit @{ Execute = $true } @('')
    Check 'Enter ist ein Nein' ($global:EopGesetzt.Count -eq 0 -and $script:text -match 'nichts geändert' -and $global:EopFragen.Count -eq 1)
    Check 'die Frage nennt Organisation, Konto und Profil' ($global:EopFragen[0].Text -match 'contoso\.onmicrosoft\.com' -and $global:EopFragen[0].Text -match 'admin@contoso\.com' -and $global:EopFragen[0].Text -match 'Baseline')
    Check 'Nein: Vorschau war zu sehen' ($script:text -match '\[VORSCHAU\] ASI-01')
    Start-Lauf $mit @{ Execute = $true; PassThru = $true } @('j')
    Check 'Ja: es wird geändert' ($global:EopGesetzt.Count -ge 10 -and $global:EopFragen.Count -eq 1)
    Check 'Ja: vor der Frage ist noch nichts geändert' ($global:EopFragen[0].Gesetzt -eq 0)
    Check 'Ja: jede Änderung zählt einmal' ($script:objekte.Count -eq @($script:objekte.ID | Sort-Object -Unique).Count -and $script:text -match "Umgesetzt : $($script:objekte.Count)\b")
    Start-Lauf $mit @{ Execute = $true; UserPrincipalName = 'wer@fabrikam.com' } @('')
    Check 'anderes Konto: eigene Frage, Enter ist ein Nein' ($global:EopFragen.Count -eq 1 -and $global:EopFragen[0].Text -match 'Trotzdem' -and $global:EopGesetzt.Count -eq 0)

    Start-Lauf $mit @{ BaselineProfile = 'Strict' }
    Check 'mit Parametern: keine Frage, keine Änderung, keine Objekte' ($global:EopFragen.Count -eq 0 -and $global:EopGesetzt.Count -eq 0 -and $script:objekte.Count -eq 0 -and $script:text -match 'BulkThreshold 5')
    Start-Lauf $ohne
    Check 'ohne Parameter und ohne Bediener: Vorschau ohne Frage' ($global:EopFragen.Count -eq 0 -and $script:text -match 'Geplante Änderungen' -and -not $script:fehler)

    # Profil Strict, Organisation ja, eigene Policy, Person erst falsch dann richtig, Safe Links A
    Start-Lauf $mit @{} @('2', 'j', '2', 'Erika', 'Erika Beispiel;erika@contoso.com', '2')
    Check 'Abfrage: ändert nichts' ($global:EopGesetzt.Count -eq 0 -and -not $script:fehler)
    Check 'Abfrage: Werte stehen in der Vorschau' ($script:text -match 'BulkThreshold 5' -and $script:text -match 'erika@contoso\.com' -and $script:text -match 'SafeLinksPolicy -Identity "Links A"')
    Check 'Abfrage: falsches Format wird erklärt' ($script:text -match '"Erika" passt nicht')
    Check 'Abfrage: Preset-Policies stehen nicht zur Wahl' ($script:text -notmatch 'Standard Preset')
    $soll = ".\Invoke-EopHardening.ps1 -Execute -BaselineProfile Strict -AntiPhishPolicy 'Eigene d''Or' -SafeLinksPolicy 'Links A' -ProtectedUsers 'Erika Beispiel;erika@contoso.com'"
    Check 'Abfrage: fertiger Aufruf stimmt' ($script:text.Contains($soll))
} finally { Remove-Item $ordner -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
