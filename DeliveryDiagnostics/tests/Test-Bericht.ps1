<#
.SYNOPSIS
    Prüft den Bericht von Test-MailboxDelivery: vollständig, und ein Schreibfehler hält nichts auf.

.DESCRIPTION
    Eine Kopie des Skripts läuft ganz durch, ohne Exchange: Alle Abfragen sind nachgebildet, die
    Voraussetzungsprüfung entfällt.
      - was auf der Konsole steht, steht auch in der Datei, Urteile tragen dort OK, WARN oder BAD,
      - Ordner und Dateiname wie bei Save-DeliveryEvidence, der Pfad steht am Ende,
      - lässt sich die Datei nicht schreiben, laufen alle Abschnitte und die Meldung nennt den Grund,
      - nach einem Abbruch bleibt das bis dahin Geprüfte.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Test-MailboxDelivery.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)

$temp = Join-Path ([IO.Path]::GetTempPath()) ('dd-bericht-{0}' -f [guid]::NewGuid())
[void](New-Item -ItemType Directory -Path $temp -Force)
function Get-ExchangeServer { [CmdletBinding()] param($Identity) [pscustomobject]@{ Name = 'EX01'; Fqdn = 'ex01.contoso.test'; DistinguishedName = 'CN=EX01' } }
function Get-Queue { [CmdletBinding()] param($Server) [pscustomobject]@{ Identity = 'EX01\7'; Status = 'Retry'; MessageCount = 3; NextHopDomain = 'DB1'; LastError = '451 4.4.0' } }
function Invoke-Command { [CmdletBinding()] param($ComputerName, $ScriptBlock, $ArgumentList) throw 'WinRM antwortet nicht' }
$attrappen = @'
function Test-ToolInteractive { $false }
function Wait-ToolWindow { }
$script:ToolLanguage = 'de'
'@
$text = [IO.File]::ReadAllText($Skript).Replace("`r`n", "`n").Replace("`nInitialize-OnPremPrerequisite`n", "`n").
    Replace('# </prolog:start>', "$attrappen`n# </prolog:start>").
    # Kein Netz und kein AD: Beides wird im echten Skript an diesen Stellen angesprochen.
    Replace('$probe = Test-DeliveryPort -Fqdn $fqdn', "`$probe = [pscustomobject]@{ Reachable = `$false; Error = 'Attrappe' }").
    Replace('$de = New-Object DirectoryServices.DirectoryEntry("LDAP://$($srv.DistinguishedName)")', "throw 'kein AD im Test'")
function Lauf([string]$Inhalt, [string]$Ordner) {
    [IO.File]::WriteAllText("$temp\lauf.ps1", $Inhalt, (New-Object Text.UTF8Encoding $true))
    $script:abbruch = ''
    try { (& "$temp\lauf.ps1" -BadServer 'EX99' -OutFolder $Ordner 6>&1 | ForEach-Object { "$_" }) -join "`n" } catch { $script:abbruch = $_.Exception.Message }
}
function Datei([string]$Ordner) { Get-ChildItem -LiteralPath $Ordner -Filter '*.txt' -ErrorAction SilentlyContinue | Select-Object -First 1 }
try {
    $aus = Lauf $text "$temp\neu\unter"
    $datei = Datei "$temp\neu\unter"
    $inhalt = if ($datei) { [IO.File]::ReadAllText($datei.FullName).Replace("`r`n", "`n") } else { '' }
    Check 'Ordner wird angelegt, Name aus Server und Zeit' ($datei -and $datei.Name -match '^MailboxDelivery_EX99_\d{8}_\d{6}\.txt$')
    Check 'Pfad steht am Ende der Ausgabe' ($datei -and $aus.TrimEnd().EndsWith("Bericht: $($datei.FullName)"))
    $fehlt = @($aus -split "`n" | Where-Object { $_.Trim() -and $_ -notmatch '^Bericht: ' -and -not $inhalt.Contains($_) })
    Check "alles von der Konsole steht im Bericht ($($fehlt.Count) Zeilen fehlen)" ($inhalt -and $fehlt.Count -eq 0)
    Check 'Urteile sind ohne Farbe erkennbar' ($inhalt -match '(?m)^\[BAD\]   *EX01\\7' -and $inhalt -match '(?m)^\[WARN\]')
    Check 'bis zur Zusammenfassung mit nächstem Schritt' ($inhalt -match '=== Zusammenfassung' -and $inhalt -match 'Nächster Schritt für EX99')

    # Eine Datei, wo der Ordner hin soll: Weder Ordner noch Bericht lassen sich anlegen.
    [IO.File]::WriteAllText("$temp\belegt", 'x')
    $aus = Lauf $text "$temp\belegt"
    Check 'Schreibfehler: alle Abschnitte laufen, die Meldung nennt den Grund' (-not $script:abbruch -and $aus -match '=== 8\.' -and $aus -match '=== Zusammenfassung' -and $aus -match 'Bericht ließ sich nicht schreiben: \S' -and $aus -notmatch '(?m)^Bericht: ')
    Check 'Schreibfehler zählt nicht als Befund' ($aus -notmatch '\[(WARN|BAD)\].*(schreiben|belegt)')

    $null = Lauf ($text.Replace("Section (Get-ToolText '5. Ressourcendruck", "throw 'Abbruch'`nSection (Get-ToolText '5. Ressourcendruck")) "$temp\halb"
    $datei = Datei "$temp\halb"
    Check 'nach einem Abbruch bleibt das bis dahin Geprüfte' ($script:abbruch -eq 'Abbruch' -and $datei -and [IO.File]::ReadAllText($datei.FullName) -match '451 4\.4\.0')
} finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
