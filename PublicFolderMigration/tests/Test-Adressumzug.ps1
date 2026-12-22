<#
.SYNOPSIS
    Prüft, dass beim Cutover keine Mailadresse verloren geht.

.DESCRIPTION
    Move-MailFolderAddress läuft gegen nachgebildete Exchange-Cmdlets. Wie in Exchange darf eine
    Adresse nicht auf zwei Objekten stehen, und Fehler brechen nur mit -ErrorAction Stop ab.
      - alle Adressen kommen an, auch X500 mit ihrem Typ; vorhandene Adressen bleiben,
      - die Sicherungsdatei ist geschrieben, bevor der Ordner deaktiviert wird,
      - verzögerte Replikation wird durch Wiederholen überbrückt,
      - scheitert die Zuweisung endgültig oder das Deaktivieren, gibt es einen Fehler.
    Am Hauptskript wird geprüft, dass es Ordner nur über diese Funktion deaktiviert und die
    Adressliste des Postfachs nirgends komplett ersetzt.

.PARAMETER Funktionen
.PARAMETER Skript
    Andere Prüfobjekte, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Funktionen, [string]$Skript)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$ordner = Split-Path $hier -Parent
if (-not $Funktionen) { $Funktionen = Join-Path $ordner 'PFmig-Functions.ps1' }
if (-not $Skript) { $Skript = Join-Path $ordner 'Migrate-PublicFolders.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Funktionen, [ref]$null, [ref]$null)
$def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Move-MailFolderAddress' }, $true)
if (-not $def) { Write-Output '  FEHL Move-MailFolderAddress fehlt'; exit 1 }
. ([scriptblock]::Create($def.Extent.Text))

# Adresse wie in Exchange: als Text mit Typ, AddressString ohne.
function New-Adresse([string]$Text) {
    $a = [pscustomobject]@{ AddressString = ($Text -replace '^[^:]+:', '') }
    $a | Add-Member ScriptMethod ToString { $this.PSObject.Properties['Voll'].Value } -Force
    $a | Add-Member NoteProperty Voll $Text -PassThru
}
$sicherung = Join-Path ([IO.Path]::GetTempPath()) ("pfmig-test-{0}.csv" -f [guid]::NewGuid())
function Reset-Lage {
    $script:postfach = @('SMTP:alt@example.test', 'smtp:zweit@example.test')
    $script:ordnerAktiv = $true; $script:sperre = 0; $script:deaktivierenScheitert = $false
    $script:sicherungVorher = $false; $script:setAufrufe = 0
    if (Test-Path $sicherung) { Remove-Item $sicherung }
}
function Start-Sleep { param($Seconds) }
function Disable-MailPublicFolder {
    [CmdletBinding()] param($Identity, [switch]$Confirm)
    $script:sicherungVorher = Test-Path $sicherung
    if ($script:deaktivierenScheitert) { Write-Error 'Zugriff verweigert'; return }
    $script:ordnerAktiv = $false
}
function Get-Mailbox { [CmdletBinding()] param($Identity) [pscustomobject]@{ EmailAddresses = $script:postfach } }
function Set-Mailbox {
    [CmdletBinding()] param($Identity, $EmailAddresses, [switch]$EmailAddressPolicyEnabled)
    $script:setAufrufe++
    if ($script:ordnerAktiv -or $script:sperre -gt 0) { $script:sperre--; Write-Error 'Adresse wird bereits verwendet'; return }
    if ($EmailAddresses -is [hashtable]) { $script:postfach += $EmailAddresses.Add } else { $script:postfach = @($EmailAddresses) }
}
$pf = [pscustomobject]@{ EmailAddresses = @((New-Adresse 'SMTP:info@example.test'), (New-Adresse 'smtp:kontakt@example.test'), (New-Adresse 'X500:/o=Org/cn=info')) }
$argumente = @{ MailFolder = $pf; FolderPath = '\Info'; MailboxName = 'PF_Info'; BackupPath = $sicherung; Attempts = 3; WaitSeconds = 0 }

try {
    Reset-Lage
    $fehler = ''; try { Move-MailFolderAddress @argumente } catch { $fehler = $_.Exception.Message }
    Check 'Normalfall ohne Fehler' ($fehler -eq '')
    Check 'alle Adressen angekommen' (($script:postfach -contains 'smtp:info@example.test') -and ($script:postfach -contains 'smtp:kontakt@example.test'))
    Check 'X500-Adresse behält ihren Typ' ($script:postfach -contains 'X500:/o=Org/cn=info')
    Check 'vorhandene Adressen bleiben' (($script:postfach -contains 'SMTP:alt@example.test') -and ($script:postfach -contains 'smtp:zweit@example.test'))
    Check 'genau eine primäre Adresse' (@($script:postfach | Where-Object { $_ -clike 'SMTP:*' }).Count -eq 1)
    Check 'gesichert, bevor deaktiviert wird' $script:sicherungVorher
    $zeilen = @(if (Test-Path $sicherung) { Import-Csv $sicherung })
    Check 'Sicherung enthält alle Adressen mit Typ' ((($zeilen | ForEach-Object { $_.Address }) -join '|') -ceq 'SMTP:info@example.test|smtp:kontakt@example.test|X500:/o=Org/cn=info')

    Reset-Lage; $script:sperre = 2
    $fehler = ''; try { Move-MailFolderAddress @argumente } catch { $fehler = $_.Exception.Message }
    Check 'verzögerte Replikation: wiederholt und angekommen' ($fehler -eq '' -and $script:postfach -contains 'smtp:info@example.test')

    Reset-Lage; $script:sperre = 99
    $fehler = ''; try { Move-MailFolderAddress @argumente } catch { $fehler = $_.Exception.Message }
    Check 'endgültig gescheitert: Fehler nennt Adressen und Sicherung' ($fehler -match 'info@example\.test' -and $fehler.Contains($sicherung))

    Reset-Lage; $script:deaktivierenScheitert = $true
    $fehler = ''; try { Move-MailFolderAddress @argumente } catch { $fehler = $_.Exception.Message }
    Check 'Deaktivieren scheitert: Fehler, Postfach unverändert' ($fehler -ne '' -and $script:setAufrufe -eq 0)
} finally { if (Test-Path $sicherung) { Remove-Item $sicherung } }

$haupt = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$befehle = @($haupt.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true))
Check 'Hauptskript deaktiviert nur über die Funktion' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Disable-MailPublicFolder' }).Count -eq 0)
Check 'Hauptskript ersetzt keine Adressliste' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Set-Mailbox' -and $_.Extent.Text -match '-EmailAddresses\b' }).Count -eq 0)
Check 'Hauptskript ruft die Funktion auf' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Move-MailFolderAddress' }).Count -eq 1)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
