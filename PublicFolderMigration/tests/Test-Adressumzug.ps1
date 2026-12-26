<#
.SYNOPSIS
    Prüft, dass beim Cutover und auf dem Rückweg keine Mailadresse verloren geht.

.DESCRIPTION
    Move-MailFolderAddress, Restore-MailFolderAddress und Undo-MailflowCutover laufen gegen
    nachgebildete Exchange-Cmdlets. Wie in Exchange darf eine Adresse nicht auf zwei Objekten
    stehen, die primäre Adresse lässt sich nicht entfernen, und Fehler brechen nur mit
    -ErrorAction Stop ab.
      - alle Adressen kommen an, auch X500 mit ihrem Typ; vorhandene Adressen bleiben,
      - die LegacyExchangeDN des Ordners kommt als X500-Adresse mit,
      - die Sicherungsdatei ist geschrieben, bevor der Ordner deaktiviert wird,
      - verzögerte Replikation wird durch Wiederholen überbrückt,
      - scheitert die Zuweisung oder wird der Lauf mittendrin gestoppt, hat der Ordner seine
        Adressen danach wieder,
      - der Rückweg stellt Ordner und Postfach her, auch aus Dateien der Version 1.1.0 und nach
        einem hart beendeten Lauf; er ist wiederholbar, -WhatIf ändert nichts.
    Am Hauptskript wird geprüft, dass es Ordner nur über diese Funktionen ändert, die Adressliste
    des Postfachs nirgends komplett ersetzt und -RollbackCutover sonst nichts tut.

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
$quelltext = foreach ($n in 'Test-StopRequest', 'Move-MailFolderAddress', 'Restore-MailFolderAddress', 'Undo-MailflowCutover') {
    $def = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true)
    if (-not $def) { Write-Output "  FEHL $n fehlt"; exit 1 }
    $def.Extent.Text
}

# Nachgebautes Exchange: $global:Welt.Postfach und $global:Welt.Ordner[Pfad] (fehlt = nicht mailaktiviert).
# Die Funktionen sind jetzt zweisprachig; hier fest auf Englisch, damit die geprüften Texte stimmen.
$attrappen = @'
function Get-ToolText([string]$De, [string]$En) { $En }
function Start-Sleep { param($Seconds) $global:Welt.Pausen++; if ($global:Welt.Haengt) { $global:Welt.Wartet = $true; [Threading.Thread]::Sleep(100) } }
function Test-Vergeben($Adressen, $Eigene) {
    $andere = @($global:Welt.Postfach) + @($global:Welt.Ordner.Values | ForEach-Object { $_ })
    foreach ($a in $Adressen) { if ($Eigene -notcontains $a -and $andere -contains $a) { return $true } }
    $false
}
function Disable-MailPublicFolder {
    [CmdletBinding()] param($Identity, [switch]$Confirm)
    $global:Welt.SicherungVorher = Test-Path $global:Welt.Sicherung
    if ($global:Welt.DeaktivierenScheitert) { Write-Error 'Zugriff verweigert'; return }
    $global:Welt.Ordner.Remove($Identity.Pfad)
}
function Enable-MailPublicFolder {
    [CmdletBinding()] param($Identity)
    if ($global:Welt.Ordner.ContainsKey($Identity)) { Write-Error 'schon mailaktiviert'; return }
    $global:Welt.Ordner[$Identity] = @("SMTP:neu$($Identity.Trim('\'))@example.test")
}
function Get-MailPublicFolder {
    [CmdletBinding()] param($Identity)
    if (-not $global:Welt.Ordner.ContainsKey($Identity)) { Write-Error 'nicht mailaktiviert'; return }
    [pscustomobject]@{ EmailAddresses = $global:Welt.Ordner[$Identity] }
}
function Set-MailPublicFolder {
    [CmdletBinding()] param($Identity, $EmailAddresses, $EmailAddressPolicyEnabled)
    $global:Welt.Schreibend++
    if ($global:Welt.OrdnerNimmtNicht) { Write-Error 'Ordner gesperrt'; return }
    if (Test-Vergeben $EmailAddresses $global:Welt.Ordner[$Identity]) { Write-Error 'Adresse wird bereits verwendet'; return }
    $global:Welt.Ordner[$Identity] = @($EmailAddresses)
}
function Get-Mailbox { [CmdletBinding()] param($Identity) $global:Welt.Gefragt = "$Identity"; [pscustomobject]@{ Guid = 'guid-1'; EmailAddresses = $global:Welt.Postfach } }
function Set-Mailbox {
    [CmdletBinding()] param($Identity, $EmailAddresses, $WindowsEmailAddress, [switch]$EmailAddressPolicyEnabled)
    $global:Welt.Schreibend++; $p = @($global:Welt.Postfach)
    if ($WindowsEmailAddress) {
        $p = @($p | Where-Object { $_ -ne "smtp:$WindowsEmailAddress" } | ForEach-Object { $_ -replace '^smtp:', 'smtp:' })
        $global:Welt.Postfach = @("SMTP:$WindowsEmailAddress") + $p; return
    }
    if ($EmailAddresses -isnot [hashtable]) { $global:Welt.Postfach = @($EmailAddresses); return }
    if ($EmailAddresses.ContainsKey('Add')) {
        if ($global:Welt.Sperre -gt 0) { $global:Welt.Sperre--; Write-Error 'Adresse wird bereits verwendet'; return }
        # Exchange lehnt eine zweite primäre (großes SMTP:) neben einer bestehenden ab und wendet dann nichts an.
        if (@($EmailAddresses.Add | Where-Object { $_ -clike 'SMTP:*' }).Count -and @($p | Where-Object { $_ -clike 'SMTP:*' }).Count) {
            Write-Error 'There are multiple primary SMTP addresses. Please ensure there is only one primary address for each address type.'; return
        }
        if (Test-Vergeben $EmailAddresses.Add $p) { Write-Error 'Adresse wird bereits verwendet'; return }
        $p += $EmailAddresses.Add
    }
    if ($EmailAddresses.ContainsKey('Remove')) {
        if (@($p | Where-Object { $_ -clike 'SMTP:*' -and $EmailAddresses.Remove -contains $_ }).Count) { Write-Error 'primäre Adresse'; return }
        $p = @($p | Where-Object { $EmailAddresses.Remove -notcontains $_ })
    }
    $global:Welt.Postfach = $p
}
'@
. ([scriptblock]::Create($attrappen + "`n" + ($quelltext -join "`n")))

# Adresse wie in Exchange: als Text mit Typ, AddressString ohne.
function New-Adresse([string]$Text) {
    $a = [pscustomobject]@{ AddressString = ($Text -replace '^[^:]+:', '') }
    $a | Add-Member ScriptMethod ToString { $this.PSObject.Properties['Voll'].Value } -Force
    $a | Add-Member NoteProperty Voll $Text -PassThru
}
$sicherung = Join-Path ([IO.Path]::GetTempPath()) ("pfmig-test-{0}.csv" -f [guid]::NewGuid())
$info = 'SMTP:info@example.test', 'smtp:kontakt@example.test', 'X500:/o=Org/cn=info'
$vorher = 'smtp:zweit@example.test', 'SMTP:alt@example.test'
function Reset-Lage {
    $global:Welt = @{ Postfach = $vorher; Ordner = @{ '\Info' = $info }; Sperre = 0; Pausen = 0; Schreibend = 0; Sicherung = $sicherung }
    if (Test-Path $sicherung) { Remove-Item $sicherung }
}
function Umzug { $script:fehler = ''; try { Move-MailFolderAddress @argumente 3>$null } catch { $script:fehler = $_.Exception.Message } }
function Rueckweg([hashtable]$P = @{}) { $script:fehler = ''; try { Undo-MailflowCutover -BackupPath $sicherung -Attempts 3 -WaitSeconds 0 @P 3>$null 6>$null } catch { $script:fehler = $_.Exception.Message } }
function Text($Liste) { (@($Liste) | Sort-Object { "$_".ToLower() }) -join '|' }
function Test-OrdnerZurueck { @($info | Where-Object { @($global:Welt.Ordner['\Info']) -cnotcontains $_ }).Count -eq 0 }
$pf = [pscustomobject]@{ Pfad = '\Info'; LegacyExchangeDN = '/o=Org/cn=alt'; EmailAddresses = @($info | ForEach-Object { New-Adresse $_ }) }
$argumente = @{ MailFolder = $pf; FolderPath = '\Info'; MailboxName = 'PF_Info'; BackupPath = $sicherung; Attempts = 3; WaitSeconds = 0 }

try {
    # Hinweg
    Reset-Lage; Umzug
    Check "Normalfall ohne Fehler ($script:fehler)" ($script:fehler -eq '')
    Check 'alle Adressen angekommen' (($global:Welt.Postfach -contains 'smtp:info@example.test') -and ($global:Welt.Postfach -contains 'smtp:kontakt@example.test'))
    Check 'X500-Adresse behält ihren Typ' ($global:Welt.Postfach -contains 'X500:/o=Org/cn=info')
    Check 'vorhandene Adressen bleiben' (($global:Welt.Postfach -ccontains 'SMTP:alt@example.test') -and ($global:Welt.Postfach -contains 'smtp:zweit@example.test'))
    Check 'genau eine primäre Adresse' (@($global:Welt.Postfach | Where-Object { $_ -clike 'SMTP:*' }).Count -eq 1)
    Check 'primäre Ordner-Adresse kommt als sekundär klein an (kein multiple-primary-Fehler)' ($script:fehler -eq '' -and ($global:Welt.Postfach -ccontains 'smtp:info@example.test'))
    Check 'gesichert, bevor deaktiviert wird' $global:Welt.SicherungVorher
    $zeilen = @(if (Test-Path $sicherung) { Import-Csv $sicherung })
    Check 'Sicherung enthält alle Adressen mit Typ' ((($zeilen | ForEach-Object { $_.Address }) -join '|') -ceq (($info + 'X500:/o=Org/cn=alt') -join '|'))
    Check 'alte interne Adresse (LegacyExchangeDN) kommt als X500 mit' ($global:Welt.Postfach -contains 'X500:/o=Org/cn=alt')
    Check 'Sicherung nennt Postfach und dessen primäre Adresse' ($zeilen[0].Mailbox -eq 'guid-1' -and $zeilen[0].MailboxPrimary -ceq 'SMTP:alt@example.test')

    Reset-Lage; $global:Welt.Sperre = 2; Umzug
    Check 'verzögerte Replikation: wiederholt und angekommen' ($script:fehler -eq '' -and $global:Welt.Postfach -contains 'smtp:info@example.test')

    $ohne = @{} + $argumente; $ohne.MailFolder = [pscustomobject]@{ Pfad = '\Info'; EmailAddresses = $pf.EmailAddresses }
    Reset-Lage; $script:fehler = ''; try { Move-MailFolderAddress @ohne } catch { $script:fehler = $_.Exception.Message }
    Check 'ohne LegacyExchangeDN: keine leere X500-Adresse' ($script:fehler -eq '' -and $global:Welt.Postfach -notcontains 'X500:')
    $schon = @{} + $argumente; $schon.MailFolder = [pscustomobject]@{ Pfad = '\Info'; LegacyExchangeDN = '/o=Org/cn=info'; EmailAddresses = $pf.EmailAddresses }
    Reset-Lage; Move-MailFolderAddress @schon
    Check 'LegacyExchangeDN schon als X500 vorhanden: nur einmal' (@($global:Welt.Postfach -eq 'X500:/o=Org/cn=info').Count -eq 1)

    # Hinweg scheitert oder wird gestoppt: Adressen sind wieder am Ordner
    Reset-Lage; $global:Welt.Sperre = 99; Umzug
    Check 'endgültig gescheitert: Fehler nennt Adressen und Sicherung' ($script:fehler -match 'info@example\.test' -and $script:fehler.Contains($sicherung))
    Check 'endgültig gescheitert: Ordner hat alle Adressen wieder' (Test-OrdnerZurueck)
    Check 'endgültig gescheitert: Fehler sagt es, Postfach wie vorher' ($script:fehler -match 'has its addresses back' -and (Text $global:Welt.Postfach) -ceq (Text $vorher))

    Reset-Lage; $global:Welt.Sperre = 99; $global:Welt.OrdnerNimmtNicht = $true; Umzug
    Check 'auch der Ordner nimmt nichts: Fehler nennt den Rückweg' ($script:fehler -match 'could NOT be restored' -and $script:fehler -match '-RollbackCutover')

    Reset-Lage; $global:Welt.DeaktivierenScheitert = $true; Umzug
    Check 'Deaktivieren scheitert: Fehler, nichts verändert' ($script:fehler -match 'Zugriff verweigert' -and $global:Welt.Schreibend -eq 0 -and (Test-OrdnerZurueck))

    # Strg+C: Der Lauf wird gestoppt, während er auf die Replikation wartet.
    Reset-Lage; $global:Welt.Sperre = 9999; $global:Welt.Haengt = $true
    $ps = [powershell]::Create()
    try {
        $ps.Runspace.SessionStateProxy.SetVariable('global:Welt', $global:Welt)
        $ps.Runspace.SessionStateProxy.SetVariable('global:Argumente', ($argumente + @{}))
        $null = $ps.AddScript($attrappen + "`n" + ($quelltext -join "`n") + "`n`$a = `$global:Argumente; `$a.Attempts = 500; Move-MailFolderAddress @a")
        $lauf = $ps.BeginInvoke(); $n = 0
        while (-not $global:Welt.Wartet -and $n++ -lt 100) { [Threading.Thread]::Sleep(50) }
        $unterwegs = -not $global:Welt.Ordner.ContainsKey('\Info')
        $ps.Stop()
        Check 'Abbruch mittendrin: Ordner war deaktiviert, Lauf gestoppt' ($global:Welt.Wartet -and $unterwegs -and $ps.InvocationStateInfo.State -eq 'Stopped')
        Check 'Abbruch mittendrin: Ordner hat alle Adressen wieder' (Test-OrdnerZurueck)
    } finally { $ps.Dispose() }

    # Rückweg
    Reset-Lage; Umzug; Set-Mailbox -Identity x -WindowsEmailAddress 'info@example.test'
    $nachUmzug = Text $global:Welt.Postfach; $global:Welt.Schreibend = 0; Rueckweg @{ WhatIf = $true }
    Check 'Rückweg mit -WhatIf ändert nichts' ($script:fehler -eq '' -and $global:Welt.Schreibend -eq 0 -and (Text $global:Welt.Postfach) -ceq $nachUmzug)
    Rueckweg
    Check "Rückweg: Ordner hat alle Adressen ($script:fehler)" ($script:fehler -eq '' -and (Test-OrdnerZurueck))
    Check 'Rückweg: Postfach wie vorher, mit alter primärer Adresse' ((Text $global:Welt.Postfach) -ceq (Text $vorher))
    Check 'Rückweg: Antworten auf alte interne Mails kommen an (X500)' ($global:Welt.Ordner['\Info'] -contains 'X500:/o=Org/cn=alt')
    Check 'Rückweg: findet das Postfach über die GUID' ($global:Welt.Gefragt -eq 'guid-1')
    $global:Welt.Schreibend = 0; Rueckweg
    Check 'Rückweg ein zweites Mal: nichts zu tun, kein Fehler' ($script:fehler -eq '' -and $global:Welt.Schreibend -eq 0)

    Reset-Lage; Umzug; $global:Welt.Postfach = $vorher; Rueckweg
    Check 'Rückweg nach hart beendetem Lauf (Adressen nirgends)' ($script:fehler -eq '' -and (Test-OrdnerZurueck))

    Reset-Lage; Umzug; $global:Welt.OrdnerNimmtNicht = $true; Rueckweg
    Check 'Rückweg scheitert: Fehler, Adressen bleiben am Postfach' ($script:fehler -match 'Not restored: \\Info' -and $global:Welt.Postfach -contains 'smtp:info@example.test')

    Reset-Lage; Umzug; Set-Mailbox -Identity x -WindowsEmailAddress 'info@example.test'
    $alt = @(Import-Csv $sicherung | Select-Object FolderPath, Address); $alt | Export-Csv $sicherung -NoTypeInformation -Encoding UTF8
    Rueckweg
    Check 'Datei der Version 1.1.0 ohne Postfach: Hinweis auf -TargetMailboxName' ($script:fehler -match 'TargetMailboxName')
    Rueckweg @{ MailboxName = 'PF_Info' }
    Check 'Datei der Version 1.1.0 mit Postfach: hergestellt' ($script:fehler -eq '' -and (Test-OrdnerZurueck) -and (Text $global:Welt.Postfach) -eq (Text $vorher))
} finally { if (Test-Path $sicherung) { Remove-Item $sicherung }; Remove-Variable Welt -Scope Global -ErrorAction SilentlyContinue }

$haupt = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$befehle = @($haupt.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true))
Check 'Hauptskript deaktiviert nur über die Funktion' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Disable-MailPublicFolder' }).Count -eq 0)
Check 'Hauptskript ersetzt keine Adressliste' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Set-Mailbox' -and $_.Extent.Text -match '-EmailAddresses\b' }).Count -eq 0)
Check 'Hauptskript ruft die Funktion auf' (@($befehle | Where-Object { $_.GetCommandName() -eq 'Move-MailFolderAddress' }).Count -eq 1)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
