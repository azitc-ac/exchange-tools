<#
.SYNOPSIS
    Prüft, dass ein Zertifikat nur gelöscht wird, wenn die Connector-Verweise wirklich gelesen wurden,
    die Auswahl stimmt und jemand zugestimmt hat.

.DESCRIPTION
    Remove-SupersededExchangeCertificate.ps1 läuft komplett gegen nachgebildete Cmdlets aus einem
    Modul. Wie die importierten Cmdlets der Exchange-Verwaltungsshell melden sie Fehler ohne Abbruch,
    solange kein -ErrorAction Stop dabeisteht. Kein Zertifikat und kein Connector wird angefasst.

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

# Der Neustart mit Adminrechten entfällt im Test, alles andere bleibt unverändert.
$pfad = Join-Path $Quelle 'Remove-SupersededExchangeCertificate.ps1'
$baum = [System.Management.Automation.Language.Parser]::ParseFile($pfad, [ref]$null, [ref]$null)
$start = $baum.Find({ param($a) $a -is [System.Management.Automation.Language.IfStatementAst] -and $a.Extent.Text -match 'IsInRole' }, $true)
$text = $baum.Extent.Text.Remove($start.Extent.StartOffset, $start.Extent.EndOffset - $start.Extent.StartOffset)
$kopie = Join-Path ([IO.Path]::GetTempPath()) ("verweis-{0}.ps1" -f [guid]::NewGuid())
# Ob jemand antworten kann, bestimmt der Test. Die Definition des Startblocks wird dafür ersetzt.
$frei = [regex]::Matches($text, '(?m)^function Test-ToolInteractive \{')
if ($frei.Count -ne 1) { Write-Output '  FEHL Test-ToolInteractive nicht gefunden'; exit 1 }
# Die Ausgabe ist jetzt zweisprachig und richtet sich sonst nach der Anzeigesprache des Testrechners.
# Die Prüftexte unten sind englisch, darum hier fest auf Englisch - sonst schlüge der Test auf
# deutschem Windows fehl, ohne dass am Werkzeug etwas falsch wäre.
$text = $text.Replace('# </prolog:start>', "# </prolog:start>`r`n`$script:ToolLanguage = 'en'`r`nfunction Test-ToolInteractive { -not `$global:Vp.OhneBediener }`r`nfunction Wait-ToolWindow { }")
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

$global:Vp = @{}
$modul = New-Module -Name VpAttrappe {
    function Kaputt($Was) { $global:Vp.Kaputt -eq $Was }
    function Get-PSSnapin { [CmdletBinding()] param($Name, [switch]$Registered) 'vorhanden' }
    function Get-ExchangeCertificate { [CmdletBinding()] param($Server)
        if (Kaputt 'Zertifikate') { Write-Error 'RPC-Fehler'; return }
        $global:Vp.Welt | ForEach-Object { [pscustomobject]@{ Thumbprint = $_.T; Issuer = 'CN=CA'; Subject = $_.S; HasPrivateKey = $true
            NotAfter = (Get-Date).Date.AddDays($_.Tage); Services = $_.D } } }
    function Get-TransportService { [CmdletBinding()] param($Identity)
        if (Kaputt 'Transport') { Write-Error 'RPC-Fehler'; return }
        [pscustomobject]@{ InternalTransportCertificateThumbprint = $global:Vp.Intern } }
    function Get-SendConnector { [CmdletBinding()] param()
        if (Kaputt 'Senden') { Write-Error 'RPC-Fehler'; return }
        foreach ($n in 'S1', 'S2') { [pscustomobject]@{ Name = $n; Identity = $n; TlsCertificateName = '<I>CN=CA<S>CN=mail.contoso.example' } } }
    function Get-ReceiveConnector { [CmdletBinding()] param($Server)
        if (Kaputt 'Empfangen') { Write-Error 'RPC-Fehler'; return }
        [pscustomobject]@{ Name = 'E1'; Identity = 'E1'; TlsCertificateName = '<I>CN=CA<S>CN=mail.contoso.example' } }
    function Setze($Art, $Id, $Wert) {
        $leeren = -not $Wert
        if (($leeren -and (Kaputt "Leeren $Id")) -or (-not $leeren -and (Kaputt "Zurück $Id"))) { return $true }
        $global:Vp.Stand[$Id] = $Wert; $false }
    function Set-SendConnector { [CmdletBinding()] param($Identity, $TlsCertificateName) if (Setze 'S' $Identity $TlsCertificateName) { Write-Error 'RPC-Fehler' } }
    function Set-ReceiveConnector { [CmdletBinding()] param($Identity, $TlsCertificateName) if (Setze 'E' $Identity $TlsCertificateName) { Write-Error 'RPC-Fehler' } }
    function Remove-ExchangeCertificate { [CmdletBinding(SupportsShouldProcess)] param($Server, $Thumbprint) $global:Vp.Weg += $Thumbprint }
    # Antwortet nach Frage; die Vorgabe (Enter) gilt, wo der Test nichts vorgibt.
    function Read-Host { param($Prompt)
        $global:Vp.Fragen += $Prompt
        foreach ($k in $global:Vp.Antwort.Keys) { if ($Prompt -match $k) { return $global:Vp.Antwort[$k] } }
        '' }
    Export-ModuleMember -Function *
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
$mail = 'CN=mail.contoso.example'
$normal = @(@{ T = 'ALT1'; S = $mail; Tage = 5; D = 'SMTP' }, @{ T = 'NEU'; S = $mail; Tage = 90; D = 'IIS, SMTP' }, @{ T = 'ALT2'; S = $mail; Tage = -30; D = 'SMTP' })
function Lauf($Kaputt, [hashtable]$P = @{}, $Welt = $normal, [hashtable]$Antwort = @{ 'Remove the old' = 'y' }, $Intern = 'INTERN', [switch]$OhneBediener) {
    $global:Vp = @{ Kaputt = $Kaputt; Stand = @{}; Weg = @(); Fragen = @(); Welt = $Welt; Antwort = $Antwort; Intern = $Intern; OhneBediener = [bool]$OhneBediener }
    $script:meldung = ''
    $script:aus = try { & $kopie @P 2>$null 3>&1 6>&1 | Out-String -Width 400 } catch { $script:meldung = $_.Exception.Message }
}
$name = '<I>CN=CA<S>CN=mail.contoso.example'
try {
    Lauf ''
    Check "alles lesbar: beide alten Zertifikate entfernt ($meldung)" (($Vp.Weg -join ',') -eq 'ALT1,ALT2')
    Check 'alles lesbar: alle Verweise wiederhergestellt' (-not @('S1', 'S2', 'E1' | Where-Object { $Vp.Stand[$_] -ne $name }))
    foreach ($k in 'Zertifikate', 'Transport', 'Senden', 'Empfangen') {
        Lauf $k
        Check "Abfrage $k scheitert: Abbruch ohne Rückfrage, nichts gelöscht, nichts geändert" ($meldung -and -not $Vp.Weg.Count -and -not $Vp.Stand.Count -and -not @($Vp.Fragen -match 'Remove the old').Count)
    }
    Lauf 'Leeren S2'
    Check 'Verweis lässt sich nicht lösen: nichts gelöscht, Rest wiederhergestellt' ($meldung -and -not $Vp.Weg.Count -and $Vp.Stand['S1'] -eq $name)
    Lauf 'Zurück S1'
    Check 'Wiederherstellung scheitert: die übrigen kommen zurück' ($Vp.Stand['S2'] -eq $name -and $Vp.Stand['E1'] -eq $name)
    Check 'Wiederherstellung scheitert: Meldung nennt Connector und Wert' ("$aus" -match 'NOT restored: send connector S1' -and "$aus".Contains($name))

    # Auswahl und Zustimmung
    Lauf '' -Antwort @{}
    Check 'Enter an der letzten Frage löscht nichts' (-not $Vp.Weg.Count -and -not $Vp.Stand.Count -and $aus -match 'Nothing was changed')
    Lauf '' @{ NewThumbprint = 'ALT1'; OldThumbprint = 'NEU' }
    Check "alt und neu vertauscht: Abbruch, nichts gelöscht ($meldung)" ($meldung -match 'swapped' -and -not $Vp.Weg.Count -and -not $Vp.Stand.Count)
    Lauf '' @{ NewThumbprint = 'ALT2'; OldThumbprint = 'ALT1' }
    Check 'das neue ist abgelaufen: Abbruch' ($meldung -match 'expired' -and -not $Vp.Weg.Count)
    Lauf '' @{} ($normal + @{ T = 'WEB'; S = $mail; Tage = 1; D = 'IIS' } + @{ T = 'FREMD'; S = 'CN=andere'; Tage = 1; D = 'SMTP' })
    Check 'angeboten werden nur ältere gleichen Namens ohne IIS' (($Vp.Weg -join ',') -eq 'ALT1,ALT2' -and $aus -match 'Not offered.*WEB')
    Lauf '' @{} $normal @{ 'Remove the old' = 'y' } 'ALT1'
    Check 'internes Transportzertifikat wird nicht angeboten' (($Vp.Weg -join ',') -eq 'ALT2')
    Lauf '' @{ NewThumbprint = 'NEU'; OldThumbprint = 'ALT1' } $normal @{ 'Remove the old' = 'y' } 'ALT1'
    Check 'internes Transportzertifikat ausdrücklich genannt: Abbruch' ($meldung -match 'internal transport' -and -not $Vp.Weg.Count)
    Lauf '' @{ NewThumbprint = 'NEU'; OldThumbprint = 'ALT1,ALT2' }
    Check 'mit Parametern: nur die Bestätigung wird gefragt' (($Vp.Weg -join ',') -eq 'ALT1,ALT2' -and $Vp.Fragen.Count -eq 1)
    Lauf '' @{ NewThumbprint = 'NEU'; OldThumbprint = 'ALT1' } -OhneBediener
    Check 'ohne Bediener: Abbruch, nichts gelöscht, keine Frage' ($meldung -match 'confirmation' -and -not $Vp.Weg.Count -and -not $Vp.Fragen.Count)
    Lauf '' -OhneBediener
    Check 'ohne Bediener und ohne Parameter: Meldung nennt den Parameter' ($meldung -match 'NewThumbprint' -and -not $Vp.Weg.Count)
} finally { Remove-Module VpAttrappe; Remove-Item $kopie -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
