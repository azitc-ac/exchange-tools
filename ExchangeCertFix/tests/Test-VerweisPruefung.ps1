<#
.SYNOPSIS
    Prüft, dass ein Zertifikat nur gelöscht wird, wenn die Connector-Verweise wirklich gelesen wurden.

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
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

$global:Vp = @{}
$modul = New-Module -Name VpAttrappe {
    function Kaputt($Was) { $global:Vp.Kaputt -eq $Was }
    function Get-PSSnapin { [CmdletBinding()] param($Name, [switch]$Registered) 'vorhanden' }
    function Get-ExchangeCertificate { [CmdletBinding()] param($Server)
        if (Kaputt 'Zertifikate') { Write-Error 'RPC-Fehler'; return }
        foreach ($t in 'NEU', 'ALT1', 'ALT2') { [pscustomobject]@{ Thumbprint = $t; Issuer = 'CN=CA'; Subject = 'CN=mail.contoso.example'; NotAfter = Get-Date; Services = 'SMTP' } } }
    function Get-TransportService { [CmdletBinding()] param($Identity)
        if (Kaputt 'Transport') { Write-Error 'RPC-Fehler'; return }
        [pscustomobject]@{ InternalTransportCertificateThumbprint = 'INTERN' } }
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
    function Out-GridView { [CmdletBinding()] param([Parameter(ValueFromPipeline)]$InputObject, [switch]$PassThru, $Title)
        begin { $alle = @() } process { $alle += $InputObject }
        end { if ($Title -match 'NEW') { $alle | Where-Object Thumbprint -eq 'NEU' } else { $alle } } }
    function Read-Host { param($Prompt) $global:Vp.Gefragt = $true; 'y' }
    Export-ModuleMember -Function *
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
function Lauf($Kaputt) {
    $global:Vp = @{ Kaputt = $Kaputt; Stand = @{}; Weg = @(); Gefragt = $false }
    $script:meldung = ''
    $script:aus = try { & $kopie 2>$null 3>&1 6>&1 | Out-String -Width 400 } catch { $script:meldung = $_.Exception.Message }
}
$name = '<I>CN=CA<S>CN=mail.contoso.example'
try {
    Lauf ''
    Check "alles lesbar: beide alten Zertifikate entfernt ($meldung)" (($Vp.Weg -join ',') -eq 'ALT1,ALT2')
    Check 'alles lesbar: alle Verweise wiederhergestellt' (-not @('S1', 'S2', 'E1' | Where-Object { $Vp.Stand[$_] -ne $name }))
    foreach ($k in 'Zertifikate', 'Transport', 'Senden', 'Empfangen') {
        Lauf $k
        Check "Abfrage $k scheitert: Abbruch ohne Rückfrage, nichts gelöscht, nichts geändert" ($meldung -and -not $Vp.Weg.Count -and -not $Vp.Stand.Count -and -not $Vp.Gefragt)
    }
    Lauf 'Leeren S2'
    Check 'Verweis lässt sich nicht lösen: nichts gelöscht, Rest wiederhergestellt' ($meldung -and -not $Vp.Weg.Count -and $Vp.Stand['S1'] -eq $name)
    Lauf 'Zurück S1'
    Check 'Wiederherstellung scheitert: die übrigen kommen zurück' ($Vp.Stand['S2'] -eq $name -and $Vp.Stand['E1'] -eq $name)
    Check 'Wiederherstellung scheitert: Meldung nennt Connector und Wert' ("$aus" -match 'NOT restored: send connector S1' -and "$aus".Contains($name))
} finally { Remove-Module VpAttrappe; Remove-Item $kopie -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
