<#
.SYNOPSIS
    Prüft, wie Invoke-EopAudit SPF- und DMARC-Einträge bewertet.

.DESCRIPTION
    Ein ganzer Lauf gegen nachgebildete Cmdlets und einen nachgebildeten Resolve-DnsName.
      - SPF: Ausschlaggebend ist der Mechanismus all oder redirect=, nicht die Zeichenfolge "-all".
        Mehrere Einträge und ein fehlendes Ende werden eigens gemeldet.
      - DMARC: p=reject mit schwächerem sp ist eine Lücke bei Subdomänen. Fehlt sp, gilt p.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Sprache fest auf Deutsch stellen, damit die geprüften deutschen Texte unabhängig von der Anzeigesprache entstehen.
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'de-DE'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Invoke-EopAudit.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$M = 'include:spf.protection.outlook.com'
$ok = 'OK'; $besser = 'Verbesserung empfohlen'; $kritisch = 'Kritisch'
# Domäne = SPF-Einträge, erwartete Bewertung, Muster im Hinweis oder Ist-Wert
$spf = [ordered]@{
    'hart.example'        = @("v=spf1 $M -all"), $ok, 'Endet auf -all'
    'gross.example'       = @("v=spf1 $M -ALL"), $ok, 'Endet auf -all'
    'include.example'     = @("v=spf1 include:spf-all.fabrikam.com ~all"), $besser, 'Endet auf ~all'
    'includeende.example' = @("v=spf1 ~all include:fabrikam-all"), $besser, 'Endet auf ~all'
    'includekurz.example' = @("v=spf1 include:fabrikam-all"), $besser, 'fehlt all'
    'includeohne.example' = @("v=spf1 include:spf-all.fabrikam.com"), $besser, 'fehlt all'
    'neutral.example'     = @("v=spf1 $M ?all"), $besser, '\?all'
    'offen.example'       = @("v=spf1 $M +all"), $kritisch, 'Jeder Server'
    'nackt.example'       = @("v=spf1 $M all"), $kritisch, 'Jeder Server'
    'ohne.example'        = @("v=spf1 $M"), $besser, 'fehlt all'
    'zwei.example'        = @("v=spf1 $M -all", 'v=spf1 ip4:192.0.2.1 -all'), $kritisch, '^2 SPF-Records: \[1\] v=spf1 .* -all  \[2\] v=spf1 ip4'
    'keiner.example'      = @('andere=angabe'), $kritisch, 'kein SPF'
    'weiter.example'      = @('v=spf1 redirect=_spf.contoso.com'), $ok, '_spf\.contoso\.com'
    'weiterweich.example' = @('v=spf1 redirect=_weich.contoso.com'), $besser, 'Endet auf ~all'
    'weiterleer.example'  = @('v=spf1 redirect=_nichts.contoso.com'), $kritisch, 'kein SPF'
    'kreis.example'       = @('v=spf1 redirect=kreis.example'), $kritisch, 'Zu viele'
    'beides.example'      = @('v=spf1 redirect=_nichts.contoso.com -all'), $ok, 'Endet auf -all'
    'version.example'     = @('v=spf10 -all'), $kritisch, 'kein SPF'
}
$dmarc = [ordered]@{
    'hart.example'    = @('v=DMARC1; p=reject'), $ok, ''
    'gross.example'   = @('v=DMARC1; p=reject; sp=reject'), $ok, ''
    'include.example' = @('v=DMARC1; p=reject; sp=none'), $besser, 'Lücke bei Subdomänen.*sp=none'
    'neutral.example' = @('v=DMARC1; sp = quarantine ; p=reject'), $besser, 'Lücke bei Subdomänen.*sp=quarantine'
    'offen.example'   = @('v=DMARC1; p=quarantine; sp=none'), $besser, 'Lücke bei Subdomänen'
    'nackt.example'   = @('v=DMARC1; p=quarantine; sp=reject'), $besser, '^$'
    'ohne.example'    = @('v=DMARC1; p=reject; sp=nein'), $kritisch, 'ungültig'
    'zwei.example'    = @('v=DMARC1; p=reject', 'v=DMARC1; p=none'), $kritisch, 'mehreren'
    'sub.hart.example' = @('v=DMARC1; p=reject; sp=none'), $ok, ''
}
$global:EopTxt = @{ '_spf.contoso.com' = @("v=spf1 $M -all"); '_weich.contoso.com' = @('v=spf1 ~all') }
foreach ($k in $spf.Keys) { $global:EopTxt[$k] = $spf[$k][0] }
foreach ($k in $dmarc.Keys) { $global:EopTxt["_dmarc.$k"] = $dmarc[$k][0] }
$global:EopTxt['zeit.example'] = @('v=spf1 redirect=zeitaus.example')

$baum = [System.Management.Automation.Language.Parser]::ParseFile($Skript, [ref]$null, [ref]$null)
$baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] -and $a.GetCommandName() -eq 'Invoke-SafeCommand' }, $true) | ForEach-Object {
    $_.FindAll({ param($x) $x -is [System.Management.Automation.Language.CommandAst] -and $x.GetCommandName() -like 'Get-*' }, $true) | ForEach-Object { $_.GetCommandName() }
} | Where-Object { $_ -ne 'Get-SafeProperty' } | Sort-Object -Unique | ForEach-Object { Set-Item "function:global:$_" { } }
$global:EopDomaenen = @(@($spf.Keys) + 'sub.hart.example' + 'zeit.example')
function global:Get-AcceptedDomain { $global:EopDomaenen | ForEach-Object { [pscustomobject]@{ DomainName = $_; DomainType = 'Authoritative' } } }
function global:Get-ConnectionInformation { }
function global:Resolve-DnsName {
    [CmdletBinding()] param($Name, $Type)
    if ($Name -eq 'zeitaus.example') { throw (New-Object System.ComponentModel.Win32Exception 1460) }
    # Lange Einträge kommen als mehrere Zeichenketten eines Eintrags an.
    if ($Type -eq 'TXT') { foreach ($e in $global:EopTxt[$Name]) { if ($e) { [pscustomobject]@{ QueryType = 'TXT'; Strings = @($e.Substring(0, 5), $e.Substring(5)) } } } }
}
$ziel = Join-Path ([IO.Path]::GetTempPath()) ('eop-dns-' + [guid]::NewGuid().ToString('N'))
try {
    $r = @(& $Skript -SkipConnect -OutputFolder $ziel -CustomerName Test -PassThru 3>$null 6>$null)
} finally { if (Test-Path $ziel) { Remove-Item $ziel -Recurse -Force } }
foreach ($art in @{ Id = 'AUTH-01'; Soll = $spf; Name = 'SPF' }, @{ Id = 'AUTH-06'; Soll = $dmarc; Name = 'DMARC' }) {
    foreach ($d in $art.Soll.Keys) {
        $eintrag, $rate, $muster = $art.Soll[$d]
        $b = @($r | Where-Object { $_.ID -eq $art.Id -and $_.Objekt -eq $d })
        $passt = $b.Count -eq 1 -and $b[0].Bewertung -eq $rate -and ("$($b[0].Hinweis)" -match $muster -or "$($b[0].IstWert)" -match $muster)
        Check "$($art.Name) $($eintrag -join ' | '): $rate$(if (-not $passt) { " - ist $($b.Bewertung): $($b.Hinweis)" })" $passt
    }
}
Check 'redirect-Ziel nicht abfragbar: kein SPF-Urteil, sondern nicht prüfbar' (@($r | Where-Object { $_.ID -eq 'AUTH-01' -and $_.Objekt -eq 'zeit.example' }).Count -eq 0 -and @($r | Where-Object { $_.Bewertung -eq 'Nicht pruefbar' -and $_.Hinweis -match 'AUTH-01' }).Count -eq 1)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
