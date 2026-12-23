<#
.SYNOPSIS
    Prüft, dass die Dokumentation gescheiterte Abfragen nicht als "NO" oder als leere Datei ausgibt.

.DESCRIPTION
    Das On-Premises-Skript läuft als Kopie im Temp-Ordner komplett durch. Alle Exchange-Cmdlets sind
    nachgebildet und liefern nichts, einzelne scheitern. Aus dem Online-Skript wird nur die
    MX-Abfrage ausgeführt.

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

$ziel = Join-Path ([IO.Path]::GetTempPath()) ("exdoku-{0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ziel
$skript = Join-Path $ziel 'Get-ExchangeDocumentation.ps1'
Copy-Item (Join-Path $Quelle 'Get-ExchangeDocumentation.ps1') $skript
$baum = [System.Management.Automation.Language.Parser]::ParseFile($skript, [ref]$null, [ref]$null)
$eigene = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object Name)
$namen = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() }) +
         @([regex]::Matches($baum.Extent.Text, '"(Get-\w+VirtualDirectory)"') | ForEach-Object { $_.Groups[1].Value })
$namen = @($namen | Where-Object { $_ -like 'Get-*' -and $_ -notin $eigene -and $_ -notin 'Get-Date', 'Get-Command', 'Get-Member' } | Sort-Object -Unique)

$ort = Get-Location
$global:Dk = @{}
$modul = New-Module -Name DkAttrappe -ArgumentList (, $namen) {
    param($Namen)
    foreach ($n in $Namen) {
        Invoke-Expression "function script:$n { [CmdletBinding()] param([Parameter(ValueFromRemainingArguments)]`$Rest) Antwort '$n' `$Rest }"
    }
    function script:Antwort($Name, $Rest) {
        if ($global:Dk.Kaputt -contains $Name) { Write-Error 'RPC-Fehler'; return }
        if ($global:Dk.Listen -and $Name -ne 'Get-PSSnapin') {
            # Jede Abfrage liefert Text, Feld und Sammlung, wie es die echten Objekte tun.
            [pscustomobject]@{ Name = 'Contoso'; DomainName = 'contoso.example'; Identity = 'Contoso\Posteingang'; Alias = 'eva'; UserPrincipalName = 'eva@contoso.example'
                PrimarySmtpAddress = 'eva@contoso.example'; ParentPath = '\'; MailEnabled = $true; User = 'CONTOSO\anna'; Trustee = 'CONTOSO\anna'; Thumbprint = 'AB12'
                AccessRights = @('FullAccess', 'ReadPermission'); ExtendedRights = @('Send-As', 'Receive-As'); GrantSendOnBehalfTo = @('anna', 'bert'); EmailAddresses = [Collections.Generic.List[string]]@('smtp:a@contoso.example', 'smtp:b@contoso.example')
                ManagedBy = @('anna', 'bert'); Bindings = @('0.0.0.0:25', '[::]:25'); Leer = $null; Zahl = 7 }
            return
        }
        switch ($Name) {
            'Get-OrganizationConfig' { [pscustomobject]@{ Name = 'Contoso' } }
            'Get-AcceptedDomain'     { [pscustomobject]@{ Name = 'contoso'; DomainName = 'contoso.example'; DomainType = 'Authoritative'; Default = $true } }
            'Get-Mailbox'            { if (-not ($Rest -match 'GroupMailbox|PublicFolder|Archive')) { [pscustomobject]@{ UserPrincipalName = 'eva@contoso.example'; Alias = 'eva'; Name = 'eva'; RecipientTypeDetails = 'UserMailbox' } } }
            'Get-RetentionPolicy'    { if ($global:Dk.Teil) { [pscustomobject]@{ Name = 'Teil' }; Write-Error 'RPC-Fehler' } }
            'Get-PublicFolder'       { Write-Error 'keine Postfächer' -ErrorId $(if ($global:Dk.PfKaputt) { 'RpcException' } else { 'Cmdlet-ObjectNotFoundException' }) }
        }
    }
    function script:Resolve-DnsName { [CmdletBinding()] param($Name, $Type) if ($global:Dk.Dns) { Write-Error -Exception (New-Object ComponentModel.Win32Exception $global:Dk.Dns) } }
    Export-ModuleMember -Function (@($Namen) + 'Resolve-DnsName')
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
function Lauf([hashtable]$Welt) {
    $global:Dk = $Welt
    Set-Location $ort
    $ordner = Join-Path $ziel 'EXOnprem-Doku'
    if (Test-Path $ordner) { Remove-Item $ordner -Recurse -Force }
    $script:fehler = ''
    $script:aus = try { & $skript 2>$null 3>$null 6>&1 | Out-String -Width 400 } catch { $script:fehler = $_.Exception.Message }
    $script:datei = @{}
    foreach ($f in Get-ChildItem $ordner -File) { $script:datei[($f.Name -replace '^Contoso_|\.\w+$', '')] = [IO.File]::ReadAllText($f.FullName) }
}
try {
    Lauf @{ Dns = 9003 }
    $s = $datei['Hybrid_Summary']
    Check "alles beantwortet: Lauf vollständig ($fehler)" ($fehler -eq '' -and $aus -match 'All done' -and $aus -notmatch 'Incomplete')
    Check 'alles beantwortet: NO bleibt NO' ($s -match 'Hybrid deployed +: NO' -and $s -match 'HMA\) +: DISABLED' -and $s -match 'AuthServer +: NO' -and $s -match 'Trust +: NO')
    Check 'Domäne ohne MX' ($datei['Org_MXRecords'] -match '\(no MX record\)')
    Check 'keine öffentlichen Ordner' ($datei['PF_Structure'] -match 'No public folders found')
    Check 'Übersicht: alle Abfragen beantwortet' ($datei['NotDetermined'] -match 'All queries were answered')

    $k = 'Get-HybridConfiguration', 'Get-IntraOrganizationConnector', 'Get-AuthServer', 'Get-FederationTrust', 'Get-MailboxDatabase', 'Get-MailboxPermission', 'Get-OwaVirtualDirectory', 'Get-ReceiveConnector'
    Lauf @{ Kaputt = $k; Dns = 1460; PfKaputt = $true; Teil = $true }
    $s = $datei['Hybrid_Summary']
    Check "gescheiterte Abfragen: Lauf vollständig ($fehler)" ($fehler -eq '' -and $aus -match 'All done')
    foreach ($z in 'Hybrid deployed', 'HMA\)', 'AuthServer', 'Federation Trust') { Check "Übersicht Hybrid, ${z}: nicht ermittelt mit Grund" ($s -match "$z +: NOT DETERMINED \(.*RPC-Fehler") }
    Check 'Hybrid-Datei behauptet nicht "keine Konfiguration"' ($datei['Hybrid_HybridConfiguration'] -match 'NOT DETERMINED' -and $datei['Hybrid_HybridConfiguration'] -notmatch 'No hybrid')
    Check 'MX bei Zeitüberschreitung: nicht ermittelt' ($datei['Org_MXRecords'] -match 'not determined' -and $datei['Org_MXRecords'] -notmatch 'no MX record')
    Check 'öffentliche Ordner: nicht ermittelt' ($datei['PF_Structure'] -match 'NOT DETERMINED' -and $datei['PF_Structure'] -notmatch 'No public')
    foreach ($d in 'Infrastructure_MailboxDatabases', 'Hybrid_AuthServers', 'Transport_ReceiveConnectors', 'Mailboxes_FullAccess') { Check "leere Datei mit Hinweis: $d" ($datei[$d] -match 'NOT DETERMINED: .*RPC-Fehler') }
    Check 'Journal je Datenbank nicht als "nicht eingerichtet" gemeldet' ($aus -notmatch 'No per-database journaling')
    Check 'Teilergebnis bleibt erhalten, Lauf nennt es unvollständig' ($datei['Policies_RetentionPolicies'] -notmatch 'NOT DETERMINED' -and $aus -match 'RetentionPolicies.csv +\(1 records, INCOMPLETE')
    Check 'Übersicht nennt jede gescheiterte Abfrage' (-not @($k | Where-Object { $_ -ne 'Get-OwaVirtualDirectory' -and $datei['NotDetermined'] -notmatch $_ }) -and $aus -match 'Incomplete')
    Check 'Postfächer bleiben in der Zusammenführung' ($datei['Merged_MailboxesAndStatistics'] -match 'eva@contoso')
    Lauf @{ Kaputt = @('Get-Mailbox'); Dns = 9003 }
    Check "Postfachabfrage scheitert: Hinweis statt Zeile in der Zusammenführung ($fehler)" ($datei['Mailboxes_Mailboxes'] -match 'NOT DETERMINED' -and "$($datei['Merged_MailboxesAndStatistics'])" -notmatch 'NOT DETERMINED')

    Lauf @{ Dns = 9003; Listen = $true }
    Check "Abfragen mit Text, Feldern und Sammlungen: Lauf vollständig ($fehler)" ($fehler -eq '' -and $aus -match 'All done')
    $falsch = @($datei.Keys | Where-Object { $datei[$_] -match 'System\.(Object|String)\[\]|System\.Collections' } | Sort-Object)
    Check "keine der $($datei.Count) Ausgabedateien enthält einen Typnamen statt des Inhalts ($($falsch -join ', '))" ($datei.Count -gt 30 -and -not $falsch)
    $rc = $datei['Transport_ReceiveConnectors']
    Check 'Text und Listen stehen vollständig in der Datei' ($rc -match '"Contoso"' -and $rc -match '0\.0\.0\.0:25.+\[::\]:25' -and $rc -match 'smtp:a@contoso\.example.+smtp:b@contoso\.example')

    # Online-Skript: nur die MX-Schleife
    $on = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle 'Get-ExchangeOnlineDocumentation.ps1'), [ref]$null, [ref]$null)
    $schleife = $on.Find({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and $a.Condition.Extent.Text -match 'Get-AcceptedDomain' -and $a.Body.Extent.Text -match 'Resolve-DnsName' }, $true)
    function Add-EXOError($Scope, $Target, $Message) { $script:exoFehler += $Target }
    foreach ($fall in @(@{ Dns = 9501; Soll = '\(no MX record\)'; Fehler = 0 }, @{ Dns = 1460; Soll = 'not determined'; Fehler = 1 })) {
        $global:Dk = @{ Dns = $fall.Dns }; $script:exoFehler = @()
        $mxList = New-Object 'System.Collections.Generic.List[PSObject]'
        . ([scriptblock]::Create($schleife.Extent.Text)) 2>$null
        Check "Online, DNS-Code $($fall.Dns)" ("$($mxList[0].MXHost)" -match $fall.Soll -and $exoFehler.Count -eq $fall.Fehler)
    }
} finally { Set-Location $ort; Remove-Module DkAttrappe; Remove-Item $ziel -Recurse -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
