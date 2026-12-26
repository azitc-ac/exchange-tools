<#
.SYNOPSIS
    Prüft, dass die Dokumentation gescheiterte Abfragen nicht als "NO" oder als leere Datei ausgibt.

.DESCRIPTION
    Das On-Premises-Skript läuft als Kopie im Temp-Ordner komplett durch. Alle Exchange-Cmdlets sind
    nachgebildet und liefern nichts, einzelne scheitern. Ohne lesbare Organisation wird nichts
    geschrieben. Ohne Parameter wird nach den langsamen Teilen gefragt, ohne Bediener nicht.
    Das Online-Skript läuft ebenso als Kopie durch, die Anmeldung aus dem Prolog ist entfernt.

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
# Ob ein Bediener da ist, bestimmt der Test
$ersatz = 'function Test-ToolInteractive { return [bool]$global:Dk.Bediener'
# Die Sprache wählt das Skript sonst nach der Anzeigesprache des Rechners. Für deterministische
# Erwartungen wird sie hier festgelegt: 'en' für die bestehenden Prüfungen, 'de' für den Sprachwechsel.
$autoSprache = "[System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de'"
function Hole-Skripttext([string]$Name, [string]$Sprache) {
    $t = [IO.File]::ReadAllText((Join-Path $Quelle "$Name.ps1")).Replace('function Test-ToolInteractive {', $ersatz)
    $t.Replace($autoSprache, $(if ($Sprache -eq 'de') { '$true' } else { '$false' }))
}
[IO.File]::WriteAllText($skript, (Hole-Skripttext 'Get-ExchangeDocumentation' 'en'), (New-Object Text.UTF8Encoding $true))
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
        # Wie die Exchange-Verwaltungsshell: ein ganzes Objekt gilt nicht als -Identity
        foreach ($w in $Rest) { if ($null -ne $w -and $w.PSObject.BaseObject -is [Management.Automation.PSCustomObject]) { $global:Dk.Objekte += "$Name "; Write-Error 'Objekt als Identity'; return } }
        if ($global:Dk.Kaputt -contains $Name) { Write-Error 'RPC-Fehler'; return }
        if ($global:Dk.Listen -and $Name -ne 'Get-PSSnapin') {
            # Jede Abfrage liefert Text, Feld und Sammlung, wie es die echten Objekte tun.
            [pscustomobject]@{ Name = 'Contoso'; DistinguishedName = 'CN=eva,DC=contoso'; RecipientTypeDetails = 'RoomMailbox'; ArchiveName = 'Archiv'; TotalItemSize = '1.5 GB (1,610,612,736 bytes)'; DomainName = 'contoso.example'; Identity = 'Contoso\Posteingang'; Alias = 'eva'; UserPrincipalName = 'eva@contoso.example'
                PrimarySmtpAddress = 'eva@contoso.example'; ParentPath = '\'; MailEnabled = $true; User = 'CONTOSO\anna'; Trustee = 'CONTOSO\anna'; Thumbprint = 'AB12'
                AccessRights = @('FullAccess', 'ReadPermission'); ExtendedRights = @('Send-As', 'Receive-As'); GrantSendOnBehalfTo = @('anna', 'bert'); EmailAddresses = [Collections.Generic.List[string]]@('smtp:a@contoso.example', 'smtp:b@contoso.example')
                ManagedBy = @('anna', 'bert'); Bindings = @('0.0.0.0:25', '[::]:25'); Leer = $null; Zahl = 7 }
            return
        }
        switch ($Name) {
            'Get-PSSnapin'           { if (-not $global:Dk.OhneSnapin) { 'geladen' } }
            'Get-ADServerSettings'   { [pscustomobject]@{ ViewEntireForest = $false } }
            'Get-MailboxPermission'  { foreach ($u in 'NT AUTHORITY\SELF', 'CONTOSO\itself') { [pscustomobject]@{ Identity = 'eva'; User = $u; IsInherited = $false; AccessRights = @('FullAccess') } } }
            'Get-ADPermission'       { $global:Dk.SendAs = "$Rest"; foreach ($u in 'NT AUTHORITY\SELF', 'NT-AUTORITÄT\SELBST', 'CONTOSO\itself') { [pscustomobject]@{ Identity = 'eva'; User = $u; IsInherited = $false; Deny = $false; ExtendedRights = @('Send-As') } }; [pscustomobject]@{ Identity = 'eva'; User = 'CONTOSO\nurlesen'; ExtendedRights = @('Receive-As') } }
            'Get-OrganizationConfig' { [pscustomobject]@{ Name = 'Contoso' } }
            'Get-AcceptedDomain'     { [pscustomobject]@{ Name = 'contoso'; DomainName = 'contoso.example'; DomainType = 'Authoritative'; Default = $true } }
            'Get-Mailbox'            { if (-not ($Rest -match 'GroupMailbox|PublicFolder|Archive')) { [pscustomobject]@{ UserPrincipalName = 'eva@contoso.example'; Alias = 'eva'; Name = 'eva'; DistinguishedName = 'CN=eva,DC=contoso'; RecipientTypeDetails = 'UserMailbox' } } }
            'Get-RetentionPolicy'    { if ($global:Dk.Teil) { [pscustomobject]@{ Name = 'Teil' }; Write-Error 'RPC-Fehler' } }
            'Get-PublicFolder'       { Write-Error 'keine Postfächer' -ErrorId $(if ($global:Dk.PfKaputt) { 'RpcException' } else { 'Cmdlet-ObjectNotFoundException' }) }
        }
    }
    function script:Resolve-DnsName { [CmdletBinding()] param($Name, $Type) if ($global:Dk.Dns) { Write-Error -Exception (New-Object ComponentModel.Win32Exception $global:Dk.Dns) } }
    function script:Set-ADServerSettings { [CmdletBinding()] param($ViewEntireForest) $global:Dk.Bereich += "$ViewEntireForest " }
    function script:Read-Host { param($Prompt) $global:Dk.Fragen++; if ($global:Dk.Antworten.Count) { $a, $global:Dk.Antworten = $global:Dk.Antworten; $a } }
    function script:Invoke-Item { }
    Export-ModuleMember -Function (@($Namen) + 'Resolve-DnsName', 'Set-ADServerSettings', 'Read-Host', 'Invoke-Item')
}
Import-Module $modul -Global -Force
# Wie in der Exchange-Verwaltungsshell: global gilt Continue, die Cmdlets im Modul sehen nur das.
$global:ErrorActionPreference = 'Continue'
function Lauf([hashtable]$Welt, [hashtable]$Schalter = @{}) {
    $global:Dk = $Welt
    Set-Location $ort
    $ordner = Join-Path $ziel 'EXOnprem-Doku'
    if (Test-Path $ordner) { Remove-Item $ordner -Recurse -Force }
    $script:fehler = ''
    $script:aus = try { & $skript @Schalter 2>$null 3>$null 6>&1 | Out-String -Width 400 } catch { $script:fehler = $_.Exception.Message }
    $script:datei = @{}
    foreach ($f in Get-ChildItem $ordner -File -ErrorAction SilentlyContinue) { $script:datei[($f.Name -replace '^Contoso_|\.\w+$', '')] = [IO.File]::ReadAllText($f.FullName) }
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

    Lauf @{ Dns = 9003; Listen = $true } @{ includeMailboxFolderPermissions = $true; includeInboxRules = $true; includeMobileDevices = $true }
    Check "Abfragen mit Text, Feldern und Sammlungen: Lauf vollständig ($fehler)" ($fehler -eq '' -and $aus -match 'All done')
    $falsch = @($datei.Keys | Where-Object { $datei[$_] -match 'System\.(Object|String)\[\]|System\.Collections' } | Sort-Object)
    Check "keine der $($datei.Count) Ausgabedateien enthält einen Typnamen statt des Inhalts ($($falsch -join ', '))" ($datei.Count -gt 30 -and -not $falsch)
    $rc = $datei['Transport_ReceiveConnectors']
    Check "kein Cmdlet bekommt ein ganzes Objekt als Kennung ($($global:Dk.Objekte))" (-not $global:Dk.Objekte -and $aus -match '\[Opt\] Mob' -and $datei['Recipients_ResourceMBX_CalendarProcessing'] -match 'eva@')
    Check 'Größe in Byte auch aus dem Text der Verwaltungsshell' ($datei['Mailboxes_MailboxStatistics'] -match '"1610612736"' -and $datei['Merged_MailboxesAndStatistics'] -match '"3221225472"')
    Check 'Text und Listen stehen vollständig in der Datei' ($rc -match '"Contoso"' -and $rc -match '0\.0\.0\.0:25.+\[::\]:25' -and $rc -match 'smtp:a@contoso\.example.+smtp:b@contoso\.example')

    # Sprachwechsel: auf Deutsch greift der deutsche Zweig, die Abschlusszeile kommt deutsch statt englisch.
    # Gegenprobe: ohne die zweisprachige Fassung bleibt die Ausgabe englisch, dann fehlt 'Gesamtlaufzeit'.
    $skriptDe = Join-Path $ziel 'Get-ExchangeDocumentation.de.ps1'
    [IO.File]::WriteAllText($skriptDe, (Hole-Skripttext 'Get-ExchangeDocumentation' 'de'), (New-Object Text.UTF8Encoding $true))
    $global:Dk = @{ Dns = 9003 }
    Set-Location $ort
    $ordnerDe = Join-Path $ziel 'EXOnprem-Doku'
    if (Test-Path $ordnerDe) { Remove-Item $ordnerDe -Recurse -Force }
    $ausDe = try { & $skriptDe 2>$null 3>$null 6>&1 | Out-String -Width 400 } catch { '' }
    Check 'Sprachwahl Deutsch: Abschluss deutsch statt englisch' ($ausDe -match 'Gesamtlaufzeit' -and $ausDe -notmatch 'All done')

    # Voraussetzungen, AD-Bereich, Rückfragen
    Lauf @{ Dns = 9003; Kaputt = @('Get-OrganizationConfig') }
    Check "Organisation nicht lesbar: Abbruch, keine Datei ($fehler)" ($fehler -match 'nothing was written.*RPC-Fehler' -and -not $datei.Count -and "$aus" -notmatch 'All done')
    Lauf @{ Dns = 9003; OhneSnapin = $true }
    Check 'ohne Exchange-Verwaltungsshell: Abbruch, keine Datei' ($fehler -match 'Exchange Management Shell' -and -not $datei.Count)
    Lauf @{ Dns = 9003 }
    Check 'ganze Gesamtstruktur, danach zurückgestellt' ($global:Dk.Bereich -eq 'True False ')
    Check 'SendAs über den eindeutigen Namen' ($global:Dk.SendAs -match 'CN=eva,DC=contoso')
    Check 'Vollzugriff und SendAs: ohne SELF, andere Konten bleiben' (($datei['Mailboxes_FullAccess'] -match 'CONTOSO.itself') -and ($datei['Mailboxes_SendAs'] -match 'CONTOSO.itself') -and "$($datei['Mailboxes_FullAccess'])$($datei['Mailboxes_SendAs'])" -notmatch '\\(SELF|SELBST)"|nurlesen')
    Check 'ohne Bediener keine Frage' (-not $global:Dk.Fragen -and $aus -match 'All done')
    Lauf @{ Dns = 9003; Bediener = $true; Antworten = @('1') }
    Check 'Abfrage, Standard: ohne die langsamen Teile' ($aus -match 'Next time directly:\s+\.\\Get-ExchangeDocumentation\.ps1\s*\r?\n' -and $aus -notmatch '\[Opt\]')
    Lauf @{ Dns = 9003; Bediener = $true; Antworten = @('3', 'n', 'y', 'n') }
    Check 'Abfrage, Auswahl: nur der gewählte Teil' ($aus -match 'ps1 -includeInboxRules\s' -and $aus -match '\[Opt\] Inbox Rules' -and $aus -notmatch '\[Opt\] Mob')

    # Nur Cmdlets, deren Verfügbarkeit in der jeweiligen Umgebung nachgeprüft ist (Exchange Server SE und
    # Microsoft-Referenz). Ein neues Cmdlet erst dort nachschlagen, dann hier eintragen.
    $geprueft = @{
        'Get-ExchangeDocumentation' = @(
            'Get-ADPermission', 'Get-ADServerSettings', 'Get-AcceptedDomain', 'Get-ActiveSyncVirtualDirectory', 'Get-AddressList',
            'Get-AuthServer', 'Get-CalendarProcessing', 'Get-ClientAccessService', 'Get-DatabaseAvailabilityGroup',
            'Get-DistributionGroup', 'Get-DistributionGroupMember', 'Get-DynamicDistributionGroup', 'Get-EcpVirtualDirectory',
            'Get-EmailAddressPolicy', 'Get-ExchangeCertificate', 'Get-ExchangeServer', 'Get-FederationTrust', 'Get-GlobalAddressList',
            'Get-HybridConfiguration', 'Get-IRMConfiguration', 'Get-InboxRule', 'Get-IntraOrganizationConnector', 'Get-JournalRule',
            'Get-MailContact', 'Get-MailPublicFolder', 'Get-MailUser', 'Get-Mailbox', 'Get-MailboxDatabase',
            'Get-MailboxFolderPermission', 'Get-MailboxFolderStatistics', 'Get-MailboxPermission', 'Get-MailboxStatistics',
            'Get-MapiVirtualDirectory', 'Get-MobileDeviceMailboxPolicy', 'Get-MobileDeviceStatistics', 'Get-OabVirtualDirectory',
            'Get-OfflineAddressBook', 'Get-OrganizationConfig', 'Get-OrganizationRelationship', 'Get-OwaMailboxPolicy',
            'Get-OwaVirtualDirectory', 'Get-PowerShellVirtualDirectory', 'Get-PublicFolder', 'Get-PublicFolderClientPermission',
            'Get-PublicFolderStatistics', 'Get-RMSTemplate', 'Get-ReceiveConnector', 'Get-RemoteDomain', 'Get-RetentionPolicy',
            'Get-RetentionPolicyTag', 'Get-SendConnector', 'Get-TransportRule', 'Get-WebServicesVirtualDirectory',
            'Set-ADServerSettings')
        'Get-ExchangeOnlineDocumentation' = @(
            'Get-AcceptedDomain', 'Get-AddressList', 'Get-CalendarProcessing', 'Get-ConnectionInformation', 'Get-DistributionGroup',
            'Get-DistributionGroupMember', 'Get-DynamicDistributionGroup', 'Get-EXOMailbox', 'Get-EXOMailboxFolderPermission',
            'Get-EXOMailboxFolderStatistics', 'Get-EXOMailboxPermission', 'Get-EXOMailboxStatistics', 'Get-EXORecipientPermission',
            'Get-InboundConnector', 'Get-JournalRule', 'Get-MailContact', 'Get-MailPublicFolder', 'Get-MailUser', 'Get-Mailbox',
            'Get-MailboxFolderPermission', 'Get-MailboxFolderStatistics', 'Get-MailboxPermission', 'Get-MailboxStatistics',
            'Get-MobileDeviceMailboxPolicy', 'Get-OfflineAddressBook', 'Get-OrganizationConfig', 'Get-OrganizationRelationship',
            'Get-OutboundConnector', 'Get-OwaMailboxPolicy', 'Get-PublicFolder', 'Get-PublicFolderClientPermission',
            'Get-PublicFolderStatistics', 'Get-RecipientPermission', 'Get-RemoteDomain', 'Get-RetentionPolicy',
            'Get-RetentionPolicyTag', 'Get-SharingPolicy', 'Get-TransportRule', 'Get-UnifiedGroup')
    }
    foreach ($n in 'Get-ExchangeDocumentation', 'Get-ExchangeOnlineDocumentation') {
        $text = [IO.File]::ReadAllText((Join-Path $Quelle "$n.ps1"))
        $b = [System.Management.Automation.Language.Parser]::ParseInput($text, [ref]$null, [ref]$null)
        $selbst = @($b.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object Name) + @('Get-Date', 'Get-Command', 'Get-Member', 'Get-ChildItem', 'Get-Content', 'Get-Item', 'Get-Process', 'Get-CimInstance', 'Get-Module', 'Get-PackageProvider', 'Get-PSSnapin', 'Get-Culture', 'Get-Location')
        $benutzt = @($b.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() }) +
                   @($b.FindAll({ param($a) $a -is [System.Management.Automation.Language.StringConstantExpressionAst] -and $a.Value -match '^Get-\w+$' }, $true) | ForEach-Object Value)
        $offen = @($benutzt | Where-Object { $_ -match '^(Get|Set)-\w+$' -and $_ -notin $selbst -and $_ -notin $geprueft[$n] -and $_ -notmatch '^Set-(Location|Content|StrictMode)$' } | Sort-Object -Unique)
        Check "${n}: jedes Cmdlet gibt es in dieser Umgebung ($($offen -join ', '))" (-not $offen)
    }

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

    # Online-Skript ganz. Statt der Anmeldung aus dem Prolog steht nichts.
    $online = Join-Path $ziel 'Get-ExchangeOnlineDocumentation.ps1'
    $text = Hole-Skripttext 'Get-ExchangeOnlineDocumentation' 'en'
    Check 'Online: Verbindung nur über den Prolog, keine Sitzung einer Verwaltungsshell' ($text -match '# <prolog:exo ' -and $text -notmatch 'Get-PSSession')
    $text = $text.Replace('$script:ExoConnection = Initialize-ExoPrerequisite', '')
    [IO.File]::WriteAllText($online, $text, (New-Object Text.UTF8Encoding $true))
    $onlineNamen = @([regex]::Matches($text, "Get-(EXO)?(Mailbox|Recipient|Inbound|Outbound|Sharing|Unified|MailPublic|PublicFolder)\w*") | ForEach-Object Value | Sort-Object -Unique | Where-Object { $_ -notin $namen -and $text -notmatch "function $_\b" })
    $modul2 = New-Module -Name DkOnline -ArgumentList (, $onlineNamen) {
        param($Namen)
        foreach ($n in $Namen) { Invoke-Expression "function script:$n { [CmdletBinding()] param([Parameter(ValueFromRemainingArguments)]`$Rest) if (`$global:Dk.Kaputt -contains '$n') { Write-Error 'RPC-Fehler' } elseif ('$n' -eq 'Get-EXOMailbox') { [pscustomobject]@{ UserPrincipalName = 'eva@contoso.example'; Alias = 'eva'; ExchangeGuid = [guid]::NewGuid(); PrimarySmtpAddress = 'eva@contoso.example'; RecipientTypeDetails = 'UserMailbox' } } }" }
        Export-ModuleMember -Function $Namen
    }
    Import-Module $modul2 -Global -Force
    function OnlineLauf([hashtable]$Welt, [switch]$Behalten) {
        $global:Dk = $Welt; Set-Location $ort
        $ordner = Join-Path $ziel 'EXO-Documentation\Contoso'
        if (-not $Behalten -and (Test-Path $ordner)) { Remove-Item $ordner -Recurse -Force }
        $script:fehler = ''
        $script:aus = try { & $online 2>$null 3>$null 6>&1 | Out-String -Width 400 } catch { $script:fehler = $_.Exception.Message }
        $script:datei = @{}
        foreach ($f in Get-ChildItem $ordner -File -ErrorAction SilentlyContinue) { $script:datei[($f.Name -replace '^Contoso_|\.\w+$', '')] = [IO.File]::ReadAllText($f.FullName) }
    }
    OnlineLauf @{ Dns = 9003; Kaputt = 'Get-TransportRule', 'Get-DistributionGroup', 'Get-EXOMailboxPermission', 'Get-PublicFolder'; PfKaputt = $true }
    Check "Online, gescheiterte Abfragen: Lauf vollständig ($fehler)" ($fehler -eq '' -and $aus -match 'All tasks completed')
    foreach ($d in 'TransportRules', 'DistributionGroups', 'DistributionGroupMembers', 'MailboxPermissions', 'PFStructure') { Check "Online, leere Datei mit Hinweis: $d" ($datei[$d] -match 'NOT DETERMINED: .*RPC-Fehler') }
    Check 'Online: wirklich leere Abfrage bleibt "no data"' ($datei['MailContacts'] -match 'no data')
    Check 'Online: Fehlerliste nennt die Abfragen' ($datei['Errors'] -match 'Get-TransportRule' -and $datei['Errors'] -match 'Get-DistributionGroup')
    OnlineLauf @{ Dns = 9003 } -Behalten
    Check 'Online, guter Lauf danach: Fehlerliste ist nicht die alte' ($datei['Errors'] -match 'All queries were answered' -and $datei['Errors'] -notmatch 'RPC-Fehler')
    Check 'Online, keine öffentlichen Ordner: so genannt' ($datei['PFStructure'] -match 'No public folders found')
    OnlineLauf @{ Dns = 9003; Kaputt = @('Get-EXOMailbox') }
    Check "Online, Postfachabfrage scheitert: Lauf nennt es ($fehler)" ($fehler -eq '' -and $datei['Mailboxes'] -match 'NOT DETERMINED' -and $datei['MailboxStatistics'] -match 'NOT DETERMINED')
    OnlineLauf @{ Dns = 9003; Bediener = $true; Antworten = @('') }
    Check 'Online, Abfrage mit Enter: ohne Ordnerrechte' ($global:Dk.Fragen -ge 1 -and $aus -match 'IncludeMailboxFolderPermissions \$false' -and $aus -notmatch 'FOLDER permission')
} finally { Set-Location $ort; Remove-Module DkAttrappe; Remove-Module DkOnline -ErrorAction SilentlyContinue; Remove-Item $ziel -Recurse -Force }

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
