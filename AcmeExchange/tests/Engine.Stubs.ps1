# Stand-ins for everything that would touch Exchange, Azure, Posh-ACME, the certificate store or the task
# scheduler. New-TestEngine puts them into a copy of the engine; the rest of the engine runs unchanged.
# The state of the pretended environment is in state.json in the folder of the test.
$script:EngineStubs = @'
if (-not $env:ACMETEST_DIR) { throw 'The test engine needs ACMETEST_DIR.' }
$script:InstallDir = Join-Path $env:ACMETEST_DIR 'Programs\AcmeExchange'
$script:Lab = [IO.File]::ReadAllText("$env:ACMETEST_DIR\state.json") | ConvertFrom-Json
function Save-Lab { [IO.File]::WriteAllText("$env:ACMETEST_DIR\state.json", ($script:Lab | ConvertTo-Json -Depth 6)) }
function Note([string]$Text) { [IO.File]::AppendAllText("$env:ACMETEST_DIR\calls.txt", "$Text`r`n") }
Note ("RUN $($PSBoundParameters.Keys | Where-Object { $_ -notin 'Events', 'NonInteractive' } | ForEach-Object { if ($_ -eq 'ConfigPath') { Split-Path $ConfigPath -Leaf } else { $_ } })")
if (Test-Path -LiteralPath $ConfigPath) { try { $testHome = ([IO.File]::ReadAllText($ConfigPath) | ConvertFrom-Json).Paths.Home } catch { $testHome = $env:ACMETEST_DIR }
    if ("$testHome" -notlike "$env:ACMETEST_DIR*") { throw "The test must not work in '$testHome'." } }
function Test-Elevated { $true }
function Wait-ToolWindow { }
function Install-ToolModule { param($Name, $MinimumVersion) throw "The test installs no module ($Name)." }
function Connect-AzAccount { throw 'The test signs in nowhere (Az.Accounts).' }
function Invoke-WebRequest { throw 'The test uses no network.' }
function Get-ChildItem { if ("$($args[0])" -like 'Cert:*') { [pscustomobject]@{ Thumbprint = $script:Lab.authCert; NotAfter = (Get-Date).AddYears(3) } } else { Microsoft.PowerShell.Management\Get-ChildItem @args } }
function Get-LocalServerName { 'EX01' }
function Connect-ExchangeManagement { if ($script:Lab.noExchange) { throw 'Exchange management tools not found on this machine. Run the script on an Exchange server.' } }
function Get-ExchangeServer { [CmdletBinding()] param($Identity)
    if ($Identity -and $script:Lab.gone -contains $Identity) { throw "The operation couldn't be performed because object '$Identity' couldn't be found." }
    foreach ($n in 'EX01', 'EX02') { if (-not $Identity -or $Identity -eq $n) { [pscustomobject]@{ Name = $n; Fqdn = "$n.contoso.example"; ServerRole = 'Mailbox'; AdminDisplayVersion = [version]'15.2.1' } } } }
function Resolve-DnsName { [CmdletBinding()] param($Name, $Type, [switch]$DnsOnly) if ($Name -ne 'contoso.com') { throw 'no NS' }; [pscustomobject]@{ Type = 'NS'; NameHost = $script:Lab.ns } }
function Get-OwaVirtualDirectory { [CmdletBinding()] param([switch]$ADPropertiesOnly) [pscustomobject]@{ ExternalUrl = 'https://mail.contoso.com/owa'; InternalUrl = 'https://ex01.contoso.local/owa' } }
function Get-WebServicesVirtualDirectory { [CmdletBinding()] param([switch]$ADPropertiesOnly) throw 'not available' }
function Get-ActiveSyncVirtualDirectory { [CmdletBinding()] param([switch]$ADPropertiesOnly) [pscustomobject]@{ ExternalUrl = $null; InternalUrl = $null } }
function Get-MapiVirtualDirectory { [CmdletBinding()] param([switch]$ADPropertiesOnly) }
function Get-OabVirtualDirectory { [CmdletBinding()] param([switch]$ADPropertiesOnly) }
function Get-OutlookAnywhere { [CmdletBinding()] param([switch]$ADPropertiesOnly) [pscustomobject]@{ ExternalHostname = 'mail.contoso.com'; InternalHostname = 'mail.contoso.com' } }
function Get-ClientAccessService { [CmdletBinding()] param() [pscustomobject]@{ AutoDiscoverServiceInternalUri = 'https://autodiscover.contoso.com/Autodiscover/Autodiscover.xml' } }
# Mail domains, their addresses, connectors, POP/IMAP and tasks of the pretended environment; empty unless a test sets them.
function Get-AcceptedDomain { [CmdletBinding()] param() if ($script:Lab.noDomains) { throw 'no domains' }; foreach ($d in $script:Lab.domains) { [pscustomobject]@{ DomainName = $d.name; DomainType = $d.type } } }
function Resolve-HostAddress { param([string[]]$Name, [int]$Seconds) $r = @{}; foreach ($n in $Name) { if ($script:Lab.ip.PSObject.Properties[$n]) { $a = $script:Lab.ip.$n; if ($a -ne 'timeout') { $r[$n] = @($a) } } else { $r[$n] = @() } }; $r }
function Get-Connector($Kind) { foreach ($c in @($script:Lab.connectors | Where-Object { $_.kind -eq $Kind })) { [pscustomobject]@{ Name = $c.fqdn; Identity = $c.fqdn; Fqdn = $c.fqdn; Enabled = $c.enabled; TlsCertificateName = $c.tls } } }
function Get-SendConnector { [CmdletBinding()] param() Get-Connector 'send' }
function Get-ReceiveConnector { [CmdletBinding()] param($Server) Get-Connector 'receive' }
function Get-PopSettings { [CmdletBinding()] param($Server) [pscustomobject]@{ X509CertificateName = "$Server.contoso.example" } }
function Get-ImapSettings { [CmdletBinding()] param($Server) [pscustomobject]@{ X509CertificateName = $script:Lab.imap } }
function Invoke-OnServer { param($Server, $ScriptBlock, $ArgumentList) $script:At = $Server.Name; if ($script:Lab.noWinRm -contains $script:At) { throw 'WinRM Zugriff verweigert' }; & $ScriptBlock }
function Get-Short($HostName) { ($HostName -split '\.')[0].ToUpper() }
function Test-TlsEndpoint { param($HostName, $Port) $n = Get-Short $HostName; if ($script:Lab.down -notcontains $n) { $script:Lab.shown.$n } }
function Test-StartTls { param($HostName, $Port) $n = Get-Short $HostName; if ($script:Lab.down -notcontains $n) { $script:Lab.shown.$n } }
function Get-KeptTransportThumbprint { param($ServerName) '' }
function Get-ExchangeCertificate { [CmdletBinding()] param($Server, $Thumbprint)
    if ($script:Lab.down -contains $Server -or $script:Lab.noRpc -contains $Server) { throw 'The RPC server is unavailable. Müller' }
    foreach ($tp in 'OLD', 'NEW') {
        if ($Thumbprint -and $tp -ne $Thumbprint) { continue }
        if ($tp -eq 'NEW' -and $script:Lab.shown.$Server -ne 'NEW') { continue }
        [pscustomobject]@{ Thumbprint = $tp; Subject = 'CN=mail.contoso.com'; Issuer = 'CN=CA'; Services = 'IIS, SMTP'; CertificateDomains = @('mail.contoso.com', 'autodiscover.contoso.com', 'legacy.contoso.com')
            NotAfter = (Get-Date).AddDays($(if ($tp -eq 'NEW') { $script:Lab.newDays } else { 20.5 })) } }
    foreach ($x in $script:Lab.extra) { if (-not $Thumbprint) { [pscustomobject]@{ Thumbprint = 'X'; Subject = 'CN=x'; Issuer = 'CN=CA'; Services = $x.services; CertificateDomains = @($x.name); NotAfter = (Get-Date).AddDays($x.days) } } } }
function Install-CertificateOnServer { param($Server, $PfxBytes, $PfxPassword, $Thumbprint)
    Note "INSTALL $($Server.Name)"
    Send-ToolEvent 'server' @{ server = $Server.Name; state = 'import' }
    if ($script:Lab.down -contains $Server.Name) { throw 'The RPC server is unavailable. Müller' }
    Send-ToolEvent 'server' @{ server = $Server.Name; state = 'iis' }
    $script:Lab.shown.($Server.Name) = 'NEW'; Save-Lab; $true }
function Update-ConnectorCertificates { param($NewCert) }
function Confirm-SmtpPresented { param($Servers, $Thumbprint) }
function Remove-SupersededCertificates { param($NewCert, $Servers) Note 'REMOVE-OLD' }
function Backup-Pfx { param($PfxPath, $Domain) }
function Write-EventLogEntry { param($Message, $Type, $Id) }
function Send-Notification { param($Subject, $Body, $Level)
    if ($Subject -ne 'Test notification') { [IO.File]::AppendAllText("$env:ACMETEST_DIR\notify.txt", "$Subject`r`n$Body`r`n"); return }
    Note "MAIL $($script:Config.Notify.To -join ',') from $($script:Config.Notify.From)"
    if ($script:Lab.mail) { Send-ToolEvent 'mail' @{ ok = $true } } else { Send-ToolEvent 'mail' @{ ok = $false; message = 'Relay nicht erlaubt für diese Domäne' } } }
function Initialize-PoshAcme { param([switch]$Quiet) }
function Initialize-PAAccountSafe { param($Contact) }
function Wait-AuthCertPropagation { }
function Get-PfxPasswordSecure { param($PACert) }
function Get-AzurePluginArgs { param($Cfg) @{ Azure = 1 } }
function Get-PAOrderSafe { param($MainDomain) if ($script:Lab.order -and $script:Lab.order.MainDomain -eq $MainDomain -and -not $Staging) { $script:Lab.order } }
function Get-PAPluginArgs { param($MainDomain) @{ R53AccessKey = 'stored'; R53SecretKey = 'stored' } }
function Get-PAServer { [pscustomobject]@{ Name = 'LE_PROD' } }
function Set-PAOrder { param($MainDomain, $PluginArgs) }
function Get-Issued { $f = "$env:ACMETEST_DIR\issued.pfx"; [IO.File]::WriteAllText($f, 'x'); [pscustomobject]@{ Thumbprint = 'NEW'; PfxFullChain = $f; PfxFile = $f; NotAfter = (Get-Date).AddDays(89.5) } }
function Get-PACertificate { [CmdletBinding()] param($MainDomain) if ($script:Lab.issued) { Get-Issued } }
function New-PACertificate { [CmdletBinding()] param($Domain, $Plugin, $PluginArgs, $Contact, [switch]$AcceptTOS, $PfxPass, $FriendlyName, $CertKeyLength, [switch]$Force)
    Note "ISSUE $($Domain -join ',') $Plugin args=$(@($PluginArgs.Keys | Sort-Object | ForEach-Object { "$_=$(if ($PluginArgs[$_] -is [securestring]) { 'secret' } else { $PluginArgs[$_] })" }) -join ';') staging=$([bool]$Staging)"
    Write-Verbose "Publishing challenge for Domain $($Domain[0]) with Token x using Plugin $Plugin, DnsAlias '', and DnsVariant ''."
    if ($script:Lab.acmeError) { throw $script:Lab.acmeError }
    Write-Verbose 'Sleeping for 120 seconds while DNS change(s) propagate'
    Write-Verbose 'Requesting challenge validations'
    Write-Verbose 'Finalizing the order.'
    if (-not $Staging) { $script:Lab.order = [pscustomobject]@{ Name = $Domain[0]; MainDomain = $Domain[0]; SANs = @($Domain | Select-Object -Skip 1); Plugin = @($Plugin); status = 'valid'; CertExpires = 'x'; RenewAfter = (Get-Date).AddDays(60).ToString('o') }; $script:Lab.issued = $true; Save-Lab }
    Get-Issued }
function Submit-Renewal { [CmdletBinding()] param($MainDomain, [switch]$Force)
    Note "SUBMIT force=$([bool]$Force)"
    if ($Force) { Write-Verbose 'Finalizing the order.'; foreach ($n in 'EX01', 'EX02') { $script:Lab.shown.$n = 'OLD' }; Get-Issued } }
function New-CertFromPfx { param($Path)
    $pw = Get-PfxPasswordFromFile; $plain = if ($pw) { (New-Object Management.Automation.PSCredential('x', $pw)).GetNetworkCredential().Password }
    if ($plain -ne 'Geheim-äöü') { throw 'Could not open mail.pfx: x. Wrong password, or the file is not a PFX.' }
    $f = if ($Path) { $Path } else { (Resolve-PfxFile -Path '').FullName }
    [pscustomobject]@{ Thumbprint = 'NEW'; Subject = 'CN=mail.contoso.com'; NotAfter = (Get-Date).AddDays(300); PfxFile = $f; PfxFullChain = $f; SourceFile = (Get-Item $f) } }
function Step-Preflight { param($Cfg) $script:Config = $Cfg }
function Invoke-RestMethod { [CmdletBinding()] param($Method, $Uri, $Body)
    if ($Uri -like '*devicecode') { return [pscustomobject]@{ user_code = 'ABCD12345'; verification_uri = 'https://microsoft.com/devicelogin'; expires_in = 900; interval = 1; message = 'm'; device_code = 'd' } }
    if ($Body.grant_type -like '*device_code') {
        for ($i = 0; $i -lt 200 -and -not (Test-Path "$env:ACMETEST_DIR\signedin"); $i++) { Start-Sleep -Milliseconds 100 }
        if ($script:Lab.loginError) { throw $script:Lab.loginError }
        $claims = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes('{"tid":"t","upn":"admin@contoso.com"}')).TrimEnd('=')
        return [pscustomobject]@{ access_token = "a.$claims.b"; refresh_token = 'r' } }
    [pscustomobject]@{ access_token = 'g' } }
function Step-Discovery { param($Cfg, $Tok) if ($script:Lab.zoneError) { throw "No Azure DNS zone found for 'x' (searched 1 subscription(s))." }
    $Cfg.Azure.SubscriptionId = 'sub'; $Cfg.Azure.DnsZoneIds = @('/x/dnszones/contoso.com') }
function Step-AppRegistration { param($Cfg, $Tok) $Cfg.Azure.AppId = 'app'; $Cfg.Azure.AppObjectId = 'obj'; $Cfg.Azure.AppDisplayName = 'ACME-DNS-contoso.com' }
function Step-AuthCertificate { param($Cfg, $Tok) $Cfg.Azure.AuthCertThumbprint = "$($script:Lab.authCert)" }
function Step-Role { param($Cfg, $Tok) }
function New-ScheduledTaskAction { param($Execute, $Argument) $Argument }
function New-ScheduledTaskTrigger { param([switch]$Daily, $At, $RandomDelay) }
function New-ScheduledTaskPrincipal { param($UserId, $LogonType, $RunLevel) }
function New-ScheduledTaskSettingsSet { param([switch]$StartWhenAvailable, $ExecutionTimeLimit, $MultipleInstances) }
function Register-ScheduledTask { [CmdletBinding()] param($TaskName, $Action, $Trigger, $Principal, $Settings, [switch]$Force) Note "TASK $Action"; $script:Lab.task = "$Action"; Save-Lab }
function Get-ScheduledTask { [CmdletBinding()] param($TaskName)
    if (-not $TaskName) { foreach ($t in @($script:Lab.tasks | Where-Object { $_.server -eq $script:At })) { [pscustomobject]@{ TaskName = $t.name; State = $t.state; Actions = @([pscustomobject]@{ ClassId = 'x' }, [pscustomobject]@{ Execute = $t.exe }) } }; return }
    if ($script:Lab.task) { [pscustomobject]@{ TaskName = $TaskName; State = $script:Lab.taskState; Actions = @([pscustomobject]@{ Arguments = $script:Lab.task }) } } }
function Get-ScheduledTaskInfo { param([Parameter(ValueFromPipeline)]$InputObject) process { [pscustomobject]@{ LastRunTime = [datetime]'1999-11-30'; LastTaskResult = 267011; NextRunTime = (Get-Date).Date.AddDays(1).AddHours(3) } } }
function Unregister-ScheduledTask { [CmdletBinding(SupportsShouldProcess)] param($TaskName) Note 'UNTASK'; $script:Lab.task = ''; Save-Lab }

'@

function New-TestEngine {
    <# Copies the engine with the stand-ins to $Folder\bundle and creates the state. Returns the path. #>
    param([Parameter(Mandatory)][string]$Engine, [Parameter(Mandatory)][string]$Folder)
    $text = [IO.File]::ReadAllText($Engine); $mark = '#region ---------------------------------------------------------------- Main'
    if (@([regex]::Matches($text, [regex]::Escape($mark))).Count -ne 1) { throw 'Region Main not found in the engine.' }
    $null = New-Item -ItemType Directory -Path "$Folder\bundle" -Force
    $env:ACMETEST_DIR = $Folder
    Reset-Lab
    [IO.File]::WriteAllText("$Folder\bundle\Invoke-AcmeExchangeCert.ps1", $text.Replace($mark, $script:EngineStubs + $mark), (New-Object Text.UTF8Encoding $true))
    return "$Folder\bundle\Invoke-AcmeExchangeCert.ps1"
}
function Reset-Lab {
    param([hashtable]$Change = @{})
    $lab = @{ noExchange = $false; ns = 'ns1-01.azure-dns.com'; shown = @{ EX01 = 'OLD'; EX02 = 'OLD' }; down = @(); noRpc = @(); gone = @(); order = $null; issued = $false; acmeError = ''; loginError = ''; zoneError = $false; authCert = 'AUTH1'; mail = $true; newDays = 89.5; task = ''; taskState = 'Ready'
        domains = @(); noDomains = $false; ip = @{}; connectors = @(); imap = ''; tasks = @(); noWinRm = @(); extra = @() }
    foreach ($k in $Change.Keys) { $lab[$k] = $Change[$k] }
    [IO.File]::WriteAllText("$env:ACMETEST_DIR\state.json", ($lab | ConvertTo-Json -Depth 6))
    foreach ($f in 'calls', 'notify') { [IO.File]::WriteAllText("$env:ACMETEST_DIR\$f.txt", '') }
    if (Test-Path "$env:ACMETEST_DIR\signedin") { Remove-Item "$env:ACMETEST_DIR\signedin" }
}
function Set-Lab { param([hashtable]$Change)
    $lab = [IO.File]::ReadAllText("$env:ACMETEST_DIR\state.json") | ConvertFrom-Json
    foreach ($k in $Change.Keys) { $lab.$k = $Change[$k] }
    [IO.File]::WriteAllText("$env:ACMETEST_DIR\state.json", ($lab | ConvertTo-Json -Depth 6)) }
function Get-Calls { param([switch]$Clear) $f = "$env:ACMETEST_DIR\calls.txt"; $c = @([IO.File]::ReadAllLines($f)); if ($Clear) { [IO.File]::WriteAllText($f, '') }; $c }
