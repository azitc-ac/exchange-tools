<#
.SYNOPSIS
    Tests Exchange.KeepDefaultSmtpCertificate: the default SMTP certificate stays, the new one gets SMTP.

.DESCRIPTION
    The functions are taken from the engine. A stand-in for Enable-ExchangeCertificate behaves as measured
    on Exchange SE: it adds SMTP first and then asks whether to overwrite the default, unless -Force is
    given. The question is a real one (ShouldContinue), so the test shows that nobody can answer it.
    No Exchange server, no AD and no certificate store is touched.

.PARAMETER Engine
    Other script to test, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Engine)
$ErrorActionPreference = 'Stop'
$here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Engine) { $Engine = Join-Path (Split-Path $here -Parent) 'Invoke-AcmeExchangeCert.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$module = Join-Path ([IO.Path]::GetTempPath()) ("acme-smtp-{0}.psm1" -f [guid]::NewGuid())
[IO.File]::WriteAllText($module, @'
function Enable-ExchangeCertificate {
    [CmdletBinding()] param($Server, $Thumbprint, $Services, [switch]$Force, $DomainController)
    $w = [AppDomain]::CurrentDomain.GetData('AcmeSmtpTest')
    $w.Calls += "$Thumbprint $Services force=$([bool]$Force)"
    if ($w.Refuse -and $Services -match 'SMTP') { throw 'RPC error' }
    $w.Services[$Thumbprint] += ",$Services"
    if ($Services -notmatch 'SMTP') { return }
    if ($w.Ignores -and $Thumbprint -eq 'NEW') { $w.Default = 'NEW'; return }
    if ($Force -or $PSCmdlet.ShouldContinue('Overwrite the existing default SMTP certificate?', 'Confirm')) { $w.Default = $Thumbprint }
}
'@)
$ast = [Management.Automation.Language.Parser]::ParseFile($Engine, [ref]$null, [ref]$null)
foreach ($fn in 'Test-KeepDefaultSmtp', 'Get-KeptTransportThumbprint', 'Enable-SmtpWithoutDefault', 'Enable-CertificateServices', 'Remove-SupersededCertificates',
                'Get-BoundCertificateStatus', 'Confirm-SmtpPresented', 'Get-DefaultConfig', 'Step-ExchangeParams') {
    $def = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn missing"; exit 1 }
    $text = $def.Extent.Text
    if ($fn -eq 'Enable-SmtpWithoutDefault') {
        # The stand-in replaces the snap-in. Without the replacement the real Exchange would answer.
        $load = 'Add-PSSnapin Microsoft.Exchange.Management.PowerShell.SnapIn -ErrorAction Stop'
        if (@([regex]::Matches($text, [regex]::Escape($load))).Count -ne 1) { Write-Output '  FEHL loading the snap-in not found'; exit 1 }
        $text = $text.Replace($load, "Import-Module '$module'")
    }
    . ([scriptblock]::Create($text))
}
Import-Module $module -Force
function Write-Log { param($Message, $Level) $script:log += "$Level $Message" }
function Get-DomainControllerName { 'dc1.contoso.example' }
function Get-InternalTransportCertificate { param($ServerName, $DomainController)
    if ($w.AdError) { return [pscustomobject]@{ Thumbprint = ''; NotAfter = $null; IsSelfSigned = $false; Error = $w.AdError } }
    if ($w.Default) { [pscustomobject]@{ Thumbprint = $w.Default; NotAfter = $w.NotAfter; IsSelfSigned = $w.SelfSigned; Error = $null } } }
function Get-ExchangeCertificate { [CmdletBinding()] param($Server)
    foreach ($t in 'NEW', 'OLD', 'SELF') { [pscustomobject]@{ Thumbprint = $t; Subject = $(if ($t -eq 'SELF') { 'CN=EX1' } else { 'CN=mail' }); Issuer = $(if ($t -eq 'SELF') { 'CN=EX1' } else { 'CN=CA' })
        Services = $w.Services[$t]; NotAfter = (Get-Date).AddDays($(if ($t -eq 'NEW') { 80 } else { 10 })) } } }
function Get-SendConnector { [CmdletBinding()] param() }
function Remove-ExchangeCertificate { [CmdletBinding(SupportsShouldProcess)] param($Server, $Thumbprint) $script:removed += $Thumbprint }
function Connect-ExchangeManagement { }
function Get-MainDomainOrNull { 'mail' }
function Get-LocalServerName { 'EX1' }
function Get-CertSubject { param($Domain) "CN=$Domain" }
function Resolve-ExchangeServer { param($Name) [pscustomobject]@{ Name = $Name; Fqdn = $Name; IsLocal = $true } }
function Test-TlsEndpoint { param($HostName, $Port) 'NEW' }
function Test-StartTls { param($HostName, $Port) $w.Port25 }
function Wait-ForThumbprint { param($Expected, $Probe, $Attempts, $DelaySeconds) $w.Port25 -eq $Expected }
function Get-Service { [CmdletBinding()] param($ComputerName, $Name) $script:restarts++ }
function Restart-Service { param([Parameter(ValueFromPipeline)]$InputObject, [switch]$Force) }
function Start-Sleep { param($Seconds) }

$server = [pscustomobject]@{ Name = 'EX1'; Fqdn = 'ex1.contoso.example'; IsLocal = $true }
$new = [pscustomobject]@{ Thumbprint = 'NEW'; Issuer = 'CN=CA'; Subject = 'CN=mail' }
function New-World($Keep, [hashtable]$Set = @{}) {
    $script:w = @{ Default = 'SELF'; SelfSigned = $true; NotAfter = (Get-Date).AddYears(3); Services = @{ NEW = 'None'; OLD = 'IIS,SMTP'; SELF = 'SMTP' }; Calls = @(); Port25 = 'NEW' }
    foreach ($k in $Set.Keys) { $w[$k] = $Set[$k] }
    [AppDomain]::CurrentDomain.SetData('AcmeSmtpTest', $w)
    $script:log = @(); $script:removed = @(); $script:restarts = 0; $script:DefaultSmtpNotes = @{}
    $ex = [ordered]@{ Servers = @('EX1'); Services = 'IIS,SMTP'; RestartTransportIfStale = $true }
    if ($null -ne $Keep) { $ex.KeepDefaultSmtpCertificate = $Keep }
    $script:Config = [pscustomobject]@{ Exchange = [pscustomobject]$ex }
}
function Enable-It { try { Enable-CertificateServices -Server $server -Thumbprint 'NEW'; '' } catch { $_.Exception.Message } }
try {
    foreach ($keep in $null, $false) {
        New-World $keep; $null = Enable-It
        Check "setting $(if ($null -eq $keep) { 'missing (older config)' } else { 'off' }): one call with -Force, the new one is the default" ($w.Default -eq 'NEW' -and "$($w.Calls)" -eq 'NEW IIS,SMTP force=True')
    }
    Check 'the default configuration has the setting switched off' (& { $script:BootstrapClientId = 'x'; (Get-DefaultConfig).Exchange.KeepDefaultSmtpCertificate -eq $false })

    New-World $true; $err = Enable-It
    Check "on: the default stays, the new one has IIS and SMTP ($err)" (-not $err -and $w.Default -eq 'SELF' -and $w.Services.NEW -match 'IIS' -and $w.Services.NEW -match 'SMTP')
    Check 'on: only the question without -Force reached Exchange, the default was never moved' ("$($w.Calls -join '; ')" -eq 'NEW IIS force=True; NEW SMTP force=False')
    Check 'on: log says unchanged' ($log -match '^OK .*Default SMTP certificate: unchanged')
    New-World $true @{ Ignores = $true }; $null = Enable-It
    Check 'Exchange moves it anyway: set back, with a warning' ($w.Default -eq 'SELF' -and $log -match '^WARN .*set back')
    New-World $true @{ Refuse = $true }; $err = Enable-It
    Check "SMTP cannot be enabled: error with the reason ($err)" ($err -match 'could not be enabled.*RPC error')
    New-World $true @{ AdError = 'LDAP down' }; $err = Enable-It
    Check 'AD not readable: still no -Force for SMTP, with a warning' ($w.Default -eq 'SELF' -and -not $err -and $log -match '^WARN .*not confirmed')
    New-World $true @{ Default = 'OLD'; SelfSigned = $false; NotAfter = (Get-Date).AddDays(10) }; $null = Enable-It
    Check 'the default is a short-lived public one: stays, with advice' ($w.Default -eq 'OLD' -and $log -match '^WARN .*RestoreSelfSignedDefault')

    # clean-up
    $null = Remove-SupersededCertificates -NewCert $new -Servers $server
    Check 'the old certificate that still is the default is not removed' (-not $removed.Count -and $log -match 'OLD is not removed')
    New-World $true; $null = Remove-SupersededCertificates -NewCert $new -Servers $server
    Check 'another old certificate is removed' ("$removed" -eq 'OLD')
    New-World $true @{ AdError = 'LDAP down' }; $null = Remove-SupersededCertificates -NewCert $new -Servers $server
    Check 'default not readable: nothing removed' (-not $removed.Count)
    New-World $null @{ Default = 'OLD' }; $null = Remove-SupersededCertificates -NewCert $new -Servers $server
    Check 'setting off: clean-up as before' ("$removed" -eq 'OLD')

    # port 25 may present the default without a daily warning
    New-World $true @{ Port25 = 'SELF' }; $w.Services.NEW = 'IIS,SMTP'
    Check 'on: port 25 presents the default, counts as consistent' (@(Get-BoundCertificateStatus)[0].Consistent)
    Confirm-SmtpPresented -Servers $server -Thumbprint 'NEW'
    Check 'on: no restart of the transport service for it' ($restarts -eq 0)
    New-World $false @{ Port25 = 'SELF' }; $w.Services.NEW = 'IIS,SMTP'
    Check 'off: port 25 presents another one, is reported' (-not @(Get-BoundCertificateStatus)[0].Consistent)

    # wizard
    function Show-Banner { param($Text) }
    function Get-ExchangeServer { [CmdletBinding()] param() [pscustomobject]@{ Name = 'EX1'; ServerRole = 'Mailbox'; AdminDisplayVersion = [version]'15.2' } }
    function Read-List { param($Prompt, $Default) @('EX1') }
    function Read-Default { param($Prompt, $Default) $Default }
    function Read-YesNo { param($Prompt, $Default) if ($Prompt -match 'default SMTP') { $script:suggest = $Default; $true } else { $Default } }
    $cfg = Get-DefaultConfig; Step-ExchangeParams $cfg 6>$null
    Check 'the wizard asks, suggests No and stores the answer' ($suggest -eq $false -and $cfg.Exchange.KeepDefaultSmtpCertificate -eq $true)
} finally {
    Remove-Module ([IO.Path]::GetFileNameWithoutExtension($module)) -ErrorAction SilentlyContinue
    Remove-Item $module -Force -ErrorAction SilentlyContinue
}
Write-Output ("  {0} passed, {1} failed" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
