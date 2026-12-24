<#
.SYNOPSIS
    Tests how Invoke-AcmeExchangeCert.ps1 starts: menu without a mode, never a question for the
    scheduled task, and no staging certificate on a server.

.DESCRIPTION
    A copy of the script runs in its own process. Everything that would touch Exchange, the
    certificate store, the task scheduler or the network is replaced by a stub that only writes down
    that it was called. The questions are answered from a list.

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

$work = Join-Path ([IO.Path]::GetTempPath()) ("acme-start-{0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $work
$env:ACMETEST_INSTALL = Join-Path $work 'installed'
$copy = Join-Path $work 'engine.ps1'; $cfgPath = Join-Path $work 'config.json'
$text = [IO.File]::ReadAllText($Engine)
$mark = '#region ---------------------------------------------------------------- Main'
if (@([regex]::Matches($text, [regex]::Escape($mark))).Count -ne 1) { Write-Output '  FEHL region Main not found'; exit 1 }
$stubs = @'
$script:InstallDir = "$env:ACMETEST_INSTALL"
if (-not $script:InstallDir) { throw 'The test must not write to Program Files.' }
$script:Answers = @("$env:ACMETEST_ANSWERS" -split '\|')
function Test-Elevated { $true }
function Test-ToolInteractive { $env:ACMETEST_OPERATOR -eq '1' }
function Wait-ToolWindow { }
function Read-Host { param($Prompt, [switch]$AsSecureString)
    Write-Output "QUESTION $Prompt" | Out-Host
    $a, $rest = $script:Answers; $script:Answers = @($rest); if ("$a" -eq '') { return '' }; $a }
function Connect-ExchangeManagement { }
function Resolve-ExchangeServer { param($Name) [pscustomobject]@{ Name = $Name; Fqdn = $Name; IsLocal = $true } }
function Protect-PfxPath { param($Path) }
function Get-ExchangeCertificate { [CmdletBinding()] param($Server, $Thumbprint)
    [pscustomobject]@{ Thumbprint = 'OLD1'; Subject = 'CN=mail.contoso.example'; Issuer = 'CN=CA'; NotAfter = [datetime]'2030-01-02' } }
function Initialize-PoshAcme { param([switch]$Quiet) }
function Invoke-AuthCertCheck { }
function Initialize-PAAccountSafe { param($Contact) }
function Resolve-PluginArgs { }
function Get-PAOrderSafe { param($MainDomain) [pscustomobject]@{ status = 'valid'; CertExpires = 'x'; RenewAfter = 'x' } }
function Submit-Renewal { [CmdletBinding()] param($MainDomain, [switch]$Force) Write-Host "CALL Submit staging=$([bool]$script:Staging)"; [pscustomobject]@{ Thumbprint = 'NEW1'; NotAfter = [datetime]'2030-01-01' } }
function Install-Certificate { param($PACert) Write-Host "CALL Install $($PACert.Thumbprint)" }
function Publish-InstallResult { param($Result, $Headline) }
function Invoke-ExpiryCheck { Write-Host 'CALL Expiry' }
function Invoke-SetupWizard { Write-Host 'CALL Setup' }
function Invoke-Teardown { Write-Host 'CALL Teardown' }
function Show-Status { Write-Host 'CALL Status' }
function Invoke-PfxImport { Write-Host "CALL PfxImport skip=$($script:SkipInstall)" }
function Set-PfxPasswordFile { param($Password) Write-Host "CALL Password $(if ($Password) { (New-Object Management.Automation.PSCredential('x', $Password)).GetNetworkCredential().Password.Length } else { 'none' }) left=$([bool]$env:ACME_PFX_PASSWORD)" }
function New-CertFromPfx { param($Path) if ($env:ACMETEST_BADPFX) { throw 'Wrong password' }
    [pscustomobject]@{ Thumbprint = 'PFX1'; Subject = 'CN=mail.contoso.example'; NotAfter = [datetime]'2031-02-03'; PfxFile = 'C:\pfx\Müller.pfx' } }
function Test-CertDeployed { param($Thumbprint) $false }
function Get-ServerWithout { param($Thumbprint) 'EX01' }
function Send-Notification { param($Subject, $Body, $Level) Write-Host "CALL Mail $Subject" }
function Write-EventLogEntry { param($Message, $Type, $Id) }
function New-ScheduledTaskAction { param($Execute, $Argument) Write-Host "TASK $Argument" }
function New-ScheduledTaskTrigger { param([switch]$Daily, $At, $RandomDelay) }
function New-ScheduledTaskPrincipal { param($UserId, $LogonType, $RunLevel) }
function New-ScheduledTaskSettingsSet { param([switch]$StartWhenAvailable, $ExecutionTimeLimit, $MultipleInstances) }
function Register-ScheduledTask { [CmdletBinding()] param($TaskName, $Action, $Trigger, $Principal, $Settings, [switch]$Force) }
function Unregister-ScheduledTask { throw 'must not run' }

'@
[IO.File]::WriteAllText($copy, $text.Replace($mark, $stubs + $mark), (New-Object Text.UTF8Encoding $true))

function Set-Cfg([string]$Server = 'LE_PROD', [bool]$Pfx = $false) {
    @{ Version = 1
       Acme = @{ Server = $Server; Domains = @('mail.contoso.example'); Contact = 'a@contoso.example'; DnsProvider = 'Azure' }
       Exchange = @{ Servers = @('EX01'); Services = 'IIS,SMTP'; UpdateConnectors = $true; RemoveOldCertificate = $true }
       Notify = @{ To = @(); From = '' }; Azure = @{}
       Pfx = @{ Enabled = $Pfx; DropFolder = "$work\pfx"; PasswordFile = "$work\none.dat"; Subject = '' }
       Paths = @{ Home = $work; BackupKeep = 3 }; Task = @{ Name = 'Test'; Time = '03:00' }
    } | ConvertTo-Json -Depth 5 | Set-Content $cfgPath -Encoding UTF8
}
function Get-Version([string]$Path, [string]$Name) { if ([IO.File]::ReadAllText($Path) -match "script:$Name\s*=\s*'([\d.]+)'") { $Matches[1] } }
$setupVersion = Get-Version (Join-Path (Split-Path $here -Parent) 'AcmeExchange.ps1') 'Version'
Check "window and engine have the same version ($setupVersion)" ($setupVersion -and $setupVersion -eq (Get-Version $Engine 'ScriptVersion'))
function Run([string[]]$Params = @(), [string]$Answers = '', [string]$Operator = '1') {
    $env:ACMETEST_ANSWERS = $Answers; $env:ACMETEST_OPERATOR = $Operator
    $script:out = (& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $copy @Params -ConfigPath $cfgPath 2>&1 | Out-String -Width 500)
    $script:code = $LASTEXITCODE
}
try {
    Set-Cfg
    # --- the scheduled task: explicit mode, never a question
    Run @('-InstallTask')
    $task = [regex]::Match($out, '(?m)^TASK (.*)$').Groups[1].Value.Trim()
    Check 'the task passes its mode and the config path' ($task -match '-NonInteractive .*-File ".*\\installed\\Invoke-AcmeExchangeCert\.ps1" -Renew -ConfigPath ".*config\.json"' -and (Test-Path (Join-Path $env:ACMETEST_INSTALL 'Invoke-AcmeExchangeCert.ps1')))
    Check 'real folder untouched: the test installs into its own folder' ($out -match [regex]::Escape("Engine copied to $env:ACMETEST_INSTALL"))
    # The registered command line itself, taken apart as the task scheduler does it.
    $env:ACMETEST_ANSWERS = ''
    foreach ($op in '0', '1') {
        $env:ACMETEST_OPERATOR = $op
        $file = Join-Path $work 'task.txt'
        $p = Start-Process powershell.exe -ArgumentList $task -NoNewWindow -Wait -PassThru -RedirectStandardOutput $file
        $out = [IO.File]::ReadAllText($file)
        Check "the task's command line renews and installs without a question (operator=$op)" ($p.ExitCode -eq 0 -and $out -match 'CALL Install NEW1' -and $out -notmatch 'QUESTION')
    }
    foreach ($m in 'Renew', 'ForceRenew', 'Status', 'TestMail', 'InstallTask', 'ImportPfx', 'Setup', 'Teardown') {
        Run @("-$m", '-NonInteractive')
        Check "-$m -NonInteractive: no question, exit code 0" ($code -eq 0 -and $out -notmatch 'QUESTION' -and $out -cmatch 'CALL|TASK')
    }
    Run @('-Renew')
    Check '-Renew at the keyboard: runs without a question' ($code -eq 0 -and $out -match 'CALL Install NEW1' -and $out -notmatch 'QUESTION')
    Set-Cfg 'LE_PROD' $true
    Run @('-InstallTask')
    Check 'PFX mode: the task imports' ($out -match 'TASK .*-ImportPfx -ConfigPath')

    # --- no mode
    Set-Cfg
    Run @('-NonInteractive')
    Check 'no mode, unattended: stops, names the modes, does nothing' ($code -eq 1 -and $out -match 'No mode given.*-Renew' -and $out -cnotmatch 'CALL|TASK|QUESTION')
    Run @() '' '0'
    Check 'no mode, no operator: stops, does nothing' ($code -eq 1 -and $out -cnotmatch 'CALL|TASK|QUESTION')
    Run @()
    Check 'no mode, Enter: status only' ($code -eq 0 -and $out -match 'CALL Status' -and $out -notmatch 'CALL (Submit|Install)')
    Run @() '3|'
    Check 'menu, renew, Enter at the confirmation: nothing happens' ($out -match 'Install now\?' -and $out -cnotmatch 'CALL|TASK' -and $out -match 'Nothing was changed')
    Check 'the plan names server, interruption and what gets removed' ($out -match 'EX01' -and $out -match 'iisreset' -and $out -match 'OLD1 \(until 2030-01-02, CN=CA\)')
    Run @() '3|y'
    Check 'menu, renew, yes: installs and shows the direct command' ($out -match 'CALL Install NEW1' -and $out -match 'Next time directly: .* -Renew')
    Run @() '5|'
    Check 'menu, create task, Enter: no task' ($out -cnotmatch '(?m)^TASK')
    $pfx = Join-Path $work 'my.pfx'; [IO.File]::WriteAllText($pfx, 'x')
    Run @() "4|$pfx|"
    Check 'menu, PFX, Enter at the confirmation: no import' ($out -match 'Install now\?' -and $out -notmatch 'CALL PfxImport')
    Run @() "4|$pfx|y"
    Check 'menu, PFX, yes: import' ($out -match 'CALL PfxImport')

    # --- the way the GUI uses: plan first, password without a command line
    Run @('-ImportPfx', '-PlanOnly', '-NonInteractive')
    $plan = try { [regex]::Match($out, '(?m)^PLAN:(.*)$').Groups[1].Value | ConvertFrom-Json } catch { $null }
    Check '-PlanOnly: names file, servers and what gets removed, installs nothing' ($plan.File -like 'C:\pfx\M*.pfx' -and @($plan.Servers) -contains 'EX01' -and "$($plan.Old)" -match 'OLD1' -and
        $plan.NotAfter -eq '2031-02-03' -and $plan.Deployed -eq $false -and $plan.DefaultSmtp -eq 'replaced' -and $code -eq 0 -and $out -cnotmatch 'CALL|TASK|QUESTION')
    $env:ACMETEST_BADPFX = '1'
    Run @('-ImportPfx', '-PlanOnly', '-NonInteractive')
    Check '-PlanOnly with a bad PFX: exit code 1, no error mail' ($code -eq 1 -and $out -match 'Wrong password' -and $out -cnotmatch 'CALL')
    $env:ACMETEST_BADPFX = $null
    $secure = New-Object Security.SecureString; foreach ($c in 'abcde'.ToCharArray()) { $secure.AppendChar($c) }
    $env:ACME_PFX_PASSWORD = ConvertFrom-SecureString $secure
    Run @('-SetPfxPassword', '-NonInteractive')
    $env:ACME_PFX_PASSWORD = $null
    Check 'password from the GUI arrives and is taken out of the environment' ($code -eq 0 -and $out -match 'CALL Password 5 left=False' -and $out -notmatch 'abcde')
    Check 'storing the password creates the drop folder' (Test-Path "$work\pfx")

    # --- staging never reaches a server
    Run @() '2'
    Check 'menu, rehearsal: staging, not installed' ($out -match 'CALL Submit staging=True' -and $out -notmatch 'CALL Install')
    foreach ($m in '-Renew', '-ForceRenew') {
        Run @($m, '-Staging')
        Check "$m -Staging: not installed" ($out -match 'CALL Submit staging=True' -and $out -notmatch 'CALL Install' -and $code -eq 0)
    }
    Run @('-ImportPfx', '-Staging')
    Check '-ImportPfx -Staging: rehearsal only' ($out -match 'CALL PfxImport skip=True')
    foreach ($srv in 'LE_STAGE', 'https://acme-staging-v02.api.letsencrypt.org/directory') {
        Set-Cfg $srv
        Run @('-Renew', '-NonInteractive')
        Check "config with $srv`: the task installs nothing and still watches the expiry" ($out -match 'NOT installed' -and $out -notmatch 'CALL Install' -and $out -match 'CALL Expiry')
    }

    # --- no config
    Remove-Item $cfgPath
    Run @('-Renew', '-NonInteractive')
    Check 'no config: error with exit code 1' ($code -eq 1 -and $out -match 'No configuration')
    Run @() ''
    Check 'no config, Enter: exit, nothing written' ($code -eq 0 -and $out -match 'Nothing was changed' -and -not (Test-Path $cfgPath))
} finally {
    Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue
    $env:ACMETEST_ANSWERS = $null; $env:ACMETEST_OPERATOR = $null; $env:ACMETEST_BADPFX = $null; $env:ACME_PFX_PASSWORD = $null
}

# --- setup and paths, from the functions alone
$ast = [Management.Automation.Language.Parser]::ParseFile($Engine, [ref]$null, [ref]$null)
foreach ($fn in 'Resolve-ConfigPath', 'New-PfxConfig', 'Get-DefaultConfig', 'Get-PfxSettings', 'Read-Config', 'Save-Config') {
    . ([scriptblock]::Create($ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true).Extent.Text))
}
$wizard = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Invoke-SetupWizard' }, $true).Extent.Text
Check 'the setup never stores a staging server' ($wizard -notmatch "Server = 'LE_STAGE'" -and $wizard -match "Acme\.Server = 'LE_PROD'")
$a = Join-Path ([IO.Path]::GetTempPath()) ("acme-a-{0}" -f [guid]::NewGuid()); $b = "$a-gui"
$null = New-Item -ItemType Directory $a, $b
try {
    Check 'no config anywhere: next to the script' ((Resolve-ConfigPath $a "$b\config.json") -eq "$a\config.json")
    [IO.File]::WriteAllText("$b\config.json", '{}')
    Check 'only the GUI config exists: it is used' ((Resolve-ConfigPath $a "$b\config.json") -eq "$b\config.json")
    [IO.File]::WriteAllText("$a\config.json", '{}')
    Check 'both exist: the one next to the script' ((Resolve-ConfigPath $a "$b\config.json") -eq "$a\config.json")

    # PFX settings without Azure
    $script:BootstrapClientId = 'x'
    function Show-Banner { param($Text) }
    function Connect-ExchangeManagement { }
    function Get-LocalServerName { 'EX01' }
    function Write-Log { param($Message, $Level) }
    function Protect-PfxPath { param($Path) }
    function Test-Path { param($Path, $LiteralPath) if ("$Path$LiteralPath" -like 'C:\Tools\*') { $true } else { Microsoft.PowerShell.Management\Test-Path -LiteralPath "$Path$LiteralPath" } }
    function Read-ToolValue { param($Prompt, $Default, $Check, [switch]$Optional, $ParameterName) if ($Prompt -match 'Recipients') { 'ops@contoso.example' } else { $Default } }
    $ConfigPath = "$a\pfx.json"
    $null = New-PfxConfig 6>$null
    $c = Read-Config
    Check 'PFX settings: server, sender and PFX mode are stored' (($c.Exchange.Servers -join ',') -eq 'EX01' -and $c.Pfx.Enabled -and $c.Notify.From -eq 'acme@contoso.example' -and -not @($c.Acme.Domains | Where-Object { $_ }).Count)
} finally { Remove-Item $a, $b -Recurse -Force }

Write-Output ("  {0} passed, {1} failed" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
