<#
.SYNOPSIS
    Tests what happens after the setup: the engine is installed for the task, servers that are done are
    left alone, and the window asks about forgotten servers and missing recipients.

.DESCRIPTION
    The functions are taken from both scripts and work in a temporary folder with stand-ins. No Exchange,
    no certificate store, no task scheduler, nothing below Program Files.

.PARAMETER Root
    Other folder with both scripts, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Root)
$ErrorActionPreference = 'Stop'
$here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Root) { $Root = Split-Path $here -Parent }
$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
function Get-Source([string]$File, [string[]]$Names) {
    $ast = [Management.Automation.Language.Parser]::ParseFile((Join-Path $Root $File), [ref]$null, [ref]$null)
    foreach ($n in $Names) {
        $def = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $n }, $true)
        if (-not $def) { throw "$n is missing in $File" }
        $def.Extent.Text
    }
}
$work = Join-Path ([IO.Path]::GetTempPath()) ("acme-betrieb-{0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $work
function Write-Log { param($Message, $Level) $script:log += "$Level $Message" }
try {
    # --- engine for the task
    $download = Join-Path $work 'Download'; $null = New-Item -ItemType Directory "$download\lib\Posh-ACME" -Force
    # $PSCommandPath cannot be set, so the functions run from a script in the folder of the download.
    $engine = Join-Path $download 'Invoke-AcmeExchangeCert.ps1'
    [IO.File]::WriteAllText($engine, "param([switch]`$Load, [bool]`$Given)`r`n`$script:InstallDir = '$work\Programs\AcmeExchange'`r`n`$script:ConfigPathGiven = `$Given`r`n" +
        ((Get-Source 'Invoke-AcmeExchangeCert.ps1' 'Move-FolderAside', 'Install-Engine', 'Uninstall-Engine', 'Move-ConfigFromBundle', 'Get-TaskEnginePath') -join "`r`n"), (New-Object Text.UTF8Encoding $true))
    'one' | Set-Content "$download\lib\Posh-ACME\old.txt"
    $target = "$work\Programs\AcmeExchange\Invoke-AcmeExchangeCert.ps1"
    $script:log = @()
    . $engine -Load
    $path = Install-Engine
    Check 'the engine is copied with its library, the task gets the new path' ($path -eq $target -and (Test-Path $target) -and (Test-Path "$work\Programs\AcmeExchange\lib\Posh-ACME\old.txt"))
    Remove-Item "$download\lib\Posh-ACME\old.txt"; 'two' | Set-Content "$download\lib\Posh-ACME\new.txt"
    $null = Install-Engine
    Check 'an update replaces the copy completely' ((Test-Path "$work\Programs\AcmeExchange\lib\Posh-ACME\new.txt") -and -not (Test-Path "$work\Programs\AcmeExchange\lib\Posh-ACME\old.txt"))
    Check 'no half-finished folders stay behind' (@(Get-ChildItem "$work\Programs").Count -eq 1)
    $lock = [IO.File]::Open("$work\Programs\AcmeExchange\lib\Posh-ACME\new.txt", 'Open', 'Read', 'Read')
    'three' | Set-Content "$download\lib\Posh-ACME\third.txt"
    $err = try { $null = Install-Engine; '' } catch { $_.Exception.Message }
    $lock.Dispose()
    Check 'a file in use: error, the installed copy stays complete' ($err -and (Test-Path $target) -and (Test-Path "$work\Programs\AcmeExchange\lib\Posh-ACME\new.txt") -and @(Get-ChildItem "$work\Programs").Count -eq 1)
    Check 'started from the installed copy: nothing is copied' ((Install-Engine -Source $target) -eq $target)

    Check 'the path is read from the task' ((Get-TaskEnginePath ([pscustomobject]@{ Actions = @([pscustomobject]@{ Arguments = "-NoProfile -File `"$target`" -Renew" }) })) -eq $target)

    $ConfigPath = "$download\config.json"; '{}' | Set-Content $ConfigPath
    . $engine -Load -Given $true
    Check 'a config path given by the caller stays, with a warning' ((Move-ConfigFromBundle -Target "$work\home\config.json") -eq $ConfigPath -and (Test-Path $ConfigPath) -and $log[-1] -match '^WARN')
    . $engine -Load
    Check 'config.json in the folder of the download moves out' ((Move-ConfigFromBundle -Target "$work\home\config.json") -eq "$work\home\config.json" -and (Test-Path "$work\home\config.json") -and -not (Test-Path $ConfigPath))
    '{"a":1}' | Set-Content $ConfigPath
    Check 'an existing configuration is never overwritten' ((Move-ConfigFromBundle -Target "$work\home\config.json") -eq $ConfigPath -and (Get-Content "$work\home\config.json") -eq '{}')

    Uninstall-Engine
    Check 'removing the task removes the copy, the download stays' (-not (Test-Path "$work\Programs\AcmeExchange") -and (Test-Path $engine))
    $null = New-Item -ItemType Directory "$work\Programs\AcmeExchange"; 'x' | Set-Content "$work\Programs\AcmeExchange\other.txt"
    $err = try { $null = Install-Engine; '' } catch { $_.Exception.Message }
    Uninstall-Engine
    Check 'a folder of something else is neither replaced nor removed' ($err -match 'belongs to something else' -and (Test-Path "$work\Programs\AcmeExchange\other.txt"))

    # --- servers that are done
    foreach ($s in Get-Source 'Invoke-AcmeExchangeCert.ps1' 'Test-ServerDone', 'Install-Certificate') { . ([scriptblock]::Create($s)) }
    function Connect-ExchangeManagement { }
    function Get-PfxPasswordSecure { param($PACert) }
    function Resolve-ExchangeServer { param($Name) [pscustomobject]@{ Name = $Name; Fqdn = $Name; IsLocal = $Name -eq 'EX01' } }
    function Test-TlsEndpoint { param($HostName, $Port) $script:shown[$HostName] }
    function Get-ExchangeCertificate { [CmdletBinding()] param($Server, $Thumbprint) [pscustomobject]@{ Thumbprint = 'NEW'; Services = $script:services; Subject = 'CN=mail'; Issuer = 'CN=CA'; NotAfter = Get-Date } }
    function Install-CertificateOnServer { param($Server, $PfxBytes, $PfxPassword, $Thumbprint) $script:installed += $Server.Name; if ($Server.Name -eq $script:down) { throw 'RPC server unavailable' }; $true }
    function Confirm-SmtpPresented { param($Servers, $Thumbprint) }
    function Backup-Pfx { param($PfxPath, $Domain) }
    $script:UsedFallback = @()
    $script:Config = [pscustomobject]@{ Exchange = [pscustomobject]@{ Servers = @('EX01', 'EX02'); Services = 'IIS,SMTP'; UpdateConnectors = $false; RemoveOldCertificate = $false } }
    'pfx' | Set-Content "$work\c.pfx"
    $cert = [pscustomobject]@{ Thumbprint = 'new'; PfxFullChain = "$work\c.pfx" }
    function Install-It($Shown, $Services, $Down) {
        $script:shown = $Shown; $script:services = $Services; $script:down = $Down; $script:installed = @(); $script:log = @()
        try { $null = Install-Certificate -PACert $cert; '' } catch { $_.Exception.Message }
    }
    $err = Install-It @{ EX01 = 'OLD'; EX02 = 'OLD' } 'IIS, SMTP' 'EX02'
    Check 'one server fails: the message names both sides and the reason' ("$installed" -eq 'EX01 EX02' -and $err -match 'failed on: EX02\..*installed on: EX01\.' -and $err -match 'EX02: RPC server unavailable')
    $err = Install-It @{ EX01 = 'NEW'; EX02 = 'OLD' } 'IIS, SMTP' 'EX02'
    Check 'the next run leaves the finished server alone' ("$installed" -eq 'EX02' -and $err -match 'failed on: EX02')
    $err = Install-It @{ EX01 = 'NEW'; EX02 = 'OLD' } 'IIS' ''
    Check "a service is still missing: the server is not done ($err)" ("$installed" -eq 'EX01 EX02' -and -not $err)

    # --- questions of the window
    Add-Type -AssemblyName System.Windows.Forms
    foreach ($s in Get-Source 'AcmeExchangeSetup.ps1' 'Split-Csv', 'Confirm-ServerList', 'Confirm-NoMail', 'Get-MissingInput', 'Write-TaskHint') { . ([scriptblock]::Create($s)) }
    function T([string]$Key) { "$Key {0}" }
    function Write-GuiLog($Text) { $script:gui += $Text }
    function Box($Text) { [pscustomobject]@{ Text = $Text } }
    function Get-MailboxServer { if ($script:adDown) { throw 'AD down' }; 'EX01', 'EX02' }
    function Show-Question($Text, $Title, $Buttons, $Default) { $script:asked += "$Text|$Default"; $script:answer }
    $txtTo = Box ''; $txtFrom = Box ''
    foreach ($case in @('Yes', $true, 'ex01.contoso.example, EX02'), @('No', $true, 'ex01.contoso.example'), @('Cancel', $false, 'ex01.contoso.example')) {
        $txtServers = Box 'ex01.contoso.example'; $script:answer = $case[0]; $script:asked = @(); $script:gui = @(); $script:adDown = $false
        $ok = Confirm-ServerList
        Check "forgotten server, answer $($case[0]): continue=$($case[1]), list '$($case[2])'" ($ok -eq $case[1] -and $txtServers.Text -eq $case[2] -and $asked.Count -eq 1 -and $asked[0] -match 'EX02')
    }
    $txtServers = Box 'EX02, EX01'; $script:asked = @()
    Check 'all servers listed: no question' ((Confirm-ServerList) -and -not $asked.Count)
    $txtServers = Box 'EX01'; $script:adDown = $true; $script:gui = @()
    Check 'servers not readable: the list applies, the log says so' ((Confirm-ServerList) -and "$gui" -match 'AD down')
    $script:answer = 'No'; $script:asked = @()
    Check 'no recipient: question with No as default, No stops' (-not (Confirm-NoMail) -and $asked[0] -match 'Button2')
    $txtTo = Box 'admin@contoso.example'; $script:asked = @()
    Check 'with a recipient: no question' ((Confirm-NoMail) -and -not $asked.Count)

    $txtDomains = Box 'mail.contoso.example'; $txtContact = Box 'a@contoso.example'; $txtTaskTime = Box '03:00'; $txtDrop = Box ''; $txtPfxPw = Box ''; $txtPfxFile = Box ''
    $txtCred1 = Box 'x'; $txtCred2 = Box ''; $chkIIS = [pscustomobject]@{ Checked = $true }; $chkSMTP = $chkIIS
    $cboProvider = [pscustomobject]@{ SelectedItem = 'Cloudflare' }; $script:CurFields = @([pscustomobject]@{ Key = 'CFToken'; Label = 'Token' })
    Check 'a recipient needs a sender' ((@(Get-MissingInput 'Task' $false $true) -join ',') -match '^vFrom')
    $txtFrom = Box 'acme@contoso.example'
    Check 'Cloudflare: no task before the credentials are stored' (((@(Get-MissingInput 'Task' $false $false) -join ',') -match '^vTaskCred Cloudflare') -and -not @(Get-MissingInput 'Task' $false $true).Count)
    $script:CurFields = @()
    Check 'Azure: the task may issue the first certificate itself' (-not @(Get-MissingInput 'Task' $false $false).Count)

    # --- hint about an older task
    $InstallDir = "$work\Installed"; $null = New-Item -ItemType Directory $InstallDir; $txtTaskName = Box 'Task'; $EnginePath = "$work\bundle.ps1"
    "`$script:ScriptVersion   = '2.0'" | Set-Content $EnginePath; $inst = "$InstallDir\Invoke-AcmeExchangeCert.ps1"
    function Get-ScheduledTask { [CmdletBinding()] param($TaskName) if ($script:taskFile) { [pscustomobject]@{ Actions = @([pscustomobject]@{ Arguments = "-File `"$script:taskFile`" -Renew" }) } } }
    $hints = foreach ($c in @('', '2.0'), @("$download\x.ps1", '2.0'), @($inst, '1.9'), @($inst, '2.0')) {
        $script:taskFile = $c[0]; "`$script:ScriptVersion   = '$($c[1])'" | Set-Content $inst; $script:gui = @(); Write-TaskHint; "[$($gui -replace ' .*')]" }
    Check "hint only for a task from another folder or version ($hints)" ("$hints" -eq '[] [logTaskOld] [logTaskVer] []')
} finally { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
