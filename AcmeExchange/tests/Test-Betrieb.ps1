<#
.SYNOPSIS
    Tests what happens after the setup: the engine is installed for the task, and servers that are
    done are left alone.

.DESCRIPTION
    The functions are taken from the engine and work in a temporary folder with stand-ins. No Exchange,
    no certificate store, no task scheduler, nothing below Program Files.

.PARAMETER Root
    Other folder with the engine, for the rollback test with a guard removed.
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
function Send-ToolEvent { param($Type, $Data) }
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
} finally { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue }

Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
