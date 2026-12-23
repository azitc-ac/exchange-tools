<#
.SYNOPSIS
    Tests Invoke-KspFallback of Invoke-AcmeExchangeCert.ps1. No Exchange server and no certificate
    store is touched: Exchange and the import are replaced by stubs.

.DESCRIPTION
    - the password reaches the import as a SecureString,
    - the key is exportable only if Exchange.PrivateKeyExportable says so,
    - success is reported only if the certificate is in the store WITH its private key,
    - a failed import is reported as a failure, and the temporary PFX is always deleted,
    - without WinRM the certificate on a remote server is left alone.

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

$ast = [Management.Automation.Language.Parser]::ParseFile($Engine, [ref]$null, [ref]$null)
foreach ($fn in 'Invoke-OnServer', 'Invoke-KspFallback') {
    $def = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    if (-not $def) { Write-Output "  FEHL $fn fehlt"; exit 1 }
    . ([scriptblock]::Create($def.Extent.Text))
}

# ---------------------------------------------------------------- stubs
function Write-Log { param($Message, $Level) $script:log += "$Level $Message" }
function Test-WinRm { param($Fqdn) $false }
function Get-KeyProviderInfo { param($Server, $Thumbprint) 'Test Provider' }
function Remove-ExchangeCertificate { [CmdletBinding(SupportsShouldProcess)] param($Server, $Thumbprint) $script:removed++ }
function Import-PfxCertificate {
    [CmdletBinding()] param($FilePath, $CertStoreLocation, $Password, [switch]$Exportable)
    $script:call = [pscustomobject]@{ Path = $FilePath; Store = $CertStoreLocation; Password = $Password
        Exportable = [bool]$Exportable; Bytes = [IO.File]::ReadAllBytes($FilePath) }
    if ($script:importError) { throw $script:importError }
}
function Get-Item {
    [CmdletBinding()] param([Parameter(Position = 0)]$Path, $LiteralPath)
    if ("$Path$LiteralPath" -eq 'Cert:\LocalMachine\My\ABC123') { $script:inStore }
}

$pw = New-Object Security.SecureString
foreach ($ch in 'x1'.ToCharArray()) { $pw.AppendChar($ch) }
$bytes = [byte[]](1, 2, 3, 4)
$local = [pscustomobject]@{ Name = 'EX1'; Fqdn = 'ex1.example.net'; IsLocal = $true }
function Invoke-Case($InStore, [string]$ImportError = '', [bool]$Exportable = $true, $Server = $local) {
    $script:call = $null; $script:log = @(); $script:removed = 0
    $script:inStore = $InStore; $script:importError = $ImportError
    $script:Config = [pscustomobject]@{ Exchange = [pscustomobject]@{ PrivateKeyExportable = $Exportable } }
    Invoke-KspFallback -Server $Server -PfxBytes $bytes -PfxPassword $pw -Thumbprint 'ABC123'
}
$good = [pscustomobject]@{ HasPrivateKey = $true }

$r = @(Invoke-Case $good)
Check 'import with private key: success' ($r.Count -eq 1 -and $r[0] -eq $true)
Check 'PFX goes to the computer store' ($call.Store -eq 'Cert:\LocalMachine\My' -and ($call.Bytes -join ',') -eq '1,2,3,4')
Check 'password stays a SecureString' ($call.Password -is [Security.SecureString])
Check 'exportable as configured: yes' $call.Exportable
Check 'temporary PFX deleted' ($call.Path -and -not (Test-Path $call.Path))
Check 'key provider is logged' (($log -join "`n") -match 'Test Provider')

$null = Invoke-Case $good -Exportable $false
Check 'exportable as configured: no' ($call -and -not $call.Exportable)

$r = @(Invoke-Case $null)
Check 'certificate missing afterwards: failure' ($r.Count -eq 1 -and $r[0] -eq $false -and ($log -match '^ERROR'))
$r = @(Invoke-Case ([pscustomobject]@{ HasPrivateKey = $false }))
Check 'certificate without private key: failure' ($r.Count -eq 1 -and $r[0] -eq $false)

$r = @(try { Invoke-Case $good -ImportError 'wrong password' } catch { "threw: $_" })
Check 'failed import: failure with its reason' ($r.Count -eq 1 -and $r[0] -eq $false -and ($log -join "`n") -match 'ERROR.*wrong password')
Check 'temporary PFX deleted after a failed import' ($call.Path -and -not (Test-Path $call.Path))

$r = @(Invoke-Case $good -Server ([pscustomobject]@{ Name = 'EX2'; Fqdn = 'ex2.example.net'; IsLocal = $false }))
Check 'remote server without WinRM: nothing removed or imported' ($r[0] -eq $false -and $removed -eq 0 -and -not $call)

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
