<#
.SYNOPSIS
    Tests that AcmeExchange removes old certificates only if every check before it was answered.

.DESCRIPTION
    Runs Remove-SupersededCertificates and Update-ConnectorCertificates against stubs. Like imported
    Exchange cmdlets the stubs report an error without stopping unless -ErrorAction Stop is given.
    No Exchange server and no certificate store is touched.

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
foreach ($fn in 'Update-ConnectorCertificates', 'Remove-SupersededCertificates', 'Test-KeepDefaultSmtp', 'Get-KeptTransportThumbprint') {
    $def = $ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $true)
    . ([scriptblock]::Create($def.Extent.Text))
}

$global:Ax = @{}
$module = New-Module -Name AxStub {
    function Get-ExchangeCertificate { [CmdletBinding()] param($Server)
        if ($global:Ax.Broken -eq "Cert $Server") { Write-Error 'RPC error'; return }
        [pscustomobject]@{ Thumbprint = "OLD-$Server"; Issuer = 'CN=CA1'; Subject = 'CN=mail'; NotAfter = Get-Date } }
    function Get-SendConnector { [CmdletBinding()] param()
        if ($global:Ax.Broken -eq 'Send') { Write-Error 'RPC error'; return }
        [pscustomobject]@{ Name = 'S1'; Identity = 'S1'; TlsCertificateName = '<I>CN=CA1<S>CN=mail' } }
    function Get-ReceiveConnector { [CmdletBinding()] param($Server) if ($global:Ax.Broken -eq 'Receive') { Write-Error 'RPC error' } }
    function Set-SendConnector { [CmdletBinding()] param($Identity, $TlsCertificateName) if ($global:Ax.Broken -eq 'Set') { Write-Error 'RPC error' } else { $global:Ax.Set += $Identity } }
    function Remove-ExchangeCertificate { [CmdletBinding(SupportsShouldProcess)] param($Server, $Thumbprint) $global:Ax.Removed += $Thumbprint }
    Export-ModuleMember -Function *
}
Import-Module $module -Global -Force
# As in the Exchange Management Shell: the cmdlets in the module only see the global preference.
$global:ErrorActionPreference = 'Continue'
function Write-Log { param($Message, $Level) $global:Ax.Log += "$Level $Message" }
function Start-Sleep { param($Seconds) }
$script:Config = [pscustomobject]@{ Exchange = [pscustomobject]@{ Servers = @('EX1') } }
$new = [pscustomobject]@{ Thumbprint = 'NEW'; Issuer = 'CN=CA2'; Subject = 'CN=mail' }
$servers = [pscustomobject]@{ Name = 'EX1' }, [pscustomobject]@{ Name = 'EX2' }
function Reset-World($Broken) { $global:Ax = @{ Broken = $Broken; Set = @(); Removed = @(); Log = @() } }
try {
    Reset-World ''
    $r = @(Remove-SupersededCertificates -NewCert $new -Servers $servers 2>$null)
    Check 'all answered: connector repointed, old certificates removed' ($Ax.Set.Count -eq 1 -and $Ax.Removed.Count -eq 2 -and $r.Count -eq 2)
    foreach ($b in 'Cert EX2', 'Send', 'Set') {
        Reset-World $b
        $err = ''
        try { [void](Remove-SupersededCertificates -NewCert $new -Servers $servers 2>$null) } catch { $err = $_.Exception.Message }
        Check "'$b' fails: nothing removed, run continues, log says why ($err)" (-not $Ax.Removed.Count -and -not $err -and ($Ax.Log -match 'WARN .*not removed.*RPC error'))
    }
    foreach ($b in 'Send', 'Receive', 'Set') {
        Reset-World $b
        $err = ''
        try { [void](Update-ConnectorCertificates -NewCert $new 2>$null) } catch { $err = $_.Exception.Message }
        Check "connector update, '$b' fails: reported as an error" ($err -match 'RPC error')
    }
} finally { Remove-Module AxStub }

Write-Output ("  {0} passed, {1} failed" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
