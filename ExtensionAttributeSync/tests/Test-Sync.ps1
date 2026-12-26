# Runs the mirror against fake AD and Exchange Online cmdlets. No tenant or domain needed.
param([string]$Script)
$ErrorActionPreference = 'Stop'
if (-not $Script) {
    $here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
    $Script = Join-Path (Split-Path $here -Parent) 'Sync-ExtensionAttributeToExo.ps1'
}
$script:fail = 0
$log = Join-Path ([IO.Path]::GetTempPath()) 'extattr-test.csv'

function global:Import-Module { [CmdletBinding()] param($Name) }
function global:Get-Module { [CmdletBinding()] param($Name) [pscustomobject]@{ Version = [Version]$global:ExoVersion } }
function global:Get-ConnectionInformation { [pscustomobject]@{ Organization = 'fake'; UserPrincipalName = 'admin@fake' } }
function global:Connect-ExchangeOnline { throw 'must not connect' }
function global:Get-ADForest { [CmdletBinding()] param() [pscustomobject]@{ Domains = @('a.local', 'b.local') } }
function global:Get-Mailbox {
    [CmdletBinding()] param($Identity, $ResultSize, $Filter)
    if ($Identity) { $global:Mbx | Where-Object UserPrincipalName -eq $Identity } else { $global:Mbx | Where-Object IsDirSynced }
}
function global:Get-ADUser {
    [CmdletBinding()] param($LDAPFilter, $Server, $Properties)
    $global:Ad | Where-Object { $_.Domain -eq $Server -and $LDAPFilter -like "*(userPrincipalName=$($_.UPN))*" }
}
function global:Set-Mailbox {
    [CmdletBinding()] param($Identity, $CustomAttribute1, $CustomAttribute2, $CustomAttribute3)
    if ($Identity -eq $global:Broken) { throw 'fake write error' }
    $m = $global:Mbx | Where-Object { [string]$_.Guid -eq $Identity }
    foreach ($k in @($PSBoundParameters.Keys | Where-Object { $_ -like 'CustomAttribute*' })) {
        $m.$k = [string]$PSBoundParameters[$k]
        $global:Writes += "$($m.UserPrincipalName):$k=$($m.$k)"
    }
}
function New-Mbx($Upn, $A1, $A2, $Cloud = $true, $Synced = $true) {
    [pscustomobject]@{ UserPrincipalName = $Upn; Guid = [guid]::NewGuid(); ExchangeGuid = [guid]::NewGuid(); ExternalDirectoryObjectId = [string][guid]::NewGuid()
        IsDirSynced = $Synced; IsExchangeCloudManaged = $Cloud; CustomAttribute1 = $A1; CustomAttribute2 = $A2; CustomAttribute3 = '' }
}
function New-Ad($Upn, $A1, $A2, $Domain = 'a.local') {
    [pscustomobject]@{ UPN = $Upn; Domain = $Domain; ObjectGUID = [guid]::NewGuid(); extensionAttribute1 = $A1; extensionAttribute2 = $A2 }
}
function Reset {
    $global:Writes = @(); $global:Broken = ''; $global:ExoVersion = '3.6.0'
    $global:Mbx = @(
        (New-Mbx 'diff@x' 'old' 'same'), (New-Mbx 'clear@x' 'stale' ''), (New-Mbx 'case@x' 'abc' ''), (New-Mbx 'equal@x' 'v' ''),
        (New-Mbx 'onprem@x' 'old' '' $false), (New-Mbx 'cloudonly@x' 'old' '' $true $false), (New-Mbx 'dup@x' 'old' ''), (New-Mbx 'noad@x' 'old' ''))
    $global:Ad = @(
        (New-Ad 'diff@x' 'new' 'same' 'b.local'), (New-Ad 'clear@x' $null $null), (New-Ad 'case@x' 'ABC' $null), (New-Ad 'equal@x' 'v ' $null),
        (New-Ad 'onprem@x' 'new' $null), (New-Ad 'cloudonly@x' 'new' $null), (New-Ad 'dup@x' 'new' $null), (New-Ad 'dup@x' 'new2' $null 'b.local'))
    if (Test-Path $log) { Remove-Item $log }
}
function Check($Name, $Expected, $Actual) {
    if ("$Expected" -ceq "$Actual") { Write-Host "PASS $Name" } else { $script:fail++; Write-Host "FAIL $Name - expected [$Expected], got [$Actual]" }
}
function Run([hashtable]$P) { if (-not $P.ContainsKey('Confirm')) { $P.Confirm = $false }; & $Script @P -LogPath $log *> $null; $LASTEXITCODE }

Reset; $rc = Run @{ All = $true; WhatIf = $true }
Check 'WhatIf writes nothing' 0 $global:Writes.Count
Check 'WhatIf still creates the log' $true (Test-Path $log)

Reset; $rc = Run @{ All = $true }
Check 'AD wins, empty clears, case matters, others untouched' 'diff@x:CustomAttribute1=new clear@x:CustomAttribute1= case@x:CustomAttribute1=ABC' "$global:Writes"
Check 'ambiguous or missing AD user gives exit code 1' 1 $rc
Check 'old cloud value is in the log' 'stale' (Import-Csv $log | Where-Object Mailbox -eq 'clear@x').OldValueExo

$global:Writes = @(); $rc = Run @{ All = $true }
Check 'second run writes nothing' 0 $global:Writes.Count

Reset; $rc = Run @{ All = $true; MaxChanges = 2 }
Check 'MaxChanges stops before writing' '0/2' "$($global:Writes.Count)/$rc"

Reset; $rc = Run @{ Identity = 'diff@x' }
Check 'Identity touches one mailbox' 'diff@x:CustomAttribute1=new/0' "$global:Writes/$rc"

Reset; $rc = Run @{ Identity = 'onprem@x' }
Check 'not cloud-managed is skipped' 0 $global:Writes.Count

Reset; $rc = Run @{ Identity = 'diff@x'; AttributeNumber = 2 }
Check 'AttributeNumber limits the scope' 0 $global:Writes.Count

Reset; $global:Broken = [string]$global:Mbx[0].Guid; $rc = Run @{ Identity = 'diff@x', 'clear@x' }
Check 'one failure does not stop the rest' 'clear@x:CustomAttribute1=/1' "$global:Writes/$rc"

Reset; $global:ExoVersion = '3.5.1'; $message = ''
try { $null = Run @{ Identity = 'diff@x' } } catch { $message = $_.Exception.Message }
Check 'old module version is rejected' $true ($message -like '*3.6.0 or later*')

$impact = [Management.Automation.Language.Parser]::ParseFile((Resolve-Path $Script).ProviderPath, [ref]$null, [ref]$null).ParamBlock.Attributes.NamedArguments |
    Where-Object ArgumentName -eq 'ConfirmImpact'
Check 'asks before each mailbox by default' 'High' $impact.Argument.Value

Write-Host "Failed: $script:fail"
exit $script:fail
