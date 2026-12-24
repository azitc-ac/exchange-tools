<#
.SYNOPSIS
    Tests how AcmeExchange.exe puts its engine to Program Files and removes it again. Works in a temporary
    folder that only administrators can write to, never in the real one.

.PARAMETER Window
    Other AcmeExchange.ps1, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Window)
. (Join-Path $PSScriptRoot 'Window.Helpers.ps1')
function New-Package([string]$Version, [string]$Extra) {
    $ms = New-Object IO.MemoryStream; $zip = New-Object IO.Compression.ZipArchive ($ms, [IO.Compression.ZipArchiveMode]::Create, $true)
    $files = @{ 'Invoke-AcmeExchangeCert.ps1' = "`$script:ScriptVersion   = '$Version'"; 'lib/Posh-ACME/a.txt' = 'x'; 'LICENSE' = 'l'; 'icon.ico' = 'i' }
    if ($Extra) { $files[$Extra] = 'evil' }
    foreach ($n in $files.Keys) { $w = New-Object IO.StreamWriter ($zip.CreateEntry($n).Open()); $w.Write($files[$n]); $w.Dispose() }
    $zip.Dispose(); $ms
}
function Get-Error([scriptblock]$Do) { try { $null = & $Do; '' } catch { $_.Exception.Message } }
function Get-ScheduledTask { [CmdletBinding()] param($TaskName) if ($script:taskError) { throw 'access denied' }; if ($script:taskArg) { [pscustomobject]@{ Actions = @([pscustomobject]@{ Arguments = $script:taskArg }) } } }
$dir = $script:InstallDir; $file = Join-Path $dir 'Invoke-AcmeExchangeCert.ps1'; $programs = Split-Path $dir -Parent
try {
    if ($dir -notlike "$env:TEMP*" -and $dir -notlike "$([IO.Path]::GetTempPath())*") { throw 'The test must not write to Program Files.' }
    $S.Lang = 'de'
    # the temporary folder belongs to the user: nothing may be started from there with administrative rights
    $err = Get-Error { Install-Program -Package (New-Package $script:Version) }
    Check 'folder that others can write to: refused, nothing unpacked' ($err -match [regex]::Escape($programs) -and -not @(Get-ChildItem $programs).Count)
    $acl = New-Object Security.AccessControl.DirectorySecurity; $acl.SetAccessRuleProtection($true, $false)
    foreach ($id in 'S-1-5-18', 'S-1-5-32-544') { $acl.AddAccessRule((New-Object Security.AccessControl.FileSystemAccessRule((New-Object Security.Principal.SecurityIdentifier $id), 'FullControl', 'ContainerInherit,ObjectInherit', 'None', 'Allow'))) }
    Set-Acl -LiteralPath $programs -AclObject $acl
    Check 'only administrators: accepted' (-not @(Get-WeakWriter $programs).Count)

    $path = Install-Program -Package (New-Package $script:Version)
    Check 'first start: engine and library are there, nothing else' ($path -eq $file -and (Test-Path "$dir\lib\Posh-ACME\a.txt") -and @(Get-ChildItem $programs).Count -eq 1 -and -not (Test-Path "$dir\icon.ico"))
    Check 'the installed files are writable for administrators only' (-not @(Get-WeakWriter $dir).Count -and -not @(Get-WeakWriter "$dir\lib").Count)
    'mark' | Set-Content "$dir\mark.txt"; $null = Install-Program -Package (New-Package $script:Version)
    Check 'same version: nothing is written' (Test-Path "$dir\mark.txt")
    [IO.File]::WriteAllText($file, "`$script:ScriptVersion   = '1.1.1'"); $null = Install-Program -Package (New-Package $script:Version)
    Check 'older version: replaced completely' ((Get-EngineVersion ([IO.File]::ReadAllText($file))) -eq [version]$script:Version -and -not (Test-Path "$dir\mark.txt"))
    [IO.File]::WriteAllText($file, "`$script:ScriptVersion   = '9.0.0'")
    $err = Get-Error { Install-Program -Package (New-Package $script:Version) }
    Check 'newer version: stays, with a message' ($err -match '9\.0\.0' -and [IO.File]::ReadAllText($file) -match '9\.0\.0')
    Remove-Item $dir -Recurse -Force; $null = New-Item -ItemType Directory $dir; 'x' | Set-Content "$dir\other.txt"
    $err = Get-Error { Install-Program -Package (New-Package $script:Version) }
    Check 'folder of another program: stays' ($err -and (Test-Path "$dir\other.txt") -and @(Get-ChildItem $dir).Count -eq 1)
    Remove-Item $dir -Recurse -Force
    $err = Get-Error { Install-Program -Package (New-Package $script:Version '../../evil.txt') }
    Check 'a package that points outside is refused' ($err -match 'outside' -and -not @(Get-ChildItem $script:Work -Recurse -Filter 'evil.txt').Count -and -not @(Get-ChildItem $programs).Count)
    Check 'a file is read from the package without unpacking' ([Text.Encoding]::UTF8.GetString((Read-PackageFile -Package (New-Package $script:Version) -Name 'LICENSE')) -eq 'l')

    $null = New-Item -ItemType Directory $dir; 'x' | Set-Content "$dir\AcmeExchange.pkg"; Remove-ProgramRest
    Check 'the package left by the start is removed, also the empty folder' (-not (Test-Path $dir))
    $null = Install-Program -Package (New-Package $script:Version); 'x' | Set-Content "$dir\AcmeExchange.pkg"; Remove-ProgramRest
    Check 'with an engine only the package is removed' ((Test-Path $file) -and -not (Test-Path "$dir\AcmeExchange.pkg"))

    $script:taskArg = "-File `"$file`" -Renew"; Remove-UnusedProgram
    Check 'closing with a task: the engine stays' (Test-Path $file)
    $script:taskArg = ''; $script:taskError = $true; Remove-UnusedProgram
    Check 'tasks not readable: the engine stays' (Test-Path $file)
    $script:taskError = $false; $script:taskArg = '-File "D:\old\x.ps1"'; Remove-UnusedProgram
    Check 'closing without a task: nothing stays behind' (-not (Test-Path $dir))
    Check 'the real folder was never touched' ($script:realProgramFiles -and $dir -notlike "$script:realProgramFiles*")
} finally { Complete-WindowTest }
Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
