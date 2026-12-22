<#
.SYNOPSIS
    Tests two parts of AcmeExchangeSetup.ps1: taking over the engine's helper functions, and the
    grey fill-in help in empty text boxes. No engine run, no Exchange, no network.

.DESCRIPTION
    Both parts are taken from the script itself, so a change there is noticed here.
    -Setup takes another version of the script, e.g. one with a guard removed, to show that the
    tests really fail then.
#>
[CmdletBinding()]
param([string]$Setup)
$ErrorActionPreference = 'Stop'
$root = Split-Path $PSScriptRoot -Parent
if (-not $Setup) { $Setup = Join-Path $root 'AcmeExchangeSetup.ps1' }
$EnginePath = Join-Path $root 'Invoke-AcmeExchangeCert.ps1'

$script:pass = 0; $script:fail = 0
function Check([string]$Name, [bool]$Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$ast = [System.Management.Automation.Language.Parser]::ParseFile($Setup, [ref]$null, [ref]$null)

# the loader: engine AST -> functions, exactly the statements from the script
$engineAst = [System.Management.Automation.Language.Parser]::ParseFile($EnginePath, [ref]$null, [ref]$null)
$script:BootstrapClientId = 'test-client'
$loader = $ast.Find({ param($a) $a -is [System.Management.Automation.Language.ForEachStatementAst] -and $a.Extent.Text -match 'Get-DnsProviders' }, $false)
if (-not $loader) { throw 'Loader loop not found in the setup script.' }
. ([scriptblock]::Create($loader.Extent.Text))
Check 'helper functions are taken over from the engine' ([bool](Get-Command Get-DefaultConfig -ErrorAction SilentlyContinue) -and [bool](Get-Command Get-DnsProviders -ErrorAction SilentlyContinue))
$cfg = Get-DefaultConfig
Check 'default config is complete and sees script variables' ($cfg.Paths.Home -and $cfg.Azure.BootstrapClientId -eq 'test-client')
Check 'provider table is complete and ordered' (@((Get-DnsProviders).Keys)[0] -eq 'Azure' -and (Get-DnsProviders).Count -ge 6)

# fill-in help
Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing
$def = $ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Set-Cue' }, $false)
. ([scriptblock]::Create($def.Extent.Text))
$form = New-Object System.Windows.Forms.Form
$form.StartPosition = 'Manual'; $form.Location = New-Object System.Drawing.Point(-4000, -4000); $form.ShowInTaskbar = $false
$box = New-Object System.Windows.Forms.TextBox
$form.Controls.Add((New-Object System.Windows.Forms.Button))   # takes the initial focus
$form.Controls.Add($box)
$form.Show(); [System.Windows.Forms.Application]::DoEvents()
try {
    Set-Cue $box 'EX01, EX02'
    $cue = $box.Controls['cue']
    Check 'empty box shows the help text' ($cue.Visible -and $cue.Text -eq 'EX01, EX02')
    Check 'help text is never part of the value' ($box.Text -eq '')
    $form.ActiveControl = $box; [System.Windows.Forms.Application]::DoEvents()
    Check 'help stays visible on focus and leaves room for the caret' ($cue.Visible -and $cue.Left -ge 2)
    $box.Text = 'SRV1'
    Check 'help disappears once there is text' (-not $cue.Visible)
    Set-Cue $box 'other'
    Check 'updating the help keeps it hidden and does not add a second one' (-not $cue.Visible -and $cue.Text -eq 'other' -and $box.Controls.Count -eq 1)
    $box.Text = ''
    Check 'help returns when the box is emptied' ($cue.Visible)
} finally { $form.Close(); $form.Dispose() }

Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
