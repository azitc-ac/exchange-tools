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

# saving keeps everything the form does not show, and required fields are checked first
foreach ($fn in 'New-Config', 'Split-Csv', 'Get-ConfigFromForm', 'Get-MissingInput', 'Drain-Capture', 'Read-CaptureStream', 'Start-EngineCapture') {
    . ([scriptblock]::Create($ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq $fn }, $false).Extent.Text))
}
function T([string]$key) { if ($key -in 'vCred', 'cfgUnreadable', 'logFailed') { "$key {0}" } else { $key } }
function Write-GuiLog($msg) { $script:lines += $msg }
function Box($Text) { [pscustomobject]@{ Text = $Text } }
function Tick($Checked) { [pscustomobject]@{ Checked = $Checked } }
$script:Lang = 'de'; $script:CurFields = @()
$txtDomains = Box 'mail.contoso.example'; $txtContact = Box 'a@contoso.example'; $txtServers = Box 'EX01'; $txtHome = Box ''
$txtSmtp = Box 'localhost'; $txtPort = Box '25'; $txtFrom = Box ''; $txtTo = Box ''; $txtWarn = Box '14'; $txtSub = Box ''; $txtApp = Box ''
$txtTaskName = Box 'Task'; $txtTaskTime = Box '03:00'; $txtCred1 = Box ''; $txtCred2 = Box ''
$chkIIS = Tick $true; $chkSMTP = Tick $true; $chkSuccess = Tick $true; $chkStaging = Tick $false
$cboProvider = [pscustomobject]@{ SelectedItem = 'Azure' }
$ConfigPath = Join-Path ([IO.Path]::GetTempPath()) ("acme-gui-{0}.json" -f [guid]::NewGuid())
try {
    @{ Acme = @{ Server = 'LE_STAGE'; KeyLength = '4096'; Domains = @('x') }; Azure = @{ AppId = 'app'; AuthCertWarnDays = 30; DnsZoneIds = @('zone') }
       Exchange = @{ Services = 'IIS,SMTP,IMAP'; RemoveOldCertificate = $false; UpdateConnectors = $false; PrivateKeyExportable = $false }
       Notify = @{ UseSsl = $true }; Paths = @{ BackupKeep = 9 }; Pfx = @{ Enabled = $true; Subject = 'CN=Müller' }; Own = @{ Note = 1 }
    } | ConvertTo-Json -Depth 5 | Set-Content $ConfigPath -Encoding UTF8
    $c = Get-ConfigFromForm
    Check 'saving keeps the switches of the installation' (-not $c.Exchange.RemoveOldCertificate -and -not $c.Exchange.UpdateConnectors -and -not $c.Exchange.PrivateKeyExportable)
    Check 'saving keeps the PFX mode and its text' ($c.Pfx.Enabled -and $c.Pfx.Subject -eq 'CN=Müller')
    Check 'saving keeps the other settings' ($c.Notify.UseSsl -and $c.Paths.BackupKeep -eq 9 -and $c.Acme.KeyLength -eq '4096' -and $c.Azure.AppId -eq 'app' -and $c.Azure.AuthCertWarnDays -eq 30 -and $c.Own.Note -eq 1)
    Check 'services the form does not show stay' ($c.Exchange.Services -eq 'IIS,SMTP,IMAP')
    Check 'the form wins for what it shows' ((@($c.Acme.Domains) -join ',') -eq 'mail.contoso.example' -and (@($c.Exchange.Servers) -join ',') -eq 'EX01')
    Check 'Staging not ticked: the production server is stored' ($c.Acme.Server -eq 'LE_PROD')
    [IO.File]::WriteAllText($ConfigPath, '{ broken')
    $err = try { $null = Get-ConfigFromForm; '' } catch { $_.Exception.Message }
    Check 'an unreadable config is not overwritten' ($err -match 'cfgUnreadable')

    Check 'complete input: nothing missing' (-not @(Get-MissingInput 'Renew' $false $false).Count)
    $txtServers.Text = ''; $txtDomains.Text = ' '; $txtTaskTime.Text = '25:00'
    Check 'missing servers and domains are named' ((@(Get-MissingInput 'Renew' $false $false) -join ',') -eq 'vDomains,vServers')
    Check 'a wrong start time is named for the task' (@(Get-MissingInput 'Task' $false $false) -contains 'vTime')
    Check 'PFX mode: the task needs no domains' (@(Get-MissingInput 'Task' $true $false) -notcontains 'vDomains')
    $script:CurFields = @((Get-DnsProviders)['Cloudflare'].Fields)
    Check 'missing credentials are named until an order exists' ((@(Get-MissingInput 'Renew' $false $false) -match 'vCred').Count -eq 1 -and -not (@(Get-MissingInput 'Renew' $false $true) -match 'vCred').Count)

    # the result line follows the exit code of the engine
    $logTimer = New-Object System.Windows.Forms.Timer
    $engine = $EnginePath; $EnginePath = [IO.Path]::ChangeExtension($ConfigPath, 'ps1')
    foreach ($n in 0, 3) {
        [IO.File]::WriteAllText($EnginePath, "param(`$ConfigPath) exit $n")
        $script:lines = @(); $script:Cap = @{ Proc = $null }
        Start-EngineCapture @() 'done'
        [void]$script:Cap.Proc.WaitForExit(30000); Drain-Capture
        Check "exit code $n is reported as $(if ($n) { 'failed' } else { 'done' })" (($script:lines -join ',') -eq $(if ($n) { "logFailed $n" } else { 'done' }))
    }
    Remove-Item $EnginePath; $EnginePath = $engine
} finally { Remove-Item $ConfigPath -Force -ErrorAction SilentlyContinue }

Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
