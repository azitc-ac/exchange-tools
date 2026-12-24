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
foreach ($fn in 'New-Config', 'Split-Csv', 'Get-ConfigFromForm', 'Get-MissingInput', 'Drain-Capture', 'Read-CaptureStream', 'Start-EngineCapture',
              'Get-ConsoleEncoding', 'Save-PfxPassword', 'Get-PlanFromOutput', 'Format-PfxPlan', 'Complete-PfxPlan', 'Start-PfxImport', 'Get-WindowHeight') {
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
$chkKeep = Tick $false; $rbPfx = Tick $true; $txtDrop = Box ''; $txtPfxFile = Box ''; $txtPfxPw = Box ''
$ConfigPath = Join-Path ([IO.Path]::GetTempPath()) ("acme-gui-{0}.json" -f [guid]::NewGuid())
try {
    @{ Acme = @{ Server = 'LE_STAGE'; KeyLength = '4096'; Domains = @('x') }; Azure = @{ AppId = 'app'; AuthCertWarnDays = 30; DnsZoneIds = @('zone') }
       Exchange = @{ Services = 'IIS,SMTP,IMAP'; RemoveOldCertificate = $false; UpdateConnectors = $false; PrivateKeyExportable = $false }
       Notify = @{ UseSsl = $true }; Paths = @{ BackupKeep = 9 }; Pfx = @{ Enabled = $true; Subject = 'CN=Müller' }; Own = @{ Note = 1 }
    } | ConvertTo-Json -Depth 5 | Set-Content $ConfigPath -Encoding UTF8
    $c = Get-ConfigFromForm
    Check 'saving keeps the switches of the installation' (-not $c.Exchange.RemoveOldCertificate -and -not $c.Exchange.UpdateConnectors -and -not $c.Exchange.PrivateKeyExportable)
    Check 'saving keeps the PFX mode and its text' ($c.Pfx.Enabled -and $c.Pfx.Subject -eq 'CN=Müller')
    Check 'a config without the switch for the default SMTP certificate: off' ($c.Exchange.KeepDefaultSmtpCertificate -eq $false)
    $chkKeep.Checked = $true; $rbPfx.Checked = $false; $txtDrop.Text = ' D:\pfx '
    $d = Get-ConfigFromForm
    Check 'switch, mode and drop folder are stored' ($d.Exchange.KeepDefaultSmtpCertificate -eq $true -and $d.Pfx.Enabled -eq $false -and $d.Pfx.DropFolder -eq 'D:\pfx')
    $chkKeep.Checked = $false; $rbPfx.Checked = $true; $txtDrop.Text = ''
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

    $script:CurFields = @(); $txtServers.Text = 'EX01'; $txtTaskTime.Text = '03:00'; $txtDomains.Text = ''; $txtContact.Text = ''
    Check 'PFX mode: storing needs a password, installing a stored one' ((@(Get-MissingInput 'Setup' $true $false $false) -join ',') -eq 'vPfxPw' -and
        (@(Get-MissingInput 'Renew' $true $false $false) -join ',') -eq 'vPfxPwStep' -and -not @(Get-MissingInput 'Renew' $true $false $true).Count)
    $txtPfxPw.Text = 'x'
    Check 'PFX mode: a typed password has to be stored first' ((@(Get-MissingInput 'Renew' $true $false $true) -join ',') -eq 'vPfxPwStep')
    $txtPfxPw.Text = ''; $txtDrop.Text = 'pfx'
    Check 'PFX mode: a relative drop folder is refused' ((@(Get-MissingInput 'Task' $true $false $true) -join ',') -eq 'vDrop')
    $txtDrop.Text = ''

    # Child processes run without a window of their own; their command lines are written down.
    $script:started = @()
    function Start-Process { param($FilePath, $ArgumentList, $WindowStyle, [switch]$PassThru, $RedirectStandardOutput, $RedirectStandardError)
        $script:started += "$ArgumentList"
        Microsoft.PowerShell.Management\Start-Process $FilePath -ArgumentList $ArgumentList -NoNewWindow -PassThru -RedirectStandardOutput $RedirectStandardOutput -RedirectStandardError $RedirectStandardError }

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

    # a long action ends with a message that says how it went, in the window and not in a console
    . ([scriptblock]::Create($ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Start-Engine' }, $false).Extent.Text))
    function Show-RunResult($Title, $Ok, $Text) { $script:shown += "$Title|$Ok|$Text" }
    foreach ($n in 0, 3) {
        [IO.File]::WriteAllText($EnginePath, "param([switch]`$Renew, [switch]`$NonInteractive, `$ConfigPath) `"interactive=`$(-not `$NonInteractive)`"; exit $n")
        $script:lines = @(); $script:shown = @(); $script:Cap = @{ Proc = $null }
        Start-Engine @('-Renew') 'done' 'Renewal'
        [void]$script:Cap.Proc.WaitForExit(30000); Drain-Capture; Drain-Capture
        Check "long action, exit code ${n}: one message with the result ($($script:shown))" (($script:shown -join ';') -eq $(if ($n) { 'Renewal|False|mbRunFailed' } else { 'Renewal|True|done' }) -and $script:lines -contains 'interactive=False')
    }

    # PFX: password, plan, confirmation
    function Update-PasswordState { $script:state++ }
    function Start-Engine($engineArgs) { $script:installed += "$engineArgs" }
    function Confirm-PfxPlan($Text) { $script:asked += $Text; $script:yes }
    function Wait-Capture { [void]$script:Cap.Proc.WaitForExit(30000); Drain-Capture }
    [IO.File]::WriteAllText($EnginePath, 'param([switch]$SetPfxPassword, [switch]$NonInteractive, $ConfigPath) $s = ConvertTo-SecureString $env:ACME_PFX_PASSWORD; "length $($s.Length)"')
    $script:lines = @(); $script:started = @(); $script:state = 0; $script:Cap = @{ Proc = $null }
    $txtPfxPw = New-Object System.Windows.Forms.TextBox; $txtPfxPw.Text = 'geheim-77'
    Save-PfxPassword
    $handed = $env:ACME_PFX_PASSWORD
    Wait-Capture
    Check 'the password reaches the engine' ($script:lines -contains 'length 9' -and $script:lines -contains 'logPwDone')
    Check 'the password is neither on the command line nor in the log nor left in the environment' (
        $script:started.Count -eq 1 -and "$($script:started) $($script:lines)" -notmatch 'geheim' -and -not $handed)
    Check 'after storing: box empty, state refreshed' ($txtPfxPw.Text -eq '' -and $script:state -eq 1)

    $json = '{"Subject":"CN=mail.contoso.example","Servers":["EX01"],"Services":"IIS,SMTP","DefaultSmtp":"kept","UpdateConnectors":true,"RemoveOld":true,"Old":["EX01 OLD1"],"OldError":"","File":"C:\\pfx\\a b.pfx","NotAfter":"2031-02-03","Deployed":false}'
    foreach ($case in @(@($false, 0), @($true, 1))) {
        [IO.File]::WriteAllText($EnginePath, "param([switch]`$ImportPfx, [switch]`$PlanOnly, [switch]`$NonInteractive, `$PfxPath, `$ConfigPath) Write-Host 'checking'; Write-Host 'PLAN:$json'")
        $script:lines = @(); $script:asked = @(); $script:installed = @(); $script:yes = $case[0]
        Start-PfxImport; Wait-Capture
        Check "plan answered with $(if ($case[0]) { 'Yes' } else { 'No' }): $($case[1]) installation(s)" ($script:asked.Count -eq 1 -and $script:installed.Count -eq $case[1])
    }
    Check 'the plan names certificate, server and what is removed' ($script:asked[0] -match 'pSmtpKept' -and $script:asked[0] -match 'EX01 OLD1')
    Check 'exactly the checked file is installed' ($script:installed[0] -eq '-ImportPfx -PfxPath "C:\pfx\a b.pfx"')
    Check 'the raw plan stays out of the log' (-not @($script:lines -match 'PLAN:').Count -and $script:lines -contains 'checking')
    $script:asked = @(); $script:installed = @(); Complete-PfxPlan ('PLAN:' + $json.Replace('"Deployed":false', '"Deployed":true'))
    Check 'already presented by all servers: no question, no installation' (-not $script:asked.Count -and -not $script:installed.Count)
    [IO.File]::WriteAllText($EnginePath, 'param([switch]$ImportPfx, [switch]$PlanOnly, [switch]$NonInteractive, $ConfigPath) exit 1')
    Start-PfxImport; Wait-Capture
    Check 'the check fails: no question, no installation' (-not $script:asked.Count -and -not $script:installed.Count)
    Remove-Item function:Start-Process
    Remove-Item $EnginePath; $EnginePath = $engine

    # low screen: the window fits and the log stays in view
    $confirm = $ast.Find({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Confirm-PfxPlan' }, $false).Extent.Text
    Check 'No is the default of the confirmation' ($confirm -match "'Button2'")
    # Windows caps a window at the height of the real screen, so 5000 can still be too low.
    foreach ($h in 600, 5000) {
        $env:ACMEGUI_HEIGHT = $h
        $layout = (& powershell.exe -NoProfile -STA -ExecutionPolicy Bypass -File $Setup -SelfTest -ConfigPath "$ConfigPath.none" -EnginePath $engine 2>&1 | Out-String)
        $m = [regex]::Match($layout, 'Layout: height=(\d+) log=(\d+) of (\d+) scroll=(\w+) needed=(\d+)')
        $okay = $m.Success -and [int]$m.Groups[1].Value -le $h -and [int]$m.Groups[2].Value -le [int]$m.Groups[3].Value -and $m.Groups[4].Value -eq "$([int]$m.Groups[1].Value -lt [int]$m.Groups[5].Value)" -and ($h -ne 600 -or $m.Groups[4].Value -eq 'True')
        Check "screen height ${h}: window fits, log in view, scrolling only when needed ($($m.Value))" $okay
    }
    $env:ACMEGUI_HEIGHT = $null
} finally { Remove-Item $ConfigPath -Force -ErrorAction SilentlyContinue }

Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
