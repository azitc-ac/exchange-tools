# Shared by the tests of the window: loads AcmeExchange.ps1 without opening it, with a copy of the engine
# that has stand-ins (Engine.Stubs.ps1), everything in one temporary folder. Dot-source it.
$ErrorActionPreference = 'Stop'
$script:Root = Split-Path $PSScriptRoot -Parent
. (Join-Path $PSScriptRoot 'Engine.Stubs.ps1')
$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$script:Work = Join-Path ([IO.Path]::GetTempPath()) "acme-window-$([guid]::NewGuid())"
$null = New-Item -ItemType Directory "$script:Work\Programs", "$script:Work\home", "$script:Work\temp" -Force
$script:realTemp = $env:TEMP; $env:TEMP = "$script:Work\temp"     # the output files of the engine, apart from other tests
$script:realProgramFiles = $env:ProgramFiles
$testEngine = New-TestEngine -Engine (Join-Path $script:Root 'Invoke-AcmeExchangeCert.ps1') -Folder $script:Work
$env:ProgramFiles = "$script:Work\Programs"
if (-not $Window) { $Window = Join-Path $script:Root 'AcmeExchange.ps1' }
. $Window -SelfTest -ConfigPath "$script:Work\home\config.json" -EnginePath $testEngine
if ($script:InstallDir -ne "$script:Work\Programs\AcmeExchange" -or $ConfigPath -notlike "$script:Work*") { throw 'The test must not write to the real folders.' }

$script:asked = @(); $script:answer = $true; $script:access = $true
function Confirm-Question { param($Title, $Text) $script:asked += $Title; $script:question = $Text; $script:answer }
function Get-AccessCertificate { param($Thumbprint) if ($script:access) { [pscustomobject]@{ NotAfter = (Get-Date).AddYears(3) } } }
function Open-Log { }
$script:choice = 'stay'; $script:closed = $false; $script:question = ''
function Read-SaveChoice { $script:asked += 'save'; $script:choice }
function Close-Window { $script:closed = $true }
function Restart-Window {
    # A fresh window with an empty folder, or with the given configuration.
    param($Config, [hashtable]$Lab = @{})
    Get-ChildItem "$script:Work\home" -Force | Remove-Item -Recurse -Force
    Reset-Lab $Lab; New-State; $script:S.Lang = 'de'; $script:S.Home = "$script:Work\home"; $script:asked = @(); $script:answer = $true; $script:closed = $false
    if ($Config) { [IO.File]::WriteAllText($ConfigPath, ($Config | ConvertTo-Json -Depth 6)) }
}
function Wait-Engine {
    # Lets the timer of the window work until the engine is done, or until $Until is true.
    param([scriptblock]$Until = { -not $script:Job }, [int]$Seconds = 60)
    $end = (Get-Date).AddSeconds($Seconds)
    while (-not (& $Until)) {
        if ((Get-Date) -gt $end) { throw "The engine did not finish: $($script:DetailLines -join ' / ')" }
        $script:Win.Dispatcher.Invoke([action]{ }, 'ApplicationIdle'); Start-Sleep -Milliseconds 50
    }
}
function Click {
    # Presses the button of the page itself: a button that is missing or grey is an error.
    param([string]$Tag, [switch]$NoWait)
    $b = @(Get-ElementList $script:Win.Content | Where-Object { $_ -is [Windows.Controls.Button] -and "$($_.Tag)" -eq $Tag })[0]
    if (-not $b) { throw "No button '$Tag' on page '$($script:S.View)'. $($script:S.Fail.Message) $($script:S.Problems) $($script:DetailLines | Select-Object -Last 6)" }
    if (-not $b.IsEnabled) { throw "Button '$Tag' is grey on page '$($script:S.View)'." }
    $b.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.Controls.Primitives.ButtonBase]::ClickEvent)))
    if (-not $NoWait) { Wait-Engine }
}
function Find-Input {
    param([string]$Tag)
    $e = @(Get-ElementList $script:Win.Content | Where-Object { $_ -is [Windows.FrameworkElement] -and "$($_.Tag)" -eq $Tag })[0]
    if (-not $e) { throw "No input '$Tag' on page '$($script:S.View)'." }
    $e
}
function Get-PageText { (@(Get-ElementList $script:Win.Content | ForEach-Object { if ($_ -is [Windows.Controls.TextBlock]) { $_.Text } elseif ($_ -is [Windows.Controls.ContentControl] -and $_.Content -is [string]) { $_.Content } }) -join ' | ') }
function Get-Live { [IO.File]::ReadAllText($ConfigPath) | ConvertFrom-Json }
function New-OldConfig {
    # As version 1.0 wrote it: no provider, no PFX part, settings the window does not show.
    param([hashtable]$Change = @{})
    $c = @{ Version = 1; Acme = @{ Server = 'LE_PROD'; Domains = @('mail.contoso.com', 'autodiscover.contoso.com'); Contact = 'a@contoso.com'; KeyLength = '4096' }
        Azure = @{ SubscriptionId = 'sub'; AppId = 'app'; AppObjectId = 'obj'; AppDisplayName = 'ACME-DNS'; AuthCertThumbprint = 'AUTH0'; AuthCertWarnDays = 30; DnsZoneIds = @('/x/contoso.com') }
        Exchange = @{ Servers = @('EX01', 'EX02'); Services = 'IIS,SMTP,IMAP'; UpdateConnectors = $false; RemoveOldCertificate = $false; PrivateKeyExportable = $false }
        Notify = @{ To = @('ops@contoso.com'); From = 'x@contoso.com'; SmtpServer = 'relay'; Port = 587; UseSsl = $true; WarnDaysBeforeExpiry = 21; SendSuccessMail = $false }
        Paths = @{ Home = "$script:Work\home"; BackupKeep = 9 }; Task = @{ Name = 'My task'; Time = '04:15' }; Own = @{ Note = 1 } }
    foreach ($k in $Change.Keys) { $c[$k] = $Change[$k] }
    $c
}
function Complete-WindowTest {
    $env:TEMP = $script:realTemp; $env:ProgramFiles = $script:realProgramFiles; $env:ACMETEST_DIR = $null
    if ($script:Job -and $script:Job.Proc -and -not $script:Job.Proc.HasExited) { $script:Job.Proc.Kill() }
    Remove-Item $script:Work -Recurse -Force -ErrorAction SilentlyContinue
}
