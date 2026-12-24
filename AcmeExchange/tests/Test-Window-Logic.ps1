<#
.SYNOPSIS
    Tests what the window makes of configurations, events and errors: taking over older configurations,
    overview, failure page, texts in both languages, and that every page can be built.

.PARAMETER Window
    Other AcmeExchange.ps1, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Window)
. (Join-Path $PSScriptRoot 'Window.Helpers.ps1')
function Json($o) { $o | ConvertTo-Json -Depth 6 | ConvertFrom-Json }
try {
    # --- a configuration of an older version
    Restart-Window (New-OldConfig); Import-Config (Read-ConfigFile $ConfigPath)
    $c = Json (ConvertTo-Config (Read-ConfigFile $ConfigPath))
    Check 'old configuration: names, servers, recipient, time are taken over' ((@($c.Acme.Domains) -join ',') -eq 'mail.contoso.com,autodiscover.contoso.com' -and (@($c.Exchange.Servers) -join ',') -eq 'EX01,EX02' -and $c.Notify.To -eq 'ops@contoso.com' -and $c.Task.Time -eq '04:15')
    Check 'old configuration: provider Azure, no PFX' ($c.Acme.DnsProvider -eq 'Azure' -and $c.Pfx.Enabled -eq $false -and $S.Mode -eq 'acme')
    Check 'old configuration: switches that are off stay off' (-not $c.Exchange.UpdateConnectors -and -not $c.Exchange.RemoveOldCertificate -and -not $c.Notify.SendSuccessMail -and $c.Notify.UseSsl)
    Check 'what the window does not show stays' ($c.Exchange.Services -eq 'IIS,SMTP,IMAP' -and $c.Exchange.PrivateKeyExportable -eq $false -and $c.Acme.KeyLength -eq '4096' -and $c.Azure.AppId -eq 'app' -and $c.Azure.AuthCertWarnDays -eq 30 -and $c.Paths.BackupKeep -eq 9 -and $c.Task.Name -eq 'My task' -and $c.Own.Note -eq 1)
    $before = [IO.File]::ReadAllText($ConfigPath)
    Initialize-Window; Wait-Engine
    Check "an existing configuration opens the overview and is not changed ($($S.View) $($S.Fail.Message))" ($S.View -eq 'overview' -and [IO.File]::ReadAllText($ConfigPath) -eq $before)
    Restart-Window (New-OldConfig @{ Pfx = @{ Enabled = $true; DropFolder = 'D:\pfx'; PasswordFile = 'D:\pw.dat'; Subject = 'CN=Müller' } }); Import-Config (Read-ConfigFile $ConfigPath)
    Save-Draft; Complete-Draft; $c = Get-Live
    Check 'PFX configuration: folder, password file and filter stay' ($S.Mode -eq 'pfx' -and $c.Pfx.DropFolder -eq 'D:\pfx' -and $c.Pfx.PasswordFile -eq 'D:\pw.dat' -and $c.Pfx.Subject -eq 'CN=Müller')
    Restart-Window; [IO.File]::WriteAllText($ConfigPath, '{ broken'); Initialize-Window
    Check 'unreadable configuration: error page, file untouched' ($S.View -eq 'fail' -and (Get-PageText) -match 'config\.json' -or $Ui['detailBox'].Text -match 'config\.json')
    Close-Program
    Check 'unreadable configuration: still untouched after closing' ([IO.File]::ReadAllText($ConfigPath) -eq '{ broken')

    Restart-Window; $script:Win.Content = $null; $script:Ui = @{}
    $err = try { $script:Win.RaiseEvent((New-Object Windows.RoutedEventArgs ([Windows.FrameworkElement]::LoadedEvent))); $script:Win.Dispatcher.Invoke([action]{ }, 'ApplicationIdle'); '' } catch { $_.Exception.Message }
    Check "the window fills itself as soon as it is there $err" (-not $err -and $script:Win.Content -and $S.View -eq 'source')

    # --- sign-in in an abandoned assistant
    Restart-Window (New-OldConfig); Import-Config (Read-ConfigFile $ConfigPath); Save-Draft
    $d = Read-ConfigFile (Get-DraftPath); $d.Azure.AuthCertThumbprint = 'AUTH9'; $d.Acme.Domains = @('other.contoso.com'); Write-ConfigFile $d (Get-DraftPath)
    Sync-AzureLogin
    Check 'new key of the same app: also in the configuration in use, nothing else' ((Get-Live).Azure.AuthCertThumbprint -eq 'AUTH9' -and (Get-Live).Acme.Domains[0] -eq 'mail.contoso.com')
    $d.Azure.AppObjectId = 'other'; $d.Azure.AuthCertThumbprint = 'AUTH8'; Write-ConfigFile $d (Get-DraftPath); Sync-AzureLogin
    Check 'key of another app: the configuration in use stays' ((Get-Live).Azure.AuthCertThumbprint -eq 'AUTH9')
    $S.Names = @(@{ Name = 'mail.contoso.com'; On = $true }, @{ Name = 'mail.fabrikam.com'; On = $true })
    Check 'access does not cover a second domain' ((Get-AzureAccess).State -eq 'zone' -and (Get-AzureAccess).Name -eq 'mail.fabrikam.com')
    $d.Azure.DnsZoneIds = @('/x/contoso.example'); Write-ConfigFile $d (Get-DraftPath)
    $S.Names = @(@{ Name = 'mail.contoso.example'; On = $true }); $own = (Get-AzureAccess).State
    $S.Names = @(@{ Name = 'mail.notcontoso.example'; On = $true })
    Check "a similar domain is not covered either ($own)" ($own -eq 'ok' -and (Get-AzureAccess).State -eq 'zone')

    # --- what Exchange says together with an existing selection
    Restart-Window (New-OldConfig @{ Exchange = @{ Servers = @('ex01.contoso.local') } }); Import-Config (Read-ConfigFile $ConfigPath)
    Merge-Discovery (Json @{ type = 'discover'; servers = @(@{ server = 'EX01'; local = $true; online = $true }, @{ server = 'EX02'; local = $false; online = $true }); names = @(@{ name = 'new.contoso.com'; uses = @('mail') }); certs = @(); zone = 'contoso.com'; provider = 'Cloudflare' })
    Check 'existing selection stays: new server and new name are offered, not ticked' (@($S.Servers | Where-Object { $_.On }).Count -eq 1 -and @($S.Servers).Count -eq 2 -and -not @($S.Names | Where-Object { $_.Name -eq 'new.contoso.com' })[0].On)

    # --- overview
    $good = @{ type = 'status'; mode = 'acme'; subject = 'mail.contoso.com'; staging = $false; warn = 14; servers = @(@{ server = 'EX01'; https = $true; smtp = $true; days = 60; same = $true }, @{ server = 'EX02'; https = $true; smtp = $true; days = 60; same = $true })
        task = @{ state = 'ok'; mode = 'acme'; path = 'x'; last = '2026-12-24T03:00'; next = '2026-12-25T03:00'; result = 0 }; renewAfter = '2027-02-01'; azure = '2029-01-01' }
    $cases = @(
        @('all good', { }, 'ok', '', ''),
        @('certificate expired', { $o.servers[1].days = -1 }, 'fail', 'EX02', ''),
        @('no answer on HTTPS', { $o.servers[1].https = $false; $o.servers[1].days = -1 }, 'fail', 'EX02', ''),
        @('expires within the warning days', { $o.servers[0].days = 14 }, 'warn', 'EX01', ''),
        @('another certificate on one server', { $o.servers[1].same = $false }, 'warn', 'EX02', ''),
        @('one server cannot be read', { $o.servers[1] | Add-Member problem 'RPC'; $o.servers[1].https = $false; $o.servers[1].days = -1 }, 'fail', 'EX02', 'refresh'),
        @('a server with the previous certificate', { $o | Add-Member issued 'B'; $o.servers[0] | Add-Member thumb 'B'; $o.servers[1] | Add-Member thumb 'A' }, 'warn', 'EX02', 'repair'),
        @('due yesterday', { $o.renewAfter = (Get-Date).AddDays(-1).ToString('yyyy-MM-dd') }, 'ok', '', ''),
        @('due for three days and not renewed', { $o.renewAfter = (Get-Date).AddDays(-3).ToString('yyyy-MM-dd') }, 'warn', 'Erneuerung überfällig', 'force'),
        @('no order, 30 days left', { $o.PSObject.Properties.Remove('renewAfter'); $o.servers[0].days = 30 }, 'warn', 'Keine Erneuerung vorgemerkt', 'wizard'),
        @('no order, 31 days left', { $o.PSObject.Properties.Remove('renewAfter'); foreach ($x in $o.servers) { $x.days = 31 } }, 'ok', '', ''),
        @('PFX without an order, 30 days left', { $o.PSObject.Properties.Remove('renewAfter'); $o.PSObject.Properties.Remove('azure'); $o.mode = 'pfx'; $o.task.mode = 'pfx'; $o.servers[0].days = 30 }, 'ok', '', ''),
        @('old limit of 60 days, 28 left', { $o.warn = 60; $o.servers[0].days = 28 }, 'ok', '', ''),
        @('no task', { $o.task = [pscustomobject]@{ state = 'none' } }, 'warn', 'Automatische Erneuerung', 'task'),
        @('script of the task missing', { $o.task = [pscustomobject]@{ state = 'missing'; path = 'D:\x\y.ps1' } }, 'fail', 'Automatische Erneuerung', 'task'),
        @('task from an old folder', { $o.task = [pscustomobject]@{ state = 'other'; path = 'D:\x\y.ps1' } }, 'warn', 'Automatische Erneuerung', 'task'),
        @('task disabled', { $o.task = [pscustomobject]@{ state = 'off'; path = 'x' } }, 'warn', 'Automatische Erneuerung', 'task'),
        @('task for the other source', { $o.task.mode = 'pfx' }, 'warn', 'Automatische Erneuerung', 'task'),
        @('last run failed', { $o.task.result = 1 }, 'warn', 'Automatische Erneuerung', 'log'),
        @('task has never run', { $o.task.last = ''; $o.task.result = 267011 }, 'ok', '', ''),
        @('no recipient', { $S.To = '' }, 'warn', 'Warnmails', 'settings'),
        @('Azure access gone', { $o.azure = '' }, 'fail', 'Zugang zu Azure DNS', 'login'),
        @('Azure access ends soon', { $o.azure = (Get-Date).AddDays(30).ToString('yyyy-MM-dd') }, 'warn', 'Zugang zu Azure DNS', 'login'),
        @('one name missing', { $o | Add-Member missing @([pscustomobject]@{ name = 'smtp.contoso.com'; uses = @('smtp'); servers = @('EX01') }) }, 'warn', 'Im Zertifikat fehlt smtp.contoso.com', 'wizard'),
        @('six names missing', { $o | Add-Member missing @(1..6 | ForEach-Object { [pscustomobject]@{ name = "n$_.contoso.com"; uses = @('mail', 'smtp'); servers = @('EX01') } }) }, 'warn', 'Im Zertifikat fehlen Namen', 'wizard'),
        @('PFX with a name missing', { $o.PSObject.Properties.Remove('renewAfter'); $o.PSObject.Properties.Remove('azure'); $o.mode = 'pfx'; $o.task.mode = 'pfx'; $o | Add-Member missing @([pscustomobject]@{ name = 'smtp.contoso.com'; uses = @('smtp'); servers = @('EX01') }) }, 'warn', 'Im Zertifikat fehlt smtp', 'settings'),
        @('two win-acme tasks on one server', { $o | Add-Member others @([pscustomobject]@{ server = 'EX02'; task = 'a' }, [pscustomobject]@{ server = 'EX02'; task = 'b' }) }, 'warn', 'win-acme ist auf EX02', 'refresh'),
        @('nothing missing, no other task', { $o | Add-Member missing @(); $o | Add-Member others @() }, 'ok', '', ''),
        @('test server configured', { $o.staging = $true }, 'warn', '', 'wizard'))
    foreach ($case in $cases) {
        Restart-Window; $S.To = 'a@contoso.com'; $o = Json $good
        . $case[1]
        $v = Get-Overview $o; $bad = @(@($v.Servers) + @($v.Rows) | Where-Object { $_.Level -ne 'ok' })
        Check "overview, $($case[0]): $($case[2])" ($v.Level -eq $case[2] -and $bad.Count -eq [int]($case[2] -ne 'ok') -and ($case[2] -eq 'ok' -or ($bad[0].Title -like "$($case[3])*" -and "$($bad[0].Action)" -eq $case[4] -and $bad[0].Text)))
    }

    # --- names left out on purpose
    Restart-Window; $S.Ignore = 'old.contoso.com, mail.contoso.com'
    $S.Names = @(@{ Name = 'mail.contoso.com'; Use = 'mail+smtp'; On = $true }, @{ Name = 'smtp.contoso.com'; Use = 'smtp'; On = $false }, @{ Name = 'legacy.contoso.com'; Use = 'cert'; On = $false }, @{ Name = 'x.contoso.com'; Use = 'autodiscover'; On = $false; Cover = '*.contoso.com' }, @{ Name = 'y.contoso.com'; Use = 'config'; On = $false })
    Update-Ignore; $c = Json (ConvertTo-Config $null)
    Check "only names of Exchange without a tick get no warning ($($S.Ignore))" ($S.Ignore -eq 'old.contoso.com, smtp.contoso.com' -and (@($c.Notify.IgnoreNames) -join ',') -eq 'old.contoso.com,smtp.contoso.com')
    $S.Others = $false; $c = Json (ConvertTo-Config $null); Restart-Window; $before = $S.Others; Import-Config $c
    Check 'both survive in the configuration, an old one warns' ($before -and -not $S.Others -and $S.Ignore -eq 'old.contoso.com, smtp.contoso.com')
    $S.Ignore = 'server.local'
    Check 'settings: a name that can be in no certificate is refused' (@(Get-StepProblem 'settings') -join '' -match 'server\.local')
    $S.View = 'names'; $S.Contact = 'a@contoso.com'; $S.Names = @(1..101 | ForEach-Object { @{ Name = "n$_.contoso.com"; Use = 'mail'; On = $true } }); $a = @(Get-StepProblem 'names'); $S.Names[0].On = $false; $b = @(Get-StepProblem 'names')
    Check 'at most 100 names' ($a.Count -eq 1 -and $a[0] -match '101' -and -not $b.Count)
    Restart-Window; Merge-Discovery (Json @{ servers = @(); certs = @(); zone = ''; provider = ''; names = @(@{ name = 'smtp.contoso.com'; uses = @('smtp') }, @{ name = 'autodiscover.contoso.com'; uses = @('autodiscover') }, @{ name = 'mail.contoso.com'; uses = @('mail', 'smtp') }) })
    $S.View = 'names'; Show-View
    Check 'the main name is one for the clients, every use is shown' ($S.Names[0].Name -eq 'mail.contoso.com' -and (Get-PageText) -match 'Smartphones; Mailverkehr')

    # --- every value of the settings page comes back with Cancel
    $lost = foreach ($m in 'acme', 'pfx') { foreach ($adv in $true, $false) {
            Restart-Window; $S.Mode = $m; $S.Configured = $true; $S.Status = Json $good; $S.View = 'overview'; Open-Settings -Advanced:$adv; Show-View
            $tags = @(Get-ElementList $Win.Content | Where-Object { $_ -is [Windows.Controls.TextBox] -or $_ -is [Windows.Controls.CheckBox] } | ForEach-Object { "$($_.Tag)" } | Where-Object { $_ })
            if ($tags.Count -lt 10) { "only $($tags.Count) inputs" }; $tags | Where-Object { $script:SettingKeys -notcontains $_ } } }
    Check "settings: Cancel and the question about unsaved values know every input ($lost)" (-not @($lost).Count)

    # --- test mail: only for these recipients and this mail server
    Restart-Window; $S.To = 'b@contoso.com, a@contoso.com, B@contoso.com'; $S.SmtpServer = 'relay'
    Check 'recipients: every one once' ((@(Split-List $S.To) -join ',') -eq 'b@contoso.com,a@contoso.com' -and @((ConvertTo-Config $null).Notify.To).Count -eq 2)
    $S.MailTested = '2026-12-24'; $S.MailTestedFor = Get-MailKey; $o = Json $good
    $seen = foreach ($c in { }, { $S.To = 'a@contoso.com, b@contoso.com' }, { $S.To = 'a@contoso.com' }, { $S.To = 'a@contoso.com, b@contoso.com'; $S.SmtpServer = 'other' }, { $S.SmtpServer = 'relay'; $S.Port = '587' }) { . $c; [bool]@((Get-Overview $o).Rows | Where-Object { $_.Text -match 'Test-Mail am' }).Count }
    Check "test mail is only shown for the same recipients and mail server ($seen)" ("$seen" -eq 'True True False False False')
    $S.Port = '25'; $S.To = 'a@contoso.com, b@contoso.com'; $c = Json (ConvertTo-Config $null); Restart-Window; Import-Config $c
    Check 'and survives in the configuration' ($S.MailTestedFor -eq (Get-MailKey) -and $S.MailTested)
    $S.View = 'servers'; $S.Servers = @(@{ Name = 'EX01'; On = $true; Online = $false; Found = $true }); $S.Discovered = $true; Show-View
    Check 'no note for a complete address' ("$($Ui['mailNote'].Visibility)" -eq 'Collapsed')
    (Find-Input 'To').Text = 'ops@intern'
    Check 'recipient without a dot in the domain: allowed, with a note while typing' (-not @(Get-StepProblem 'servers').Count -and "$($Ui['mailNote'].Visibility)" -eq 'Visible' -and $Ui['mailNote'].Text -match 'ops@intern')
    Check 'account address needs a public domain' (-not (Test-Mail 'a@intern' -Public) -and -not (Test-Mail 'a@contoso.local' -Public) -and (Test-Mail 'a@Contoso.com' -Public))
    $orange = @(Get-ElementList $Win.Content | Where-Object { $_ -is [Windows.Controls.TextBlock] -and $_.Text -match 'Starte den Server zuerst' })
    Check 'a server out of reach: orange, with advice' ($orange.Count -eq 1 -and "$($orange[0].Foreground)" -eq '#FFBC4B09')

    # --- check boxes react without a mouse click
    $S.View = 'settings'; $S.Undo = @{}; $S.IIS = $true; Show-View; $page = $Win.Content
    (Find-Input 'IIS').IsChecked = $false; $a = $S.IIS; (Find-Input 'IIS').IsChecked = $true
    Check 'check box: every change counts, not only a click' (-not $a -and $S.IIS)
    $S.View = 'servers'; Show-View; $script:shown = 0; $page = $Win.Content; (Find-Input 'Server:0').IsChecked = $false
    Check 'check box that builds the page again: once, no loop' (-not $S.Servers[0].On -and -not (Find-Input 'Server:0').IsChecked -and -not [object]::ReferenceEquals($page, $Win.Content))

    # --- days before a warning
    Restart-Window (New-OldConfig @{ Notify = @{ To = @('ops@contoso.com'); From = 'x@contoso.com'; WarnDaysBeforeExpiry = 60 } }); Import-Config (Read-ConfigFile $ConfigPath); $S.Configured = $true; $S.Status = Json $good; Open-Settings
    Check "60 days from an older configuration: read, may stay, explained" ($S.WarnDays -eq '60' -and -not @(Get-StepProblem 'settings').Count -and $(Show-View; (Get-PageText) -match 'Mit 60 Tagen kann eine Warnung'))
    $S.WarnDays = '15'; $a = @(Get-StepProblem 'settings').Count; $S.WarnDays = '14'; $b = @(Get-StepProblem 'settings').Count; $S.Mode = 'pfx'; $S.WarnDays = '60'; $S.Undo.WarnDays = '14'; $c = @(Get-StepProblem 'settings').Count
    Check "Let's Encrypt: 14 at most, PFX up to 89 ($a $b $c)" ($a -eq 1 -and $b -eq 0 -and $c -eq 0)
    $S.TaskTime = '4:30'; $null = Test-Setting
    Check 'time always with two digits' ($S.TaskTime -eq '04:30')

    # --- after the move: may the old folder go?
    $S.Status = Json $good; $S.Status.task = [pscustomobject]@{ state = 'other'; path = 'D:\Downloads\Acme\Invoke-AcmeExchangeCert.ps1' }
    $a = Get-MoveNote; $S.Status.task.path = "$Work\home\Invoke-AcmeExchangeCert.ps1"; $b = Get-MoveNote
    Check 'move: the old folder may go, unless the settings are in it' ($a -match 'D:\\Downloads\\Acme wird nicht mehr gebraucht' -and $b -match 'Lass den Ordner')

    # --- closing during a run
    Restart-Window; $S.Servers = @(@{ Name = 'EX01'; On = $true }); New-Run 'setup'; $S.View = 'run'
    $a = Get-CloseQuestion; Set-RunItem 'task' 'ok'; $b = Get-CloseQuestion
    Check 'question at closing: names the missing renewal only while it is missing' ($a -match 'Erneuerung wird dann nicht eingerichtet' -and $b -notmatch 'nicht eingerichtet')
    $closing = { $x = [ComponentModel.CancelEventArgs]::new(); $null = $script:Win.GetType().GetMethod('OnClosing', [Reflection.BindingFlags]'Instance,NonPublic').Invoke($script:Win, @($x)); $x.Cancel }
    $real = ${function:Confirm-Question}; $script:answer = $true
    $script:Job = @{ ReadOnly = $false }; $a = & $closing
    function Confirm-Question { param($Title, $Text) $script:Job = $null; $true }
    $script:Job = @{ ReadOnly = $false }; $b = & $closing
    ${function:Confirm-Question} = $real; $script:Job = $null
    Check "closing: Yes closes; if the run has ended meanwhile, the result stays on the screen ($a $b)" ($a -eq $false -and $b -eq $true)

    # --- summary with a server that cannot be read
    Restart-Window; $S.Servers = @(@{ Name = 'EX01'; On = $true; Online = $true; Found = $true }, @{ Name = 'EX02'; On = $true; Online = $false; Found = $true }); $S.Names = @(@{ Name = 'mail.contoso.com'; On = $true; Use = 'mail' }); $S.Discovered = $true
    $S.Plan = Json @{ Subject = 'CN=mail.contoso.com'; Need = 'first'; Servers = @('EX01', 'EX02'); Install = @('EX01', 'EX02'); Unread = @('EX02'); OldError = 'EX02: RPC'; Old = @(@{ server = 'EX01'; thumb = 'AB12CD34EF567890'; until = '2027-01-14'; issuer = 'CN=R11' }) }
    $S.View = 'plan'; Show-View; $text = Get-PageText
    Check 'summary names the server out of reach and keeps the lines of the others' ($text -match 'EX02 ist nicht erreichbar' -and $text -match 'EX01: gültig bis 14\.01\.2027, Aussteller R11, Fingerabdruck endet auf EF567890' -and $text -match 'EX02: nicht lesbar')
    $S.Connectors = $false; Show-View
    Check 'summary: connectors have their own line, also when they stay' ($text -match 'Connectors umstellen' -and (Get-PageText) -match 'Connectors bleiben, wie sie sind')

    # --- issuer in short
    Check 'issuer in short' ((Get-IssuerName "CN=R11, O=Let's Encrypt, C=US") -eq "Let's Encrypt R11" -and (Get-IssuerName 'CN=CA') -eq 'CA' -and (Get-IssuerName 'x') -eq 'x')

    # --- failure page: every cause has a title and a step, and a way on
    $kinds = [regex]::Matches([IO.File]::ReadAllText((Join-Path $Root 'Invoke-AcmeExchangeCert.ps1')), "return '(server|codeExpired|declined|rights|zone|rateLimit|caa|credentials|validation|pfx\w+|exchange|network|dnsLogin|other)'") | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique
    if (-not $kinds) { $kinds = 'server', 'codeExpired', 'declined', 'rights', 'zone', 'rateLimit', 'caa', 'credentials', 'validation', 'pfxPassword', 'pfxKey', 'pfxDate', 'pfxChain', 'pfxMissing', 'exchange', 'network', 'dnsLogin', 'other' }
    $poor = foreach ($lang in 'de', 'en') { foreach ($k in $kinds | Where-Object { $_ -ne 'server' }) { $S.Lang = $lang; $f = Get-FailureView $k $null; if (-not $f.Title -or $f.Title -match '^e_' -or -not $f.Steps.Count -or ($k -ne 'other' -and $f.Title -eq (T 'e_other_t'))) { "$lang/$k" } } }
    Check "every cause has its own words ($(@($kinds).Count) causes, missing: $poor)" (@($kinds).Count -ge 15 -and -not $poor)
    $S.Lang = 'de'; $S.Servers = @(@{ Name = 'EX01'; On = $true }, @{ Name = 'EX02'; On = $true }); New-Run 'setup'
    foreach ($e in @{ type = 'server'; server = 'EX01'; state = 'ok' }, @{ type = 'server'; server = 'EX02'; state = 'fail'; reason = 'offline'; message = 'x' }) { Update-Run (Json $e) }
    $f = Get-FailureView 'server' $S.Run
    Check 'server failure without a task: no promise of a nightly repetition' ($f.Title -match 'EX02' -and $f.Label -match 'EX02' -and -not $f.Nightly)
    Set-RunItem 'task' 'ok'
    Check 'with a task: the nightly repetition is mentioned' ((Get-FailureView 'server' $S.Run).Nightly)
    $S.Mode = 'pfx'; $S.PfxFile = 'D:\elsewhere\a.pfx'
    Check 'PFX outside of the watched folder: no promise' (-not (Get-FailureView 'server' $S.Run).Nightly)
    Check 'nothing was changed: said about a run only' (-not (Get-FailureView 'other' $null).Sub -and -not (Get-FailureView 'exchange' $null).Sub)
    New-Run 'rehearse'; Check 'rehearsal failed: this run changed nothing' ((Get-FailureView 'network' $S.Run).Sub -eq (T 'unchanged') -and (T 'unchanged') -match 'diesem Lauf')
    $S.Servers = @(@{ Name = 'EX01'; On = $true }); New-Run 'setup'; Set-RunItem 'srv:EX01' 'fail' 'e_error'
    Check 'a server failed halfway: no claim that nothing was changed' ((Get-FailureView 'network' $S.Run).Sub -ne (T 'unchanged'))
    New-Run 'setup'; Set-RunItem 'srv:EX01' 'ok'
    Check 'something already changed: the page does not say nothing was changed' ((Get-FailureView 'network' $S.Run).Sub -ne (T 'unchanged'))

    # --- texts
    $bad = @(foreach ($k in $script:TextTable.Keys) { $t = @($script:TextTable[$k]); $p = @($t | ForEach-Object { (@([regex]::Matches($_, '\{\d\}') | ForEach-Object { $_.Value } | Sort-Object -Unique) -join '') }); if ($t.Count -ne 2 -or -not $t[0] -or -not $t[1] -or $p[0] -ne $p[1]) { $k } })
    Check "$($script:TextTable.Count) texts: both languages, same placeholders $bad" ($script:TextTable.Count -gt 100 -and -not $bad.Count)
    $code = [IO.File]::ReadAllText($Window)
    $keys = @([regex]::Matches($code, "\bT '(\w+)'") | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
    $missing = @($keys | Where-Object { -not $script:TextTable.ContainsKey($_) })
    Check "$($keys.Count) texts used in the code exist $missing" ($keys.Count -gt 80 -and -not $missing.Count)
    $unused = @($script:TextTable.Keys | Where-Object { $_ -notmatch '^(e|r|s|i|p|use|u|n)_' -and $code -notmatch "'$_'" })
    Check "no text without use: $unused" (-not $unused.Count)

    # --- every page in both languages, with everything it can show
    foreach ($lang in 'de', 'en') {
        Restart-Window; $S.Lang = $lang; $S.Servers = @(@{ Name = 'EX01'; On = $true; Local = $true; Online = $true }); $S.Names = @(@{ Name = 'mail.<x>&"''.example'; Use = 'mail'; On = $true })
        New-Run 'setup'; $S.Fail = @{ Kind = 'other'; Message = '<&>' }; $S.FailFrom = 'run'; $S.Status = Json $good
        $err = foreach ($p in 'source', 'discover', 'check', 'load', 'names', 'dns', 'file', 'servers', 'plan', 'run', 'done', 'fail', 'overview', 'settings') { $S.View = $p; try { Show-View; if ((Get-PageText) -match '(^| )[eorsiv]_\w+') { "$p shows a key" } } catch { "$p $($_.Exception.Message)" } }
        Check "14 pages in '$lang', also with special characters $err" (-not $err)
    }
} finally { Complete-WindowTest }
Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
