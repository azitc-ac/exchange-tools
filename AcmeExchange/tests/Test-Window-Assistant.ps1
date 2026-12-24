<#
.SYNOPSIS
    Goes through the assistant with its own buttons: Let's Encrypt with Azure and with another provider,
    and a PFX file. Then settings, renewal and failures.

.DESCRIPTION
    The real page is built and its buttons are pressed, only the window is not shown. The engine runs in its
    own process with stand-ins for Exchange, Azure and Let's Encrypt.

.PARAMETER Window
    Other AcmeExchange.ps1, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Window)
. (Join-Path $PSScriptRoot 'Window.Helpers.ps1')
try {
    # --- Let's Encrypt with Azure, start to finish
    Restart-Window; $script:access = $false; Initialize-Window
    Check 'without a configuration: the assistant' ($S.View -eq 'source' -and -not $S.Configured)
    Click 'next'
    Check 'servers and names come from Exchange' ($S.View -eq 'names' -and (@($S.Names | ForEach-Object { "$($_.Name)=$($_.On)" }) -join ' ') -eq 'mail.contoso.com=True autodiscover.contoso.com=True legacy.contoso.com=False' -and @($S.Servers | Where-Object { $_.On }).Count -eq 2)
    Click 'next'
    Check 'without a mail address the page stays and says why' ($S.View -eq 'names' -and (Get-PageText) -match 'gültige E-Mail-Adresse')
    (Find-Input 'Contact').Text = 'admin@contoso.com'; (Find-Input 'Extra').Text = 'owa.contoso.com, server.local'
    Click 'next'
    Check 'an internal name is refused, the good one is in the list' ($S.View -eq 'names' -and (Get-PageText) -match 'server\.local ist kein Name' -and $S.Names[-1].Name -eq 'owa.contoso.com')
    (Find-Input 'Extra').Text = ''; Click 'next'
    Check 'DNS: provider recognised, sign-in missing, no way on' ($S.View -eq 'dns' -and $S.Provider -eq 'Azure' -and -not @(Get-ElementList $Win.Content | Where-Object { $_ -is [Windows.Controls.Button] -and $_.Tag -eq 'next' })[0].IsEnabled)
    Click 'login' -NoWait
    Wait-Engine { $S.Login.State -eq 'code' }
    Check 'the code is on the page' ((Get-PageText) -match 'ABCD12345')
    $proc = $Job.Proc; Click 'stoplogin'
    Check 'sign-in stopped: process gone, nothing created' ($proc.HasExited -and $S.Login.State -eq 'none' -and $S.View -eq 'dns' -and -not (Test-Path $ConfigPath))
    Set-Content "$Work\signedin" ''; $script:access = $true
    Click 'login'
    Check "signed in ($($S.View) $($S.Fail.Message))" ($S.View -eq 'dns' -and (Get-AzureAccess).State -eq 'ok' -and (Get-PageText) -match 'eingerichtet')
    Click 'next'
    (Find-Input 'To').Text = 'kein-at'; Click 'next'
    Check 'a wrong recipient is named' ($S.View -eq 'servers' -and (Get-PageText) -match 'kein-at')
    (Find-Input 'To').Text = 'ops@contoso.com'; Click 'testmail'
    Check 'test mail: handed over, with the time' ($S.Mail.State -eq 'ok' -and $S.Mail.Text -match '\d\d:\d\d' -and @(Get-Calls | Where-Object { $_ -eq 'MAIL ops@contoso.com from acme@contoso.com' }).Count -eq 1)
    Set-Lab @{ mail = $false }; Click 'testmail'
    Check 'test mail refused: reason with umlauts' ($S.Mail.State -eq 'fail' -and (Get-PageText) -match 'Relay nicht erlaubt für diese Domäne')
    (Find-Input 'To').Text = ''; $script:answer = $false; Click 'next'
    Check 'no recipient: question, No stays on the page' ($S.View -eq 'servers' -and $script:asked.Count -eq 1)
    $script:answer = $true; (Find-Input 'To').Text = 'ops@contoso.com'; Click 'next'
    Check 'summary: names, servers, old certificates per server' ($S.View -eq 'plan' -and (Get-PageText) -match 'owa\.contoso\.com' -and (Get-PageText) -match 'EX02: gültig bis')
    Check 'up to here the configuration in use does not exist' (-not (Test-Path $ConfigPath) -and (Test-Path (Get-DraftPath)))
    $null = Get-Calls -Clear; Click 'rehearse'
    $c = (Get-Calls) -join '|'
    Check 'rehearsal: test certificate, nothing installed, still no configuration' ($S.View -eq 'done' -and $c -match 'staging=True' -and $c -notmatch 'INSTALL|TASK' -and -not (Test-Path $ConfigPath))
    Click 'plan'; $null = Get-Calls -Clear; Click 'go'
    $c = Get-Calls
    Check "set up: certificate, both servers, task, then the overview ($($S.View) $($S.Fail.Message))" ($S.View -eq 'overview' -and (@($c | Where-Object { $_ -match '^(INSTALL|TASK)' } | ForEach-Object { ($_ -split ' ')[0..1] -join ' ' }) -join ',') -match '^INSTALL EX01,INSTALL EX02,TASK' -and (Test-Path $ConfigPath) -and -not (Test-Path (Get-DraftPath)))
    Check 'the overview is green' ((Get-Overview $S.Status).Level -eq 'ok' -and (Get-PageText) -match 'Alles in Ordnung')
    $live = Get-Live
    Check 'stored: names, servers, access, language' ((@($live.Acme.Domains) -join ',') -eq 'mail.contoso.com,autodiscover.contoso.com,owa.contoso.com' -and (@($live.Exchange.Servers) -join ',') -eq 'EX01,EX02' -and $live.Azure.AppId -eq 'app' -and $live.Acme.Server -eq 'LE_PROD' -and $live.Ui.Language -eq 'de')

    # --- settings and assistant on a running installation
    $before = [IO.File]::ReadAllText($ConfigPath)
    Click 'settings'; (Find-Input 'TaskTime').Text = '25:00'; Click 'setsave'
    Check 'settings: a wrong time is not stored' ($S.View -eq 'settings' -and [IO.File]::ReadAllText($ConfigPath) -eq $before)
    Click 'setcancel'
    Check 'cancel brings the old value back' ($S.View -eq 'overview' -and $S.TaskTime -eq '03:00')
    $null = Get-Calls -Clear; Click 'settings'; (Find-Input 'WarnDays').Text = '12'; Click 'setsave'
    Check 'other setting: stored, the task stays' ((Get-Live).Notify.WarnDaysBeforeExpiry -eq 12 -and -not @(Get-Calls | Where-Object { $_ -like 'TASK*' }).Count)
    Click 'settings'; (Find-Input 'TaskTime').Text = '05:30'; Click 'setsave'
    Check 'other time: the task is created again' ((Get-Live).Task.Time -eq '05:30' -and @(Get-Calls | Where-Object { $_ -like 'TASK*' }).Count -eq 1)
    Click 'lang'
    Check 'language: page in English, choice stored' ((Get-PageText) -match 'Everything is fine' -and (Get-Live).Ui.Language -eq 'en')
    Click 'lang'; $before = [IO.File]::ReadAllText($ConfigPath)
    Click 'settings'; Click 'wizard'; Click 'next'
    Check 'nothing changed in the settings: no question' ($S.View -eq 'names' -and $script:asked -notcontains 'save')
    (Find-Input 'Name:0').IsChecked = $false; Click 'next'; Click 'next'; Click 'next'
    Check 'assistant abandoned at the summary: the configuration in use is unchanged' ($S.View -eq 'plan' -and [IO.File]::ReadAllText($ConfigPath) -eq $before)
    Close-Program
    Check 'closing removes the draft' (-not (Test-Path (Get-DraftPath)) -and [IO.File]::ReadAllText($ConfigPath) -eq $before)

    # --- renewal now, and a server that fails
    New-State; Initialize-Window; Wait-Engine
    Set-Lab @{ down = @('EX02') }; Click 'force'; $null = Get-Calls -Clear; Click 'go'
    Check 'a server fails: named, the other one is done' ($S.View -eq 'fail' -and (Get-PageText) -match 'EX02 ist noch nicht fertig' -and (Get-PageText) -match 'EX01 arbeitet schon' -and (Get-PageText) -match 'nicht erreichbar')
    Set-Lab @{ down = @() }; $null = Get-Calls -Clear; Click 'retry'
    $c = (Get-Calls) -join '|'
    Check 'repeat: only the failed server, no further certificate' ($S.View -eq 'overview' -and $c -match 'INSTALL EX02' -and $c -notmatch 'INSTALL EX01|force=True|ISSUE')

    # --- setup with a failing server still creates the task; without a certificate it does not
    Restart-Window; Initialize-Window; Click 'next'; $S.Contact = 'a@contoso.com'; $S.To = 'ops@contoso.com'; Save-Draft
    $d = Read-ConfigFile (Get-DraftPath); $d.Azure.AppId = 'app'; $d.Azure.AuthCertThumbprint = 'X'; $d.Azure.DnsZoneIds = @('/x/contoso.com'); Write-ConfigFile $d (Get-DraftPath)
    Click 'next'; Click 'next'; Click 'next'; Set-Lab @{ acmeError = 'Authorization invalid for contoso.com: DNS problem: NXDOMAIN looking up TXT' }; Click 'rehearse'
    Check 'rehearsal fails: cause in words, nothing in use' ($S.View -eq 'fail' -and (Get-PageText) -match "fand den DNS-Eintrag nicht" -and (Get-PageText) -match 'In diesem Lauf wurde an den Servern nichts geändert' -and -not (Test-Path $ConfigPath))
    Click 'details'
    Check 'the technical message is one click away' ($Ui['detailBox'].Text -match 'NXDOMAIN')
    $null = Get-Calls -Clear; Click 'failback'; Click 'go'
    Check 'no certificate: no installation and no task' ($S.View -eq 'fail' -and ((Get-Calls) -join '|') -notmatch 'INSTALL|TASK')
    Set-Lab @{ acmeError = ''; down = @('EX02') }; Click 'retry'
    Check 'one server fails during the setup: the task is there all the same' ($S.View -eq 'fail' -and ((Get-Calls) -join '|') -match 'INSTALL EX02.*TASK' -and (Get-PageText) -match 'versucht es die tägliche Prüfung')

    Check 'connectors and old certificates: still open, after EX02' ((Get-PageText) -match 'Connectors umstellen, Altes aufräumen \| noch offen, folgt nach EX02')
    Set-Lab @{ down = @() }; $null = Get-Calls -Clear; Click 'overview'
    Check 'back in reach, but without the new certificate: yellow, with a button for this server only' ($S.View -eq 'overview' -and (Get-PageText) -match 'zeigt noch nicht das neue Zertifikat' -and (Get-PageText) -match 'Nur EX02 wiederholen')
    Click 'repair'; $c = (Get-Calls) -join '|'
    Check 'the button installs on this server only, without another certificate' ($S.View -eq 'overview' -and $c -match 'INSTALL EX02' -and $c -notmatch 'INSTALL EX01|ISSUE|force=True' -and -not @((Get-Overview $S.Status).Servers | Where-Object { $_.Level -ne 'ok' }).Count)
    Set-Lab @{ noRpc = @('EX02') }; Click 'refresh'
    Check 'overview, EX02 cannot be read: red with a next step, EX01 green' ($S.View -eq 'overview' -and (Get-PageText) -match 'EX02 \| HTTPS antwortet, aber Exchange lässt sich nicht abfragen' -and (Get-PageText) -match 'EX01 \| HTTPS und SMTP zeigen')
    Set-Lab @{ noRpc = @() }; Click 'refresh'; Click 'details'
    Check 'details: all names, issuer, thumbprint' ($Ui['detailBox'].Text -match 'legacy\.contoso\.com' -and $Ui['detailBox'].Text -match 'CN=CA' -and $Ui['detailBox'].Text -match 'Fingerabdruck: NEW')

    # --- a summary that fits the run: only settings change
    Click 'settings'; Click 'wizard'; Click 'next'; Click 'next'; Click 'next'; (Find-Input 'To').Text = 'neu@contoso.com'; Click 'next'
    Check 'summary: no new certificate, no installation' ($S.View -eq 'plan' -and (Get-PageText) -match 'Kein neues Zertifikat nötig' -and (Get-PageText) -match 'Jetzt speichern' -and (Get-PageText) -notmatch 'installieren \||Let.s Encrypt holen|entfernen')
    $null = Get-Calls -Clear; Click 'go'; $c = (Get-Calls) -join '|'
    Check 'and that is what happens' ($S.View -eq 'overview' -and $c -notmatch 'ISSUE|INSTALL EX' -and $c -match 'TASK' -and (Get-Live).Notify.To -eq 'neu@contoso.com')
    Click 'settings'; Click 'wizard'; Click 'next'; (Find-Input 'Extra').Text = 'neu.contoso.com'; Click 'next'; Click 'next'; Click 'next'
    Check 'summary: another name, a new certificate for both servers' ((Get-PageText) -match "Zertifikat von Let's Encrypt holen" -and (Get-PageText) -match 'Auf EX01, EX02 installieren' -and (Get-PageText) -match 'Connectors umstellen' -and (Get-PageText) -match 'Aussteller CA, Fingerabdruck endet auf OLD')
    Click 'cancel'
    Check 'cancel at the summary: overview with the values in use, draft gone' ($S.View -eq 'overview' -and @($S.Names).Count -eq 2 -and -not (Test-Path (Get-DraftPath)))

    # --- a name of Exchange that the certificate lacks: leave it out on purpose, or take it in
    Set-Lab @{ connectors = @(@{ kind = 'send'; fqdn = 'smtp.contoso.com'; enabled = $true; tls = '' }) }; Click 'refresh'
    Check 'overview: the missing name, what it is used for, and the way on' ((Get-PageText) -match 'Im Zertifikat fehlt smtp\.contoso\.com \| Benutzt für: Mailverkehr')
    Click 'wizard'; Click 'next'; $n = @($S.Names | ForEach-Object { $_.Name }).IndexOf('smtp.contoso.com')
    Check 'assistant: the name is offered without a tick' ($n -ge 0 -and -not $S.Names[$n].On)
    Click 'next'; Click 'next'; Click 'next'; $null = Get-Calls -Clear; Click 'go'
    Check 'left without a tick: no warning any more, no new certificate' ($S.View -eq 'overview' -and (@((Get-Live).Notify.IgnoreNames) -join ',') -eq 'smtp.contoso.com' -and (Get-PageText) -notmatch 'Im Zertifikat fehlt' -and ((Get-Calls) -join '|') -notmatch 'ISSUE')
    Click 'settings'; (Find-Input 'Ignore').Text = ''; Click 'setsave'
    Check 'taken from the list in the settings: the warning is back' ((Get-PageText) -match 'Im Zertifikat fehlt smtp')
    Click 'wizard'; Click 'next'; (Find-Input "Name:$(@($S.Names | ForEach-Object { $_.Name }).IndexOf('smtp.contoso.com'))").IsChecked = $true; Click 'next'; Click 'next'; Click 'next'; $null = Get-Calls -Clear; Click 'go'
    Check 'ticked: ordered with this name, no warning, no exception' ($S.View -eq 'overview' -and ((Get-Calls) -join '|') -match 'ISSUE \S*smtp\.contoso\.com' -and (Get-PageText) -notmatch 'Im Zertifikat fehlt' -and -not @((Get-Live).Notify.IgnoreNames | Where-Object { $_ }).Count)
    Set-Lab @{ connectors = @() }

    # --- unsaved settings and the assistant
    $script:asked = @(); Click 'settings'; (Find-Input 'Keep').IsChecked = $true; $script:choice = 'stay'; Click 'wizard'
    Check 'unsaved settings, stay: the page and the value are kept' ($S.View -eq 'settings' -and $S.Keep -and $script:asked -contains 'save' -and -not (Get-Live).Exchange.KeepDefaultSmtpCertificate)
    $script:choice = 'discard'; Click 'wizard'
    Check 'unsaved settings, discard: assistant with the old value' ($S.View -eq 'source' -and -not $S.Keep -and -not (Get-Live).Exchange.KeepDefaultSmtpCertificate)
    Click 'cancel'; Click 'settings'; (Find-Input 'Keep').IsChecked = $true; (Find-Input 'TaskTime').Text = '4:30'; $null = Get-Calls -Clear; $script:choice = 'save'; Click 'wizard'
    Check 'unsaved settings, save: stored, task with the new time, then the assistant' ($S.View -eq 'source' -and (Get-Live).Exchange.KeepDefaultSmtpCertificate -and (Get-Live).Task.Time -eq '04:30' -and @(Get-Calls | Where-Object { $_ -like 'TASK*' }).Count -eq 1)
    Click 'cancel'; Click 'settings'; (Find-Input 'Port').Text = 'x'; Click 'wizard'
    Check 'unsaved settings that cannot be stored: the page stays and says why' ($S.View -eq 'settings' -and $S.Problems.Count -eq 1)
    Click 'setcancel'

    # --- names: star and covered name, take one out again, cancel
    Restart-Window; Initialize-Window; Click 'next'; $S.Contact = 'a@contoso.com'; (Find-Input 'Extra').Text = '*.contoso.com, x.fabrikam.com'; Click 'addname'
    Check 'star name added: the covered names lose their tick, and the page says so' ((@($S.Names | Where-Object { $_.On } | ForEach-Object { $_.Name }) -join ',') -eq '*.contoso.com,x.fabrikam.com' -and (Get-PageText) -match 'mail\.contoso\.com, autodiscover\.contoso\.com ist schon durch einen Stern')
    (Find-Input 'Name:0').IsChecked = $true; Click 'next'
    Check 'ticked again: cleared at Next, and the page stays once' ($S.View -eq 'names' -and -not $S.Names[0].On -and (Get-PageText) -match 'Stern abgedeckt')
    $n = @($S.Names | ForEach-Object { $_.Name }).IndexOf('x.fabrikam.com'); Click "delname:$n"
    Check 'a typed name can be taken out, the others cannot' (@($S.Names | Where-Object { $_.Name -eq 'x.fabrikam.com' }).Count -eq 0 -and @(Get-ElementList $Win.Content | Where-Object { "$($_.Tag)" -like 'delname:*' }).Count -eq 1)
    (Find-Input 'Contact').Text = 'a@contoso'; Click 'next'
    Check 'account address without a dot in the domain is refused' ($S.View -eq 'names' -and $S.Problems.Count -eq 1)
    Click 'cancel'
    Check 'cancel without a configuration closes the window' ($script:closed -and -not (Test-Path $ConfigPath))
    Restart-Window; Initialize-Window; Click 'next' -NoWait; $proc = $Job.Proc; Click 'cancel'
    Check 'cancel while Exchange is read: the process is gone' ($proc.HasExited -and -not $Job -and $script:closed)

    # --- another provider: credentials
    Restart-Window -Lab @{ ns = 'ns-1.awsdns-01.com' }; Initialize-Window; Click 'next'; $S.Contact = 'a@contoso.com'; $S.To = 'ops@contoso.com'; Click 'next'
    Check 'Route 53 recognised, its fields are shown' ($S.Provider -eq 'Route53' -and (Find-Input 'Cred:R53AccessKey') -and (Find-Input 'Cred:R53SecretKey') -is [Windows.Controls.PasswordBox])
    Click 'next'
    Check 'missing credentials are named' ($S.View -eq 'dns' -and $S.Problems.Count -eq 2)
    (Find-Input 'Cred:R53AccessKey').Text = 'AKIA'; (Find-Input 'Cred:R53SecretKey').Password = 'streng-geheim'
    Click 'next'; Click 'next'; Click 'go'
    $c = (Get-Calls) -join '|'
    Check "credentials reach the engine ($($S.View) $($S.Fail.Message))" ($S.View -eq 'overview' -and $c -match 'ISSUE \S+ Route53 args=R53AccessKey=AKIA;R53SecretKey=(secret|streng-geheim)')
    $all = (Get-ChildItem "$Work\home" -Recurse -File | ForEach-Object { [IO.File]::ReadAllText($_.FullName) }) -join ' '
    Check 'the secret is neither in a file nor in the environment nor in the window' ($all -notmatch 'streng-geheim' -and -not $env:ACME_PLUGIN_SECRETS -and -not $S.Cred['R53SecretKey'] -and -not @(Get-ChildItem "$Work\home" -Filter 'handover*').Count)

    # --- PFX file
    Restart-Window; $pfx = "$Work\mein zert.pfx"; [IO.File]::WriteAllText($pfx, 'x'); Initialize-Window
    (Find-Input 'Mode:pfx').IsChecked = $true; Click 'next'
    Check 'PFX: next page is the file' ($S.View -eq 'file' -and @(Get-StepList).Count -eq 5)
    (Find-Input 'PfxFile').Text = "$Work\fehlt.pfx"; Click 'next'
    Check 'PFX: missing file and password are named' ($S.View -eq 'file' -and $S.Problems.Count -eq 2)
    (Find-Input 'PfxFile').Text = $pfx; (Find-Input 'PfxPw').Password = 'falsch'; Click 'next'
    Check 'PFX: wrong password in words, the button leads back to the file' ($S.View -eq 'fail' -and $S.Fail.Kind -eq 'pfxPassword')
    Check 'PFX: one button for the file, not two' (-not @(Get-ElementList $Win.Content | Where-Object { "$($_.Tag)" -eq 'failback' }).Count -and (Get-PageText) -match 'Datei ändern')
    Click 'goto_file'; (Find-Input 'PfxPw').Password = 'Geheim-äöü'; Click 'next'
    Check "PFX: checked ($($S.Fail.Message))" ($S.View -eq 'servers' -and -not (Test-Path $ConfigPath) -and (Test-Path (Get-DraftPasswordPath)))
    $S.To = 'ops@contoso.com'; Click 'next'
    Check 'PFX: summary with file and end date' ($S.View -eq 'plan' -and (Get-PageText) -match 'mein zert\.pfx')
    $null = Get-Calls -Clear; Click 'go'
    $live = Get-Live
    Check "PFX: installed, task, overview ($($S.View) $($S.Fail.Message))" ($S.View -eq 'overview' -and ((Get-Calls) -join '|') -match 'INSTALL EX01\|INSTALL EX02.*TASK .*-ImportPfx' -and $live.Pfx.Enabled -and $live.Pfx.PasswordFile -notmatch 'draft' -and -not $S.PfxPw)
    Check 'PFX: password stored encrypted, draft files gone' ((Test-Path "$Work\home\pfxpass.dat") -and [IO.File]::ReadAllText("$Work\home\pfxpass.dat") -notmatch 'Geheim' -and -not (Test-Path (Get-DraftPasswordPath)) -and -not $env:ACME_PFX_PASSWORD)
    Check 'the output files of the engine are gone' (($env:TEMP -like "$Work*") -and -not @(Get-ChildItem $env:TEMP -Filter 'acme-*.log').Count)

    # --- task: move, remove; every page has only buttons with a function
    Set-Lab @{ task = "-File `"$testEngine`" -ImportPfx -ConfigPath `"$ConfigPath`"" }; Click 'refresh'
    Check 'old task: shown as something to do, not moved by itself' ((Get-PageText) -match 'startet noch aus' -and (Get-PageText) -match 'Umstellen')
    Click 'task'
    Check 'move: the task starts from the program folder, the settings stay' ($S.View -eq 'overview' -and $S.Status.task.state -eq 'ok' -and (Get-Live).Notify.To -eq 'ops@contoso.com')
    Check 'move: the page says what to do with the old folder' ((Get-PageText) -match 'startet jetzt aus .*Der alte Ordner .*bundle wird nicht mehr gebraucht')
    $script:answer = $false; Click 'settings'; $null = Get-Calls -Clear; Click 'taskoff'
    Check 'remove the task: No changes nothing' (-not @(Get-Calls | Where-Object { $_ -like '*TASK*' }).Count)
    $known = [regex]::Matches((Get-Command Invoke-Action).Definition, "(?m)^\s+'(\w+)'\s+\{") | ForEach-Object { $_.Groups[1].Value }
    $used = [regex]::Matches([IO.File]::ReadAllText($Window), "(?:Get-Button|Get-Link) (?:\([^()]*(?:\([^()]*\))?[^()]*\)|\S+) '(\w+)'|Action = '(\w+)'") | ForEach-Object { $_.Groups[1].Value + $_.Groups[2].Value } | Select-Object -Unique
    $missing = @($used | Where-Object { $_ -notin $known -and "goto_$_" -notin $known })
    Check "every button has a function ($($used.Count) found, missing: $missing)" ($used.Count -ge 20 -and -not $missing.Count)
} finally { Complete-WindowTest }
Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
