<#
.SYNOPSIS
    Tests what the engine reports to the window, and when it asks for a new certificate.

.DESCRIPTION
    A copy of the engine with stand-ins (Engine.Stubs.ps1) runs in its own process. No Exchange, no network,
    no certificate store, no task scheduler, nothing below Program Files.

.PARAMETER Engine
    Other engine, for the rollback test with a guard removed.
#>
[CmdletBinding()]
param([string]$Engine)
$ErrorActionPreference = 'Stop'
$here = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Engine) { $Engine = Join-Path (Split-Path $here -Parent) 'Invoke-AcmeExchangeCert.ps1' }
. (Join-Path $here 'Engine.Stubs.ps1')
$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
$work = Join-Path ([IO.Path]::GetTempPath()) "acme-events-$([guid]::NewGuid())"
$null = New-Item -ItemType Directory $work
$copy = New-TestEngine -Engine $Engine -Folder $work
$cfgPath = "$work\home\config.json"; $null = New-Item -ItemType Directory "$work\home"
function Set-Cfg([hashtable]$Acme = @{}, [bool]$Pfx = $false) {
    $a = @{ Server = 'LE_PROD'; Domains = @('mail.contoso.com', 'autodiscover.contoso.com'); Contact = 'a@contoso.com'; KeyLength = '2048'; DnsProvider = 'Azure' }
    foreach ($k in $Acme.Keys) { if ($null -eq $Acme[$k]) { $a.Remove($k) } else { $a[$k] = $Acme[$k] } }
    @{ Version = 1; Acme = $a; Azure = @{ AuthCertThumbprint = 'AUTH1' }; Exchange = @{ Servers = @('EX01', 'EX02'); Services = 'IIS,SMTP'; UpdateConnectors = $true; RemoveOldCertificate = $true }
       Notify = @{ To = @('ops@contoso.com'); From = 'a@contoso.com'; WarnDaysBeforeExpiry = 14; SendSuccessMail = $true }; Pfx = @{ Enabled = $Pfx }; Ui = @{ Language = 'de' }
       Paths = @{ Home = "$work\home"; BackupKeep = 3 }; Task = @{ Name = 'AcmeTest'; Time = '03:00' } } | ConvertTo-Json -Depth 6 | Set-Content $cfgPath -Encoding UTF8
}
function Run([string[]]$Params) {
    $script:out = @(& powershell.exe -NoProfile -ExecutionPolicy Bypass -File $copy @Params -NonInteractive -ConfigPath $cfgPath 2>&1 | ForEach-Object { "$_" })
    $script:code = $LASTEXITCODE
    $script:ev = @($out | Where-Object { $_ -like 'EVENT:*' } | ForEach-Object { $_.Substring(6) | ConvertFrom-Json })
}
function Find-Event([string]$Type) { @($script:ev | Where-Object { $_.type -eq $Type }) }
$order = { param($names, $plugin = 'Azure') [pscustomobject]@{ Name = $names[0]; MainDomain = $names[0]; SANs = @($names | Select-Object -Skip 1); Plugin = @($plugin); status = 'valid'; CertExpires = 'x'; RenewAfter = (Get-Date).AddDays(60).ToString('o') } }
try {
    Set-Cfg
    # --- output with and without -Events
    Run '-Discover'
    Check 'without -Events there is no event line' ($code -eq 0 -and -not $ev.Count -and "$out" -match 'mail\.contoso\.com')
    Run '-Discover', '-Events'
    $d = (Find-Event 'discover')[0]
    Check 'discover: servers, with this one marked' ((@($d.servers.server) -join ',') -eq 'EX01,EX02' -and $d.servers[0].local -and -not $d.servers[1].local)
    Check 'discover: public names with their use, no internal ones' ((@($d.names | ForEach-Object { "$($_.name)=$($_.uses -join '+')" }) -join ' ') -eq 'mail.contoso.com=mail autodiscover.contoso.com=autodiscover')
    Check 'discover: certificate in use and DNS provider' ($d.certs[0].names -contains 'legacy.contoso.com' -and $d.provider -eq 'Azure' -and $d.zone -eq 'contoso.com')
    Check 'discover needs no configuration and writes none' (-not (Get-Calls | Where-Object { $_ -match 'INSTALL|ISSUE|TASK' }))

    # --- first certificate
    Run '-Renew', '-Events'
    $s = @($ev | Where-Object { $_.type -eq 'step' } | ForEach-Object { "$($_.id):$($_.state)" })
    Check "renew: progress in order ($($s -join ' '))" (($s | Select-Object -Unique) -join ' ' -match '^dns:run dns:ok validate:run validate:ok finish:run finish:ok$')
    Check 'renew: every server reports ok, then the result' ((@(Find-Event 'server' | Where-Object { $_.state -eq 'ok' } | ForEach-Object { $_.server }) -join ',') -eq 'EX01,EX02' -and (Find-Event 'result')[0].result -eq 'installed')

    # --- when a new certificate is requested: only for other names or another provider
    $cases = @(
        @('unchanged', @{}, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $false),
        @('other order of the names', @{ Domains = @('mail.contoso.com', 'b.contoso.com', 'autodiscover.contoso.com') }, @('mail.contoso.com', 'autodiscover.contoso.com', 'b.contoso.com'), 'Azure', $false),
        @('other spelling', @{ Domains = @('Mail.Contoso.com', 'AUTODISCOVER.contoso.com') }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $false),
        @('a name listed twice', @{ Domains = @('mail.contoso.com', 'mail.contoso.com', 'autodiscover.contoso.com') }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $false),
        @('old configuration without DnsProvider', @{ DnsProvider = $null }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $false),
        @('one name only', @{ Domains = @('mail.contoso.com') }, @('mail.contoso.com'), 'Azure', $false),
        @('Route 53 unchanged', @{ DnsProvider = 'Route53'; DnsPluginArgs = @{ R53AccessKey = 'k' } }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Route53', $false),
        @('a name added', @{ Domains = @('mail.contoso.com', 'autodiscover.contoso.com', 'new.contoso.com') }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $true),
        @('a name removed', @{ Domains = @('mail.contoso.com') }, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Azure', $true),
        @('other DNS provider', @{}, @('mail.contoso.com', 'autodiscover.contoso.com'), 'Cloudflare', $true))
    foreach ($c in $cases) {
        Set-Cfg $c[1]
        Reset-Lab @{ order = (& $order $c[2] $c[3]); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } }
        Run '-Renew', '-Events'
        $calls = Get-Calls; $issued = [bool]@($calls | Where-Object { $_ -like 'ISSUE*' }).Count
        Check "nightly run, $($c[0]): new certificate = $($c[4])" ($code -eq 0 -and $issued -eq $c[4] -and (-not $issued) -eq [bool]@($calls | Where-Object { $_ -like 'SUBMIT*' }).Count -and ($issued -or -not @($calls | Where-Object { $_ -like 'INSTALL*' }).Count))
    }
    Set-Cfg @{ DnsProvider = 'Route53'; DnsPluginArgs = @{ R53AccessKey = 'k' }; Domains = @('mail.contoso.com', 'new.contoso.com') }
    Reset-Lab @{ order = (& $order @('mail.contoso.com') 'Route53'); issued = $true }
    Run '-Renew', '-Events'
    Check 'changed names keep the stored credentials of the provider' (@(Get-Calls | Where-Object { $_ -match '^ISSUE mail\.contoso\.com,new\.contoso\.com Route53 args=R53AccessKey=k;R53SecretKey=stored' }).Count -eq 1)
    Reset-Lab @{ order = (& $order @('mail.contoso.com') 'Azure'); issued = $true }
    Set-Cfg @{ DnsProvider = 'Cloudflare' }
    Run '-Renew', '-Events'
    Check 'another provider never gets the credentials of the old one' ($code -eq 1 -and (Find-Event 'fail')[0].kind -eq 'credentials' -and -not @(Get-Calls | Where-Object { $_ -like 'ISSUE*' }).Count)

    # --- nothing to do, failure of one server, rehearsal
    Set-Cfg
    Reset-Lab @{ order = (& $order @('mail.contoso.com', 'autodiscover.contoso.com')); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } }
    Run '-Renew', '-Events'
    Check 'nothing due: result current' ((Find-Event 'result')[0].result -eq 'current' -and (Find-Event 'result')[0].until)
    Reset-Lab @{ down = @('EX02') }
    Run '-Renew', '-Events'
    $f = (Find-Event 'server' | Where-Object { $_.state -eq 'fail' })
    Check 'one server down: named with the reason, umlauts intact' ($code -eq 1 -and $f.server -eq 'EX02' -and $f.reason -eq 'offline' -and $f.message -match 'Müller' -and (Find-Event 'fail')[0].kind -eq 'server')
    Check 'event lines are pure ASCII' (-not @($out | Where-Object { $_ -like 'EVENT:*' -and $_ -match '[^\x20-\x7E]' }).Count)
    Set-Lab @{ down = @() }; $null = Get-Calls -Clear
    Run '-Renew', '-Events'
    Check 'the next run only installs on the server that failed' (((Get-Calls | Where-Object { $_ -like 'INSTALL*' }) -join ',') -eq 'INSTALL EX02' -and (Find-Event 'server' | Where-Object { $_.server -eq 'EX01' }).before)
    Reset-Lab
    Run '-ForceRenew', '-Staging', '-Events'
    Check 'rehearsal: certificate from the test server, no installation' ((Find-Event 'result')[0].result -eq 'rehearsal' -and ((Get-Calls) -join '|') -match 'staging=True' -and ((Get-Calls) -join '|') -notmatch 'INSTALL')
    Run '-Renew', '-PlanOnly', '-Events'
    $plan = @($out | Where-Object { $_ -like 'PLAN:*' })
    Check 'plan: old certificates per server, nothing issued' ($plan.Count -eq 1 -and @(($plan[0].Substring(5) | ConvertFrom-Json).Old).Count -eq 2 -and @(Get-Calls | Where-Object { $_ -like 'ISSUE*' }).Count -eq 1)

    # --- does the plan say what the run will do? The run after it decides.
    $names = @('mail.contoso.com', 'autodiscover.contoso.com')
    $late = & $order $names; $late.RenewAfter = (Get-Date).AddDays(-1).ToString('o')
    foreach ($c in @(
            @('no order', $null, @{ EX01 = 'OLD'; EX02 = 'OLD' }, 'first', 'EX01,EX02'),
            @('other names', (& $order @('mail.contoso.com')), @{ EX01 = 'OLD'; EX02 = 'OLD' }, 'changed', 'EX01,EX02'),
            @('due', $late, @{ EX01 = 'NEW'; EX02 = 'NEW' }, 'due', 'EX01,EX02'),
            @('current everywhere', (& $order $names), @{ EX01 = 'NEW'; EX02 = 'NEW' }, 'current', ''),
            @('current, one server without it', (& $order $names), @{ EX01 = 'NEW'; EX02 = 'OLD' }, 'current', 'EX02'))) {
        Set-Cfg; Reset-Lab @{ order = $c[1]; issued = [bool]$c[1]; shown = $c[2] }
        Run '-Renew', '-PlanOnly', '-Events'
        $p = @($out | Where-Object { $_ -like 'PLAN:*' })[0].Substring(5) | ConvertFrom-Json; $quiet = -not @(Get-Calls | Where-Object { $_ -match 'ISSUE|SUBMIT|INSTALL' }).Count
        Run '-Renew', '-Events'
        $calls = Get-Calls; $new = [bool]@($calls | Where-Object { $_ -like 'ISSUE*' }).Count; $inst = @($calls | Where-Object { $_ -like 'INSTALL*' } | ForEach-Object { $_.Substring(8) }) -join ','
        Check "plan, $($c[0]): $($c[3]), install on '$($c[4])'" ($quiet -and $p.Need -eq $c[3] -and (@($p.Install) -join ',') -eq $c[4])
        if ($c[3] -ne 'due') { Check "plan, $($c[0]): the run does the same" ($new -eq ($p.Need -in 'first', 'changed') -and $inst -eq (@($p.Install) -join ',')) }
    }
    Set-Cfg; Reset-Lab @{ order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } }
    Run '-ForceRenew', '-PlanOnly', '-Events'
    Check 'plan, forced: a new certificate for all servers' ((@($out | Where-Object { $_ -like 'PLAN:*' })[0].Substring(5) | ConvertFrom-Json).Need -eq 'forced')
    Reset-Lab @{ noRpc = @('EX02') }
    Run '-Renew', '-PlanOnly', '-Events'
    $p = @($out | Where-Object { $_ -like 'PLAN:*' })[0].Substring(5) | ConvertFrom-Json
    Check 'plan, one server cannot be read: it is named, the other one keeps its line' ((@($p.Unread) -join ',') -eq 'EX02' -and $p.OldError -match 'RPC' -and @($p.Old).Count -eq 1 -and $p.Old[0].server -eq 'EX01' -and $p.Old[0].issuer -eq 'CN=CA' -and $p.Old[0].thumb -eq 'OLD')

    # --- a star name and a name it covers
    Set-Cfg @{ Domains = @('*.contoso.com', 'mail.contoso.com', 'a.b.contoso.com', 'contoso.com') }; Reset-Lab
    Run '-Renew', '-Events'
    $f = @(Find-Event 'fail')[0]
    Check 'star name and covered name: refused before the order, only the covered one is named' ($code -eq 1 -and $f.kind -eq 'names' -and $f.message -match 'star name: mail\.contoso\.com\.' -and -not @(Get-Calls | Where-Object { $_ -like 'ISSUE*' }).Count)
    Set-Cfg @{ Domains = @('*.contoso.com', 'contoso.com', 'a.b.contoso.com') }; Reset-Lab
    Run '-Renew', '-Events'
    Check 'star name with names it does not cover: ordered' ($code -eq 0 -and @(Get-Calls | Where-Object { $_ -like 'ISSUE*' }).Count -eq 1)

    # --- one server does not answer: the others are still reported
    Set-Cfg
    foreach ($c in @('noRpc', $true, 'RPC server'), @('gone', $true, "couldn't be found"), @('down', $false, 'RPC server')) {
        Reset-Lab @{ $c[0] = @('EX02'); order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } }
        Run '-Status', '-Events'
        $st = @(Find-Event 'status')[0]; $r = @($st.servers | Where-Object { $_.server -eq 'EX02' })[0]; $r1 = @($st.servers | Where-Object { $_.server -eq 'EX01' })[0]
        Check "status, EX02 $($c[0]): own line with the reason, EX01 as usual" ($code -eq 0 -and @($st.servers).Count -eq 2 -and $r.problem -match $c[2] -and $r.https -eq ($c[1]) -and $r1.days -eq 89 -and -not $r1.problem -and $r1.same)
    }
    Check 'status: names, issuer and fingerprint of the certificate in use' ($r1.thumb -eq 'NEW' -and $r1.cert.issuer -eq 'CN=CA' -and $r1.cert.names -contains 'legacy.contoso.com' -and $st.issued -eq 'NEW')
    foreach ($c in @(
            @('EX02 cannot be read', @{ noRpc = @('EX02') }, 'EX02 not reachable', 'EX02: NOT REACHABLE - The RPC server'),
            @('a certificate ends soon and EX02 cannot be read', @{ noRpc = @('EX02'); newDays = 5.5 }, 'expires soon', 'EX02: NOT REACHABLE'),
            @('a certificate has expired', @{ newDays = -1.5 }, 'has expired on EX01, EX02', 'EX01: https=NEW'))) {
        Reset-Lab (@{ order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } } + $c[1])
        Run '-Renew', '-Events'
        $n = @([IO.File]::ReadAllLines("$work\notify.txt"))
        Check "nightly check, $($c[0]): '$($c[2])'" ($code -eq 0 -and @(Find-Event 'result')[0].result -eq 'current' -and $n.Count -and $n[0] -match $c[2] -and ($n -join ' ') -match $c[3] -and ($c[2] -eq 'expires soon' -or $n[0] -notmatch 'expires soon'))
    }
    Reset-Lab @{ order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' } }
    Run '-Renew', '-Events'
    Check 'nightly check, all well: no mail' (-not [IO.File]::ReadAllText("$work\notify.txt"))
    Reset-Lab @{ gone = @('EX02') }
    Run '-Renew', '-Events'
    Check 'installation, EX02 unknown to Exchange: EX01 gets the certificate, EX02 is named' ($code -eq 1 -and ((Get-Calls | Where-Object { $_ -like 'INSTALL*' }) -join ',') -eq 'INSTALL EX01' -and @(Find-Event 'server' | Where-Object { $_.state -eq 'fail' })[0].server -eq 'EX02' -and @(Find-Event 'fail')[0].kind -eq 'server')

    # --- status
    foreach ($c in @('', 'Ready', 'none'), @("-File `"$work\old\x.ps1`" -Renew", 'Ready', 'missing'), @("-File `"$copy`" -Renew", 'Ready', 'other'), @("-File `"$work\Programs\AcmeExchange\Invoke-AcmeExchangeCert.ps1`" -Renew", 'Ready', 'ok'), @("-File `"$work\Programs\AcmeExchange\Invoke-AcmeExchangeCert.ps1`" -Renew", 'Disabled', 'off')) {
        $null = New-Item -ItemType Directory "$work\Programs\AcmeExchange" -Force; Set-Content "$work\Programs\AcmeExchange\Invoke-AcmeExchangeCert.ps1" 'x'
        Reset-Lab @{ task = $c[0]; taskState = $c[1] }
        Run '-Status', '-Events'
        $st = (Find-Event 'status')[0]
        Check "status: task '$($c[2])'" ($code -eq 0 -and $st.task.state -eq $c[2] -and @($st.servers).Count -eq 2 -and $st.servers[0].days -eq 20)
    }
    Set-Cfg -Pfx $true
    Run '-Status', '-Events'
    $st = (Find-Event 'status')[0]
    Check 'status with PFX: folder and missing password' ($st.mode -eq 'pfx' -and $st.pfx.password -eq 'none' -and $st.pfx.drop -eq "$work\home\pfx" -and -not $st.PSObject.Properties['azure'])

    # --- names Exchange uses: the assistant suggests them, status compares them with the certificate
    $lab = @{ order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' }; imap = 'imap.contoso.com'
        domains = @(@{ name = 'contoso.com'; type = 'Authoritative' }, @{ name = 'fabrikam.com'; type = 'Authoritative' }, @{ name = 'cloud.example'; type = 'InternalRelay' }, @{ name = 'web.example'; type = 'Authoritative' }, @{ name = 'slow.example'; type = 'Authoritative' },
            @{ name = 'relay.example'; type = 'ExternalRelay' }, @{ name = '*.fabrikam.com'; type = 'Authoritative' }, @{ name = 'contoso.local'; type = 'Authoritative' }, @{ name = 'contoso.onmicrosoft.com'; type = 'Authoritative' })
        ip = @{ 'mail.contoso.com' = '192.0.2.10'; 'autodiscover.contoso.com' = '192.0.2.10'; 'autodiscover.fabrikam.com' = '192.0.2.10'; 'autodiscover.cloud.example' = '198.51.100.7'; 'autodiscover.slow.example' = 'timeout'; 'autodiscover.relay.example' = '192.0.2.10'; 'autodiscover.contoso.onmicrosoft.com' = '192.0.2.10' }
        connectors = @(@{ kind = 'send'; fqdn = 'smtp.contoso.com'; enabled = $true; tls = '' }, @{ kind = 'receive'; fqdn = 'EX01.contoso.example'; enabled = $true; tls = '' }, @{ kind = 'send'; fqdn = 'off.contoso.com'; enabled = $false; tls = '' },
            @{ kind = 'receive'; fqdn = 'own.contoso.com'; enabled = $true; tls = '<I>CN=CA<S>CN=own.contoso.com' }, @{ kind = 'receive'; fqdn = 'in.contoso.com'; enabled = $true; tls = '<I>CN=CA<S>CN=mail.contoso.com, O=x' }) }
    $expected = 'mail.contoso.com=mail autodiscover.contoso.com=autodiscover autodiscover.fabrikam.com=autodiscover smtp.contoso.com=smtp in.contoso.com=smtp imap.contoso.com=popimap'
    $list = { param($e, $p) @(@($e.$p) | ForEach-Object { "$($_.name)=$($_.uses -join '+')" }) -join ' ' }
    Set-Cfg; Reset-Lab $lab
    Run '-Discover', '-Events'
    Check "discover: mail domains that lead here, connectors, IMAP; not Exchange Online, web server, server names or other certificates ($(& $list (Find-Event 'discover')[0] 'names'))" ((& $list (Find-Event 'discover')[0] 'names') -eq $expected)
    Check 'discover: a name without an answer from DNS is named in the log' ("$out" -match 'not checked: autodiscover\.slow\.example')
    Run '-Status', '-Events'
    $st = (Find-Event 'status')[0]
    Check "status: names missing in the certificate ($(& $list $st 'missing'))" ($code -eq 0 -and (& $list $st 'missing') -eq 'autodiscover.fabrikam.com=autodiscover smtp.contoso.com=smtp in.contoso.com=smtp imap.contoso.com=popimap' -and (@($st.missing[0].servers) -join ',') -eq 'EX01,EX02' -and "$out" -match 'Name missing in the certificate: smtp\.contoso\.com')
    Set-Lab @{ extra = @(@{ name = '*.contoso.com'; services = 'IMAP, SMTP'; days = 30 }) }
    Run '-Status', '-Events'; $a = & $list (Find-Event 'status')[0] 'missing'
    Set-Lab @{ extra = @(@{ name = '*.contoso.com'; services = 'IMAP, SMTP'; days = -1 }) }
    Run '-Status', '-Events'; $b = @((Find-Event 'status')[0].missing).Count
    Set-Lab @{ extra = @(@{ name = '*.contoso.com'; services = 'IIS'; days = 30 }, @{ name = '*.fabrikam.com'; services = 'SMTP'; days = 30 }) }
    Run '-Status', '-Events'; $c = @((Find-Event 'status')[0].missing).Count
    Check "status: another certificate counts for SMTP and IMAP only if valid and with that service ($a / $b / $c)" ($a -eq 'autodiscover.fabrikam.com=autodiscover' -and $b -eq 4 -and $c -eq 4)
    Set-Cfg @{ Domains = @('mail.contoso.com', '*.contoso.com') }; Reset-Lab $lab
    Run '-Status', '-Events'
    Check 'status: names of the configuration come with the next renewal, not reported' ((& $list (Find-Event 'status')[0] 'missing') -eq 'autodiscover.fabrikam.com=autodiscover')
    Set-Cfg; $j = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json; $j.Notify | Add-Member IgnoreNames 'AUTODISCOVER.fabrikam.com'; $j | ConvertTo-Json -Depth 6 | Set-Content $cfgPath -Encoding UTF8
    Run '-Status', '-Events'
    Check 'status: a name left out on purpose is not reported' ((& $list (Find-Event 'status')[0] 'missing') -eq 'smtp.contoso.com=smtp in.contoso.com=smtp imap.contoso.com=popimap')
    Set-Lab @{ noDomains = $true }
    Run '-Status', '-Events'
    Check 'status: a failed query costs only its own part' ($code -eq 0 -and "$out" -match 'Accepted domains could not be checked: no domains' -and @((Find-Event 'status')[0].missing).Count -eq 3)

    # --- win-acme still active
    $wa = 'win-acme renew (acme-v02.api.letsencrypt.org)'
    $tasks = @(@{ server = 'EX01'; name = $wa; state = 'Ready'; exe = 'C:\wa\wacs.exe' }, @{ server = 'EX01'; name = 'Backup'; state = 'Ready'; exe = 'C:\x\notwacs.exe' }, @{ server = 'EX02'; name = $wa; state = 'Disabled'; exe = 'C:\wa\wacs.exe' }, @{ server = 'EX02'; name = 'Own name'; state = 'Ready'; exe = '"C:\Program Files\wa\wacs.exe"' })
    $lab = @{ order = (& $order $names); issued = $true; shown = @{ EX01 = 'NEW'; EX02 = 'NEW' }; tasks = $tasks }
    $who = { @(@((Find-Event 'status')[0].others) | ForEach-Object { "$($_.server)=$($_.task)" }) -join '; ' }
    Set-Cfg; Reset-Lab $lab
    Run '-Status', '-Events'
    Check "win-acme: active tasks by name or program, not the disabled one ($(& $who))" ((& $who) -eq "EX01=$wa; EX02=Own name" -and "$out" -match 'Active win-acme task on EX01')
    Set-Lab @{ noWinRm = @('EX02') }
    Run '-Status', '-Events'
    Check 'win-acme: a server that cannot be asked is named, the other one is checked' ($code -eq 0 -and (& $who) -eq "EX01=$wa" -and "$out" -match '\[EX02\] Scheduled tasks could not be read')
    Set-Cfg -Pfx $true; $j = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json; $j.Pfx | Add-Member Subject 'CN=mail.contoso.com'; $j | ConvertTo-Json -Depth 6 | Set-Content $cfgPath -Encoding UTF8
    Run '-Status', '-Events'; $a = & $who
    Set-Cfg; $j = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json; $j.Notify | Add-Member WarnOtherRenewals $false; $j | ConvertTo-Json -Depth 6 | Set-Content $cfgPath -Encoding UTF8
    Run '-Status', '-Events'
    Check 'win-acme: not reported with PFX files or when switched off' (-not $a -and -not (& $who))

    # --- the mail of the daily run: once, again only for something new
    $mails = { @([IO.File]::ReadAllLines("$work\notify.txt") | Where-Object { $_ -like 'WARNING*' }) }
    $con = { param($f) @{ kind = 'send'; fqdn = $f; enabled = $true; tls = '' } }
    Set-Cfg; Reset-Lab ($lab + @{ connectors = @(& $con 'smtp.contoso.com') })
    Run '-Renew', '-Events'; $a = @(& $mails)
    Check "daily run: one mail names both ($a)" ($code -eq 0 -and $a.Count -eq 1 -and $a[0] -match 'names are missing, win-acme is still active' -and [IO.File]::ReadAllText("$work\notify.txt") -match 'smtp\.contoso\.com')
    Run '-Renew', '-Events'; $b = @(& $mails).Count
    Set-Lab @{ connectors = @((& $con 'smtp.contoso.com'), (& $con 'new.contoso.com')) }
    Run '-Renew', '-Events'; $c = @(& $mails).Count
    Set-Lab @{ connectors = @(); tasks = @() }
    Run '-Renew', '-Events'; $d = @(& $mails).Count
    Set-Lab @{ connectors = @(& $con 'smtp.contoso.com') }
    Run '-Renew', '-Events'; $e = @(& $mails).Count
    Check "daily run: silent while nothing is new, again for a new name and after it was solved ($b $c $d $e)" ("$b $c $d $e" -eq '1 2 2 3')

    # --- sign-in
    Set-Cfg; Reset-Lab; Set-Content "$work\signedin" ''
    Run '-Setup', '-DnsOnly', '-Events'
    $c = Get-Content $cfgPath -Raw -Encoding UTF8 | ConvertFrom-Json
    Check 'sign-in: code, then account, access and stored values' ((Find-Event 'code')[0].code -eq 'ABCD12345' -and (@(Find-Event 'step' | ForEach-Object { $_.id }) -join ',') -eq 'login,zone,access' -and $c.Azure.AppId -eq 'app')
    Check 'sign-in only: servers, recipients and language stay' ((@($c.Exchange.Servers) -join ',') -eq 'EX01,EX02' -and $c.Notify.To -eq 'ops@contoso.com' -and $c.Ui.Language -eq 'de' -and -not @(Get-Calls | Where-Object { $_ -like 'MAIL*' }).Count)
    Set-Lab @{ loginError = '{"error":"authorization_declined"}' }
    Run '-Setup', '-DnsOnly', '-Events'
    Check 'sign-in fails: reported, no fallback to another module' ($code -eq 1 -and @(Find-Event 'fail').Count -eq 1 -and "$out" -notmatch 'Az\.Accounts')

    # --- the real look-up: this computer has no address outside, a name that cannot exist is known to have none
    $ast = [Management.Automation.Language.Parser]::ParseFile($Engine, [ref]$null, [ref]$null)
    . ([scriptblock]::Create($ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Resolve-HostAddress' }, $true).Extent.Text))
    $r = Resolve-HostAddress 'localhost', '192.0.2.10', '192.0.2.10'
    Check 'look-up: loopback does not count, an address stays, nothing twice' ($r.Count -eq 2 -and -not @($r['localhost']).Count -and "$($r['192.0.2.10'])" -eq '192.0.2.10' -and (Resolve-HostAddress @()).Count -eq 0)

    # --- causes of failures, with messages as they really come
    $ast = [Management.Automation.Language.Parser]::ParseFile($Engine, [ref]$null, [ref]$null)
    . ([scriptblock]::Create($ast.Find({ param($a) $a -is [Management.Automation.Language.FunctionDefinitionAst] -and $a.Name -eq 'Get-FailureKind' }, $true).Extent.Text))
    $kinds = @(
        @('names', "Names already covered by a star name: mail.contoso.com. Let's Encrypt refuses an order with both."),
        @('server', 'Certificate installation failed on: EX02. The previous certificate was left in place there.'),
        @('codeExpired', 'Device code expired before sign-in completed.'), @('declined', 'Device code login failed: authorization_declined The remote server returned an error: (400) Bad Request.'),
        @('rights', 'PUT ... failed (403): {"error":{"code":"AuthorizationFailed","message":"The client does not have authorization"}}'), @('zone', "No Azure DNS zone found for 'mail.contoso.com' (searched 2 subscription(s))."),
        @('rateLimit', 'too many certificates (5) already issued for this exact set of identifiers in the last 168h0m0s, retry after 2026-12-26 10:00:00 UTC'),
        @('caa', 'Authorization invalid for contoso.com: CAA record for contoso.com prevents issuance'), @('validation', 'Authorization invalid for contoso.com: DNS problem: NXDOMAIN looking up TXT for _acme-challenge.contoso.com'),
        @('credentials', "No DNS credentials available for provider 'Cloudflare'. Enter them in AcmeExchange.exe and try again."), @('dnsLogin', 'The remote server returned an error: (401) Unauthorized.'),
        @('pfxPassword', 'Could not open mail.pfx: The specified network password is not correct. Wrong password, or the file is not a PFX.'), @('pfxChain', 'Chain for mail.pfx is incomplete - an intermediate certificate is missing.'),
        @('pfxDate', 'mail.pfx expired on 2026-01-01 - refusing to install it.'), @('pfxKey', 'mail.pfx contains no certificate with a private key.'), @('pfxMissing', 'No *.pfx in C:\Tools\AcmeExchange\pfx.'),
        @('exchange', 'Exchange management tools not found on this machine.'), @('network', "The remote name could not be resolved: 'acme-v02.api.letsencrypt.org'"), @('other', 'Object reference not set'))
    $wrong = @($kinds | Where-Object { (Get-FailureKind $_[1]) -ne $_[0] } | ForEach-Object { "$($_[0])->$(Get-FailureKind $_[1])" })
    Check "causes of $($kinds.Count) error messages $wrong" (-not $wrong.Count)
    Check 'nothing outside the test folder' (-not (Test-Path 'C:\Program Files\AcmeExchange\issued.pfx') -and (Test-Path "$work\Programs"))
} finally { Remove-Item $work -Recurse -Force -ErrorAction SilentlyContinue; $env:ACMETEST_DIR = $null }
Write-Output "  $script:pass passed, $script:fail failed"
if ($script:fail) { exit 1 }
