<#
.SYNOPSIS
    Functions for the public folder migration scripts.

.DESCRIPTION
    Loaded by Migrate-PublicFolders.ps1 and Migrate-PublicFolders-BatchLevel1.ps1, not started on its own.
    Contains EWS access with the EWS Managed API, folder and item copying, address moves and the certificate check.
    Certificates are validated; Connect-Exchange -SkipCertificateCheck accepts an invalid one for the Exchange host only.

.NOTES
    Based on EWS scripts by Glen Scales, adapted by Alexander Zarenko.
#>


function Install-EwsManagedApi {
    # Lädt Microsoft.Exchange.WebServices.dll nach Rückfrage aus dem offiziellen NuGet-Paket in $Folder.
    # Dorthin kommt sie nur mit gültiger Signatur von Microsoft. Gibt den Pfad zurück, nichts bei "Nein".
    param([Parameter(Mandatory)][string]$Folder)
    if (-not (Test-ToolInteractive)) { return }
    if (-not (Read-ToolYesNo -DefaultYes -Prompt (Get-ToolText `
        "Die EWS Managed API (Microsoft.Exchange.WebServices.dll) fehlt. Jetzt das offizielle Paket von nuget.org laden und in '$Folder' ablegen?" `
        "The EWS Managed API (Microsoft.Exchange.WebServices.dll) is missing. Download the official package from nuget.org to '$Folder' now?"))) { return }
    $temp = Join-Path ([IO.Path]::GetTempPath()) ('ews-' + [guid]::NewGuid().ToString('N'))
    try {
        $null = New-Item -ItemType Directory -Path $temp -ErrorAction Stop
        [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
        $package = Join-Path $temp 'ews.zip'
        Invoke-WebRequest -UseBasicParsing -OutFile $package -ErrorAction Stop `
            -Uri 'https://api.nuget.org/v3-flatcontainer/microsoft.exchange.webservices/2.2.0/microsoft.exchange.webservices.2.2.0.nupkg'
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $file = Join-Path $temp 'Microsoft.Exchange.WebServices.dll'
        $zip = [IO.Compression.ZipFile]::OpenRead($package)
        try {
            $entry = $zip.Entries | Where-Object { $_.Name -eq 'Microsoft.Exchange.WebServices.dll' } | Select-Object -First 1
            if (-not $entry) { throw (Get-ToolText 'Das Paket enthält die DLL nicht.' 'The package does not contain the DLL.') }
            [IO.Compression.ZipFileExtensions]::ExtractToFile($entry, $file)
        } finally { $zip.Dispose() }
        $signature = Get-AuthenticodeSignature -LiteralPath $file
        if ("$($signature.Status)" -ne 'Valid' -or "$($signature.SignerCertificate.Subject)" -notmatch '(^|,\s*)O=Microsoft Corporation(,|$)') {
            throw (Get-ToolText "Die DLL trägt keine gültige Signatur von Microsoft ($($signature.Status)) und wird nicht benutzt." `
                                "The DLL has no valid Microsoft signature ($($signature.Status)) and is not used.")
        }
        $null = New-Item -ItemType Directory -Path $Folder -Force -ErrorAction Stop
        Copy-Item -LiteralPath $file -Destination $Folder -Force -ErrorAction Stop
        return (Join-Path $Folder 'Microsoft.Exchange.WebServices.dll')
    } catch {
        throw (Get-ToolText "Die EWS Managed API ließ sich nicht laden: $($_.Exception.Message)" "The EWS Managed API could not be downloaded: $($_.Exception.Message)")
    } finally { Remove-Item -LiteralPath $temp -Recurse -Force -ErrorAction SilentlyContinue }
}

function Load-EWSManagedAPI {
    [CmdletBinding()]
    param(
        # Optional explicit path to Microsoft.Exchange.WebServices.dll
        [string]$DllPath
    )

    # Check if EWS assembly is already loaded in current AppDomain (don't reload)
    $loaded = [AppDomain]::CurrentDomain.GetAssemblies() |
              Where-Object { $_.GetName().Name -eq 'Microsoft.Exchange.WebServices' }
    if ($loaded) {
        Write-Verbose ("EWS already loaded: {0}" -f ($loaded | Select-Object -First 1 -Expand Location))
        return
    }

    # Build ordered list of candidate DLL locations.
    # Preference order: explicit param > env var > script dir / lib subfolder
    # (NuGet-style install) > legacy MSI registry path.
    $candidates = New-Object System.Collections.Generic.List[string]
    if ($DllPath)            { $candidates.Add($DllPath) }
    if ($env:EWS_MANAGED_API_DLL) { $candidates.Add($env:EWS_MANAGED_API_DLL) }
    $candidates.Add((Join-Path $PSScriptRoot 'Microsoft.Exchange.WebServices.dll'))
    $candidates.Add((Join-Path $PSScriptRoot 'lib\Microsoft.Exchange.WebServices.dll'))

    # Legacy: highest version from MSI registry entry (old web download)
    $key = 'Registry::HKEY_LOCAL_MACHINE\SOFTWARE\Microsoft\Exchange\Web Services'
    $ewsKey = Get-ChildItem -Path $key -ErrorAction SilentlyContinue |
              Sort-Object Name -Descending | Select-Object -First 1 -ExpandProperty Name
    if ($ewsKey) {
        $installDir = (Get-ItemProperty -Path "Registry::$ewsKey" -ErrorAction SilentlyContinue).'Install Directory'
        if ($installDir) {
            $candidates.Add((Join-Path $installDir 'Microsoft.Exchange.WebServices.dll'))
        }
    }

    # Every Exchange server has a copy in its Bin folder
    if ($env:ExchangeInstallPath) { $candidates.Add((Join-Path $env:ExchangeInstallPath 'Bin\Microsoft.Exchange.WebServices.dll')) }

    foreach ($dll in $candidates) {
        if ($dll -and (Test-Path $dll)) {
            # Add-Type -Path loads the assembly into the AppDomain (correct for a
            # plain .NET assembly; Import-Module would treat it as a binary module)
            Add-Type -Path $dll -ErrorAction Stop
            Write-Verbose ("EWS Managed API loaded from: {0}" -f $dll)
            return
        }
    }

    # The question needs the start block of the main scripts; loaded on its own, this file only reports.
    $dll = if (Get-Command Test-ToolInteractive -ErrorAction SilentlyContinue) { Install-EwsManagedApi -Folder (Join-Path $PSScriptRoot 'lib') }
    if ($dll) {
        Add-Type -Path $dll -ErrorAction Stop
        return
    }
    throw (Get-ToolText `
        ("EWS Managed API (Microsoft.Exchange.WebServices.dll) nicht gefunden. " +
        "Sie liegt im Bin-Ordner jedes Exchange-Servers. Von dort oder aus dem NuGet-Paket " +
        "Microsoft.Exchange.WebServices in einen 'lib'-Ordner neben den Skripten kopieren, oder `$env:EWS_MANAGED_API_DLL auf den vollständigen Pfad setzen. " +
        "Siehe README für Details.") `
        ("EWS Managed API (Microsoft.Exchange.WebServices.dll) not found. " +
        "It is in the Bin folder of every Exchange server. Copy it from there or from the NuGet package " +
        "Microsoft.Exchange.WebServices to a 'lib' folder next to the scripts, or set `$env:EWS_MANAGED_API_DLL to its full path. " +
        "See README for details."))
}

function Enable-HostCertificateBypass {
    <#
      Accepts invalid server certificates ONLY for the given host names (e.g. a self-signed
      Exchange certificate). Every other host - including Microsoft sign-in endpoints - is still
      validated. The EWS Managed API offers no per-request hook, so the process-wide callback is
      used, restricted by host and reset by Restore-CertificateValidation.
    #>
    [CmdletBinding()]
    param([Parameter(Mandatory=$true)][string[]]$HostName)
    if ($null -eq $script:CertBypassHosts) {
        $script:CertBypassHosts = New-Object 'System.Collections.Generic.HashSet[string]' ([System.StringComparer]::OrdinalIgnoreCase)
        $script:CertCallbackBefore = [System.Net.ServicePointManager]::ServerCertificateValidationCallback
        $allowed = $script:CertBypassHosts   # captured by the closure; later Add() calls stay visible
        [System.Net.ServicePointManager]::ServerCertificateValidationCallback = {
            param($sender, $certificate, $chain, $sslPolicyErrors)
            if ($sslPolicyErrors -eq [System.Net.Security.SslPolicyErrors]::None) { return $true }
            $request = $sender -as [System.Net.HttpWebRequest]
            return ($null -ne $request -and $allowed.Contains($request.RequestUri.Host))
        }.GetNewClosure()
    }
    foreach ($h in $HostName) { if ($h) { [void]$script:CertBypassHosts.Add($h) } }
    Write-Verbose ("Certificate check skipped for: {0}" -f (@($script:CertBypassHosts) -join ', '))
}

function Restore-CertificateValidation {
    # Puts back whatever callback was active before Enable-HostCertificateBypass.
    if ($null -eq $script:CertBypassHosts) { return }
    [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $script:CertCallbackBefore
    $script:CertBypassHosts = $null
    $script:CertCallbackBefore = $null
}

function Test-CertificateFailure {
    # True if the exception chain shows a TLS certificate validation failure.
    param($ErrorRecord)
    $e = if ($ErrorRecord -is [System.Management.Automation.ErrorRecord]) { $ErrorRecord.Exception } else { $ErrorRecord }
    while ($e) {
        if ($e -is [System.Security.Authentication.AuthenticationException]) { return $true }
        if ($e -is [System.Net.WebException] -and $e.Status -eq [System.Net.WebExceptionStatus]::TrustFailure) { return $true }
        $e = $e.InnerException
    }
    return $false
}

function Connect-Exchange {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$MailboxName,
        [Parameter()][string]$Url,
        # Accept an invalid (e.g. self-signed) certificate, but only for the Exchange host(s) used here.
        [switch]$SkipCertificateCheck
    )
    Load-EWSManagedAPI

    if ($SkipCertificateCheck) {
        $hosts = @('localhost', $env:COMPUTERNAME)
        try { $hosts += [System.Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName } catch {}
        if ($Url) { $hosts += ([System.Uri]$Url).Host }
        else {
            $domain = ($MailboxName -split '@')[-1]
            $hosts += @("autodiscover.$domain", $domain)
        }
        Enable-HostCertificateBypass -HostName $hosts
    }

    $ExchangeVersion = [Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2010_SP2
    $service = New-Object Microsoft.Exchange.WebServices.Data.ExchangeService($ExchangeVersion)
    $service.UseDefaultCredentials = $true

    if ($Url) {
        $uri = [System.Uri]$Url
        $service.Url = $uri
    } else {
        # 1) Try Autodiscover with WIA
        try {
            $service.AutodiscoverUrl($MailboxName, { $true })
        } catch {
            # 2) Fallback: Script runs on Exchange server itself.
            #    Autodiscover often fails (no SCP, loopback, no DNS record).
            #    Use local EWS endpoint directly. Try localhost first
            #    because it avoids Kerberos loopback 401.
            Write-Warning ((Get-ToolText "Autodiscover gescheitert ({0}). Versuche lokale EWS-Endpunkte." "Autodiscover failed ({0}). Trying local EWS endpoints.") -f $_.Exception.Message)

            $fqdn = $null
            try { $fqdn = [System.Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName } catch {}

            $candidates = New-Object System.Collections.Generic.List[string]
            $candidates.Add("https://localhost/EWS/Exchange.asmx")
            if ($fqdn) { $candidates.Add(("https://{0}/EWS/Exchange.asmx" -f $fqdn)) }

            $connected = $false
            foreach ($candidate in $candidates) {
                try {
                    $service.Url = [System.Uri]$candidate
                    # Inexpensive validation: bind root folder of admin mailbox
                    $testId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
                        [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $MailboxName
                    )
                    [void][Microsoft.Exchange.WebServices.Data.Folder]::Bind($service, $testId)
                    Write-Host ((Get-ToolText "Mit EWS über Ausweich-URL [{0}] verbunden" "Connected to EWS via fallback URL [{0}]") -f $candidate) -ForegroundColor DarkGray
                    $connected = $true
                    break
                } catch {
                    Write-Verbose ("Fallback URL [{0}] failed: {1}" -f $candidate, $_.Exception.Message)
                    $service.Url = $null
                }
            }
            if (-not $connected) {
                throw ((Get-ToolText "Verbindung zu EWS gescheitert. Bitte -Url ausdrücklich angeben (z.B. https://localhost/EWS/Exchange.asmx). Postfach: '{0}'" "Connection to EWS failed. Please specify -Url explicitly (e.g., https://localhost/EWS/Exchange.asmx). Mailbox: '{0}'") -f $MailboxName)
            }
        }
    }

    if (-not $service.Url) { throw ((Get-ToolText "Fehler beim Verbinden mit EWS (Postfach '{0}')." "Error connecting to EWS (Mailbox '{0}').") -f $MailboxName) }
    # Autodiscover may have returned a host that was not known beforehand.
    if ($SkipCertificateCheck) { Enable-HostCertificateBypass -HostName $service.Url.Host }
    return $service
}

function Resolve-MailboxSmtp {
    # WindowsEmailAddress may be empty on newly created mailboxes, then PrimarySmtpAddress counts.
    param($Mailbox)
    $smtp = $null
    if ($Mailbox.WindowsEmailAddress -and $Mailbox.WindowsEmailAddress.Address) { $smtp = $Mailbox.WindowsEmailAddress.Address }
    if ([string]::IsNullOrWhiteSpace($smtp) -and $Mailbox.PrimarySmtpAddress) { $smtp = $Mailbox.PrimarySmtpAddress.ToString() }
    return $smtp
}

function Get-AdminMailboxSmtp {
    # Address of the mailbox of the running account; EWS needs one.
    param([Parameter(Mandatory)][string]$Identity)
    $mailbox = Get-Mailbox -Identity $Identity -ErrorAction SilentlyContinue
    if (-not $mailbox) { throw ((Get-ToolText "Admin-Postfach '{0}' nicht gefunden (die EWS-Verbindung braucht ein Postfach)." "Admin mailbox '{0}' not found (EWS connection requires a mailbox).") -f $Identity) }
    $smtp = Resolve-MailboxSmtp -Mailbox $mailbox
    if ([string]::IsNullOrWhiteSpace($smtp)) { throw ((Get-ToolText "Die SMTP-Adresse des Admin-Postfachs '{0}' ließ sich nicht ermitteln." "Could not determine SMTP address for admin mailbox '{0}'.") -f $Identity) }
    return $smtp
}

function Get-EwsCandidate {
    # EWS addresses to try: this server first (short name, FQDN), then the internal addresses set in Exchange.
    # An address behind a load balancer is often refused on the server itself (loopback check), so it comes last.
    $urls = @("https://$env:COMPUTERNAME/EWS/Exchange.asmx")
    try { $urls += "https://{0}/EWS/Exchange.asmx" -f [System.Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName } catch { Write-Verbose $_.Exception.Message }
    try {
        $urls += Get-WebServicesVirtualDirectory -ADPropertiesOnly -ErrorAction Stop |
            Sort-Object { "$($_.Server)" -ne $env:COMPUTERNAME } | ForEach-Object { "$($_.InternalUrl)" } | Where-Object { $_ }
    } catch { Write-Verbose ("EWS addresses not readable from Exchange: {0}" -f $_.Exception.Message) }
    $urls | Select-Object -Unique
}

function Test-EwsUrl {
    # Nothing when the server answers EWS requests of this account, otherwise the error.
    param([string]$MailboxSmtp, [string]$Url, [switch]$SkipCertificateCheck)
    try {
        $service = if ($SkipCertificateCheck) { Connect-Exchange -MailboxName $MailboxSmtp -Url $Url -SkipCertificateCheck }
                   else { Connect-Exchange -MailboxName $MailboxSmtp -Url $Url }
        $id = New-Object Microsoft.Exchange.WebServices.Data.FolderId([Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $MailboxSmtp)
        [void][Microsoft.Exchange.WebServices.Data.Folder]::Bind($service, $id)
    } catch {
        # A response with an EWS error comes from a working endpoint
        for ($e = $_.Exception; $e; $e = $e.InnerException) { if ($e.GetType().Name -eq 'ServiceResponseException') { return } }
        return $_
    }
}

function Find-EwsUrl {
    # First EWS address that answers; with -Url only this one is tried. A certificate problem is thrown
    # unchanged, so that the caller can recognise it with Test-CertificateFailure.
    param([Parameter(Mandatory)][string]$MailboxSmtp, [string]$Url, [switch]$SkipCertificateCheck)
    $certificate = $null; $last = $null
    foreach ($candidate in @(if ($Url) { $Url } else { Get-EwsCandidate })) {
        $problem = if ($SkipCertificateCheck) { Test-EwsUrl -MailboxSmtp $MailboxSmtp -Url $candidate -SkipCertificateCheck }
                   else { Test-EwsUrl -MailboxSmtp $MailboxSmtp -Url $candidate }
        if (-not $problem) { Write-Verbose ("EWS endpoint: {0}" -f $candidate); return $candidate }
        Write-Verbose ("EWS endpoint {0} not usable: {1}" -f $candidate, $problem.Exception.Message)
        if (-not $certificate -and (Test-CertificateFailure $problem)) { $certificate = $problem }
        $last = "{0}: {1}" -f $candidate, $problem.Exception.Message
    }
    if ($certificate) { throw $certificate }
    throw ((Get-ToolText "Keine EWS-Adresse antwortet. Die richtige mit -Url angeben, z.B. https://ex01.contoso.com/EWS/Exchange.asmx. Letzter Versuch: {0}" "No EWS address answers. Pass the right one with -Url, e.g. https://ex01.contoso.com/EWS/Exchange.asmx. Last attempt: {0}") -f $last)
}

function Get-TargetMailboxName {
    # Name of the target mailbox derived from the last part of the folder path.
    param([string]$PublicFolderPath)
    $last = ($PublicFolderPath.Split("\") | Select-Object -Last 1)
    if ([string]::IsNullOrWhiteSpace($last)) { $last = "ROOT" }
    return ("PF_{0}" -f $last) `
        -ireplace 'ä','ae' -ireplace 'ö','oe' -ireplace 'ü','ue' -ireplace 'ß','ss' `
        -ireplace ' ', '' -ireplace '\\','_'
}

function Format-ToolCommand {
    # The command line for a set of parameters, ready to copy.
    param([string]$Script, [System.Collections.IDictionary]$Arguments)
    $quote = { "'" + ("$args" -replace "'", "''") + "'" }
    $parts = foreach ($name in $Arguments.Keys) {
        $value = $Arguments[$name]
        if ($value -is [switch] -or $value -is [bool]) { if ($value) { "-$name" } }
        elseif ($value -is [array]) { "-$name " + (@($value | ForEach-Object { & $quote $_ }) -join ',') }
        elseif ($value -is [ValueType]) { "-$name $value" }
        else { "-$name " + (& $quote $value) }
    }
    return (@(".\$Script") + @($parts)) -join ' '
}

function Test-StopRequest {
    # Start-PublicFolderMigration.ps1 asks a running script to stop by creating this file.
    # The script finishes the current item or folder first.
    return [bool]($env:PFMIG_STOP_FILE -and (Test-Path -LiteralPath $env:PFMIG_STOP_FILE))
}

function ConvertTo-ByteCount {
    # Bytes of an Exchange size such as "36 MB (37,748,736 bytes)", nothing for Unlimited or an unknown text.
    param($Size)
    if ("$Size" -match '\(([\d.,\s\u00A0\u202F]+)bytes\)') { return [long]($Matches[1] -replace '\D', '') }
}

function Format-ByteSize {
    param([double]$Bytes)
    $text = if ($Bytes -ge 1GB) { '{0:0.0} GB', ($Bytes / 1GB) } elseif ($Bytes -ge 1MB) { '{0:0.0} MB', ($Bytes / 1MB) } else { '{0:0} KB', ([math]::Ceiling($Bytes / 1KB)) }
    return [string]::Format([Globalization.CultureInfo]::InvariantCulture, $text[0], $text[1])
}

function Get-FolderItemSummary {
    # Number and sizes of the items in one public folder. Reads ids and sizes only and throws if a page is missing,
    # so that a partial answer never looks like the whole folder.
    param(
        [Parameter(Mandatory)]$Service,
        [Parameter(Mandatory)][string]$FolderPath,
        [Parameter(Mandatory)][string]$AdminMailboxSmtp,
        [string]$AutodiscoverUrl,
        [long]$MaxItemSize,
        [long]$MailboxLimit
    )
    foreach ($hdr in 'X-AnchorMailbox', 'X-PublicFolderMailbox') { if ($Service.HttpHeaders.ContainsKey($hdr)) { [void]$Service.HttpHeaders.Remove($hdr) } }
    Get-PublicFolderRoutingHeader -Service $Service -MailboxName $AdminMailboxSmtp -Header 'X-AnchorMailbox' -AutodiscoverUrl $AutodiscoverUrl
    $id = PublicFolderIdFromPath -Service $Service -FolderPath $FolderPath -SmtpAddress $AdminMailboxSmtp -AutodiscoverUrl $AutodiscoverUrl
    if (-not $id) { throw (Get-ToolText 'Der Ordner wurde über EWS nicht gefunden.' 'The folder was not found over EWS.') }
    $folderId = New-Object Microsoft.Exchange.WebServices.Data.FolderId($id)
    $view = New-Object Microsoft.Exchange.WebServices.Data.ItemView(1000)
    $view.PropertySet = New-Object Microsoft.Exchange.WebServices.Data.PropertySet([Microsoft.Exchange.WebServices.Data.BasePropertySet]::IdOnly)
    [void]$view.PropertySet.Add([Microsoft.Exchange.WebServices.Data.ItemSchema]::Size)
    $sum = [pscustomobject]@{ Items = 0; Bytes = [long]0; Largest = [long]0; Over = 0; OverMailbox = 0 }
    do {
        $page = $Service.FindItems($folderId, $view)
        foreach ($item in $page.Items) {
            $size = [long]$item.Size
            $sum.Items++; $sum.Bytes += $size
            if ($size -gt $sum.Largest) { $sum.Largest = $size }
            if ($size -gt $MaxItemSize) { $sum.Over++ }
            if ($MailboxLimit -and $size -gt $MailboxLimit) { $sum.OverMailbox++ }
        }
        if ($page.MoreAvailable -and -not $page.Items.Count) { throw (Get-ToolText 'Der Server kündigte weitere Elemente an, lieferte aber keine.' 'The server announced more items but returned none.') }
        $view.Offset += $page.Items.Count
    } while ($page.MoreAvailable)
    return $sum
}

function Get-MigrationSize {
    # Number and sizes of the items below one source, for the plan. Folders that cannot be read are listed in
    # NotRead with the reason. The size limit of the target mailbox counts if the mailbox exists.
    param(
        [Parameter(Mandatory)][object[]]$Folders,
        [Parameter(Mandatory)][string]$AdminMailboxSmtp,
        [Parameter(Mandatory)][string]$Url,
        [switch]$SkipCertificateCheck,
        [Parameter(Mandatory)][long]$MaxItemSize,
        $Mailbox
    )
    $limits = @(if ($Mailbox) { ConvertTo-ByteCount $Mailbox.MaxSendSize; ConvertTo-ByteCount $Mailbox.MaxReceiveSize }) | Where-Object { $_ }
    $mailboxLimit = [long]($limits | Measure-Object -Minimum).Minimum
    $result = [pscustomobject]@{ Folders = $Folders.Count; Items = 0; Bytes = [long]0; Largest = [long]0; Over = 0; MaxItemSize = $MaxItemSize; MailboxLimit = $mailboxLimit; OverMailbox = 0; NotRead = @() }
    $service = Connect-Exchange -MailboxName $AdminMailboxSmtp -Url $Url -SkipCertificateCheck:$SkipCertificateCheck
    $autodiscover = Resolve-AutodiscoverUrl -Service $service
    $done = 0
    foreach ($f in $Folders) {
        $path = $f.ParentPath.TrimEnd('\') + '\' + $f.Name
        Write-Progress -Activity 'Reading item sizes' -Status $path -PercentComplete (100 * $done++ / $Folders.Count)
        try {
            $sum = Get-FolderItemSummary -Service $service -FolderPath $path -AdminMailboxSmtp $AdminMailboxSmtp -AutodiscoverUrl $autodiscover -MaxItemSize $MaxItemSize -MailboxLimit $mailboxLimit
            foreach ($n in 'Items', 'Bytes', 'Over', 'OverMailbox') { $result.$n += $sum.$n }
            $result.Largest = [math]::Max($result.Largest, $sum.Largest)
        } catch { $result.NotRead += "{0}: {1}" -f $path, $_.Exception.Message }
    }
    Write-Progress -Activity 'Reading item sizes' -Completed
    return $result
}

function Format-MigrationSize {
    # The lines of the plan about number and size of the items.
    param([Parameter(Mandatory)]$Size)
    $limit = Format-ByteSize $Size.MaxItemSize
    if ($Size.NotRead.Count -ge $Size.Folders) {
        Get-ToolText "Elemente     : konnte nicht ermittelt werden ($($Size.NotRead[0]))" "Items        : could not be determined ($($Size.NotRead[0]))"
        Get-ToolText "Über Grenze  : unbekannt; Elemente über $limit werden übersprungen und gelistet (-MaxItemSize)" "Over limit   : not known; items over $limit are skipped and listed (-MaxItemSize)"
    } else {
        (Get-ToolText "Elemente     : {0}, {1}" "Items        : {0}, {1}") -f $Size.Items, (Format-ByteSize $Size.Bytes)
        (Get-ToolText "Größtes Elem.: {0}" "Largest item : {0}") -f $(if ($Size.Items) { Format-ByteSize $Size.Largest } else { Get-ToolText 'keine Elemente' 'no items' })
        (Get-ToolText "Über Grenze  : {0} Element(e) über {1} werden übersprungen und gelistet (-MaxItemSize)" "Over limit   : {0} item(s) over {1} are skipped and listed (-MaxItemSize)") -f $Size.Over, $limit
        if ($Size.NotRead.Count) { (Get-ToolText "UNVOLLSTÄNDIG: {0} von {1} Ordnern nicht lesbar, es könnte mehr und größere Elemente geben. {2}" "INCOMPLETE   : {0} of {1} folders could not be read, there may be more and larger items. {2}") -f $Size.NotRead.Count, $Size.Folders, $Size.NotRead[0] }
    }
    if ($Size.MailboxLimit) {
        (Get-ToolText "Postfachgrenze: {0} (MaxSendSize/MaxReceiveSize), {1} Element(e) sind größer. Exchange kann sie ablehnen, dann werden sie als fehlgeschlagen gelistet." "Mailbox limit: {0} (MaxSendSize/MaxReceiveSize), {1} item(s) are larger. Exchange may refuse them, then they are listed as failed.") -f (Format-ByteSize $Size.MailboxLimit), $Size.OverMailbox
    }
}

function Read-EwsUrl {
    # Finds an EWS address that works and asks if there is none or its certificate is not trusted.
    # Returns Url and SkipCertificateCheck, nothing on cancel.
    param([Parameter(Mandatory)][string]$MailboxSmtp, [string]$Url, [switch]$SkipCertificateCheck)
    $skip = [bool]$SkipCertificateCheck
    while ($true) {
        try { return [pscustomobject]@{ Url = (Find-EwsUrl -MailboxSmtp $MailboxSmtp -Url $Url -SkipCertificateCheck:$skip); SkipCertificateCheck = $skip } }
        catch {
            Write-Host ("  {0}" -f $_.Exception.Message) -ForegroundColor Yellow
            if (-not $skip -and (Test-CertificateFailure $_)) {
                if (-not (Read-ToolYesNo -Prompt (Get-ToolText 'Dem Zertifikat des Exchange-Servers wird nicht vertraut oder es hat einen anderen Namen. Für diesen Server in diesem Lauf annehmen?' 'The certificate of the Exchange server is not trusted or has another name. Accept it for this server in this run?'))) { return }
                $skip = $true
                continue
            }
            $Url = Read-ToolValue -Prompt (Get-ToolText 'EWS-Adresse, z.B. https://ex01.contoso.com/EWS/Exchange.asmx (Strg+C = abbrechen)' 'EWS address, e.g. https://ex01.contoso.com/EWS/Exchange.asmx (Ctrl+C = cancel)') `
                -Check { param($v) if ($v -notmatch '^https://[^/]+/') { Get-ToolText 'Die Adresse beginnt mit https:// und enthält den Servernamen.' 'The address starts with https:// and contains the server name.' } }
        }
    }
}

function Wait-RunEnd {
    # Keeps the window open after "Run with PowerShell". PowerShell itself would show an error only after the
    # wait, when the window closes, so it is shown before. Calls from another script of this folder never wait.
    param([string]$ErrorText)
    if ($toolPrompted) { return }
    if ($ErrorText -and [Environment]::CommandLine -match '\.ps1' -and [Environment]::CommandLine -notmatch '-noe') { Write-Host "`n$ErrorText" -ForegroundColor Red }
    Wait-ToolWindow
}

function Move-MailFolderAddress {
    <#
      Mail-disables a public folder and moves ALL of its addresses to the target mailbox.
      Exchange rejects an address that another recipient still has ("The proxy address ... is
      already being used by ..."), so the folder has to be disabled first. To make sure no
      address is lost on the way:
        - the addresses are written to a backup file before anything is changed,
        - they are assigned right after disabling, not at the end of the whole run,
        - they are added; addresses the mailbox already has are kept,
        - the LegacyExchangeDN of the folder is added as an X500 address,
        - the mailbox is read back; the function only returns when every address is there,
        - if that fails or the run is interrupted, the folder gets its addresses back
          (Restore-MailFolderAddress) before the run stops.
      Only a killed process or a lost connection leaves the folder without addresses;
      Undo-MailflowCutover then restores it from the backup file.
    #>
    param(
        [Parameter(Mandatory)]$MailFolder,
        [Parameter(Mandatory)][string]$FolderPath,
        [Parameter(Mandatory)][string]$MailboxName,
        [Parameter(Mandatory)][string]$BackupPath,
        [int]$Attempts = 40,
        [int]$WaitSeconds = 3
    )
    # As text including the type (SMTP:, smtp:, X500:). The AddressString property lacks the
    # type - an X500 address would no longer be one, and replies to old mails would bounce.
    $addresses = @($MailFolder.EmailAddresses | ForEach-Object { "$_" } | Where-Object { $_ })
    if (-not $addresses.Count) { throw (Get-ToolText "Keine Mailadressen für '$FolderPath' lesbar - der Ordner bleibt unverändert." "No mail addresses readable for '$FolderPath' - folder left unchanged.") }
    # Outlook addresses replies to internal mails by LegacyExchangeDN. It disappears with the mail
    # object; as an X500 address on the mailbox it keeps those replies deliverable.
    $legacy = "$($MailFolder.LegacyExchangeDN)"
    if ($legacy -and $addresses -notcontains "X500:$legacy") { $addresses += "X500:$legacy" }

    $mailbox = Get-Mailbox -Identity $MailboxName -ErrorAction Stop
    $before = @($mailbox.EmailAddresses | ForEach-Object { "$_" })
    $primary = "$($before | Where-Object { $_ -clike 'SMTP:*' } | Select-Object -First 1)"
    $rows = @($addresses | ForEach-Object {
        [pscustomobject]@{ FolderPath = $FolderPath; Address = $_; Mailbox = "$($mailbox.Guid)"; MailboxPrimary = $primary
                           OnMailboxBefore = ($before -contains $_); LegacyExchangeDN = $legacy }
    })
    $rows | Export-Csv -LiteralPath $BackupPath -Append -NoTypeInformation -Encoding UTF8 -ErrorAction Stop

    # Until Active Directory has replicated, Exchange may still report the addresses as in use.
    $missing = $addresses
    $lastError = ''
    $done = $false
    $restoreError = ''
    try {
        Disable-MailPublicFolder -Identity $MailFolder -Confirm:$false -ErrorAction Stop
        for ($i = 0; $i -le $Attempts; $i++) {
            if ($i -gt 0) { Start-Sleep -Seconds $WaitSeconds }
            try {
                $present = @((Get-Mailbox -Identity $MailboxName -ErrorAction Stop).EmailAddresses | ForEach-Object { "$_" })
                $missing = @($addresses | Where-Object { $present -notcontains $_ })
                if (-not $missing.Count) { $done = $true; return }
                if ($i -lt $Attempts) {
                    # Lower-case "smtp:" = secondary address; the primary one is set at the end of the run.
                    $add = [string[]]@($missing | ForEach-Object { $_ -replace '^smtp:', 'smtp:' })
                    Set-Mailbox -Identity $MailboxName -EmailAddresses @{ Add = $add } -EmailAddressPolicyEnabled:$false -ErrorAction Stop
                }
            } catch { $lastError = $_.Exception.Message }
        }
    } catch {
        $lastError = $_.Exception.Message
    } finally {
        # Also reached on Ctrl+C, where nothing after the loop runs any more.
        if (-not $done) {
            Write-Warning (Get-ToolText "Das Verschieben der Adressen von '$FolderPath' wurde nicht abgeschlossen. Gebe sie dem Ordner zurück ..." "Moving the addresses of '$FolderPath' did not finish. Giving them back to the folder ...")
            try { Restore-MailFolderAddress -Rows $rows -MailboxName $MailboxName -Attempts $Attempts -WaitSeconds $WaitSeconds }
            catch { $restoreError = $_.Exception.Message; Write-Warning $restoreError }
        }
    }
    $state = if ($restoreError) {
        (Get-ToolText "Der Ordner konnte NICHT wiederhergestellt werden ({0}). Erneut mit -RollbackCutover '{1}' ausführen." "The folder could NOT be restored ({0}). Run again with -RollbackCutover '{1}'.") -f $restoreError, $BackupPath
    } else { Get-ToolText 'Der Ordner hat seine Adressen zurück.' 'The folder has its addresses back.' }
    throw ((Get-ToolText "Die Adressen des Ordners '{0}' wurden nicht in das Postfach '{1}' verschoben: {2}. {3} {4} Alle Adressen des Ordners: {5}" "The addresses of folder '{0}' were not moved to mailbox '{1}': {2}. {3} {4} All addresses of the folder: {5}") -f `
           $FolderPath, $MailboxName, ($missing -join '; '), $lastError, $state, $BackupPath)
}

function Restore-MailFolderAddress {
    <#
      Gives a public folder the mail addresses listed in the rows of the backup file:
      mail-enables it if necessary, takes the addresses off the mailbox (except those the
      mailbox had before), sets them on the folder and reads the folder back. If the folder
      does not accept them, the mailbox gets them again. Throws if anything is missing.
      Not restored: Send-As rights and other settings of the former mail object.
    #>
    param(
        [Parameter(Mandatory)][object[]]$Rows,
        [Parameter(Mandatory)][string]$MailboxName,
        [int]$Attempts = 40,
        [int]$WaitSeconds = 3
    )
    $path = $Rows[0].FolderPath
    # Files of version 1.1.0 have the columns FolderPath and Address only.
    $own = @($Rows | Where-Object { "$($_.OnMailboxBefore)" -ne 'True' } | ForEach-Object { $_.Address })
    # An address the mailbox had before cannot have been on the folder as well; it stays there.
    $legacy = "$($Rows[0].LegacyExchangeDN)"

    $folder = $null
    try { $folder = Get-MailPublicFolder -Identity $path -ErrorAction Stop } catch { Write-Verbose $_.Exception.Message }
    if ($folder) {
        $has = @($folder.EmailAddresses | ForEach-Object { "$_" })
        # Never lost them. Its own LegacyExchangeDN is not in the address list of an untouched folder.
        if (-not @($own | Where-Object { $has -notcontains $_ -and $_ -ne "X500:$legacy" }).Count) { return }
    } else {
        Enable-MailPublicFolder -Identity $path -ErrorAction Stop | Out-Null
    }

    $taken = @()
    $lastError = ''
    for ($i = 0; $i -le $Attempts; $i++) {
        if ($i -gt 0) { Start-Sleep -Seconds $WaitSeconds }
        try {
            $present = @((Get-Mailbox -Identity $MailboxName -ErrorAction Stop).EmailAddresses | ForEach-Object { "$_" })
            $remove = @($present | Where-Object { $own -contains $_ })
            if ($remove.Count) {
                if ($remove -clike 'SMTP:*') {
                    # The primary address cannot be removed: the previous one becomes primary again.
                    $rest = @($present | Where-Object { $_ -like 'smtp:*' -and $own -notcontains $_ })
                    $new = @(@($rest | Where-Object { $_ -eq "$($Rows[0].MailboxPrimary)" }) + $rest)[0]
                    if (-not $new) { throw (Get-ToolText "Postfach '$MailboxName' hat keine andere SMTP-Adresse, die primär werden könnte." "Mailbox '$MailboxName' has no other SMTP address that could become primary.") }
                    Set-Mailbox -Identity $MailboxName -WindowsEmailAddress $new.Substring(5) -EmailAddressPolicyEnabled:$false -ErrorAction Stop
                }
                $lower = [string[]]@($remove | ForEach-Object { $_ -replace '^smtp:', 'smtp:' })
                Set-Mailbox -Identity $MailboxName -EmailAddresses @{ Remove = $lower } -EmailAddressPolicyEnabled:$false -ErrorAction Stop
                $taken += $lower
            }
            Set-MailPublicFolder -Identity $path -EmailAddresses ([string[]]$own) -EmailAddressPolicyEnabled:$false -ErrorAction Stop
            $has = @((Get-MailPublicFolder -Identity $path -ErrorAction Stop).EmailAddresses | ForEach-Object { "$_" })
            $missing = @($own | Where-Object { $has -notcontains $_ })
            if (-not $missing.Count) { return }
            $lastError = "missing: $($missing -join '; ')"
        } catch { $lastError = $_.Exception.Message }
    }
    if ($taken.Count) {
        try { Set-Mailbox -Identity $MailboxName -EmailAddresses @{ Add = [string[]]$taken } -ErrorAction Stop }
        catch { $lastError += " The mailbox did not take them back either: $($_.Exception.Message)" }
    }
    throw (Get-ToolText "Adressen des Ordners '$path' nicht wiederhergestellt: $lastError" "Addresses of folder '$path' not restored: $lastError")
}

function Undo-MailflowCutover {
    <#
      Restores every folder of a backup file written by -CutoverMailflow. A folder that fails
      does not stop the others; the function throws at the end. Can be repeated.
    #>
    [CmdletBinding(SupportsShouldProcess = $true)]
    param(
        [Parameter(Mandatory)][string]$BackupPath,
        [string]$MailboxName,
        [int]$Attempts = 40,
        [int]$WaitSeconds = 3
    )
    $rows = @(Import-Csv -LiteralPath $BackupPath -ErrorAction Stop | Where-Object { $_.FolderPath -and $_.Address })
    if (-not $rows.Count) { throw (Get-ToolText "Keine Adressen in '$BackupPath'." "No addresses in '$BackupPath'.") }
    $failed = @()
    foreach ($group in ($rows | Group-Object FolderPath)) {
        $target = if ($group.Group[0].Mailbox) { $group.Group[0].Mailbox } else { $MailboxName }
        if (-not $target) { throw (Get-ToolText "'$BackupPath' nennt das Postfach nicht (von Version 1.1.0 geschrieben). -TargetMailboxName ergänzen." "'$BackupPath' does not name the mailbox (written by version 1.1.0). Add -TargetMailboxName.") }
        if (Test-StopRequest) { $failed += "$($group.Name) and the following (stopped)"; break }
        if (-not $PSCmdlet.ShouldProcess("Public folder '$($group.Name)'", "Restore $($group.Count) mail address(es) from mailbox '$target'")) { continue }
        try {
            Restore-MailFolderAddress -Rows $group.Group -MailboxName $target -Attempts $Attempts -WaitSeconds $WaitSeconds
            Write-Host ((Get-ToolText "  {0}: Adressen wiederhergestellt" "  {0}: addresses restored") -f $group.Name) -ForegroundColor Green
        } catch { $failed += $group.Name; Write-Warning $_.Exception.Message }
    }
    if ($failed.Count) { throw ((Get-ToolText "Nicht wiederhergestellt: {0}. Die Ursache beheben und den Rückweg erneut ausführen." "Not restored: {0}. Correct the cause and run the rollback again.") -f ($failed -join ', ')) }
}

function Get-TargetOU {
    <#
      Determines target OU (complete DN) for mailbox creation.
      Logic:
        - If config file exists with saved DN, ask whether to use it for this run
        - If "No" or config missing, use Out-GridView selection
        - Without an operator it stops and names -OUforMBX
        - Selected OU is saved to config file
      Returns: DN string or $null on cancel
    #>
    [CmdletBinding()]
    param(
        [Parameter()][string]$ConfigPath,
        [Parameter()][string]$Title = (Get-ToolText "Postfach anlegen: OU für das deaktivierte Benutzerkonto wählen" "Mailbox creation: Select OU for disabled user account")
    )

    if (-not (Test-ToolInteractive)) { throw (Get-ToolText 'Es fehlt eine Angabe: OU für das neue Postfach. Ohne Rückfrage als Parameter -OUforMBX übergeben.' 'A value is missing: OU for the new mailbox. Without a prompt, pass it as parameter -OUforMBX.') }

    # 1) Read saved DN (if config exists)
    $savedDn = $null
    if ($ConfigPath -and (Test-Path $ConfigPath)) {
        try {
            $raw = (Get-Content -Path $ConfigPath -Raw -ErrorAction Stop).Trim()
            if (-not [string]::IsNullOrWhiteSpace($raw)) { $savedDn = $raw }
        } catch {
            Write-Warning ((Get-ToolText "OU-Konfiguration '{0}' konnte nicht gelesen werden: {1}" "Could not read OU config '{0}': {1}") -f $ConfigPath, $_.Exception.Message)
        }
    }

    # 2) Offer saved DN
    if ($savedDn) {
        Write-Host ((Get-ToolText "Gespeicherte Ziel-OU gefunden:`n    {0}" "Saved target OU found:`n    {0}") -f $savedDn) -ForegroundColor Cyan
        if (Read-ToolYesNo -Prompt (Get-ToolText 'Diese OU für das neue Postfach verwenden?' 'Use this OU for the new mailbox?') -DefaultYes) { return $savedDn }
    }

    # 3) OGV-Auswahl
    $ou = Get-OrganizationalUnit -ResultSize Unlimited -ErrorAction Stop | Select-Object DistinguishedName, Name |
          Out-GridView -OutputMode Single -Title $Title
    if (-not $ou) { return $null }
    $ouDn = $ou.DistinguishedName
    if ([string]::IsNullOrWhiteSpace($ouDn)) { return $null }

    # 4) Persist selection
    if ($ConfigPath) {
        try {
            Set-Content -Path $ConfigPath -Value $ouDn -Encoding UTF8 -ErrorAction Stop
            Write-Host ((Get-ToolText "Ziel-OU gespeichert in [{0}]" "Target OU saved in [{0}]") -f $ConfigPath) -ForegroundColor DarkGray
        } catch {
            Write-Warning ((Get-ToolText "OU konnte nicht in die Konfiguration '{0}' gespeichert werden: {1}" "Could not save OU to config '{0}': {1}") -f $ConfigPath, $_.Exception.Message)
        }
    }
    return $ouDn
}

function Test-EwsMailboxAccess {
    <#
      Actively checks whether the given EWS service can access the mailbox
      (bind to MsgFolderRoot). With retry because:
        - Newly created mailboxes must be provisioned in the Store first
        - RBAC/Impersonation configuration takes a few minutes to take effect
      Distinguishes TRANSIENT errors (wait and retry) from
      PERMANENT auth/impersonation errors (abort with diagnostic message immediately).
    #>
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Parameter(Mandatory=$true)][string]$MailboxSmtp,
        [Parameter()][int]$MaxAttempts = 12,
        [Parameter()][int]$DelaySeconds = 10,
        [Parameter()][string]$Context = 'Target mailbox'
    )

    $rootId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
        [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $MailboxSmtp
    )

    $lastMsg = $null
    for ($attempt = 1; $attempt -le $MaxAttempts; $attempt++) {
        if (Test-StopRequest) { throw (Get-ToolText 'Vom Benutzer gestoppt.' 'Stopped by the user.') }
        try {
            [void][Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $rootId)
            Write-Verbose ("EWS access to {0} [{1}] confirmed (attempt {2})." -f $Context, $MailboxSmtp, $attempt)
            return $true
        } catch {
            # Waiting does not help; unchanged, so that the caller recognises the certificate problem
            if (Test-CertificateFailure $_) { throw }
            $msg = $_.Exception.Message
            $lastMsg = $msg
            # Detect permanent auth/impersonation errors -> don't retry indefinitely
            $isAuth = $msg -match '(?i)401|Unauthorized|nicht autorisiert|ImpersonateUserDenied|ImpersonationFailed|ImpersonateUser|AccessDenied|Zugriff verweigert'
            if ($isAuth) {
                throw (Get-ToolText `
                      ("EWS-Zugriff auf {0} [{1}] verweigert (Authentifizierung/Impersonation). " +
                      "Bitte prüfen: Ist dem laufenden Konto die Rolle ApplicationImpersonation zugewiesen? " +
                      "(New-ManagementRoleAssignment -Name 'PFMig-Impersonation' -Role ApplicationImpersonation -User <admin>) " +
                      "Der RBAC-Cache kann ~15 Minuten zum Verteilen brauchen. Ursprünglicher Fehler: {2}") `
                      ("EWS access to {0} [{1}] denied (authentication/impersonation). " +
                      "Please verify: Is ApplicationImpersonation role assigned to the running account? " +
                      "(New-ManagementRoleAssignment -Name 'PFMig-Impersonation' -Role ApplicationImpersonation -User <admin>) " +
                      "RBAC cache may take ~15 minutes to propagate. Original error: {2}")) -f $Context, $MailboxSmtp, $msg
            }
            # Transient (mailbox not yet provisioned / store temporarily unavailable).
            # Discreet wait message on first attempt, details only with -Verbose.
            if ($attempt -eq 1) {
                Write-Host ((Get-ToolText "  Warte auf die Bereitstellung von {0} [{1}] (bis zu {2}s)..." "  Waiting for {0} [{1}] provisioning (up to {2}s)...") -f $Context, $MailboxSmtp, ($MaxAttempts * $DelaySeconds)) -ForegroundColor DarkGray
            }
            Write-Verbose ("EWS access not yet available (attempt {0}/{1}): {2}" -f $attempt, $MaxAttempts, $msg)
            Start-Sleep -Seconds $DelaySeconds
        }
    }

    $secs = $MaxAttempts * $DelaySeconds
    if ($lastMsg -match '(?i)temporarily unavailable|MailboxStoreUnavailable|failed to get the correct properties|vor(ü|ue)bergehend nicht verf(ü|ue)gbar') {
        # Store/database reports unavailability -> not a permission/impersonation problem.
        throw (Get-ToolText `
              ("EWS-Zugriff auf {0} [{1}] nach {2}s gescheitert: Der Postfach-Store/die Datenbank ist 'vorübergehend nicht verfügbar'. " +
              "Das ist KEIN Rechte-/Impersonation-Problem. Bitte prüfen: " +
              "Datenbank eingebunden? (Get-MailboxDatabase -Status | ft Name,Mounted)  " +
              "Dienst 'Microsoft Exchange Information Store' läuft? (Get-Service MSExchangeIS)  " +
              "Postfach im Store sichtbar? (Get-MailboxStatistics -Identity '{1}')  " +
              "Das Postfach existiert jetzt — ein erneuter Lauf überspringt das Anlegen und versucht den Zugriff direkt. " +
              "Hinweis: Läuft Exchange auf einem Domänencontroller, sind Store-Zeitüberschreitungen häufig (nicht unterstützte Einrichtung). " +
              "Letzter Fehler: {3}") `
              ("EWS access to {0} [{1}] failed after {2}s: mailbox store/database is 'temporarily unavailable'. " +
              "This is NOT a permission/impersonation problem. Please verify: " +
              "Database mounted? (Get-MailboxDatabase -Status | ft Name,Mounted)  " +
              "Service 'Microsoft Exchange Information Store' running? (Get-Service MSExchangeIS)  " +
              "Mailbox visible in store? (Get-MailboxStatistics -Identity '{1}')  " +
              "The mailbox now exists — re-running skips creation and tries access directly. " +
              "Note: If Exchange runs on a Domain Controller, store timeouts are common (unsupported setup). " +
              "Last error: {3}")) -f $Context, $MailboxSmtp, $secs, $lastMsg
    }
    throw (Get-ToolText `
          ("EWS-Zugriff auf {0} [{1}] nach {2}s gescheitert. Das Postfach ist vielleicht noch nicht vollständig bereitgestellt, oder Rechte/Impersonation fehlen. Letzter Fehler: {3}") `
          ("EWS access to {0} [{1}] failed after {2}s. Mailbox may not be fully provisioned yet, or permission/impersonation is missing. Last error: {3}")) -f $Context, $MailboxSmtp, $secs, $lastMsg
}

function Resolve-AutodiscoverUrl {
    <#
      Resolves the Autodiscover .svc URL. Order of precedence:
        1) Explicitly passed value
        2) From the (working) EWS service host -> same CAS serves
           EWS and Autodiscover, so reliable once EWS is connected
        3) If localhost/127.0.0.1: use FQDN of machine instead (avoids
           Kerberos loopback 401 on Autodiscover SOAP call)
      Returns: URL string or $null
    #>
    [CmdletBinding()]
    param(
        [Parameter()][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Parameter()][string]$AutodiscoverUrl
    )
    if ($AutodiscoverUrl) { return $AutodiscoverUrl }

    $hostName = $null
    if ($Service -and $Service.Url) { $hostName = $Service.Url.Host }
    if (-not $hostName -or $hostName -eq 'localhost' -or $hostName -eq '127.0.0.1') {
        try { $hostName = [System.Net.Dns]::GetHostEntry($env:COMPUTERNAME).HostName } catch {}
    }
    if ($hostName) { return ("https://{0}/autodiscover/autodiscover.svc" -f $hostName) }
    return $null
}

function Get-PublicFolderRoutingHeader {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Parameter(Mandatory=$true)][string]$MailboxName,
        [Parameter(Mandatory=$true)][string]$Header,
        [Parameter()][string]$AutodiscoverUrl
    )
    if ($Header -ne 'X-AnchorMailbox') { return }
    # Header schon gesetzt? Nichts zu tun.
    if ($Service.HttpHeaders.$Header) { return }

    $ExchangeVersion = [Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2013_SP1
    $resolvedUrl = Resolve-AutodiscoverUrl -Service $Service -AutodiscoverUrl $AutodiscoverUrl

    # Try multiple strategies in sequence (self-healing if one fails):
    #   1) Explicit/derived Autodiscover URL (no SCP)
    #   2) SCP lookup in AD (very reliable on domain-joined Exchange server)
    $strategies = New-Object System.Collections.ArrayList
    if ($resolvedUrl) { [void]$strategies.Add(@{ Url = $resolvedUrl; Scp = $false }) }
    [void]$strategies.Add(@{ Url = $null; Scp = $true })

    $pfi = $null
    $lastErr = $null
    foreach ($s in $strategies) {
        try {
            $ads = New-Object Microsoft.Exchange.WebServices.Autodiscover.AutodiscoverService($ExchangeVersion)
            $ads.UseDefaultCredentials = $true
            $ads.EnableScpLookup = [bool]$s.Scp
            $ads.RedirectionUrlValidationCallback = { $true }
            $ads.PreAuthenticate = $true
            $ads.KeepAlive = $false
            if ($s.Url) { $ads.Url = [System.Uri]$s.Url }

            $gsp = $ads.GetUserSettings($MailboxName, [Microsoft.Exchange.WebServices.Autodiscover.UserSettingName]::PublicFolderInformation)
            $val = $null
            if ($gsp.Settings.TryGetValue([Microsoft.Exchange.WebServices.Autodiscover.UserSettingName]::PublicFolderInformation, [ref]$val)) {
                $pfi = $val
                Write-Verbose ("PublicFolderInformation via Autodiscover (Url={0}, Scp={1}): {2}" -f $s.Url, $s.Scp, $pfi)
                break
            }
        } catch {
            $lastErr = $_.Exception.Message
            Write-Verbose ("Autodiscover attempt (Url={0}, Scp={1}) failed: {2}" -f $s.Url, $s.Scp, $lastErr)
        }
    }

    if ($pfi) {
        if (-not $Service.HttpHeaders.$Header) { $Service.HttpHeaders.Add($Header, $pfi) }
    } else {
        throw (Get-ToolText `
               ("PublicFolderInformation (X-AnchorMailbox) ließ sich nicht über Autodiscover ermitteln. " +
               "Bitte -AutodiscoverUrl ausdrücklich angeben (z.B. https://ex01.example.com/autodiscover/autodiscover.svc). " +
               "Letzter Fehler: $lastErr") `
               ("Could not determine PublicFolderInformation (X-AnchorMailbox) via Autodiscover. " +
               "Please specify -AutodiscoverUrl explicitly (e.g., https://ex01.example.com/autodiscover/autodiscover.svc). " +
               "Last error: $lastErr"))
    }
}

function Get-PublicFolderContentRoutingHeader {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,

        [Parameter(Mandatory=$true)]
        [string]$MailboxName,

        [Parameter(Mandatory=$true)]
        [string]$PfAddress,

        [Parameter()]
        [string]$AutodiscoverUrl
    )

    process {
        $ExchangeVersion = [Microsoft.Exchange.WebServices.Data.ExchangeVersion]::Exchange2013_SP1
        $ads = New-Object Microsoft.Exchange.WebServices.Autodiscover.AutodiscoverService($ExchangeVersion)
        $ads.Credentials = [System.Net.CredentialCache]::DefaultNetworkCredentials
        $ads.UseDefaultCredentials = $true
        $ads.EnableScpLookup = $false
        $ads.RedirectionUrlValidationCallback = { $true }
        $ads.PreAuthenticate = $true
        $ads.KeepAlive = $false

        # Prefer deriving URL from EWS host (reliable once EWS is connected)
        $resolvedUrl = Resolve-AutodiscoverUrl -Service $Service -AutodiscoverUrl $AutodiscoverUrl
        if ($resolvedUrl) {
            $ads.Url = [System.Uri]$resolvedUrl
        } else {
            # Last resort: let Autodiscover discover itself (SCP)
            $ads.EnableScpLookup = $true
            $null = $ads.GetUserSettings($MailboxName, [Microsoft.Exchange.WebServices.Autodiscover.UserSettingName]::AutoDiscoverSMTPAddress)
        }

        if (-not $ads.Url) {
            throw (Get-ToolText "Die Autodiscover-URL ließ sich nicht ermitteln. -AutodiscoverUrl angeben (z.B. https://ex01.example.com/autodiscover/autodiscover.svc)." "Autodiscover URL could not be determined. Provide -AutodiscoverUrl (e.g., https://ex01.example.com/autodiscover/autodiscover.svc).")
        }

        $xml = '<Autodiscover xmlns="http://schemas.microsoft.com/exchange/autodiscover/outlook/requestschema/2006"><Request>' +
               ("<EMailAddress>{0}</EMailAddress>" -f $PfAddress) +
               '<AcceptableResponseSchema>http://schemas.microsoft.com/exchange/autodiscover/outlook/responseschema/2006a</AcceptableResponseSchema>' +
               '</Request></Autodiscover>'

        $req = [System.Net.HttpWebRequest]::Create($ads.Url.ToString().Replace(".svc",".xml"))
        $bytes = [System.Text.Encoding]::UTF8.GetBytes($xml)
        $req.ContentLength = $bytes.Length
        $req.ContentType   = "text/xml"
        $req.UserAgent     = "Microsoft Office/16.0 (Windows NT 6.3; Microsoft Outlook 16.0.6001; Pro)"
        $req.Headers.Add("Translate","F")
        $req.Method        = "POST"
        $req.Credentials   = [System.Net.CredentialCache]::DefaultNetworkCredentials

        $stream = $req.GetRequestStream()
        $stream.Write($bytes,0,$bytes.Length)
        $stream.Close()

        $req.AllowAutoRedirect = $true   # follow Autodiscover redirects

        $resp = $req.GetResponse().GetResponseStream()
        $sr   = New-Object System.IO.StreamReader($resp)
        [xml]$xmlResp = $sr.ReadToEnd()

        if ($xmlResp.Autodiscover.Response.User.AutoDiscoverSMTPAddress) {
            $anchor = $xmlResp.Autodiscover.Response.User.AutoDiscoverSMTPAddress
            Write-Verbose ("Public Folder Content Routing Information Header : {0}" -f $anchor)
            $Service.HttpHeaders["X-AnchorMailbox"]      = $anchor
            $Service.HttpHeaders["X-PublicFolderMailbox"] = $anchor
        }
    }
}

function Get-FolderFromPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)][string]$FolderPath,
        [Parameter(Mandatory=$true)][string]$MailboxName,
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Parameter()][Microsoft.Exchange.WebServices.Data.PropertySet]$PropertySet
    )

    # Bind to MsgFolderRoot of target mailbox
    $rootId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
        [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $MailboxName
    )

    # EARLY RETURN for root
    if ([string]::IsNullOrEmpty($FolderPath) -or $FolderPath -eq '\') {
        return [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service,$rootId)
    }

    $tf = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service,$rootId)

    # Split path safely: remove leading/trailing "\" and empty segments.
    # Explicit [string[]] typing + cast per element: prevents PS 5.1
    # from coercing single-element Where-Object output to scalar/boolean.
    [string[]]$segments = $FolderPath.Trim('\').Split('\') | Where-Object { $_ -ne '' } | ForEach-Object { [string]$_ }

    foreach ($seg in $segments) {
        $fv = New-Object Microsoft.Exchange.WebServices.Data.FolderView(1)
        if ($PropertySet) { $fv.PropertySet = $PropertySet }
        $sf = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
            [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $seg
        )
        # Retry loop: EWS doesn't always see newly created folders immediately
        $res = $null
        for ($attempt = 1; $attempt -le 5; $attempt++) {
            $res = $Service.FindFolders($tf.Id, $sf, $fv)
            if ($res.TotalCount -gt 0) { break }
            Write-Verbose ("Get-FolderFromPath: Segment '{0}' not yet visible, waiting 2s (attempt {1}/5)..." -f $seg, $attempt)
            Start-Sleep -Seconds 2
        }
        if ($res.TotalCount -gt 0) {
            foreach ($f in $res.Folders) { $tf = $f }
        } else {
            Write-Warning ((Get-ToolText "Get-FolderFromPath: Segment '{0}' im Pfad '{1}' nicht gefunden." "Get-FolderFromPath: Segment '{0}' in path '{1}' not found.") -f $seg, $FolderPath)
            return $null
        }
    }

    if ($tf -ne $null) { return [Microsoft.Exchange.WebServices.Data.Folder]$tf }
    throw (Get-ToolText "Ordner nicht gefunden" "Folder Not found")
}

function PublicFolderIdFromPath {
    [CmdletBinding()]
    param(
        [Parameter(Mandatory=$true)]
        [Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,

        [Parameter(Mandatory=$true)]
        [string]$FolderPath,

        [Parameter(Mandatory=$true)]
        [string]$SmtpAddress,

        [Parameter()]
        [string]$AutodiscoverUrl
    )

    process {
        # 1) Ensure X-AnchorMailbox header is set
        if (-not $Service.HttpHeaders['X-AnchorMailbox']) {
            Get-PublicFolderRoutingHeader -Service $Service -MailboxName $SmtpAddress -Header 'X-AnchorMailbox' -AutodiscoverUrl $AutodiscoverUrl
        }

        # 2) Bind PublicFoldersRoot and prepare PropertySet
        $folderId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::PublicFoldersRoot
        )

        $ps = New-Object Microsoft.Exchange.WebServices.Data.PropertySet(
            [Microsoft.Exchange.WebServices.Data.BasePropertySet]::FirstClassProperties
        )

        # Optionally add PR_REPLICA_LIST (may fail with mixed EWS DLL versions)
        $PR_REPLICA_LIST = $null
        try {
            $PR_REPLICA_LIST = New-Object Microsoft.Exchange.WebServices.Data.ExtendedPropertyDefinition(
                0x6698, [Microsoft.Exchange.WebServices.Data.MapiPropertyType]::Binary
            )
            # Explicit cast – works fine with homogeneous assembly, caught on mismatch
            [void]$ps.Add([Microsoft.Exchange.WebServices.Data.PropertyDefinitionBase]$PR_REPLICA_LIST)
        } catch {
            Write-Verbose "Could not add PR_REPLICA_LIST to PropertySet (possible EWS type conflict). Continuing without it."
            $PR_REPLICA_LIST = $null
        }

        $tf = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service, $folderId, $ps)

        # 3) Root case: return immediately
        if ([string]::IsNullOrEmpty($FolderPath) -or $FolderPath -eq '\') {
            # Optional: derive routing header from REPLICA_LIST (if available)
            if ($PR_REPLICA_LIST) {
                $val = $null
                if ($tf.TryGetProperty($PR_REPLICA_LIST, [ref]$val)) {
                    $guid = [System.Text.Encoding]::ASCII.GetString($val, 0, 36)
                    $addr = New-Object System.Net.Mail.MailAddress($Service.HttpHeaders['X-AnchorMailbox'])
                    $pfHeader = $guid + '@' + $addr.Host
                    Write-Verbose ("Root Public Folder Routing Information Header : {0}" -f $pfHeader)
                    if (-not $Service.HttpHeaders.'X-PublicFolderMailbox') {
                        $Service.HttpHeaders.Add('X-PublicFolderMailbox', $pfHeader)
                    }
                } else {
                    Write-Verbose "PR_REPLICA_LIST not available at root – using only X-AnchorMailbox."
                }
            }
            return $tf.Id.UniqueId.ToString()
        }

        # 4) Search subtree – split path safely (see Get-FolderFromPath)
        [string[]]$segments = $FolderPath.Trim('\').Split('\') | Where-Object { $_ -ne '' } | ForEach-Object { [string]$_ }

        foreach ($seg in $segments) {
            $fv = New-Object Microsoft.Exchange.WebServices.Data.FolderView(1)
            $fv.PropertySet = $ps
            $sf = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
                [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $seg
            )
            $res = $Service.FindFolders($tf.Id, $sf, $fv)

            if ($res.TotalCount -gt 0) {
                foreach ($f in $res.Folders) { $tf = $f }
            } else {
                Write-Error "Error Folder Not Found (Segment: '$seg' in path '$FolderPath')"
                return $null
            }
        }

        # 5) After successful resolution: optionally add content routing header
        if ($PR_REPLICA_LIST) {
            $val = $null
            if ($tf.TryGetProperty($PR_REPLICA_LIST, [ref]$val)) {
                $guid = [System.Text.Encoding]::ASCII.GetString($val, 0, 36)
                $addr = New-Object System.Net.Mail.MailAddress($Service.HttpHeaders['X-AnchorMailbox'])
                $pfHeader = $guid + '@' + $addr.Host
                Write-Verbose ("Target Public Folder Routing Information Header : {0}" -f $pfHeader)

                # Set X-AnchorMailbox/X-PublicFolderMailbox for content routing (Autodiscover XML)
                Get-PublicFolderContentRoutingHeader -Service $Service -MailboxName $SmtpAddress -PfAddress $pfHeader -AutodiscoverUrl $AutodiscoverUrl
            } else {
                Write-Verbose "PR_REPLICA_LIST not available at target folder – using only X-AnchorMailbox."
            }
        } else {
            Write-Verbose "PR_REPLICA_LIST not set – using only X-AnchorMailbox."
        }

        # 6) Return UniqueId as string
        return $tf.Id.UniqueId.ToString()
    }
}

function Wait-TargetMailbox {
    # Waits until a newly created mailbox can be read; throws instead of waiting forever.
    param([Parameter(Mandatory)][string]$Name, [int]$Attempts = 30, [int]$DelaySeconds = 10)
    for ($i = 1; $i -le $Attempts; $i++) {
        Write-Host ((Get-ToolText "Postfach-Erstellung gestartet, prüfe den Fortschritt in {0} Sekunden ({1}/{2})..." "Mailbox creation started, checking progress in {0} seconds ({1}/{2})...") -f $DelaySeconds, $i, $Attempts)
        Start-Sleep -Seconds $DelaySeconds
        $mbx = Get-Mailbox -Identity $Name -ErrorAction SilentlyContinue
        if ($mbx) { return $mbx }
    }
    throw ((Get-ToolText "Postfach '{0}' ist nach {1} Sekunden immer noch nicht verfügbar. Mit Get-Mailbox prüfen und erneut starten." "Mailbox '{0}' is still not available after {1} seconds. Check it with Get-Mailbox and run again.") -f $Name, ($Attempts * $DelaySeconds))
}

function Test-FullRight {
    # True when these folder rights allow reading, creating, changing and deleting every item.
    param([object[]]$AccessRights)
    $r = @($AccessRights | ForEach-Object { "$_" })
    if ($r | Where-Object { $_ -in 'Owner', 'PublishingEditor', 'Editor' }) { return $true }
    return (@('ReadItems', 'CreateItems', 'EditAllItems', 'DeleteAllItems' | Where-Object { $r -notcontains $_ }).Count -eq 0)
}

function Get-PermissionAddress($User) {
    # Address of a named permission entry, $null when the account cannot be resolved any more.
    foreach ($a in $User.ADRecipient.WindowsEmailAddress, $User.ADRecipient.PrimarySmtpAddress) {
        $text = if ($a.Address) { "$($a.Address)" } else { "$a" }
        if ($text -like '*@*') { return $text }
    }
    return $null
}

function Get-FullAccessUser {
    <#
      Who may get FullAccess to the whole mailbox: only entries that have full rights on EVERY
      migrated folder. Everybody else would gain rights, for example write access from Reviewer.
      Input: one array of permission entries per folder.
    #>
    param([System.Collections.IList]$FolderPermissions)
    $count = @{}
    foreach ($perms in $FolderPermissions) {
        $here = @($perms | Where-Object { Test-FullRight $_.AccessRights } | ForEach-Object { Get-PermissionAddress $_.User } |
                  Where-Object { $_ } | Sort-Object -Unique)
        foreach ($a in $here) { $count[$a] = 1 + [int]$count[$a] }
    }
    return @($count.Keys | Where-Object { $count[$_] -eq $FolderPermissions.Count })
}

function Grant-FolderRight {
    # Adds the entry, or updates it when a previous run already created it.
    param($Identity, $User, $AccessRights)
    try { $null = Add-MailboxFolderPermission -Identity $Identity -User $User -AccessRights $AccessRights -ErrorAction Stop -WarningAction SilentlyContinue }
    catch {
        $first = $_.Exception.Message
        try { $null = Set-MailboxFolderPermission -Identity $Identity -User $User -AccessRights $AccessRights -ErrorAction Stop -WarningAction SilentlyContinue }
        catch { Write-Warning ((Get-ToolText "Recht für '{0}' auf '{1}' nicht gesetzt: {2}" "Permission for '{0}' on '{1}' not set: {2}") -f $User, $Identity, $first) }
    }
}

function Enable-FolderTraversal {
    <#
      Lets everyone pass through a parent folder: Default gets FolderVisible, which shows the folder
      but none of its items. Rights that Default already has are kept.
    #>
    [CmdletBinding(SupportsShouldProcess=$true)]
    param([Parameter(Mandatory)][string]$Identity)
    if (-not $PSCmdlet.ShouldProcess(("Folder '{0}'" -f $Identity), 'Make folder visible for Default (traversal)')) { return }
    try {
        $now = @((Get-MailboxFolderPermission -Identity $Identity -User Default -ErrorAction Stop).AccessRights | ForEach-Object { "$_" })
        $visible = 'Owner', 'PublishingEditor', 'Editor', 'PublishingAuthor', 'Author', 'NonEditingAuthor', 'Reviewer', 'Contributor', 'FolderVisible'
        if ($now | Where-Object { $_ -in $visible }) { return }
        $new = @($now | Where-Object { $_ -notin 'None', 'AvailabilityOnly', 'LimitedDetails' }) + 'FolderVisible'
        $null = Set-MailboxFolderPermission -Identity $Identity -User Default -AccessRights $new -ErrorAction Stop -WarningAction SilentlyContinue
    } catch { Write-Warning ((Get-ToolText "Ordner '{0}' konnte nicht sichtbar gemacht werden: {1}" "Folder '{0}' could not be made visible: {1}") -f $Identity, $_.Exception.Message) }
}

function Import-CopyLog {
    # Ids of the items copied by earlier runs. Entries marked Failed or Oversized are tried again.
    param([string[]]$Path)
    $ids = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::Ordinal)
    foreach ($p in $Path) {
        if (-not (Test-Path -LiteralPath $p)) { continue }
        foreach ($row in (Import-Csv -LiteralPath $p -Encoding UTF8 -ErrorAction Stop)) {
            if ($row.UniqueId -and $row.Status -notin 'Failed', 'Oversized') { [void]$ids.Add($row.UniqueId) }
        }
    }
    return , $ids
}

function Create-Folder {
    [CmdletBinding(SupportsShouldProcess=$true)]
    param(
        [Parameter(Mandatory=$true)][string]$MailboxName,
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        [Parameter(Mandatory=$true)][string]$NewFolderName,
        [Parameter()][string]$ParentFolder,
        [Parameter()][string]$FolderClass
    )

    $parentText = if ($ParentFolder) { $ParentFolder } else { '\' }
    if (-not $PSCmdlet.ShouldProcess(("Folder '{0}' in mailbox '{1}'" -f ($parentText.TrimEnd('\') + '\' + $NewFolderName), $MailboxName), 'Create if missing')) {
        return [pscustomobject]@{ FolderName = $NewFolderName; Parent = $parentText; Created = $false }
    }

    $newFolder = New-Object Microsoft.Exchange.WebServices.Data.Folder($Service)
    $newFolder.DisplayName = $NewFolderName
    $newFolder.FolderClass = if ([string]::IsNullOrEmpty($FolderClass)) { 'IPF.Note' } else { $FolderClass }

    # Bind root directly if parent is empty or "\"
    if ([string]::IsNullOrEmpty($ParentFolder) -or $ParentFolder -eq '\') {
        $rootId = New-Object Microsoft.Exchange.WebServices.Data.FolderId(
            [Microsoft.Exchange.WebServices.Data.WellKnownFolderName]::MsgFolderRoot, $MailboxName
        )
        $EWSParentFolder = [Microsoft.Exchange.WebServices.Data.Folder]::Bind($Service,$rootId)
    } else {
        # Resolve parent path cleanly
        $EWSParentFolder = Get-FolderFromPath -MailboxName $MailboxName -Service $Service -FolderPath $ParentFolder
        if (-not $EWSParentFolder) { throw (Get-ToolText "Übergeordneter Ordner '$ParentFolder' im Zielpostfach '$MailboxName' nicht gefunden." "Parent folder '$ParentFolder' not found in target mailbox '$MailboxName'.") }
    }

    # Check existence
    $fv = New-Object Microsoft.Exchange.WebServices.Data.FolderView(1)
    $sf = New-Object Microsoft.Exchange.WebServices.Data.SearchFilter+IsEqualTo(
        [Microsoft.Exchange.WebServices.Data.FolderSchema]::DisplayName, $NewFolderName
    )
    $res = $Service.FindFolders($EWSParentFolder.Id, $sf, $fv)

    if ($res.TotalCount -eq 0) {
        $newFolder.Save($EWSParentFolder.Id)
        Write-Verbose ("Folder [{0}] Created (Parent [{1}])" -f $NewFolderName, $(if ($ParentFolder) { $ParentFolder } else { '\' }))
        $created = $true
    } else {
        Write-Verbose ("Folder [{0}] already exists (Parent [{1}])." -f $NewFolderName, $(if ($ParentFolder) { $ParentFolder } else { '\' }))
        $created = $false
    }

    # Return status so caller can log what was newly created
    return [pscustomobject]@{
        FolderName = $NewFolderName
        Parent     = $(if ($ParentFolder) { $ParentFolder } else { '\' })
        Created    = $created
    }
}

function Get-PublicFolderItems {
    <#
      Copies items from PF path to target mailbox folder.
      - No global variables required
      - Supports ShouldProcess
      - CSV de-dup uses Item.Id.UniqueId

      IMPORTANT: $Service is used exclusively for Public Folder EWS access
                 (receives X-AnchorMailbox / X-PublicFolderMailbox routing headers).
                 $TargetService is a separate, clean EWS connection for
                 accessing the target mailbox (without PF routing headers).
                 Both instances MUST be created separately (Connect-Exchange).
    #>
    [CmdletBinding(SupportsShouldProcess=$true)]
    param(
        # EWS service for Public Folder access (receives PF routing headers)
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$Service,
        # EWS service for target mailbox access (WITHOUT PF routing headers!)
        [Parameter(Mandatory=$true)][Microsoft.Exchange.WebServices.Data.ExchangeService]$TargetService,
        [Parameter(Mandatory=$true)][string]$AdminMailboxSmtp,
        [Parameter(Mandatory=$true)][string]$PublicFolderPath,
        [Parameter(Mandatory=$true)][string]$TargetMailboxSmtp,
        [Parameter(Mandatory=$true)][string]$ParentPath,
        [Parameter(Mandatory=$true)][string]$FolderName,
        [Parameter()][string]$FolderClass,
        [Parameter()][string]$AutodiscoverUrl,
        [Parameter()][switch]$DoNotCopyItems,
        # Ids of copied items; must stay the same file for a mailbox, even when its address changes
        [Parameter(Mandatory=$true)][string]$CopyLogPath,
        # Copy logs of older versions (named after the address), read only
        [Parameter()][string[]]$OldCopyLogPath,
        [Parameter()][long]$MaxItemSize = 48MB  # Skip items larger than this
    )
    # Pre-calculate path in target mailbox (for reporting even on errors)
    if ([string]::IsNullOrEmpty($ParentPath) -or $ParentPath -eq '\') {
        $targetFolderPath = '\' + $FolderName
    } else {
        $targetFolderPath = $ParentPath.TrimEnd('\') + '\' + $FolderName
    }

    # Result object returned at the end (even on errors)
    # so orchestrator can generate meaningful final accounting
    $result = [pscustomobject]@{
        SourcePath      = $PublicFolderPath
        TargetPath      = $targetFolderPath
        FolderCreated   = $false
        ItemsCopied     = 0
        ItemsSkipped    = 0
        ItemsFailed     = 0
        ItemsToCopy     = 0          # Preview only: what a run would copy
        BytesToCopy     = [long]0
        ItemsOversized  = 0  # Items exceeding MaxItemSize
        OversizedList   = New-Object System.Collections.ArrayList  # Track oversized items for reporting
        FailedList      = New-Object System.Collections.ArrayList  # Track items that failed to copy (for audit)
        Status          = 'OK'
        Error           = $null
    }

    # --- SOURCE: Determine public folder ID (PF service) ---
    try {
        Get-PublicFolderRoutingHeader -Service $Service -MailboxName $AdminMailboxSmtp -Header "X-AnchorMailbox" -AutodiscoverUrl $AutodiscoverUrl
        $fldId = PublicFolderIdFromPath -Service $Service -FolderPath $PublicFolderPath -SmtpAddress $AdminMailboxSmtp -AutodiscoverUrl $AutodiscoverUrl
        if (-not $fldId) { throw (Get-ToolText "PublicFolderIdFromPath lieferte keine ID." "PublicFolderIdFromPath returned no ID.") }
        $subFolderId = New-Object Microsoft.Exchange.WebServices.Data.FolderId($fldId)
    } catch {
        $m = $_.Exception.Message
        $hint = if ($m -match '(?i)401|Unauthorized|nicht autorisiert|AccessDenied|Zugriff verweigert') {
            " -> SOURCE access denied: does the running account have read permissions on the public folder?"
        } else { "" }
        $result.Status = 'SourceFailed'
        $result.Error  = $m + $hint
        Write-Error ("Source PF '{0}' not accessible: {1}{2}" -f $PublicFolderPath, $m, $hint)
        return $result
    }

    # --- TARGET: Create folder (TargetService, NO PF routing) ---
    try {
        $cf = Create-Folder -MailboxName $TargetMailboxSmtp -Service $TargetService -NewFolderName $FolderName -ParentFolder $ParentPath -FolderClass $FolderClass
        if ($cf) { $result.FolderCreated = [bool]$cf.Created }
    } catch {
        $m = $_.Exception.Message
        $hint = if ($m -match '(?i)401|Unauthorized|nicht autorisiert|Impersonat|AccessDenied|Zugriff verweigert') {
            " -> TARGET access denied: is ApplicationImpersonation role set? Is mailbox provisioned?"
        } else { "" }
        $result.Status = 'TargetFolderFailed'
        $result.Error  = $m + $hint
        Write-Error ("Target folder '{0}' could not be created: {1}{2}" -f $targetFolderPath, $m, $hint)
        return $result
    }

    # Resolve target folder
    # (in a preview it may not exist yet, the items are listed anyway)
    $targetFolder = $null
    if (-not $WhatIfPreference) { $targetFolder = Get-FolderFromPath -FolderPath $targetFolderPath -MailboxName $TargetMailboxSmtp -Service $TargetService }

    if ($DoNotCopyItems) {
        $result.Status = 'FolderOnly'
        return $result
    }

    if (-not $targetFolder -and -not $WhatIfPreference) {
        $result.Status = 'TargetFolderNotFound'
        $result.Error  = ("Target folder '{0}' in mailbox '{1}' not found after creation." -f $targetFolderPath, $TargetMailboxSmtp)
        Write-Error $result.Error
        return $result
    }

    # Pre-load item sizes to filter oversized items (fallback if available)
    # Note: Get-PublicFolderItemStatistics uses EntryId which may not match EWS item.Id
    # so we use it only as a hint; Bind is more reliable for size checking
    Write-Verbose ("Pre-checking item sizes (MaxItemSize: {0} bytes)" -f $MaxItemSize)
    $itemSizes = @{}

    # Paging
    $iv = New-Object Microsoft.Exchange.WebServices.Data.ItemView(1000)
    $iv.PropertySet = New-Object Microsoft.Exchange.WebServices.Data.PropertySet([Microsoft.Exchange.WebServices.Data.BasePropertySet]::FirstClassProperties)

    # Copy log
    $already = Import-CopyLog -Path (@($CopyLogPath) + @($OldCopyLogPath | Where-Object { $_ }))
    Write-Verbose ("{0} items copied by earlier runs" -f $already.Count)

    # Global item counter (spans all batches) + batch tracker
    $globalIdx = 0; $batchNumber = 0
    $pageSize = 1000

    do {
        # --- SOURCE read (PF service) ---
        try {
            $fi = $Service.FindItems($subFolderId,$iv)
        } catch {
            $m = $_.Exception.Message
            $hint = if ($m -match '(?i)401|Unauthorized|nicht autorisiert|AccessDenied|Zugriff verweigert') {
                " -> Check read permissions on public folder."
            } else { "" }
            $result.Status = 'SourceReadFailed'
            $result.Error  = $m + $hint
            Write-Error ("Items from source PF '{0}' could not be read: {1}{2}" -f $PublicFolderPath, $m, $hint)
            Write-Progress -Activity ("Copying items to [{0}]" -f $targetFolderPath) -Completed
            return $result
        }

        if ($fi.Items.Count -eq 0) { break }

        $batchNumber++
        $batchItemCount = $fi.Items.Count

        foreach ($item in $fi.Items) {
            if (Test-StopRequest) {
                Write-Progress -Activity ("Copying items to [{0}]" -f $targetFolderPath) -Completed
                $result.Status = 'Stopped'
                return $result
            }
            $globalIdx++
            $subject = if ($item.Subject) { $item.Subject } else { '#no subject#' }

            # Progress: show "Item X (Batch Y)" and estimated % based on full offset
            $estimatedTotal = $iv.Offset + $batchItemCount
            $percent = if ($estimatedTotal -gt 0) { [int](($globalIdx / $estimatedTotal) * 100) } else { 0 }
            Write-Progress `
                -Activity ("Copying items to [{0}] - Batch {1}" -f $targetFolderPath, $batchNumber) `
                -Status ("Item {0} of ~{1}" -f $globalIdx, $estimatedTotal) `
                -PercentComplete $percent

            $uid = $item.Id.UniqueId
            if ($already.Contains($uid)) {
                $result.ItemsSkipped++
            } else {
                # Pre-check for oversized items: try pre-loaded stats first (fastest),
                # fallback to Bind if unavailable
                $isOversized = $false
                $itemSize = 0

                # First: use pre-loaded statistics (via Get-PublicFolderItemStatistics)
                if ($itemSizes.ContainsKey($item.Id.UniqueId)) {
                    $itemSize = $itemSizes[$item.Id.UniqueId]
                } else {
                    # Fallback: Bind with FirstClassProperties to get Size
                    try {
                        $ps = New-Object Microsoft.Exchange.WebServices.Data.PropertySet([Microsoft.Exchange.WebServices.Data.BasePropertySet]::FirstClassProperties)
                        $boundItem = [Microsoft.Exchange.WebServices.Data.Item]::Bind($Service, $item.Id, $ps)
                        if ($boundItem.Size) {
                            $itemSize = $boundItem.Size
                        }
                    } catch {
                        Write-Verbose ("Could not determine size for item '{0}': {1}" -f $subject, $_.Exception.Message)
                    }
                }

                if ($itemSize -gt $MaxItemSize) {
                    $isOversized = $true
                }

                if ($isOversized) {
                    $result.ItemsOversized++
                    $sizeStr = "{0:N0} bytes ({1:F2} MB)" -f $itemSize, ($itemSize / 1MB)
                    $maxStr = "{0:N0} bytes ({1:F2} MB)" -f $MaxItemSize, ($MaxItemSize / 1MB)
                    [void]$result.OversizedList.Add([pscustomobject]@{
                        Subject = $subject
                        Size = $sizeStr
                        MaxAllowed = $maxStr
                        UID = $uid
                    })
                    Write-Verbose ("Skipping oversized item '{0}': {1:F2} MB (max: {2:F2} MB)" -f $subject, ($itemSize / 1MB), ($MaxItemSize / 1MB))
                } elseif ($WhatIfPreference) {
                    # Counted; the caller prints one line per folder
                    $result.ItemsToCopy++
                    $result.BytesToCopy += $itemSize
                } elseif ($PSCmdlet.ShouldProcess(("Item '{0}'" -f $subject), ("Copy to {0}" -f $targetFolderPath))) {
                    # Secure individual item: one error must not kill entire migration.
                    $copied = $false
                    try {
                        # [void]: Item.Copy() returns copied item – otherwise it leaks
                        # into output stream and corrupts $migrationResults
                        [void]$item.Copy($targetFolder.Id)
                        $copied = $true
                        $result.ItemsCopied++
                    } catch {
                        $result.ItemsFailed++
                        $errorMsg = $_.Exception.Message
                        Write-Warning ((Get-ToolText "Element '{0}' (UID {1}) konnte nicht kopiert werden: {2}" "Item '{0}' (UID {1}) could not be copied: {2}") -f $subject, $uid, $errorMsg)

                        # Track failed items for audit report
                        $sizeStr = if ($itemSize) { "{0:N0} bytes ({1:F2} MB)" -f $itemSize, ($itemSize / 1MB) } else { "Unknown" }
                        [void]$result.FailedList.Add([pscustomobject]@{
                            Subject = $subject
                            Size = $sizeStr
                            ErrorMessage = $errorMsg
                            UID = $uid
                        })
                    }
                    if ($copied) {
                        # Without this entry the next run would copy the item a second time.
                        try {
                            [pscustomobject]@{ UniqueId = $uid; Status = 'Copied' } |
                                Export-Csv -LiteralPath $CopyLogPath -NoTypeInformation -Encoding UTF8 -Append -ErrorAction Stop
                        } catch {
                            throw ((Get-ToolText "Element '{0}' wurde nach '{1}' kopiert, aber die Kopierliste '{2}' kann nicht geschrieben werden: {3} Dieses Element vor dem nächsten Lauf im Ziel löschen, sonst wird es doppelt kopiert." "Item '{0}' was copied to '{1}', but the copy log '{2}' cannot be written: {3} Delete this item in the target before the next run, otherwise it is copied twice.") -f `
                                   $subject, $targetFolderPath, $CopyLogPath, $_.Exception.Message)
                        }
                    }
                }
            }
        }

        $iv.Offset += $batchItemCount
    } while ($fi.MoreAvailable -eq $true)

    Write-Progress -Activity ("Copying items to [{0}]" -f $targetFolderPath) -Completed

    if ($result.ItemsFailed -gt 0) {
        $result.Status = 'PartiallyFailed'
    }

    # Per-folder output is generated by the orchestrator (centralized, uniform format)
    return $result
}