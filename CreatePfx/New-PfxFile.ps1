#Requires -Version 5.1

<#
.SYNOPSIS
    Builds a PFX (PKCS#12) file from a certificate, its private key and an optional chain, and checks existing PFX files.

.DESCRIPTION
    No external dependencies: no OpenSSL, no DLL, nothing but Windows built-ins (.NET Framework).
    Started without parameters it opens a small window; with parameters it runs on the console.

    Accepted input:
      Certificate  .cer/.crt/.pem (PEM or DER), also .p7b (DER or PEM), and files holding leaf plus chain
      Private key  .key/.pem - PKCS#1 ("BEGIN RSA PRIVATE KEY") and PKCS#8 ("BEGIN PRIVATE KEY"),
                   either one also encrypted with a passphrase. RSA only.
      Chain        any number of additional files (PEM bundle, DER, P7B in DER or PEM), or resolved
                   automatically from the Windows certificate store and the AIA address

    Building and checking run in Windows PowerShell 5.1 and PowerShell 7; the window needs Windows.
    Relative paths count from the current PowerShell location. A PFX is never written without a
    password, and an existing file only with -Force.

    The result works anywhere a PFX is expected - IIS, Exchange, a load balancer, a Java keystore
    conversion, an appliance upload.

    With -TestPfx it checks an existing PFX instead and reports OK, WARN or ERROR per point, each
    with one sentence on what to do: private key present and matching, key type and size, validity,
    Enhanced Key Usage, chain, signature algorithm and - most important - whether the Subject
    Alternative Name exists and contains the CN. The same SAN check runs when a PFX is built.

.PARAMETER CertPath
    The certificate (leaf). PEM or DER, .p7b (DER or PEM), or a file holding leaf plus chain.
    Relative paths count from the current PowerShell location.

.PARAMETER KeyPath
    The private key: PKCS#1 or PKCS#8, PEM or DER, also encrypted. RSA only.

.PARAMETER KeyPassword
    Passphrase of the private key (SecureString), if it is encrypted.

.PARAMETER ChainPath
    Additional files holding intermediate and root certificates. With -TestPfx: certificates the
    check may use to build the chain, for example the root of a private CA that this machine does
    not trust.

.PARAMETER OutPath
    The PFX file to write. An existing file is only overwritten with -Force.

.PARAMETER PfxPassword
    Password for the new PFX (SecureString). Without it the tool asks twice; with nobody to ask it
    stops. An empty password is refused. With -TestPfx: the password of the PFX to check.

.PARAMETER AutoChain
    Resolve missing chain links via certificate store and AIA download (default: on).

.PARAMETER NoAutoChain
    Switches AutoChain off; works with powershell.exe -File, where -AutoChain $false cannot be passed.

.PARAMETER IncludeRoot
    Put the root certificate into the PFX as well (default: off, rarely needed).

.PARAMETER FriendlyName
    Display name in the certificate store (default: the CN).

.PARAMETER Force
    Overwrite an existing file at -OutPath.

.PARAMETER TestPfx
    Check this existing PFX file instead of building one. Exit code 0 = OK, 2 = WARN, 1 = ERROR
    or aborted.

.PARAMETER WarnDays
    With -TestPfx: warn when the certificate expires within this many days (default 30).

.PARAMETER Gui
    Open the window (also the default without parameters).

.EXAMPLE
    .\New-PfxFile.ps1

    Opens the window with the tabs "Build PFX" and "Check existing PFX".

.EXAMPLE
    .\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -ChainPath intermediate.cer -OutPath mail.pfx

    Builds mail.pfx and asks twice for its password.

.EXAMPLE
    .\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -OutPath mail.pfx -PfxPassword (Read-Host -AsSecureString) -NoAutoChain -Force

    Without a question: password given, no AIA download, an existing mail.pfx is replaced.

.EXAMPLE
    .\New-PfxFile.ps1 -TestPfx C:\Temp\mail.contoso.com.pfx -WarnDays 60

    Checks an existing PFX, asks for its password; $LASTEXITCODE is 0, 2 or 1.

.EXAMPLE
    $r = .\New-PfxFile.ps1 -TestPfx .\mail.pfx -PfxPassword $pw -ChainPath .\root.cer
    $r.Results | Where-Object Status -ne 'OK' | Format-Table Check, Status, Message, Fix -Wrap

    Check with the root of a private CA, then list everything that is not OK.
#>
[CmdletBinding(DefaultParameterSetName = 'Gui')]
param(
    [Parameter(ParameterSetName = 'Cli', Mandatory = $true)] [string]$CertPath,
    [Parameter(ParameterSetName = 'Cli', Mandatory = $true)] [string]$KeyPath,
    [Parameter(ParameterSetName = 'Cli')] [securestring]$KeyPassword,
    [Parameter(ParameterSetName = 'Cli')] [Parameter(ParameterSetName = 'Test')] [string[]]$ChainPath = @(),
    [Parameter(ParameterSetName = 'Cli', Mandatory = $true)] [string]$OutPath,
    [Parameter(ParameterSetName = 'Cli')] [Parameter(ParameterSetName = 'Test')] [securestring]$PfxPassword,
    [Parameter(ParameterSetName = 'Cli')] [bool]$AutoChain = $true,
    [Parameter(ParameterSetName = 'Cli')] [switch]$NoAutoChain,
    [Parameter(ParameterSetName = 'Cli')] [switch]$IncludeRoot,
    [Parameter(ParameterSetName = 'Cli')] [string]$FriendlyName,
    [Parameter(ParameterSetName = 'Cli')] [switch]$Force,
    [Parameter(ParameterSetName = 'Test', Mandatory = $true)] [string]$TestPfx,
    [Parameter(ParameterSetName = 'Test')] [ValidateRange(0, 3650)] [int]$WarnDays = 30,
    [Parameter(ParameterSetName = 'Gui')] [switch]$Gui
)

Set-StrictMode -Version 2
$ErrorActionPreference = 'Stop'
$script:Version = '1.3.0'

# ---------------------------------------------------------------- Language (display only)
# The window and the interactive prompts follow the Windows display language (German or English).
# Everything a script, pipeline or test reads - the check results, the log protocol and the exit
# codes - stays English and unchanged, so automation keeps working whatever the language is.
function Resolve-ToolLanguage {
    param([string]$Culture = [System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName)
    if ($Culture -like 'de*') { 'de' } else { 'en' }
}
$script:ToolLanguage = Resolve-ToolLanguage
function Get-ToolText {
    # German or English, depending on $script:ToolLanguage. English when the variable is absent, for
    # example where only the functions are loaded into a background runspace.
    param([string]$De, [string]$En)
    $lang = if (Test-Path 'variable:script:ToolLanguage') { $script:ToolLanguage } else { 'en' }
    if ($lang -eq 'de') { $De } else { $En }
}

# Log sink: the console by default, the window's log box when the GUI is running.
$script:LogSink = $null
function Write-Step {
    param([string]$Message, [ValidateSet('INFO', 'OK', 'WARN', 'ERROR', 'STEP')][string]$Level = 'INFO')
    if ($script:LogSink) { & $script:LogSink $Message $Level; return }
    $c = switch ($Level) { 'OK' { 'Green' } 'WARN' { 'Yellow' } 'ERROR' { 'Red' } 'STEP' { 'Cyan' } default { 'Gray' } }
    Write-Host ("[{0,-5}] {1}" -f $Level, $Message) -ForegroundColor $c
}

#region ----------------------------------------------------------------- ASN.1 (DER)
# Minimal DER reader - enough for PKCS#1/PKCS#8 keys, not a general purpose ASN.1 parser.
function Read-DerTlv {
    <# Reads one TLV at $Offset. Returns tag, content bytes and the offset just behind it. #>
    param([byte[]]$Data, [int]$Offset)
    if ($Offset + 2 -gt $Data.Length) { throw "DER: unexpected end of data at offset $Offset." }
    $tag = $Data[$Offset]
    $i = $Offset + 1
    $len = $Data[$i]; $i++
    if ($len -band 0x80) {
        $n = $len -band 0x7F
        if ($n -eq 0 -or $n -gt 4) { throw "DER: unsupported length encoding ($n bytes)." }
        $len = 0
        for ($k = 0; $k -lt $n; $k++) { $len = ($len -shl 8) -bor $Data[$i]; $i++ }
    }
    if ($i + $len -gt $Data.Length) { throw 'DER: declared length runs past the end of the data.' }
    $val = New-Object byte[] $len
    [Array]::Copy($Data, $i, $val, 0, $len)
    [pscustomobject]@{ Tag = $tag; Value = $val; Next = $i + $len }
}

function Get-DerSequenceItems {
    <# Splits the content of a SEQUENCE into its TLVs. #>
    param([byte[]]$SequenceContent)
    $items = @(); $o = 0
    while ($o -lt $SequenceContent.Length) {
        $t = Read-DerTlv -Data $SequenceContent -Offset $o
        $items += $t
        $o = $t.Next
    }
    # Return object lists WITHOUT a leading comma: with one, a caller using @() would get an array
    # inside an array. The comma is only needed for byte[], to preserve the type.
    return $items
}

function ConvertTo-UnsignedBytes {
    <# DER INTEGER -> byte array without the sign byte, left padded to $Size. #>
    param([byte[]]$Value, [int]$Size = 0)
    $start = 0
    while ($start -lt $Value.Length - 1 -and $Value[$start] -eq 0) { $start++ }
    $len = $Value.Length - $start
    if ($Size -le 0) { $Size = $len }
    if ($len -gt $Size) { throw "Number is longer ($len) than expected ($Size)." }
    $out = New-Object byte[] $Size
    [Array]::Copy($Value, $start, $out, $Size - $len, $len)
    return ,$out   # without the comma PowerShell turns byte[] into Object[]
}

function ConvertFrom-DerOid {
    param([byte[]]$Value)
    if (-not $Value.Length) { return '' }
    # The parentheses are mandatory: the comma operator binds tighter than "%", so PowerShell
    # would otherwise compute (a, b) % 40 - a modulo on an array.
    $parts = @([int][math]::Floor($Value[0] / 40), ([int]$Value[0] % 40))
    $cur = 0
    for ($i = 1; $i -lt $Value.Length; $i++) {
        $cur = ($cur -shl 7) -bor ($Value[$i] -band 0x7F)
        if (-not ($Value[$i] -band 0x80)) { $parts += $cur; $cur = 0 }
    }
    return ($parts -join '.')
}
#endregion

#region ----------------------------------------------------------------- PEM
function Get-PemBlocks {
    <# Finds every "-----BEGIN x-----" block: label, header lines (Proc-Type/DEK-Info), raw bytes. #>
    param([string]$Text)
    $blocks = @()
    $rx = [regex]'(?ms)^-{5}BEGIN ([A-Z0-9 ]+)-{5}\r?\n(.*?)^-{5}END \1-{5}'
    foreach ($m in $rx.Matches($Text)) {
        $label = $m.Groups[1].Value.Trim()
        $body  = $m.Groups[2].Value
        $headers = @{}
        $b64 = New-Object Text.StringBuilder
        foreach ($line in ($body -split "`r?`n")) {
            $l = $line.Trim()
            if (-not $l) { continue }
            if ($l -match '^([A-Za-z-]+):\s*(.+)$' -and $l -notmatch '^[A-Za-z0-9+/=]+$') {
                $headers[$matches[1]] = $matches[2].Trim(); continue
            }
            [void]$b64.Append($l)
        }
        $blocks += [pscustomobject]@{
            Label   = $label
            Headers = $headers
            Bytes   = [Convert]::FromBase64String($b64.ToString())
        }
    }
    return $blocks
}

function Read-FileBytes { param([string]$Path) return ,([IO.File]::ReadAllBytes((Resolve-ToolPath $Path))) }

function Resolve-ToolPath {
    <#
      Relative paths count from the current PowerShell location. [IO.File] would resolve them against
      the process directory ([Environment]::CurrentDirectory), which Set-Location does not change.
    #>
    param([string]$Path)
    if (-not $Path) { return $Path }
    return $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($Path)
}

function Test-ToolInteractive {
    <# Is there someone to ask? Not in a -NonInteractive host and not without a user session. #>
    if (-not [Environment]::UserInteractive) { return $false }
    return -not @([Environment]::GetCommandLineArgs() | Where-Object { $_ -match '^-NonI' }).Count
}

function Get-NewPfxPassword {
    <#
      The password for a new PFX: the given one, otherwise asked twice. Never empty - the window
      refuses that too. With nobody to ask, it stops instead of writing an unprotected PFX.
    #>
    param([securestring]$Password, [bool]$Given, [bool]$Interactive = (Test-ToolInteractive))
    if ($Given) {
        if (-not $Password -or $Password.Length -eq 0) {
            throw 'An empty PFX password is refused - almost every importer insists on one. Give a password with -PfxPassword.'
        }
        return $Password
    }
    if (-not $Interactive) {
        throw 'No PFX password given and nobody to ask: pass it with -PfxPassword (Read-Host -AsSecureString). Nothing was written.'
    }
    for ($try = 0; $try -lt 3; $try++) {
        $first = Read-Host -AsSecureString (Get-ToolText 'Kennwort für die neue PFX' 'Password for the new PFX')
        if (-not $first -or $first.Length -eq 0) { Write-Step (Get-ToolText 'Ein leeres Kennwort wird abgelehnt.' 'An empty password is refused.') WARN; continue }
        $second = Read-Host -AsSecureString (Get-ToolText 'Kennwort wiederholen' 'Repeat the password')
        if ((ConvertFrom-SecureStringPlain $first) -ceq (ConvertFrom-SecureStringPlain $second)) { return $first }
        Write-Step (Get-ToolText 'Die beiden Kennwörter stimmen nicht überein.' 'The two passwords do not match.') WARN
    }
    throw 'No PFX password set - nothing was written.'
}

function Get-ExitCode {
    <# Exit code of a check: 0 OK, 2 WARN, 1 ERROR (1 is also every abort). #>
    param([string]$Status)
    switch ($Status) { 'OK' { 0 } 'WARN' { 2 } default { 1 } }
}

function Test-IsTextFile {
    param([byte[]]$Bytes)
    if (-not $Bytes.Length) { return $false }
    $take = [math]::Min(400, $Bytes.Length)
    $txt = [Text.Encoding]::ASCII.GetString($Bytes, 0, $take)
    return ($txt -match '-----BEGIN ')
}
#endregion

#region ----------------------------------------------------------------- Private key
function ConvertFrom-SecureStringPlain {
    <#
      WATCH OUT: X509Certificate2Collection.Import/Export have NO SecureString overload (only
      X509Certificate2 itself does). Hand one in anyway and PowerShell quietly stringifies it to
      "System.Security.SecureString" - the PFX would then carry a completely different password
      than the one that was typed. So these calls deliberately get plain text.
    #>
    param([securestring]$Secure)
    if (-not $Secure) { return '' }
    $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secure)
    try { return [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
}

function Get-PasswordBytes {
    param([securestring]$Secure)
    if (-not $Secure) { return $null }
    $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($Secure)
    try { return ,([Text.Encoding]::UTF8.GetBytes([Runtime.InteropServices.Marshal]::PtrToStringBSTR($b))) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) }
}

function Get-Pbkdf2Bytes {
    <# PBKDF2 with a selectable HMAC. Rfc2898DeriveBytes on .NET Framework only does SHA-1. #>
    param([byte[]]$Password, [byte[]]$Salt, [int]$Iterations, [int]$Length, [string]$Prf = 'SHA1')
    $hmac = switch ($Prf) {
        'SHA256' { New-Object Security.Cryptography.HMACSHA256(, $Password) }
        'SHA512' { New-Object Security.Cryptography.HMACSHA512(, $Password) }
        'SHA384' { New-Object Security.Cryptography.HMACSHA384(, $Password) }
        default  { New-Object Security.Cryptography.HMACSHA1(, $Password) }
    }
    try {
        $hLen = $hmac.HashSize / 8
        $blocks = [math]::Ceiling($Length / $hLen)
        $out = New-Object byte[] ($blocks * $hLen)
        for ($i = 1; $i -le $blocks; $i++) {
            $seed = New-Object byte[] ($Salt.Length + 4)
            [Array]::Copy($Salt, $seed, $Salt.Length)
            $seed[$Salt.Length]     = [byte](($i -shr 24) -band 0xFF)
            $seed[$Salt.Length + 1] = [byte](($i -shr 16) -band 0xFF)
            $seed[$Salt.Length + 2] = [byte](($i -shr 8)  -band 0xFF)
            $seed[$Salt.Length + 3] = [byte]($i -band 0xFF)
            $u = $hmac.ComputeHash($seed)
            $acc = $u.Clone()
            for ($j = 1; $j -lt $Iterations; $j++) {
                $u = $hmac.ComputeHash($u)
                for ($k = 0; $k -lt $hLen; $k++) { $acc[$k] = $acc[$k] -bxor $u[$k] }
            }
            [Array]::Copy($acc, 0, $out, ($i - 1) * $hLen, $hLen)
        }
        $res = New-Object byte[] $Length
        [Array]::Copy($out, $res, $Length)
        return ,$res
    } finally { $hmac.Dispose() }
}

function Get-OpenSslKdfBytes {
    <# Key derivation of the classic encrypted PEM format (Proc-Type/DEK-Info): a chain of MD5. #>
    param([byte[]]$Password, [byte[]]$Salt, [int]$Length)
    $md5 = [Security.Cryptography.MD5]::Create()
    try {
        $out = New-Object byte[] $Length
        $pos = 0; $prev = @()
        while ($pos -lt $Length) {
            $buf = New-Object byte[] ($prev.Length + $Password.Length + $Salt.Length)
            if ($prev.Length) { [Array]::Copy($prev, 0, $buf, 0, $prev.Length) }
            [Array]::Copy($Password, 0, $buf, $prev.Length, $Password.Length)
            [Array]::Copy($Salt, 0, $buf, $prev.Length + $Password.Length, $Salt.Length)
            $prev = $md5.ComputeHash($buf)
            $take = [math]::Min($prev.Length, $Length - $pos)
            [Array]::Copy($prev, 0, $out, $pos, $take)
            $pos += $take
        }
        return ,$out
    } finally { $md5.Dispose() }
}

function Invoke-SymmetricDecrypt {
    param([byte[]]$Data, [byte[]]$Key, [byte[]]$Iv, [ValidateSet('AES', '3DES', 'DES')][string]$Algorithm)
    $alg = switch ($Algorithm) {
        'AES'  { New-Object Security.Cryptography.AesManaged }
        '3DES' { New-Object Security.Cryptography.TripleDESCryptoServiceProvider }
        'DES'  { New-Object Security.Cryptography.DESCryptoServiceProvider }
    }
    try {
        $alg.Mode = 'CBC'; $alg.Padding = 'PKCS7'; $alg.Key = $Key; $alg.IV = $Iv
        $dec = $alg.CreateDecryptor()
        try { return ,($dec.TransformFinalBlock($Data, 0, $Data.Length)) } finally { $dec.Dispose() }
    } catch [Security.Cryptography.CryptographicException] {
        throw 'The private key could not be decrypted - the passphrase (-KeyPassword) is most likely wrong.'
    } finally { $alg.Dispose() }
}

function Get-CipherInfo {
    <# Name from DEK-Info or an OID -> algorithm, key size and IV size. #>
    param([string]$Name)
    switch -Regex ($Name) {
        '^AES-128-CBC$|2\.16\.840\.1\.101\.3\.4\.1\.2'  { return @{ Alg = 'AES';  KeySize = 16; IvSize = 16 } }
        '^AES-192-CBC$|2\.16\.840\.1\.101\.3\.4\.1\.22' { return @{ Alg = 'AES';  KeySize = 24; IvSize = 16 } }
        '^AES-256-CBC$|2\.16\.840\.1\.101\.3\.4\.1\.42' { return @{ Alg = 'AES';  KeySize = 32; IvSize = 16 } }
        '^DES-EDE3-CBC$|1\.2\.840\.113549\.3\.7'        { return @{ Alg = '3DES'; KeySize = 24; IvSize = 8 } }
        '^DES-CBC$|1\.3\.14\.3\.2\.7'                   { return @{ Alg = 'DES';  KeySize = 8;  IvSize = 8 } }
        default { throw "Unsupported key encryption algorithm: $Name" }
    }
}

function ConvertFrom-Pkcs1 {
    <# PKCS#1 RSAPrivateKey (DER) -> RSAParameters #>
    param([byte[]]$Der)
    $seq = Read-DerTlv -Data $Der -Offset 0
    if ($seq.Tag -ne 0x30) { throw 'Key: expected a SEQUENCE - this is not a valid PKCS#1 structure.' }
    $it = @(Get-DerSequenceItems -SequenceContent $seq.Value)
    if ($it.Count -lt 9) { throw "Key: PKCS#1 expects 9 fields, found $($it.Count). Only RSA is supported." }
    $n = ConvertTo-UnsignedBytes $it[1].Value
    $k = $n.Length; $h = [int][math]::Ceiling($k / 2)
    $p = New-Object Security.Cryptography.RSAParameters
    $p.Modulus  = $n
    $p.Exponent = ConvertTo-UnsignedBytes $it[2].Value
    $p.D        = ConvertTo-UnsignedBytes $it[3].Value $k
    $p.P        = ConvertTo-UnsignedBytes $it[4].Value $h
    $p.Q        = ConvertTo-UnsignedBytes $it[5].Value $h
    $p.DP       = ConvertTo-UnsignedBytes $it[6].Value $h
    $p.DQ       = ConvertTo-UnsignedBytes $it[7].Value $h
    $p.InverseQ = ConvertTo-UnsignedBytes $it[8].Value $h
    return $p
}

function ConvertFrom-Pkcs8 {
    <# PKCS#8 PrivateKeyInfo (DER) -> RSAParameters #>
    param([byte[]]$Der)
    $seq = Read-DerTlv -Data $Der -Offset 0
    $it = @(Get-DerSequenceItems -SequenceContent $seq.Value)
    if ($it.Count -lt 3) { throw 'Key: incomplete PKCS#8 structure.' }
    $algItems = @(Get-DerSequenceItems -SequenceContent $it[1].Value)
    $oid = ConvertFrom-DerOid $algItems[0].Value
    if ($oid -ne '1.2.840.113549.1.1.1') {
        $kind = if ($oid -eq '1.2.840.10045.2.1') { 'an EC (ECDSA) key' } else { "not an RSA key (OID $oid)" }
        throw "The private key is $kind. This tool supports RSA keys only."
    }
    return (ConvertFrom-Pkcs1 -Der $it[2].Value)
}

function ConvertFrom-EncryptedPkcs8 {
    <# EncryptedPrivateKeyInfo using PBES2 (PBKDF2 + AES/3DES-CBC) -> RSAParameters #>
    param([byte[]]$Der, [byte[]]$Password)
    if (-not $Password) { throw 'The private key is encrypted - give its passphrase with -KeyPassword (in the window: Passphrase).' }
    $seq = Read-DerTlv -Data $Der -Offset 0
    $it  = @(Get-DerSequenceItems -SequenceContent $seq.Value)
    $algItems = @(Get-DerSequenceItems -SequenceContent $it[0].Value)
    $schemeOid = ConvertFrom-DerOid $algItems[0].Value
    if ($schemeOid -ne '1.2.840.113549.1.5.13') {
        throw "Unsupported key encryption scheme (OID $schemeOid). Please supply the key unencrypted."
    }
    $pbes2 = @(Get-DerSequenceItems -SequenceContent $algItems[1].Value)   # { KDF, cipher }
    $kdf   = @(Get-DerSequenceItems -SequenceContent $pbes2[0].Value)      # { OID pbkdf2, params }
    if ((ConvertFrom-DerOid $kdf[0].Value) -ne '1.2.840.113549.1.5.12') { throw 'Unsupported key derivation (PBKDF2 expected).' }
    $kdfP  = @(Get-DerSequenceItems -SequenceContent $kdf[1].Value)        # { salt, iter, [keylen], [prf] }
    $salt  = $kdfP[0].Value
    $iter  = [int](New-Object Numerics.BigInteger(, ([byte[]]($kdfP[1].Value[($kdfP[1].Value.Length - 1)..0]))))
    $prf = 'SHA1'
    foreach ($p in $kdfP) {
        if ($p.Tag -eq 0x30) {
            $inner = @(Get-DerSequenceItems -SequenceContent $p.Value)
            switch (ConvertFrom-DerOid $inner[0].Value) {
                '1.2.840.113549.2.9'  { $prf = 'SHA256' }
                '1.2.840.113549.2.11' { $prf = 'SHA512' }
                '1.2.840.113549.2.10' { $prf = 'SHA384' }
            }
        }
    }
    $cipher = @(Get-DerSequenceItems -SequenceContent $pbes2[1].Value)     # { OID, IV }
    $info   = Get-CipherInfo (ConvertFrom-DerOid $cipher[0].Value)
    $iv     = $cipher[1].Value
    $key    = Get-Pbkdf2Bytes -Password $Password -Salt $salt -Iterations $iter -Length $info.KeySize -Prf $prf
    $plain  = Invoke-SymmetricDecrypt -Data $it[1].Value -Key $key -Iv $iv -Algorithm $info.Alg
    return (ConvertFrom-Pkcs8 -Der $plain)
}

function Import-PrivateKey {
    <#
      Reads an RSA private key from a file (PEM or DER) and returns RSAParameters.
      Handles PKCS#1 and PKCS#8, encrypted or not.
    #>
    param([string]$Path, [securestring]$Password)
    $Path = Resolve-ToolPath $Path
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "Key file not found: $Path" }
    $raw = Read-FileBytes $Path
    $pw  = Get-PasswordBytes $Password

    if (-not (Test-IsTextFile $raw)) {
        # DER: try PKCS#8 first, then PKCS#1
        try { return (ConvertFrom-Pkcs8 -Der $raw) } catch { }
        return (ConvertFrom-Pkcs1 -Der $raw)
    }

    $text = [Text.Encoding]::UTF8.GetString($raw)
    $blocks = @(Get-PemBlocks -Text $text)
    if (-not $blocks.Count) { throw "No PEM block found in $([IO.Path]::GetFileName($Path))." }

    $keyBlock = $blocks | Where-Object { $_.Label -match 'PRIVATE KEY' } | Select-Object -First 1
    if (-not $keyBlock) {
        throw "$([IO.Path]::GetFileName($Path)) contains no private key (found: $(($blocks | ForEach-Object Label) -join ', '))."
    }

    switch -Regex ($keyBlock.Label) {
        '^EC PRIVATE KEY$' { throw 'The private key is an EC (ECDSA) key. This tool supports RSA keys only.' }
        '^(DSA|OPENSSH) PRIVATE KEY$' { throw "The private key is a $($keyBlock.Label -replace ' PRIVATE KEY$') key. This tool supports RSA keys only (PKCS#1 or PKCS#8)." }
        'ENCRYPTED PRIVATE KEY' { return (ConvertFrom-EncryptedPkcs8 -Der $keyBlock.Bytes -Password $pw) }
        'RSA PRIVATE KEY' {
            if ($keyBlock.Headers.ContainsKey('DEK-Info')) {
                if (-not $pw) { throw 'The private key is encrypted - give its passphrase with -KeyPassword (in the window: Passphrase).' }
                $parts = $keyBlock.Headers['DEK-Info'] -split ','
                $info  = Get-CipherInfo $parts[0].Trim()
                $iv    = [byte[]]( ($parts[1].Trim() -split '(..)' | Where-Object { $_ }) | ForEach-Object { [Convert]::ToByte($_, 16) } )
                $salt  = $iv[0..7]
                $key   = Get-OpenSslKdfBytes -Password $pw -Salt $salt -Length $info.KeySize
                $plain = Invoke-SymmetricDecrypt -Data $keyBlock.Bytes -Key $key -Iv $iv -Algorithm $info.Alg
                return (ConvertFrom-Pkcs1 -Der $plain)
            }
            return (ConvertFrom-Pkcs1 -Der $keyBlock.Bytes)
        }
        'PRIVATE KEY' { return (ConvertFrom-Pkcs8 -Der $keyBlock.Bytes) }
        default { throw "Unknown key type: $($keyBlock.Label)" }
    }
}
#endregion

#region ----------------------------------------------------------------- Certificates
function Import-Certificates {
    <# Reads every certificate in a file: PEM (bundle too), DER or PKCS#7 (.p7b). #>
    param([string]$Path)
    $Path = Resolve-ToolPath $Path
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { throw "File not found: $Path" }
    $raw = Read-FileBytes $Path
    $certs = @()
    if (Test-IsTextFile $raw) {
        $blocks = @(Get-PemBlocks -Text ([Text.Encoding]::UTF8.GetString($raw)))
        foreach ($b in $blocks) {
            if ($b.Label -match 'CERTIFICATE' -and $b.Label -notmatch 'REQUEST') {
                $certs += New-Object Security.Cryptography.X509Certificates.X509Certificate2(, $b.Bytes)
            } elseif ($b.Label -eq 'PKCS7' -or $b.Label -eq 'CMS') {
                # PEM coded .p7b (openssl crl2pkcs7): the block holds the same DER a binary .p7b has.
                $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
                $coll.Import($b.Bytes)
                $certs += @($coll)
            }
        }
        if ($certs.Count) { return $certs }
        $found = if ($blocks.Count) { "found: $(($blocks | ForEach-Object Label) -join ', ')" } else { 'no PEM block at all' }
        throw "No certificate found in $([IO.Path]::GetFileName($Path)) ($found)."
    }
    # DER or PKCS#7
    try {
        $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
        $coll.Import($raw)          # handles single DER as well as P7B
        if ($coll.Count) { return @($coll) }
    } catch { }
    return @(New-Object Security.Cryptography.X509Certificates.X509Certificate2(, $raw))
}

function Select-LeafCertificate {
    <#
      Picks the end entity certificate out of a file holding several: the one that issued none of
      the others. (Reading basic constraints would be clumsier and breaks when the extension is
      absent.)
    #>
    param($Certificates)
    $certs = @($Certificates)
    if ($certs.Count -eq 1) { return $certs[0] }
    $issuers = @($certs | ForEach-Object { $_.Issuer })
    $cand = @($certs | Where-Object { $issuers -notcontains $_.Subject })
    if (-not $cand.Count) { $cand = $certs }
    return @($cand | Sort-Object NotAfter -Descending)[0]
}

function Test-KeyMatchesCertificate {
    <# Compares the public key inside the certificate with the private key. #>
    param($Certificate, [Security.Cryptography.RSAParameters]$KeyParameters)
    $pub = $Certificate.PublicKey.Key
    if ($pub -isnot [Security.Cryptography.RSA]) { return $false }
    $certMod = $pub.ExportParameters($false).Modulus
    $keyMod  = $KeyParameters.Modulus
    if ($certMod.Length -ne $keyMod.Length) { return $false }
    $diff = 0
    for ($i = 0; $i -lt $certMod.Length; $i++) { $diff = $diff -bor ($certMod[$i] -bxor $keyMod[$i]) }
    return ($diff -eq 0)
}

function Get-AiaUrls {
    <# caIssuers addresses from the Authority Information Access extension (1.3.6.1.5.5.7.1.1). #>
    param($Certificate)
    $ext = $Certificate.Extensions | Where-Object { $_.Oid.Value -eq '1.3.6.1.5.5.7.1.1' } | Select-Object -First 1
    if (-not $ext) { return @() }
    $txt = $ext.Format($true)
    return @([regex]::Matches($txt, 'https?://\S+') | ForEach-Object { $_.Value.TrimEnd(')', ',', ';') } |
             Where-Object { $_ -notmatch '/ocsp' } | Select-Object -Unique)
}

function Resolve-CertificateChain {
    <#
      Works out the chain for the leaf: from the supplied certificates and, with $AutoChain, also
      from the Windows certificate store and the AIA address (Windows chain building does that on
      its own as long as the machine is online).
      Returns the intermediates (without the leaf), the root separately, plus status information.
    #>
    param($Leaf, $Extra = @(), [bool]$AutoChain = $true)
    $chain = New-Object Security.Cryptography.X509Certificates.X509Chain
    $chain.ChainPolicy.RevocationMode = 'NoCheck'
    $chain.ChainPolicy.VerificationFlags = 'IgnoreNotTimeValid,IgnoreCtlNotTimeValid,IgnoreInvalidBasicConstraints,IgnoreWrongUsage,IgnoreInvalidName,IgnoreInvalidPolicy'
    foreach ($c in $Extra) { [void]$chain.ChainPolicy.ExtraStore.Add($c) }
    [void]$chain.Build($Leaf)

    $elements = @($chain.ChainElements | ForEach-Object { $_.Certificate })
    $inter = @(); $root = $null
    if ($elements.Count -gt 1) {
        for ($i = 1; $i -lt $elements.Count; $i++) {
            $c = $elements[$i]
            if ($c.Subject -eq $c.Issuer) { $root = $c } else { $inter += $c }
        }
    }
    $statuses = @($chain.ChainStatus | ForEach-Object { $_.Status } | Select-Object -Unique)
    [pscustomobject]@{
        Intermediates = $inter
        Root          = $root
        Complete      = (-not ($statuses -contains 'PartialChain'))
        # Where an incomplete chain stops: 'Intermediate' - not even the issuer of the leaf was found,
        # so an intermediate is missing for sure. 'RootUnknown' - at least one intermediate is there and
        # only the issuer of the topmost one is unknown here; normally that is a root CA this machine
        # does not trust (private CA). 'None' - complete.
        Gap           = $(if (-not ($statuses -contains 'PartialChain')) { 'None' } elseif ($inter.Count) { 'RootUnknown' } else { 'Intermediate' })
        Top           = $(if ($inter.Count) { $inter[-1] } else { $Leaf })
        Status        = $statuses
        AiaUrls       = @(Get-AiaUrls -Certificate $Leaf)
    }
}

function Write-ChainGap {
    <# Log line for an incomplete chain, while building and in "Check only". #>
    param($Chain)
    if ($Chain.Gap -eq 'Intermediate') {
        Write-Step "The chain is incomplete - the issuer of the certificate ('$($Chain.Top.Issuer)') is missing: add the intermediate with -ChainPath (window: Chain). Servers bind such a certificate anyway, but clients reject it." WARN
    } elseif ($Chain.Gap -eq 'RootUnknown') {
        Write-Step ("The issuer of '$($Chain.Top.Subject)' ('$($Chain.Top.Issuer)') is not known on this machine. Normally that is the root CA " +
            '(for example a private CA not trusted here): then nothing is missing, the root stays out of the PFX anyway. If it is another intermediate, add it with -ChainPath.') INFO
    }
}

function Get-CertificateFromUrl {
    <# Downloads a certificate from an AIA address (DER, PEM or P7B). #>
    param([string]$Url)
    $tmp = [IO.Path]::GetTempFileName()
    try {
        $old = $ProgressPreference; $ProgressPreference = 'SilentlyContinue'
        try { Invoke-WebRequest -Uri $Url -OutFile $tmp -UseBasicParsing -TimeoutSec 20 }
        finally { $ProgressPreference = $old }
        return @(Import-Certificates -Path $tmp)
    } finally { Remove-Item $tmp -Force -ErrorAction SilentlyContinue }
}
#endregion

#region ----------------------------------------------------------------- Checking a certificate or PFX
# Every check returns result objects: Check, Status (OK, WARN, ERROR or INFO), Message, Fix.
# The checks only read; they work the same on .NET Framework (Windows PowerShell 5.1) and .NET.

function New-CheckResult {
    param([string]$Check, [ValidateSet('OK', 'WARN', 'ERROR', 'INFO')][string]$Status, [string]$Message, [string]$Fix = '')
    [pscustomobject]@{ Check = $Check; Status = $Status; Message = $Message; Fix = $Fix }
}

function Get-CertificateCommonNames {
    <# Every CN of the subject, without quotes. #>
    param($Certificate)
    $flags = [Security.Cryptography.X509Certificates.X500DistinguishedNameFlags]::UseNewLines
    $lines = $Certificate.SubjectName.Decode($flags) -split "`r?`n"
    return @($lines | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^CN=' } |
             ForEach-Object { $_.Substring(3).Trim().Trim('"') } | Where-Object { $_ })
}

function Get-CertificateSan {
    <#
      DNS names and IP addresses from the Subject Alternative Name (2.5.29.17). Read from the DER
      by hand: .NET Framework has no SAN class, and Format() depends on the language of Windows.
    #>
    param($Certificate)
    $ext = $Certificate.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.17' } | Select-Object -First 1
    $dns = @(); $ip = @()
    if (-not $ext) { return [pscustomobject]@{ Present = $false; Dns = $dns; Ip = $ip } }
    $seq = Read-DerTlv -Data $ext.RawData -Offset 0
    foreach ($gn in @(Get-DerSequenceItems -SequenceContent $seq.Value)) {
        if ($gn.Tag -eq 0x82) { $dns += [Text.Encoding]::ASCII.GetString($gn.Value) }                 # [2] dNSName
        elseif ($gn.Tag -eq 0x87 -and $gn.Value.Length -in 4, 16) { $ip += ([Net.IPAddress]::new([byte[]]$gn.Value)).ToString() }  # [7] iPAddress
    }
    [pscustomobject]@{ Present = $true; Dns = $dns; Ip = $ip }
}

function Find-SanMatch {
    <# The SAN entry that covers $Name: the same name, or a wildcard for exactly one label. '' if none. #>
    param([string]$Name, [string[]]$SanDns = @())
    foreach ($s in $SanDns) { if ($s -ieq $Name) { return $s } }
    foreach ($s in $SanDns) {
        if (-not $s.StartsWith('*.')) { continue }
        $suffix = $s.Substring(1)
        if ($Name.Length -gt $suffix.Length -and $Name.EndsWith($suffix, [StringComparison]::OrdinalIgnoreCase)) {
            $label = $Name.Substring(0, $Name.Length - $suffix.Length)
            if ($label -notmatch '[.*]') { return $s }
        }
    }
    return ''
}

function Test-CertificateSan {
    <#
      The core check: is there a SAN, and does it contain the CN?
      With a SAN present, clients match the host name against the SAN only, the CN is not used:
        RFC 2818, 3.1: https://www.rfc-editor.org/rfc/rfc2818#section-3.1
        RFC 9525 (replaces RFC 6125, no CN fallback at all): https://www.rfc-editor.org/rfc/rfc9525
      Microsoft for connectors to Exchange Online: "We recommend that your certificate's common name or
      subject alternative name matches the primary SMTP domain for your organization."
        https://learn.microsoft.com/en-us/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/set-up-connectors-to-route-mail
    #>
    param($Certificate)
    $san = Get-CertificateSan -Certificate $Certificate
    $cns = @(Get-CertificateCommonNames -Certificate $Certificate)
    $cnText = if ($cns.Count) { $cns -join ', ' } else { '(none)' }
    $first = if ($cns.Count) { $cns[0] } else { '<host name>' }
    $fix = "Best practice: when requesting the certificate, fill the SAN with the same name (DNS=$first) plus every other name. A SAN cannot be added later - the certificate has to be requested again."
    if (-not $san.Present) {
        return New-CheckResult 'SAN' 'WARN' ("NO Subject Alternative Name (CN: $cnText). Modern TLS clients match the host name against the SAN only, " +
            'so they reject this certificate even though the CN is right.') $fix
    }
    $sanText = @($san.Dns + $san.Ip) -join ', '
    if (-not $sanText) { $sanText = '(empty)' }
    if (-not $cns.Count) { return New-CheckResult 'SAN' 'OK' "SAN: $sanText (no CN in the subject, which is fine)." }
    $missing = @(); $notes = @()
    foreach ($cn in $cns) {
        $ipCn = $null
        if ([Net.IPAddress]::TryParse($cn, [ref]$ipCn)) {
            if ($san.Ip -notcontains $ipCn.ToString()) { $missing += $cn }
            continue
        }
        $hit = Find-SanMatch -Name $cn -SanDns $san.Dns
        if (-not $hit) { $missing += $cn }
        elseif ($hit -ine $cn) { $notes += "$cn is covered by $hit" }
    }
    if ($missing.Count) {
        return New-CheckResult 'SAN' 'WARN' ("The CN $($missing -join ', ') is NOT in the SAN ($sanText). With a SAN present the CN is not used for " +
            "name matching: clients connecting as $($missing[0]) reject this certificate.") $fix
    }
    $extra = if ($notes.Count) { " ($($notes -join '; '))" } else { '' }
    return New-CheckResult 'SAN' 'OK' "The CN $cnText is in the SAN$extra. SAN: $sanText."
}

function Get-WildcardApexHint {
    <#
      A note, no verdict: *.domain.tld in the SAN without domain.tld itself.
      RFC 9525, 6.3: "A wildcard in a presented identifier can only match one label in a reference
      identifier." and 7.1 (wildcard certificates): https://www.rfc-editor.org/rfc/rfc9525#section-6.3
      https://www.rfc-editor.org/rfc/rfc9525#section-7.1
    #>
    param($Certificate)
    $dns = @((Get-CertificateSan -Certificate $Certificate).Dns)
    foreach ($w in @($dns | Where-Object { $_.StartsWith('*.') })) {
        $apex = $w.Substring(2)
        if (@($dns | Where-Object { $_ -ieq $apex }).Count) { continue }
        $one = "mail.$apex"
        New-CheckResult 'SAN' 'INFO' ("$w covers exactly one label ($one), not $apex itself and not a.b.$apex. " +
            "Add $apex to the SAN only if a service is reached under the bare domain.")
    }
}

function Write-SanCheck {
    <# The SAN check while building or in "Check only": logged at once, the result goes back to the caller. #>
    param($Certificate)
    $r = Test-CertificateSan -Certificate $Certificate
    Write-Step $r.Message $r.Status
    if ($r.Fix -and $r.Status -ne 'OK') { Write-Step "  -> $($r.Fix)" WARN }
    foreach ($h in @(Get-WildcardApexHint -Certificate $Certificate)) { Write-Step $h.Message INFO }
    return $r
}

function Test-CertificateValidity {
    param($Certificate, [int]$WarnDays = 30, [datetime]$Now = (Get-Date))
    $to = $Certificate.NotAfter.ToString('yyyy-MM-dd')
    if ($Certificate.NotAfter -lt $Now) {
        return New-CheckResult 'Validity' 'ERROR' "Expired on $to." 'Renew the certificate and build or export a new PFX.'
    }
    if ($Certificate.NotBefore -gt $Now) {
        return New-CheckResult 'Validity' 'ERROR' "Not valid before $($Certificate.NotBefore.ToString('yyyy-MM-dd HH:mm'))." 'Wait for the start date, or check the clock of this machine.'
    }
    $days = [int][math]::Floor(($Certificate.NotAfter - $Now).TotalDays)
    if ($days -lt $WarnDays) {
        return New-CheckResult 'Validity' 'WARN' "Expires in $days day(s), on $to." 'Renew it now, before it expires.'
    }
    return New-CheckResult 'Validity' 'OK' "Valid until $to ($days days left)."
}

function Test-CertificateEku {
    <# Server Authentication is needed for TLS servers (IIS, SMTP); Client Authentication is reported as a note. #>
    param($Certificate)
    $raw = $Certificate.Extensions | Where-Object { $_.Oid.Value -eq '2.5.29.37' } | Select-Object -First 1
    if (-not $raw) {
        return New-CheckResult 'EKU' 'OK' 'No Enhanced Key Usage restriction - usable for server and client authentication.'
    }
    $eku = New-Object Security.Cryptography.X509Certificates.X509EnhancedKeyUsageExtension($raw, $raw.Critical)
    $oids = @($eku.EnhancedKeyUsages | ForEach-Object { $_.Value })
    $names = @($eku.EnhancedKeyUsages | ForEach-Object { if ($_.FriendlyName) { $_.FriendlyName } else { $_.Value } }) -join ', '
    $any = $oids -contains '2.5.29.37.0'
    if (-not ($any -or $oids -contains '1.3.6.1.5.5.7.3.1')) {
        return New-CheckResult 'EKU' 'ERROR' "No Server Authentication (EKU: $names). TLS servers such as IIS or Exchange SMTP cannot use it." `
            'Request a certificate with Server Authentication (for example the template "Web Server").'
    }
    $out = @(New-CheckResult 'EKU' 'OK' "Server Authentication present (EKU: $names).")
    if (-not ($any -or $oids -contains '1.3.6.1.5.5.7.3.2')) {
        # Exchange also presents the certificate as the SENDING server (Send connector, TlsCertificateName):
        # https://learn.microsoft.com/en-us/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/set-up-connectors-to-route-mail
        $out += New-CheckResult 'EKU' 'INFO' ('No Client Authentication. For SMTP the certificate is also presented by the sending side; ' +
            'should a receiving server refuse it, this is the first thing to check.')
    }
    return $out
}

function Get-KeySize {
    <#
      Read through the base class: on Linux RSAOpenSsl overrides only the setter of KeySize, and
      PowerShell then reports the property as write-only.
    #>
    param($Key)
    return [int][Security.Cryptography.AsymmetricAlgorithm].GetProperty('KeySize').GetValue($Key, $null)
}

function Test-PfxPrivateKey {
    <# Private key present, matching (sign and verify), type and size. Exportability is not stored in a PFX. #>
    param($Certificate)
    if (-not $Certificate.HasPrivateKey) {
        return New-CheckResult 'Private key' 'ERROR' 'The PFX holds no private key for this certificate - a server cannot use it for TLS.' `
            'Export it again including the private key, or build a new PFX with this tool from certificate and key file.'
    }
    $out = @()
    $data = New-Object byte[] 32
    $rng = [Security.Cryptography.RandomNumberGenerator]::Create()
    try { $rng.GetBytes($data) } finally { $rng.Dispose() }
    $sha256 = [Security.Cryptography.HashAlgorithmName]::SHA256
    $kind = ''; $bits = 0
    try {
        $pub = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPublicKey($Certificate)
        if ($pub) {
            $kind = 'RSA'; $bits = Get-KeySize $pub
            $priv = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::GetRSAPrivateKey($Certificate)
            $pad = [Security.Cryptography.RSASignaturePadding]::Pkcs1
            $match = $priv -and $pub.VerifyData($data, $priv.SignData($data, $sha256, $pad), $sha256, $pad)
        } else {
            $pub = [Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPublicKey($Certificate)
            if (-not $pub) { throw "unsupported key type ($($Certificate.PublicKey.Oid.FriendlyName))" }
            $kind = 'ECDSA'; $bits = Get-KeySize $pub
            $priv = [Security.Cryptography.X509Certificates.ECDsaCertificateExtensions]::GetECDsaPrivateKey($Certificate)
            $match = $priv -and $pub.VerifyData($data, $priv.SignData($data, $sha256), $sha256)
        }
    } catch {
        return New-CheckResult 'Private key' 'ERROR' "The private key cannot be used: $($_.Exception.Message)" 'Export the PFX again, or build it anew with this tool.'
    }
    if ($match) { $out += New-CheckResult 'Private key' 'OK' 'Present and belongs to the certificate (test signature verified).' }
    else {
        $out += New-CheckResult 'Private key' 'ERROR' 'The private key does NOT belong to this certificate.' 'Build the PFX again from the certificate and its own key.'
    }
    if ($kind -eq 'RSA') {
        if ($bits -lt 2048) { $out += New-CheckResult 'Key size' 'ERROR' "RSA $bits bit - too short." 'Request a new certificate with an RSA key of at least 2048 bit.' }
        else { $out += New-CheckResult 'Key size' 'OK' "RSA $bits bit." }
    } else {
        $out += New-CheckResult 'Key size' 'WARN' "$kind $bits bit, not RSA." 'Check that the system you import it into supports ECC certificates; if unsure, request an RSA certificate (2048 bit or more).'
    }
    $out += New-CheckResult 'Exportable' 'INFO' ('A PFX does not record whether the key may be exported again - the import decides ' +
        '(Import-PfxCertificate -Exportable, Import-ExchangeCertificate -PrivateKeyExportable $true).')
    return $out
}

function Test-PfxChain {
    <#
      Which intermediates does the PFX bring along? A server sends only the chain it has. The chain
      is built from the PFX, the certificate store of this machine and - on Windows - AIA.
    #>
    param($Leaf, $Others = @(), $ExtraCertificates = @())
    if ($Leaf.Subject -eq $Leaf.Issuer) {
        return New-CheckResult 'Chain' 'WARN' 'Self-signed: only systems that trust exactly this certificate accept it.' 'For anything outside your own servers use a certificate from a CA.'
    }
    $res = Resolve-CertificateChain -Leaf $Leaf -Extra (@($Others) + @($ExtraCertificates))
    $inPfx = @($Others | ForEach-Object { $_.Thumbprint })
    $notIn = @($res.Intermediates | Where-Object { $inPfx -notcontains $_.Thumbprint })
    $fix = 'Build the PFX again with this tool: it adds the intermediates (chain file, certificate store or AIA download).'
    if ($res.Gap -eq 'Intermediate') {
        return New-CheckResult 'Chain' 'WARN' "The PFX holds no intermediate, and the issuer '$($Leaf.Issuer)' is not on this machine either. Clients then cannot build the chain." $fix
    }
    if ($notIn.Count) {
        return New-CheckResult 'Chain' 'WARN' ("Intermediate(s) NOT in the PFX: $(($notIn | ForEach-Object { $_.Subject }) -join '; '). " +
            'This machine found them elsewhere, but a server sends only what the PFX brings along.') $fix
    }
    if ($res.Gap -eq 'RootUnknown') {
        return New-CheckResult 'Chain' 'INFO' ("$(@($res.Intermediates).Count) intermediate(s) in the PFX. The issuer of '$($res.Top.Subject)' ('$($res.Top.Issuer)') " +
            'is not known on this machine - normally the root CA, which does not belong into the PFX; the clients have to trust it. ' +
            'To confirm, give the root certificate with -ChainPath (window: Root / chain).')
    }
    $rootText = if ($res.Root) { "root '$($res.Root.Subject)'" } else { 'no root' }
    return New-CheckResult 'Chain' 'OK' "Complete: $(@($res.Intermediates).Count) intermediate(s) in the PFX, $rootText."
}

function Test-SignatureAlgorithm {
    <# SHA1 and MD5 signatures: an error on the certificate itself, a warning on an intermediate. #>
    param($Leaf, $Others = @())
    $weak = @{
        '1.2.840.113549.1.1.5' = 'sha1RSA'; '1.3.14.3.2.29' = 'sha1RSA'; '1.2.840.10045.4.1' = 'sha1ECDSA'
        '1.2.840.10040.4.3' = 'sha1DSA'; '1.2.840.113549.1.1.4' = 'md5RSA'; '1.2.840.113549.1.1.2' = 'md2RSA'
    }
    $oid = $Leaf.SignatureAlgorithm.Value
    if ($weak.ContainsKey($oid)) {
        return New-CheckResult 'Signature' 'ERROR' "Signed with $($weak[$oid]) - clients reject SHA1 and MD5 signatures." 'Request a new certificate signed with SHA-256 or better.'
    }
    $name = if ($Leaf.SignatureAlgorithm.FriendlyName) { $Leaf.SignatureAlgorithm.FriendlyName } else { $oid }
    $bad = @($Others | Where-Object { $_.Subject -ne $_.Issuer -and $weak.ContainsKey($_.SignatureAlgorithm.Value) })
    if ($bad.Count) {
        return New-CheckResult 'Signature' 'WARN' "Certificate: $name, but intermediate '$($bad[0].Subject)' is signed with $($weak[$bad[0].SignatureAlgorithm.Value])." 'Get the current intermediate from the CA and build the PFX again.'
    }
    return New-CheckResult 'Signature' 'OK' "$name."
}

function Get-ExchangeSmtpHint {
    <#
      A note, not a verdict. Sources:
        Send connector, TlsCertificateName "<I>X.500Issuer<S>X.500Subject":
          https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-sendconnector
        Inbound connector in Exchange Online, TlsSenderCertificateName (an SMTP domain):
          https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-inboundconnector
        "certificate that the sending server uses to authenticate with Office 365", "subject name or
        subject alternative name (SAN) matches this domain name":
          https://learn.microsoft.com/en-us/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/set-up-connectors-to-route-mail
        Hybrid secure mail transport: https://learn.microsoft.com/en-us/exchange/certificate-requirements
    #>
    param($Certificate)
    $san = Get-CertificateSan -Certificate $Certificate
    $names = @(@(Get-CertificateCommonNames -Certificate $Certificate) + @($san.Dns) | Select-Object -Unique)
    $nameText = if ($names.Count) { $names -join ', ' } else { '(none)' }
    return New-CheckResult 'Exchange' 'INFO' ("As SMTP certificate towards Exchange Online the Send connector presents the certificate named in " +
        "TlsCertificateName (here: <I>$($Certificate.Issuer)<S>$($Certificate.Subject)). The inbound connector in Exchange Online " +
        "(with hybrid the one the Hybrid Configuration Wizard created) can require a domain in TlsSenderCertificateName, which has to match " +
        "the subject name or the SAN of this certificate - check the SAN. Names in this certificate: $nameText. " +
        "Compare with Get-InboundConnector | Format-List Name,TlsSenderCertificateName " +
        'and Get-SendConnector | Format-List Name,TlsCertificateName; if issuer or subject change on renewal, update TlsCertificateName.')
}

function Test-PfxFile {
    <# Opens a PFX, runs every check, logs it and returns a summary object with the single results. #>
    param([string]$Path, [securestring]$Password, [int]$WarnDays = 30, $ExtraCertificates = @())
    Write-Step "PFX check $script:Version" STEP
    $full = Resolve-ToolPath $Path
    if (-not $full -or -not (Test-Path -LiteralPath $full -PathType Leaf)) { throw "PFX file not found: $Path" }
    $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
    try {
        # Plain text on purpose - see ConvertFrom-SecureStringPlain for why.
        $coll.Import([IO.File]::ReadAllBytes($full), (ConvertFrom-SecureStringPlain $Password), 'EphemeralKeySet')
    } catch {
        if (-not $Password -or $Password.Length -eq 0) {
            throw "The PFX could not be opened without a password - give it with -PfxPassword (window: PFX password). If it really has none, the file is not a PFX or is damaged. ($($_.Exception.Message))"
        }
        throw "The PFX could not be opened - most likely the password is wrong, or the file is not a PFX. ($($_.Exception.Message))"
    }
    $all = @($coll)
    if (-not $all.Count) { throw 'The PFX contains no certificate.' }
    $withKey = @($all | Where-Object { $_.HasPrivateKey })
    $leaf = if ($withKey.Count) { Select-LeafCertificate -Certificates $withKey } else { Select-LeafCertificate -Certificates $all }
    $others = @($all | Where-Object { $_.Thumbprint -ne $leaf.Thumbprint })
    Write-Step "File       : $full ($($all.Count) certificate(s))" INFO
    Write-Step "Certificate: $($leaf.Subject)" INFO
    Write-Step "  Issuer   : $($leaf.Issuer)" INFO
    Write-Step "  Thumbprint $($leaf.Thumbprint)" INFO

    $results = @()
    $results += @(Test-PfxPrivateKey -Certificate $leaf)
    $results += @(Test-CertificateValidity -Certificate $leaf -WarnDays $WarnDays)
    $results += @(Test-CertificateEku -Certificate $leaf)
    $results += @(Test-PfxChain -Leaf $leaf -Others $others -ExtraCertificates $ExtraCertificates)
    $results += @(Test-SignatureAlgorithm -Leaf $leaf -Others $others)
    $results += @(Test-CertificateSan -Certificate $leaf)
    $results += @(Get-WildcardApexHint -Certificate $leaf)
    $results += @(Get-ExchangeSmtpHint -Certificate $leaf)

    foreach ($r in $results) {
        Write-Step ("{0,-12} {1}" -f $r.Check, $r.Message) $r.Status
        if ($r.Fix -and $r.Status -in 'WARN', 'ERROR') { Write-Step ("{0,-12} -> {1}" -f '', $r.Fix) INFO }
    }
    $status = if (@($results | Where-Object Status -eq 'ERROR').Count) { 'ERROR' }
              elseif (@($results | Where-Object Status -eq 'WARN').Count) { 'WARN' } else { 'OK' }
    $sanBad = @($results | Where-Object { $_.Check -eq 'SAN' -and $_.Status -ne 'OK' }).Count -gt 0
    $summary = switch ($status) {
        'ERROR' { 'Result: NOT usable as it is - see the ERROR lines.' }
        'WARN'  {
            # A missing SAN is not a matter of taste: clients reject the certificate for that name.
            if ($sanBad) { 'Result: WARN - clients reject this certificate for its CN (see SAN); it has to be requested again with the name in the SAN.' }
            else { 'Result: usable, but see the WARN lines.' }
        }
        default { 'Result: everything checked is fine.' }
    }
    Write-Step $summary $(if ($status -eq 'OK') { 'OK' } else { $status })
    [pscustomobject]@{
        Path = $full; Subject = $leaf.Subject; Thumbprint = $leaf.Thumbprint; NotAfter = $leaf.NotAfter
        Status = $status; Results = $results
    }
}
#endregion

#region ----------------------------------------------------------------- Building the PFX
function New-PfxBytes {
    <#
      Builds the PFX: leaf with its private key plus the chain certificates.
      Windows PowerShell 5.1: the key is briefly placed into a named CSP container - on .NET
      Framework that is the only way to export a PFX carrying a private key - and removed again
      afterwards. PowerShell 7: CopyWithPrivateKey, nothing is stored.
    #>
    param(
        $Leaf, [Security.Cryptography.RSAParameters]$KeyParameters, $ChainCerts = @(),
        [securestring]$Password, [string]$FriendlyName
    )
    # Plain text on purpose - see ConvertFrom-SecureStringPlain for why.
    $plain = ConvertFrom-SecureStringPlain $Password
    if ($PSVersionTable.PSEdition -eq 'Core') {
        # PowerShell 7 (.NET): no CAPI container and no PrivateKey setter there, but CopyWithPrivateKey
        # gives a certificate with an ephemeral key that Export can write.
        $rsa = [Security.Cryptography.RSA]::Create()
        try {
            $rsa.ImportParameters($KeyParameters)
            $public = New-Object Security.Cryptography.X509Certificates.X509Certificate2(, $Leaf.RawData)
            $withKey = [Security.Cryptography.X509Certificates.RSACertificateExtensions]::CopyWithPrivateKey($public, $rsa)
            # A friendly name can only be set on Windows; elsewhere .NET refuses it.
            if ($FriendlyName -and $IsWindows) { $withKey.FriendlyName = $FriendlyName }
            $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
            [void]$coll.Add($withKey)
            foreach ($c in $ChainCerts) { if ($c) { [void]$coll.Add($c) } }
            return ,($coll.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $plain))
        } finally { $rsa.Dispose() }
    }
    $csp = New-Object Security.Cryptography.CspParameters
    $csp.KeyContainerName = "PfxBuild-" + [Guid]::NewGuid().ToString('N')
    $csp.KeyNumber = 1                       # AT_KEYEXCHANGE
    $csp.Flags = [Security.Cryptography.CspProviderFlags]::UseMachineKeyStore
    $rsa = New-Object Security.Cryptography.RSACryptoServiceProvider($csp)
    try {
        $rsa.ImportParameters($KeyParameters)
        $withKey = New-Object Security.Cryptography.X509Certificates.X509Certificate2(, $Leaf.RawData)
        $withKey.PrivateKey = $rsa
        if ($FriendlyName) { $withKey.FriendlyName = $FriendlyName }

        $coll = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
        [void]$coll.Add($withKey)
        foreach ($c in $ChainCerts) { if ($c) { [void]$coll.Add($c) } }
        return ,($coll.Export([Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $plain))
    } finally {
        # do not leave the key container behind on the machine
        try { $rsa.PersistKeyInCsp = $false; $rsa.Clear() } catch { }
    }
}

function New-PfxFromFiles {
    <# The whole run. Returns a result object. #>
    param(
        [string]$CertPath, [string]$KeyPath, [securestring]$KeyPassword,
        [string[]]$ChainPath = @(), [string]$OutPath, [securestring]$PfxPassword,
        [bool]$AutoChain = $true, [bool]$IncludeRoot = $false, [string]$FriendlyName, [switch]$Force
    )
    Write-Step "PFX builder $script:Version" STEP
    # Never a PFX without password: it would hand out the private key to anyone who gets the file.
    if (-not $PfxPassword -or $PfxPassword.Length -eq 0) {
        throw 'No PFX password: give a non-empty password with -PfxPassword. A PFX without one hands out the private key to anyone who has the file.'
    }
    $OutPath = Resolve-ToolPath $OutPath
    if (-not $OutPath) { throw 'No target file given (-OutPath).' }
    if ((Test-Path -LiteralPath $OutPath -PathType Leaf) -and -not $Force) {
        throw "The file $OutPath already exists. Choose another name, or overwrite it with -Force."
    }
    $outDir = Split-Path -Parent $OutPath
    if ($outDir -and -not (Test-Path -LiteralPath $outDir -PathType Container)) { throw "The target folder does not exist: $outDir" }

    # 1. certificate
    $certs = @(Import-Certificates -Path $CertPath)
    $leaf = Select-LeafCertificate -Certificates $certs
    Write-Step "Certificate: $($leaf.Subject)" OK
    Write-Step "  Issuer   : $($leaf.Issuer)" INFO
    Write-Step "  Valid to : $($leaf.NotAfter.ToString('yyyy-MM-dd')) | Serial: $($leaf.SerialNumber)" INFO
    if ($leaf.NotAfter -lt (Get-Date)) { Write-Step 'Careful: this certificate has already expired.' WARN }
    if ($leaf.NotBefore -gt (Get-Date)) { Write-Step 'Careful: this certificate is not valid yet.' WARN }
    $extraFromCertFile = @($certs | Where-Object { $_.Thumbprint -ne $leaf.Thumbprint })
    if ($extraFromCertFile.Count) { Write-Step "  The certificate file holds $($extraFromCertFile.Count) more certificate(s) - using them as chain." INFO }
    # The PFX is built anyway - a missing SAN is fixed at the CA, not here - but it must not go unnoticed.
    $sanCheck = Write-SanCheck -Certificate $leaf
    if ($leaf.PublicKey.Oid.Value -ne '1.2.840.113549.1.1.1') {
        throw "The certificate has a $($leaf.PublicKey.Oid.FriendlyName) key (OID $($leaf.PublicKey.Oid.Value)). This tool supports RSA keys only."
    }

    # 2. private key
    $keyParams = Import-PrivateKey -Path $KeyPath -Password $KeyPassword
    $bits = $keyParams.Modulus.Length * 8
    Write-Step "Private key read (RSA, $bits bit)" OK

    # 3. do they belong together - the one check that matters most
    if (-not (Test-KeyMatchesCertificate -Certificate $leaf -KeyParameters $keyParams)) {
        throw 'This private key does NOT belong to this certificate (the public keys differ).'
    }
    Write-Step 'Key and certificate belong together.' OK

    # 4. chain
    $extra = @($extraFromCertFile)
    foreach ($p in $ChainPath) {
        if (-not $p) { continue }
        $c = @(Import-Certificates -Path $p)
        Write-Step "Chain file $([IO.Path]::GetFileName($p)): $($c.Count) certificate(s)" INFO
        $extra += $c
    }
    $res = Resolve-CertificateChain -Leaf $leaf -Extra $extra -AutoChain $AutoChain

    if ($res.Gap -eq 'Intermediate' -and $AutoChain -and $res.AiaUrls.Count) {
        Write-Step "Chain incomplete - downloading the missing intermediate from $($res.AiaUrls[0]) ..." WARN
        try {
            $downloaded = @(Get-CertificateFromUrl -Url $res.AiaUrls[0])
            foreach ($d in $downloaded) { Write-Step "  downloaded: $($d.Subject)" OK }
            $extra += $downloaded
            $res = Resolve-CertificateChain -Leaf $leaf -Extra $extra -AutoChain $AutoChain
        } catch {
            Write-Step "Download failed: $($_.Exception.Message)" WARN
        }
    }

    foreach ($c in $res.Intermediates) { Write-Step "Chain: $($c.Subject)" OK }
    if ($res.Root) { Write-Step "Root: $($res.Root.Subject)$(if (-not $IncludeRoot) { ' (left out of the PFX)' })" INFO }
    Write-ChainGap -Chain $res
    foreach ($s in ($res.Status | Where-Object { $_ -ne 'NoError' })) { Write-Step "Chain note: $s" INFO }

    # 5. write it
    $chainCerts = @($res.Intermediates)
    if ($IncludeRoot -and $res.Root) { $chainCerts += $res.Root }
    if (-not $FriendlyName) {
        $cn = ($leaf.Subject -split ',' | Where-Object { $_.Trim() -like 'CN=*' } | Select-Object -First 1)
        $FriendlyName = if ($cn) { $cn.Trim().Substring(3) } else { 'Certificate' }
    }
    $bytes = New-PfxBytes -Leaf $leaf -KeyParameters $keyParams -ChainCerts $chainCerts -Password $PfxPassword -FriendlyName $FriendlyName
    [IO.File]::WriteAllBytes($OutPath, $bytes)
    Write-Step "PFX written: $OutPath ($($bytes.Length) bytes, $(1 + $chainCerts.Count) certificate(s))" OK

    # 6. read it back as a check
    $check = New-Object Security.Cryptography.X509Certificates.X509Certificate2Collection
    $check.Import($OutPath, (ConvertFrom-SecureStringPlain $PfxPassword), 'EphemeralKeySet')
    $reLeaf = @($check | Where-Object { $_.HasPrivateKey })
    if (-not $reLeaf.Count) { throw 'The PFX that was written holds no private key - please report this.' }
    Write-Step "Verified: the PFX opens, $($check.Count) certificate(s), private key present." OK

    [pscustomobject]@{
        Path = $OutPath; Thumbprint = $leaf.Thumbprint; Subject = $leaf.Subject
        NotAfter = $leaf.NotAfter; ChainCount = $chainCerts.Count; Complete = $res.Complete
        FriendlyName = $FriendlyName; SanStatus = $sanCheck.Status
    }
}
#endregion

#region ----------------------------------------------------------------- Window
function Show-Gui {
    Add-Type -AssemblyName System.Windows.Forms, System.Drawing
    [Windows.Forms.Application]::EnableVisualStyles()

    $f = New-Object Windows.Forms.Form
    $f.Text = (Get-ToolText 'PFX-Datei bauen' 'Build a PFX file') + "  $script:Version  -  https://blog.zarenko.net"
    $f.Size = New-Object Drawing.Size(900, 720)
    $f.MinimumSize = New-Object Drawing.Size(780, 620)
    $f.StartPosition = 'CenterScreen'
    $f.Font = New-Object Drawing.Font('Segoe UI', 9)

    # Two tabs above the shared log: build a new PFX, or check an existing one.
    $head = New-Object Windows.Forms.Panel
    $head.Dock = 'Top'; $head.Height = 372
    $f.Controls.Add($head)
    $tabs = New-Object Windows.Forms.TabControl
    $tabs.Location = New-Object Drawing.Point(8, 6); $tabs.Size = New-Object Drawing.Size(868, 336); $tabs.Anchor = 'Top,Left,Right'
    $pgBuild = New-Object Windows.Forms.TabPage
    $pgBuild.Text = Get-ToolText 'PFX bauen' 'Build PFX'
    $pgTest = New-Object Windows.Forms.TabPage
    $pgTest.Text = Get-ToolText 'Vorhandene PFX prüfen' 'Check existing PFX'
    $tabs.TabPages.AddRange(@($pgBuild, $pgTest))
    $head.Controls.Add($tabs)

    $top = New-Object Windows.Forms.Panel
    $top.Dock = 'Fill'; $top.Padding = New-Object Windows.Forms.Padding(12, 10, 12, 0)
    $pgBuild.Controls.Add($top)

    function New-Row {
        param([string]$Label, [int]$Y)
        $l = New-Object Windows.Forms.Label
        $l.Text = $Label; $l.Location = New-Object Drawing.Point(12, ($Y + 4)); $l.Size = New-Object Drawing.Size(120, 20)
        $t = New-Object Windows.Forms.TextBox
        $t.Location = New-Object Drawing.Point(136, $Y); $t.Size = New-Object Drawing.Size(600, 23)
        $t.Anchor = 'Top,Left,Right'
        $b = New-Object Windows.Forms.Button
        $b.Text = '...'; $b.Location = New-Object Drawing.Point(742, ($Y - 1)); $b.Size = New-Object Drawing.Size(36, 25)
        $b.Anchor = 'Top,Right'
        $top.Controls.AddRange(@($l, $t, $b))
        return [pscustomobject]@{ Label = $l; Text = $t; Button = $b }
    }
    function Select-File {
        param([string]$Filter, [switch]$Save, [switch]$Multi)
        $d = if ($Save) { New-Object Windows.Forms.SaveFileDialog } else { New-Object Windows.Forms.OpenFileDialog }
        $d.Filter = $Filter
        if ($Multi -and -not $Save) { $d.Multiselect = $true }
        if ($d.ShowDialog() -eq 'OK') { if ($Multi -and -not $Save) { return $d.FileNames } else { return $d.FileName } }
        return $null
    }

    $rCert = New-Row (Get-ToolText 'Zertifikat' 'Certificate')         12
    $rKey  = New-Row (Get-ToolText 'Privater Schlüssel' 'Private key') 46
    $rOut  = New-Row (Get-ToolText 'PFX-Zieldatei' 'PFX to write')     150

    $lKp = New-Object Windows.Forms.Label
    $lKp.Text = 'Passphrase'; $lKp.Location = New-Object Drawing.Point(12, 84); $lKp.Size = New-Object Drawing.Size(120, 20)
    $tKp = New-Object Windows.Forms.TextBox
    $tKp.Location = New-Object Drawing.Point(136, 80); $tKp.Size = New-Object Drawing.Size(240, 23); $tKp.UseSystemPasswordChar = $true
    $lKpHint = New-Object Windows.Forms.Label
    $lKpHint.Text = Get-ToolText 'nur wenn der Schlüssel verschlüsselt ist' 'only if the key is encrypted'; $lKpHint.ForeColor = 'DimGray'
    $lKpHint.Location = New-Object Drawing.Point(384, 84); $lKpHint.Size = New-Object Drawing.Size(300, 20)
    $top.Controls.AddRange(@($lKp, $tKp, $lKpHint))

    $lCh = New-Object Windows.Forms.Label
    $lCh.Text = Get-ToolText 'Kette (optional)' 'Chain (optional)'; $lCh.Location = New-Object Drawing.Point(12, 116); $lCh.Size = New-Object Drawing.Size(120, 20)
    $tCh = New-Object Windows.Forms.TextBox
    $tCh.Location = New-Object Drawing.Point(136, 112); $tCh.Size = New-Object Drawing.Size(600, 23); $tCh.Anchor = 'Top,Left,Right'
    $bCh = New-Object Windows.Forms.Button
    $bCh.Text = '...'; $bCh.Location = New-Object Drawing.Point(742, 111); $bCh.Size = New-Object Drawing.Size(36, 25); $bCh.Anchor = 'Top,Right'
    $top.Controls.AddRange(@($lCh, $tCh, $bCh))

    $lPp = New-Object Windows.Forms.Label
    $lPp.Text = Get-ToolText 'PFX-Kennwort' 'PFX password'; $lPp.Location = New-Object Drawing.Point(12, 188); $lPp.Size = New-Object Drawing.Size(120, 20)
    $tPp = New-Object Windows.Forms.TextBox
    $tPp.Location = New-Object Drawing.Point(136, 184); $tPp.Size = New-Object Drawing.Size(240, 23); $tPp.UseSystemPasswordChar = $true
    $lPp2 = New-Object Windows.Forms.Label
    $lPp2.Text = Get-ToolText 'Wiederholen' 'Repeat'; $lPp2.Location = New-Object Drawing.Point(384, 188); $lPp2.Size = New-Object Drawing.Size(80, 20)
    $tPp2 = New-Object Windows.Forms.TextBox
    $tPp2.Location = New-Object Drawing.Point(470, 184); $tPp2.Size = New-Object Drawing.Size(240, 23); $tPp2.UseSystemPasswordChar = $true
    $top.Controls.AddRange(@($lPp, $tPp, $lPp2, $tPp2))

    $cAuto = New-Object Windows.Forms.CheckBox
    $cAuto.Text = Get-ToolText 'Fehlende Kettenglieder automatisch ermitteln (Zertifikatspeicher / AIA-Download)' 'Resolve missing chain links automatically (certificate store / AIA download)'
    $cAuto.Location = New-Object Drawing.Point(136, 216); $cAuto.Size = New-Object Drawing.Size(560, 22); $cAuto.Checked = $true
    $cRoot = New-Object Windows.Forms.CheckBox
    $cRoot.Text = Get-ToolText 'Stammzertifikat mit aufnehmen (selten nötig)' 'Include the root certificate (rarely needed)'
    $cRoot.Location = New-Object Drawing.Point(136, 240); $cRoot.Size = New-Object Drawing.Size(560, 22)
    $top.Controls.AddRange(@($cAuto, $cRoot))

    $bRun = New-Object Windows.Forms.Button
    $bRun.Text = Get-ToolText 'PFX bauen' 'Build PFX'; $bRun.Location = New-Object Drawing.Point(136, 266); $bRun.Size = New-Object Drawing.Size(140, 30)
    $bCheck = New-Object Windows.Forms.Button
    $bCheck.Text = Get-ToolText 'Nur prüfen' 'Check only'; $bCheck.Location = New-Object Drawing.Point(286, 266); $bCheck.Size = New-Object Drawing.Size(110, 30)
    $top.Controls.AddRange(@($bRun, $bCheck))

    # Tab "Check existing PFX"
    $lTest = New-Object Windows.Forms.Label
    $lTest.Text = Get-ToolText 'PFX-Datei' 'PFX file'; $lTest.Location = New-Object Drawing.Point(24, 20); $lTest.Size = New-Object Drawing.Size(120, 20)
    $tTest = New-Object Windows.Forms.TextBox
    $tTest.Location = New-Object Drawing.Point(148, 16); $tTest.Size = New-Object Drawing.Size(600, 23); $tTest.Anchor = 'Top,Left,Right'
    $bTestFile = New-Object Windows.Forms.Button
    $bTestFile.Text = '...'; $bTestFile.Location = New-Object Drawing.Point(754, 15); $bTestFile.Size = New-Object Drawing.Size(36, 25); $bTestFile.Anchor = 'Top,Right'
    $lTestPw = New-Object Windows.Forms.Label
    $lTestPw.Text = Get-ToolText 'PFX-Kennwort' 'PFX password'; $lTestPw.Location = New-Object Drawing.Point(24, 52); $lTestPw.Size = New-Object Drawing.Size(120, 20)
    $tTestPw = New-Object Windows.Forms.TextBox
    $tTestPw.Location = New-Object Drawing.Point(148, 48); $tTestPw.Size = New-Object Drawing.Size(240, 23); $tTestPw.UseSystemPasswordChar = $true
    $lDays = New-Object Windows.Forms.Label
    $lDays.Text = Get-ToolText 'Warnen ab' 'Warn within'; $lDays.Location = New-Object Drawing.Point(24, 84); $lDays.Size = New-Object Drawing.Size(120, 20)
    $nDays = New-Object Windows.Forms.NumericUpDown
    $nDays.Location = New-Object Drawing.Point(148, 80); $nDays.Size = New-Object Drawing.Size(70, 23)
    $nDays.Minimum = 0; $nDays.Maximum = 3650; $nDays.Value = 30
    $lDays2 = New-Object Windows.Forms.Label
    $lDays2.Text = Get-ToolText 'Tagen vor Ablauf' 'days before it expires'; $lDays2.Location = New-Object Drawing.Point(226, 84); $lDays2.Size = New-Object Drawing.Size(300, 20)
    $lTestCh = New-Object Windows.Forms.Label
    $lTestCh.Text = Get-ToolText 'Stamm / Kette' 'Root / chain'; $lTestCh.Location = New-Object Drawing.Point(24, 116); $lTestCh.Size = New-Object Drawing.Size(120, 20)
    $tTestCh = New-Object Windows.Forms.TextBox
    $tTestCh.Location = New-Object Drawing.Point(148, 112); $tTestCh.Size = New-Object Drawing.Size(600, 23); $tTestCh.Anchor = 'Top,Left,Right'
    $bTestCh = New-Object Windows.Forms.Button
    $bTestCh.Text = '...'; $bTestCh.Location = New-Object Drawing.Point(754, 111); $bTestCh.Size = New-Object Drawing.Size(36, 25); $bTestCh.Anchor = 'Top,Right'
    $lTestChHint = New-Object Windows.Forms.Label
    $lTestChHint.Text = Get-ToolText 'optional: der Stamm einer privaten CA, der dieser Rechner nicht vertraut' 'optional: the root of a private CA that this machine does not trust'; $lTestChHint.ForeColor = 'DimGray'
    $lTestChHint.Location = New-Object Drawing.Point(148, 138); $lTestChHint.Size = New-Object Drawing.Size(600, 20)
    $bTest = New-Object Windows.Forms.Button
    $bTest.Text = Get-ToolText 'PFX prüfen' 'Check PFX'; $bTest.Location = New-Object Drawing.Point(148, 164); $bTest.Size = New-Object Drawing.Size(140, 30)
    $lTestHint = New-Object Windows.Forms.Label
    $lTestHint.Text = (Get-ToolText ('Prüft privaten Schlüssel, Schlüssellänge, Gültigkeit, Enhanced Key Usage, Kette, Signaturalgorithmus und ob der ' +
        'Subject Alternative Name den CN enthält. Jeder Punkt meldet OK, WARN oder ERROR und was zu tun ist. Die Datei wird nur gelesen.') `
        ('Checks private key, key size, validity, Enhanced Key Usage, chain, signature algorithm and whether the ' +
        'Subject Alternative Name contains the CN. Each point says OK, WARN or ERROR and what to do. The file is only read.'))
    $lTestHint.ForeColor = 'DimGray'; $lTestHint.Location = New-Object Drawing.Point(148, 204); $lTestHint.Size = New-Object Drawing.Size(640, 60)
    $lTestHint.Anchor = 'Top,Left,Right'
    $pgTest.Controls.AddRange(@($lTest, $tTest, $bTestFile, $lTestPw, $tTestPw, $lDays, $nDays, $lDays2,
                                $lTestCh, $tTestCh, $bTestCh, $lTestChHint, $bTest, $lTestHint))

    # Status line below the tabs, the same for both.
    $lState = New-Object Windows.Forms.Label
    $lState.Location = New-Object Drawing.Point(20, 348); $lState.Size = New-Object Drawing.Size(840, 20); $lState.ForeColor = 'DimGray'
    $lState.Anchor = 'Top,Left,Right'
    $head.Controls.Add($lState)

    $log = New-Object Windows.Forms.RichTextBox
    $log.Dock = 'Fill'; $log.ReadOnly = $true; $log.WordWrap = $false
    $log.ScrollBars = 'Both'; $log.BackColor = 'White'
    $log.Font = New-Object Drawing.Font('Consolas', 9)
    $logHost = New-Object Windows.Forms.Panel
    $logHost.Dock = 'Fill'; $logHost.Padding = New-Object Windows.Forms.Padding(12, 6, 12, 12)
    $logHost.Controls.Add($log)
    $f.Controls.Add($logHost)
    $logHost.BringToFront()

    # Only script scope variables can be reached safely from inside event handlers.
    $script:LogBox   = $log
    $script:LblState = $lState
    $script:BtnRun   = $bRun
    $script:BtnCheck = $bCheck
    $script:BtnTest  = $bTest

    function Add-Log {
        param([string]$Text, [string]$Level = 'INFO')
        $box = $script:LogBox
        $color = switch ($Level) {
            'OK'    { [Drawing.Color]::FromArgb(0, 120, 60) }
            'WARN'  { [Drawing.Color]::FromArgb(180, 100, 0) }
            'ERROR' { [Drawing.Color]::FromArgb(180, 30, 20) }
            'STEP'  { [Drawing.Color]::FromArgb(0, 70, 140) }
            default { [Drawing.Color]::FromArgb(60, 60, 60) }
        }
        $box.SelectionStart = $box.TextLength
        $box.SelectionLength = 0
        $box.SelectionColor = $color
        $box.AppendText(("{0:HH:mm:ss}  {1}" -f (Get-Date), $Text) + "`n")
        $box.SelectionColor = $box.ForeColor
        $box.ScrollToCaret()
    }
    $script:LogSink = { param($m, $l) Add-Log $m $l }

    $fCert = Get-ToolText 'Zertifikate (*.cer;*.crt;*.pem;*.der;*.p7b)|*.cer;*.crt;*.pem;*.der;*.p7b|Alle Dateien (*.*)|*.*' 'Certificates (*.cer;*.crt;*.pem;*.der;*.p7b)|*.cer;*.crt;*.pem;*.der;*.p7b|All files (*.*)|*.*'
    $fKey  = Get-ToolText 'Schlüssel (*.key;*.pem;*.txt)|*.key;*.pem;*.txt|Alle Dateien (*.*)|*.*' 'Keys (*.key;*.pem;*.txt)|*.key;*.pem;*.txt|All files (*.*)|*.*'
    $rCert.Button.Add_Click({
        $p = Select-File -Filter $fCert
        if ($p) {
            $rCert.Text.Text = $p
            if (-not $rOut.Text.Text) { $rOut.Text.Text = [IO.Path]::ChangeExtension($p, '.pfx') }
            if (-not $rKey.Text.Text) {
                $guess = [IO.Path]::ChangeExtension($p, '.key')
                if (Test-Path -LiteralPath $guess) { $rKey.Text.Text = $guess }
            }
        }
    })
    $rKey.Button.Add_Click({ $p = Select-File -Filter $fKey; if ($p) { $rKey.Text.Text = $p } })
    $rOut.Button.Add_Click({ $p = Select-File -Filter 'PFX (*.pfx)|*.pfx' -Save; if ($p) { $rOut.Text.Text = $p } })
    $bCh.Add_Click({
        $p = Select-File -Filter $fCert -Multi
        if ($p) { $tCh.Text = ($p -join '; ') }
    })

    $bTestCh.Add_Click({
        $p = Select-File -Filter $fCert -Multi
        if ($p) { $tTestCh.Text = ($p -join '; ') }
    })
    $bTestFile.Add_Click({
        $p = Select-File -Filter (Get-ToolText 'PFX (*.pfx;*.p12)|*.pfx;*.p12|Alle Dateien (*.*)|*.*' 'PFX (*.pfx;*.p12)|*.pfx;*.p12|All files (*.*)|*.*')
        if ($p) { $tTest.Text = $p }
    })

    $script:Busy = $false
    function Invoke-Work {
        # Mode: Build (new PFX), Check (certificate and key files only) or TestPfx (existing PFX)
        param([ValidateSet('Build', 'Check', 'TestPfx')][string]$Mode)
        if ($script:Busy) { return }
        $OnlyCheck = ($Mode -eq 'Check')
        $cert = $rCert.Text.Text.Trim(); $key = $rKey.Text.Text.Trim(); $out = $rOut.Text.Text.Trim()
        $testFile = $tTest.Text.Trim().Trim('"')
        if ($Mode -eq 'TestPfx') {
            if (-not $testFile) { Add-Log (Get-ToolText 'Bitte die zu prüfende PFX-Datei wählen.' 'Please choose the PFX file to check.') 'ERROR'; return }
        } elseif (-not $cert -or -not $key) { Add-Log (Get-ToolText 'Bitte ein Zertifikat und einen privaten Schlüssel wählen.' 'Please choose a certificate and a private key.') 'ERROR'; return }
        if ($Mode -eq 'Build') {
            if (-not $out) { Add-Log (Get-ToolText 'Bitte wählen, wohin die PFX geschrieben werden soll.' 'Please choose where to write the PFX.') 'ERROR'; return }
            if ($tPp.Text -ne $tPp2.Text) { Add-Log (Get-ToolText 'Die beiden PFX-Kennwörter stimmen nicht überein.' 'The two PFX passwords do not match.') 'ERROR'; return }
            if (-not $tPp.Text) { Add-Log (Get-ToolText 'Eine PFX ohne Kennwort ist baubar, aber fast jeder Import besteht auf einem. Bitte eines setzen.' 'A PFX without a password can be built, but almost every importer insists on one. Please set it.') 'ERROR'; return }
        }
        # The save dialog asks before overwriting; a typed path gets the same question here.
        $overwrite = $false
        if ($Mode -eq 'Build' -and (Test-Path -LiteralPath $out -PathType Leaf)) {
            $answer = [Windows.Forms.MessageBox]::Show((Get-ToolText "Die Datei $out ist bereits vorhanden. Überschreiben?" "$out already exists. Overwrite it?"), (Get-ToolText 'PFX-Datei bauen' 'Build a PFX file'), 'YesNo', 'Warning', 'Button2')
            if ($answer -ne 'Yes') { Add-Log (Get-ToolText 'Nicht überschrieben - bitte einen anderen Dateinamen wählen.' 'Not overwritten - choose another file name.') 'INFO'; return }
            $overwrite = $true
        }
        $testChain = @()
        if ($tTestCh.Text.Trim()) { $testChain = @($tTestCh.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }

        $script:Busy = $true
        $script:BtnRun.Enabled = $false; $script:BtnCheck.Enabled = $false; $script:BtnTest.Enabled = $false
        $script:LblState.Text = switch ($Mode) { 'Build' { Get-ToolText 'PFX wird gebaut ...' 'Building the PFX ...' } 'Check' { Get-ToolText 'Prüfung läuft ...' 'Checking ...' } default { Get-ToolText 'PFX wird geprüft ...' 'Checking the PFX ...' } }

        $chainFiles = @()
        if ($tCh.Text.Trim()) { $chainFiles = @($tCh.Text -split ';' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) }

        $rs = [runspacefactory]::CreateRunspace()
        $rs.ApartmentState = 'STA'; $rs.ThreadOptions = 'ReuseThread'; $rs.Open()
        $rs.SessionStateProxy.SetVariable('ScriptPath', $PSCommandPath)
        $rs.SessionStateProxy.SetVariable('ToolVersion', $script:Version)
        # Do NOT call it 'P': PowerShell does not tell $P and $p apart, so a loop variable $p
        # would overwrite the parameter hashtable.
        $rs.SessionStateProxy.SetVariable('Job', @{
            Cert = $cert; Key = $key; KeyPw = $tKp.Text; Out = $out; PfxPw = $tPp.Text
            Chain = $chainFiles; Auto = $cAuto.Checked; Root = $cRoot.Checked; OnlyCheck = $OnlyCheck
            Mode = $Mode; TestPfx = $testFile; TestPw = $tTestPw.Text; WarnDays = [int]$nDays.Value
            TestChain = $testChain; Force = $overwrite
        })
        $ps = [powershell]::Create()
        $ps.Runspace = $rs
        [void]$ps.AddScript({
            # Load only the functions of the script - running the script itself would start over.
            $ast = [Management.Automation.Language.Parser]::ParseFile($ScriptPath, [ref]$null, [ref]$null)
            $fns = $ast.FindAll({ $args[0] -is [Management.Automation.Language.FunctionDefinitionAst] }, $false)
            . ([scriptblock]::Create((($fns | ForEach-Object { $_.Extent.Text }) -join "`r`n")))
            Set-StrictMode -Version 2
            $ErrorActionPreference = 'Stop'
            $script:Version = $ToolVersion
            $msgs = New-Object Collections.ArrayList
            $script:LogSink = { param($m, $l) [void]$msgs.Add(@($m, $l)) }
            $result = $null; $err = $null
            $toSec = { param($s) if ($s) { ConvertTo-SecureString $s -AsPlainText -Force } else { $null } }
            try {
                if ($Job.Mode -eq 'TestPfx') {
                    $extra = @()
                    foreach ($chainFile in $Job.TestChain) { $extra += @(Import-Certificates -Path $chainFile) }
                    $result = Test-PfxFile -Path $Job.TestPfx -Password (& $toSec $Job.TestPw) -WarnDays $Job.WarnDays -ExtraCertificates $extra
                } elseif ($Job.OnlyCheck) {
                    $certs = @(Import-Certificates -Path $Job.Cert)
                    $leaf = Select-LeafCertificate -Certificates $certs
                    Write-Step "Certificate: $($leaf.Subject)" OK
                    Write-Step "  Issuer : $($leaf.Issuer)" INFO
                    Write-Step "  Valid  : $($leaf.NotBefore.ToString('yyyy-MM-dd')) to $($leaf.NotAfter.ToString('yyyy-MM-dd'))" INFO
                    $null = Write-SanCheck -Certificate $leaf
                    $kp = Import-PrivateKey -Path $Job.Key -Password (& $toSec $Job.KeyPw)
                    Write-Step "Private key read (RSA, $($kp.Modulus.Length * 8) bit)" OK
                    if (Test-KeyMatchesCertificate -Certificate $leaf -KeyParameters $kp) {
                        Write-Step 'Key and certificate belong together.' OK
                    } else {
                        Write-Step 'This private key does NOT belong to this certificate.' ERROR
                    }
                    $extra = @($certs | Where-Object { $_.Thumbprint -ne $leaf.Thumbprint })
                    foreach ($chainFile in $Job.Chain) { $extra += @(Import-Certificates -Path $chainFile) }
                    $res = Resolve-CertificateChain -Leaf $leaf -Extra $extra -AutoChain $Job.Auto
                    foreach ($c in $res.Intermediates) { Write-Step "Chain: $($c.Subject)" OK }
                    if ($res.Root) { Write-Step "Root: $($res.Root.Subject)" INFO }
                    if ($res.Complete) { Write-Step 'Chain complete.' OK } else { Write-ChainGap -Chain $res }
                } else {
                    $result = New-PfxFromFiles -CertPath $Job.Cert -KeyPath $Job.Key -KeyPassword (& $toSec $Job.KeyPw) `
                        -ChainPath $Job.Chain -OutPath $Job.Out -PfxPassword (& $toSec $Job.PfxPw) `
                        -AutoChain $Job.Auto -IncludeRoot $Job.Root -Force:$Job.Force
                }
            } catch { $err = $_.Exception.Message }
            [pscustomobject]@{ Messages = $msgs; Result = $result; Error = $err }
        })

        # An event handler does NOT run in the scope of the function that registered it, so local
        # variables would be invisible by the time it fires. Keep them in the script scope.
        $script:JobHandle = $ps.BeginInvoke()
        $script:JobPs = $ps
        $script:JobRs = $rs
        $script:JobTimer = New-Object Windows.Forms.Timer
        $script:JobTimer.Interval = 150
        $script:JobTimer.Add_Tick({
            if (-not $script:JobHandle.IsCompleted) { return }
            $script:JobTimer.Stop()
            try {
                $r = @($script:JobPs.EndInvoke($script:JobHandle))[-1]
                foreach ($m in $r.Messages) { Add-Log $m[0] $m[1] }
                if ($r.Error) {
                    Add-Log $r.Error 'ERROR'
                    $script:LblState.Text = Get-ToolText 'Fehlgeschlagen' 'Failed'
                } elseif ($r.Result -and $r.Result.PSObject.Properties['Results']) {
                    $script:LblState.Text = switch ($r.Result.Status) {
                        'ERROR' { Get-ToolText 'PFX geprüft: so nicht verwendbar (siehe ERROR)' 'PFX checked: not usable as it is (see ERROR)' }
                        'WARN'  { Get-ToolText 'PFX geprüft: verwendbar, mit Warnungen' 'PFX checked: usable, with warnings' }
                        default { Get-ToolText 'PFX geprüft: alles in Ordnung' 'PFX checked: everything fine' }
                    }
                } elseif ($r.Result) {
                    Add-Log '' 'INFO'
                    Add-Log (Get-ToolText 'Fertig. Die PFX liegt bereit unter:' 'Done. The PFX is ready at:') 'STEP'
                    Add-Log "  $($r.Result.Path)" 'INFO'
                    Add-Log "  Thumbprint $($r.Result.Thumbprint), $(Get-ToolText 'gültig bis' 'valid to') $($r.Result.NotAfter.ToString('yyyy-MM-dd'))" 'INFO'
                    $script:LblState.Text = Get-ToolText 'PFX erstellt' 'PFX created'
                } else {
                    $script:LblState.Text = Get-ToolText 'Prüfung abgeschlossen' 'Check finished'
                }
            } catch {
                Add-Log ((Get-ToolText 'Unerwarteter Fehler: ' 'Unexpected error: ') + $_.Exception.Message) 'ERROR'
                $script:LblState.Text = Get-ToolText 'Fehlgeschlagen' 'Failed'
            } finally {
                $script:JobPs.Dispose(); $script:JobRs.Close(); $script:JobRs.Dispose()
                $script:Busy = $false
                $script:BtnRun.Enabled = $true; $script:BtnCheck.Enabled = $true; $script:BtnTest.Enabled = $true
                $script:JobTimer.Dispose()
            }
        })
        $script:JobTimer.Start()
    }

    $bRun.Add_Click({ Invoke-Work -Mode Build })
    $bCheck.Add_Click({ Invoke-Work -Mode Check })
    $bTest.Add_Click({ Invoke-Work -Mode TestPfx })

    Add-Log (Get-ToolText "PFX-Baukasten $script:Version - keine externen Abhängigkeiten, nur Windows-Bordmittel." "PFX builder $script:Version - no external dependencies, Windows built-ins only.") 'STEP'
    Add-Log (Get-ToolText 'Zertifikat und privaten Schlüssel wählen, ein Kennwort für die PFX setzen, dann "PFX bauen".' 'Choose a certificate and its private key, set a password for the PFX, then "Build PFX".') 'INFO'
    Add-Log (Get-ToolText '"Nur prüfen" sagt vorab, ob Schlüssel und Zertifikat zusammenpassen, ob die Kette vollständig ist und ob der SAN den CN enthält.' '"Check only" tells you up front whether key and certificate match, whether the chain is complete and whether the SAN contains the CN.') 'INFO'
    Add-Log (Get-ToolText 'Reiter "Vorhandene PFX prüfen" prüft eine PFX, die du schon hast.' 'Tab "Check existing PFX" checks a PFX you already have.') 'INFO'

    [void]$f.ShowDialog()
    $script:LogSink = $null
}
#endregion

# ----------------------------------------------------------------- Entry point
# Exit code: 0 done (check: OK), 2 check found WARN, 1 check found ERROR or the run was aborted -
# also with powershell.exe -File, where an exception alone would not say so reliably.
try { $Host.UI.RawUI.WindowTitle = (Get-ToolText 'PFX-Datei bauen' 'Build a PFX file') + " $script:Version  -  https://blog.zarenko.net" } catch { }
$exitCode = 0
try {
    if ($PSCmdlet.ParameterSetName -eq 'Test') {
        if (-not $PSBoundParameters.ContainsKey('PfxPassword') -and (Test-ToolInteractive)) {
            $PfxPassword = Read-Host -AsSecureString (Get-ToolText 'PFX-Kennwort (Enter, falls keines)' 'PFX password (Enter if it has none)')
        }
        $extra = @()
        foreach ($p in $ChainPath) { if ($p) { $extra += @(Import-Certificates -Path $p) } }
        $r = Test-PfxFile -Path $TestPfx -Password $PfxPassword -WarnDays $WarnDays -ExtraCertificates $extra
        $r
        $exitCode = Get-ExitCode $r.Status
    } elseif ($PSCmdlet.ParameterSetName -eq 'Cli') {
        $pw = Get-NewPfxPassword -Password $PfxPassword -Given $PSBoundParameters.ContainsKey('PfxPassword')
        $r = New-PfxFromFiles -CertPath $CertPath -KeyPath $KeyPath -KeyPassword $KeyPassword `
                -ChainPath $ChainPath -OutPath $OutPath -PfxPassword $pw `
                -AutoChain ($AutoChain -and -not $NoAutoChain) -IncludeRoot $IncludeRoot.IsPresent `
                -FriendlyName $FriendlyName -Force:$Force
        $r
    } else {
        Show-Gui
    }
} catch {
    Write-Step $_.Exception.Message ERROR
    $exitCode = 1
}
exit $exitCode
