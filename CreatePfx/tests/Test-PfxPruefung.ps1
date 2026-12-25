<#
.SYNOPSIS
    Prüft die PFX-Prüfung von New-PfxFile.ps1 (-TestPfx) und die SAN-Warnung beim Erzeugen.

.DESCRIPTION
    Die Funktionen werden aus dem Skript gelöst, die Zertifikate entstehen per CertificateRequest im
    Speicher: Stamm, Zwischenzertifikat und je Fall ein Zertifikat (CN mit passendem SAN, nur CN, CN nicht
    im SAN, abgelaufen, SHA1, ohne Schlüssel, RSA 1024 ...). Die PFX-Dateien liegen nur kurz im
    Temp-Ordner. Kein Zertifikatspeicher wird berührt, das Fenster wird nicht geöffnet.

    Den Stamm bekommt die Prüfung als zusätzliches Zertifikat, damit die Kette ohne Zertifikatspeicher
    bis oben reicht. Der Pfad über den Windows-Speicher und AIA wird hier nicht geprüft.

.PARAMETER Quelle
    Anderer Ordner mit dem Skript, für die Gegenprobe mit zurückgebauter Prüfung.
#>
[CmdletBinding()]
param([string]$Quelle)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$script:pass = 0; $script:fail = 0; $script:skip = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}
function Skip([string]$Name, [string]$Grund) { $script:skip++; Write-Output "  SKIP $Name ($Grund)" }

# Alle Funktionen des Skripts laden, ohne das Skript selbst zu starten (wie im Fenster).
$baum = [System.Management.Automation.Language.Parser]::ParseFile((Join-Path $Quelle 'New-PfxFile.ps1'), [ref]$null, [ref]$null)
$fns = @($baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $false))
foreach ($fn in 'Test-PfxFile', 'Test-CertificateSan', 'Write-SanCheck', 'New-PfxFromFiles') {
    if (-not ($fns | Where-Object Name -eq $fn)) { Write-Output "  FEHL $fn fehlt"; exit 1 }
}
. ([scriptblock]::Create((($fns | ForEach-Object { $_.Extent.Text }) -join "`n")))
$script:Version = 'test'
# Wie im Skript und im Hintergrund-Runspace des Fensters.
Set-StrictMode -Version 2
$script:Log = New-Object Collections.ArrayList
$script:LogSink = { param($m, $l) [void]$script:Log.Add("$l $m") }

$X = 'System.Security.Cryptography.X509Certificates'
function New-TestCert {
    param([string]$Subject, [string[]]$Dns = @(), $Issuer, [int]$Bits = 2048, [string]$Hash = 'SHA256',
          [int]$VonTagen = -1, [int]$BisTagen = 365,
          [string[]]$Eku = @('1.3.6.1.5.5.7.3.1', '1.3.6.1.5.5.7.3.2'), [switch]$Ca)
    $rsa = [System.Security.Cryptography.RSA]::Create($Bits)
    $req = New-Object "$X.CertificateRequest"($Subject, $rsa, [System.Security.Cryptography.HashAlgorithmName]::$Hash,
                                               [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
    if ($Ca) {
        $req.CertificateExtensions.Add((New-Object "$X.X509BasicConstraintsExtension"($true, $false, 0, $true)))
        $req.CertificateExtensions.Add((New-Object "$X.X509KeyUsageExtension"([System.Security.Cryptography.X509Certificates.X509KeyUsageFlags]'KeyCertSign, CrlSign', $true)))
        $req.CertificateExtensions.Add((New-Object "$X.X509SubjectKeyIdentifierExtension"($req.PublicKey, $false)))
    } elseif ($Eku) {
        $oids = New-Object System.Security.Cryptography.OidCollection
        foreach ($o in $Eku) { [void]$oids.Add((New-Object System.Security.Cryptography.Oid($o))) }
        $req.CertificateExtensions.Add((New-Object "$X.X509EnhancedKeyUsageExtension"($oids, $false)))
    }
    if ($Dns) {
        $b = New-Object "$X.SubjectAlternativeNameBuilder"
        foreach ($d in $Dns) { $b.AddDnsName($d) }
        $req.CertificateExtensions.Add($b.Build())
    }
    $von = (Get-Date).AddDays($VonTagen); $bis = (Get-Date).AddDays($BisTagen)
    if ($Issuer) {
        $serial = New-Object byte[] 8; (New-Object Random).NextBytes($serial); $serial[0] = 0x11
        $c = $req.Create($Issuer, $von, $bis, $serial)
        $c = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::CopyWithPrivateKey($c, $rsa)
    } else {
        $c = $req.CreateSelfSigned($von, $bis)
    }
    [pscustomobject]@{ Cert = $c; Key = $rsa }
}
function Get-Oeffentlich($c) { New-Object "$X.X509Certificate2"(, $c.RawData) }

$tmp = Join-Path ([IO.Path]::GetTempPath()) ('pfxpruefung-' + [guid]::NewGuid().ToString('N'))
$null = New-Item -ItemType Directory -Path $tmp
$kennwort = 'Test-123'
$sec = ConvertTo-SecureString $kennwort -AsPlainText -Force
function Save-TestPfx([string]$Name, $Certs) {
    $coll = New-Object "$X.X509Certificate2Collection"
    foreach ($c in $Certs) { [void]$coll.Add($c) }
    $pfad = Join-Path $tmp "$Name.p12"
    [IO.File]::WriteAllBytes($pfad, $coll.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $kennwort))
    $pfad
}
function Pruefe([string]$Pfad) {
    $script:Log.Clear()
    Test-PfxFile -Path $Pfad -Password $sec -WarnDays 30 -ExtraCertificates @($script:RootPub)
}
function Stand($Ergebnis, [string]$Punkt) {
    @($Ergebnis.Results | Where-Object { $_.Check -eq $Punkt -and $_.Status -ne 'INFO' })[0]
}

try {
    $root = New-TestCert -Subject 'CN=Contoso Test Root' -Ca -VonTagen -60 -BisTagen 3650
    $inter = New-TestCert -Subject 'CN=Contoso Test Issuing CA' -Ca -Issuer $root.Cert -VonTagen -50 -BisTagen 3000
    $script:RootPub = Get-Oeffentlich $root.Cert
    $interPub = Get-Oeffentlich $inter.Cert
    $cn = 'mail.contoso.com'

    # --- 1. Gutes Zertifikat: CN steht im SAN, Kette mit Zwischenzertifikat
    $gut = New-TestCert -Subject "CN=$cn, O=Contoso" -Dns $cn, 'autodiscover.contoso.com' -Issuer $inter.Cert
    $r = Pruefe (Save-TestPfx 'gut' @($gut.Cert, $interPub))
    Check 'gut: Gesamturteil OK' ($r.Status -eq 'OK')
    foreach ($p in 'Private key', 'Key size', 'Validity', 'EKU', 'Chain', 'Signature', 'SAN') {
        $s = Stand $r $p
        Check "gut: $p ist OK ($($s.Message))" ($s -and $s.Status -eq 'OK')
    }
    Check 'gut: Hinweis zu Exchange SMTP nennt TlsCertificateName und den Namen' (@($r.Results | Where-Object {
        $_.Check -eq 'Exchange' -and $_.Status -eq 'INFO' -and $_.Message -match 'TlsCertificateName' -and $_.Message -match [regex]::Escape($cn) }).Count -eq 1)
    Check 'gut: jeder Punkt steht im Protokoll' (@($script:Log | Where-Object { $_ -match '^OK +SAN ' }).Count -eq 1)

    # --- 2. Nur CN, kein SAN: deutliche Warnung mit Abhilfe
    $nurCn = New-TestCert -Subject "CN=$cn" -Issuer $inter.Cert
    $r = Pruefe (Save-TestPfx 'nurcn' @($nurCn.Cert, $interPub))
    $s = Stand $r 'SAN'
    Check 'nur CN: SAN ist WARN' ($s.Status -eq 'WARN')
    Check 'nur CN: Meldung sagt, dass der SAN fehlt' ($s.Message -match 'NO Subject Alternative Name')
    Check 'nur CN: Abhilfe nennt DNS=<cn> und neu beantragen' ($s.Fix -match ('DNS=' + [regex]::Escape($cn)) -and $s.Fix -match 'requested again')
    Check 'nur CN: Gesamturteil WARN' ($r.Status -eq 'WARN')
    Check 'nur CN: Abhilfe steht im Protokoll' (@($script:Log | Where-Object { $_ -match 'DNS=mail\.contoso\.com' }).Count -ge 1)

    # --- 3. SAN vorhanden, CN fehlt darin
    $cnFehlt = New-TestCert -Subject "CN=$cn" -Dns 'webmail.contoso.com' -Issuer $inter.Cert
    $s = Stand (Pruefe (Save-TestPfx 'cnfehlt' @($cnFehlt.Cert, $interPub))) 'SAN'
    Check 'CN nicht im SAN: WARN' ($s.Status -eq 'WARN' -and $s.Message -match 'NOT in the SAN' -and $s.Message -match 'webmail')

    # --- 4. Wildcard deckt den CN ab, kein CN, Groß/Klein
    $wild = New-TestCert -Subject "CN=$cn" -Dns '*.contoso.com' -Issuer $inter.Cert
    $s = Stand (Pruefe (Save-TestPfx 'wild' @($wild.Cert, $interPub))) 'SAN'
    Check 'Wildcard deckt den CN: OK' ($s.Status -eq 'OK' -and $s.Message -match 'covered by \*\.contoso\.com')
    $gross = New-TestCert -Subject 'CN=MAIL.Contoso.com' -Dns $cn -Issuer $inter.Cert
    Check 'Groß/Klein im CN: OK' ((Test-CertificateSan -Certificate $gross.Cert).Status -eq 'OK')
    $ohneCn = New-TestCert -Subject 'O=Contoso' -Dns $cn -Issuer $inter.Cert
    Check 'kein CN, aber SAN: OK' ((Test-CertificateSan -Certificate $ohneCn.Cert).Status -eq 'OK')
    Check 'Wildcard deckt nur eine Ebene' (-not (Find-SanMatch -Name 'a.b.contoso.com' -SanDns '*.contoso.com') -and
                                         -not (Find-SanMatch -Name 'contoso.com' -SanDns '*.contoso.com'))

    # --- 5. Gültigkeit
    $alt = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert -VonTagen -40 -BisTagen -1
    $r = Pruefe (Save-TestPfx 'alt' @($alt.Cert, $interPub))
    Check 'abgelaufen: Validity ERROR, Gesamturteil ERROR' ((Stand $r 'Validity').Status -eq 'ERROR' -and $r.Status -eq 'ERROR')
    $bald = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert -BisTagen 10
    Check 'läuft in 10 Tagen ab: WARN' ((Stand (Pruefe (Save-TestPfx 'bald' @($bald.Cert, $interPub))) 'Validity').Status -eq 'WARN')

    # --- 6. SHA1-Signatur. CertificateRequest lehnt SHA1 ab (.NET 5 und neuer), deshalb wird ein
    #     SHA-256-Zertifikat umgeschrieben: OID sha256RSA -> sha1RSA (gleich lang), TBS neu signiert.
    $sha1 = $null
    try {
        $basis = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert
        $der = [byte[]]$basis.Cert.RawData.Clone()
        $alt = [byte[]](0x2A, 0x86, 0x48, 0x86, 0xF7, 0x0D, 0x01, 0x01, 0x0B)
        for ($i = 0; $i -le $der.Length - $alt.Length; $i++) {
            $gleich = $true
            for ($k = 0; $k -lt $alt.Length; $k++) { if ($der[$i + $k] -ne $alt[$k]) { $gleich = $false; break } }
            if ($gleich) { $der[$i + 8] = 0x05 }
        }
        $aussen = Read-DerTlv -Data $der -Offset 0
        $start = $aussen.Next - $aussen.Value.Length
        $tbs = Read-DerTlv -Data $der -Offset $start
        $tbsBytes = [byte[]]$der[$start..($tbs.Next - 1)]
        $sigAlg = Read-DerTlv -Data $der -Offset $tbs.Next
        $sigTlv = Read-DerTlv -Data $der -Offset $sigAlg.Next
        $sig = $inter.Key.SignData($tbsBytes, [System.Security.Cryptography.HashAlgorithmName]::SHA1, [System.Security.Cryptography.RSASignaturePadding]::Pkcs1)
        if ($sig.Length -ne $sigTlv.Value.Length - 1) { throw 'Signaturlänge passt nicht' }
        [Array]::Copy($sig, 0, $der, $sigTlv.Next - $sig.Length, $sig.Length)
        $sha1 = [System.Security.Cryptography.X509Certificates.RSACertificateExtensions]::CopyWithPrivateKey((New-Object "$X.X509Certificate2"(, $der)), $basis.Key)
    } catch { Write-Output "  (SHA1-Zertifikat: $($_.Exception.Message))" }
    if ($sha1 -and $sha1.SignatureAlgorithm.Value -eq '1.2.840.113549.1.1.5') {
        $r = Pruefe (Save-TestPfx 'sha1' @($sha1, $interPub))
        Check 'SHA1: Signature ERROR' ((Stand $r 'Signature').Status -eq 'ERROR')
    } else { Skip 'SHA1: Signature ERROR' 'SHA1-Zertifikat ließ sich hier nicht erzeugen' }

    # --- 7. Schlüssel: fehlt, zu kurz
    $r = Pruefe (Save-TestPfx 'ohneschluessel' @((Get-Oeffentlich $gut.Cert), $interPub))
    Check 'ohne privaten Schlüssel: ERROR' ((Stand $r 'Private key').Status -eq 'ERROR' -and $r.Status -eq 'ERROR')
    $kurz = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert -Bits 1024
    $r = Pruefe (Save-TestPfx 'kurz' @($kurz.Cert, $interPub))
    Check 'RSA 1024: Key size ERROR' ((Stand $r 'Key size').Status -eq 'ERROR')
    Check 'RSA 1024: Schlüssel passt trotzdem' ((Stand $r 'Private key').Status -eq 'OK')

    # --- 8. EKU
    $client = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert -Eku '1.3.6.1.5.5.7.3.2'
    Check 'nur Clientauthentifizierung: EKU ERROR' ((Stand (Pruefe (Save-TestPfx 'client' @($client.Cert, $interPub))) 'EKU').Status -eq 'ERROR')
    $server = New-TestCert -Subject "CN=$cn" -Dns $cn -Issuer $inter.Cert -Eku '1.3.6.1.5.5.7.3.1'
    $r = Pruefe (Save-TestPfx 'server' @($server.Cert, $interPub))
    Check 'nur Serverauthentifizierung: OK plus Hinweis' ((Stand $r 'EKU').Status -eq 'OK' -and
        @($r.Results | Where-Object { $_.Check -eq 'EKU' -and $_.Status -eq 'INFO' }).Count -eq 1)

    # --- 9. Kette: Zwischenzertifikat fehlt in der PFX
    $r = Pruefe (Save-TestPfx 'ohnekette' @($gut.Cert))
    Check 'ohne Zwischenzertifikat: Chain WARN' ((Stand $r 'Chain').Status -eq 'WARN')

    # --- 10. Falsches Kennwort
    $fehler = try { $null = Test-PfxFile -Path (Join-Path $tmp 'gut.p12') -Password (ConvertTo-SecureString 'falsch' -AsPlainText -Force); '' } catch { $_.Exception.Message }
    Check 'falsches Kennwort: verständlicher Fehler' ($fehler -match 'could not be opened')

    # --- 11. Beim Erzeugen: dieselbe SAN-Prüfung. Schlüsseldatei, Container und Speicher sind nachgebildet.
    function Import-Certificates { param($Path) @(Get-Oeffentlich $script:Bau.Cert) }
    function Import-PrivateKey { param($Path, $Password) $script:Bau.Key.ExportParameters($true) }
    function New-PfxBytes { param($Leaf, $KeyParameters, $ChainCerts, $Password, $FriendlyName)
        $coll = New-Object "$X.X509Certificate2Collection"; [void]$coll.Add($script:Bau.Cert)
        return ,($coll.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $kennwort)) }
    foreach ($fall in @(@{ Name = 'nur CN'; Zert = $nurCn; Soll = 'WARN' }, @{ Name = 'CN im SAN'; Zert = $gut; Soll = 'OK' })) {
        $script:Bau = $fall.Zert; $script:Log.Clear()
        $aus = Join-Path $tmp 'bau.p12'
        $e = New-PfxFromFiles -CertPath 'x' -KeyPath 'y' -OutPath $aus -PfxPassword $sec -AutoChain $false
        $warnung = @($script:Log | Where-Object { $_ -match '^WARN .*Subject Alternative Name' }).Count
        Check "Erzeugen, $($fall.Name): SanStatus $($fall.Soll), Warnung im Protokoll: $warnung" ($e.SanStatus -eq $fall.Soll -and
            (($fall.Soll -eq 'WARN') -eq ($warnung -gt 0)) -and (Test-Path $aus))
    }
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen, {2} übersprungen" -f $script:pass, $script:fail, $script:skip)
if ($script:fail) { exit 1 }
