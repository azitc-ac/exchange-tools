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
function Save-TestPfx([string]$Name, $Certs, [string]$Kw = $kennwort) {
    $coll = New-Object "$X.X509Certificate2Collection"
    foreach ($c in $Certs) { [void]$coll.Add($c) }
    $pfad = Join-Path $tmp "$Name.p12"
    [IO.File]::WriteAllBytes($pfad, $coll.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs12, $Kw))
    $pfad
}
function Save-Pem([string]$Pfad, [string]$Label, [byte[]]$Bytes) {
    $b64 = [Convert]::ToBase64String($Bytes, [Base64FormattingOptions]::InsertLineBreaks)
    [IO.File]::WriteAllText($Pfad, "-----BEGIN $Label-----`n$b64`n-----END $Label-----`n")
}
# PKCS#1 RSAPrivateKey als DER, von Hand: Windows PowerShell 5.1 (.NET Framework) kann ihn nicht exportieren.
function New-DerTlv([byte]$Tag, [byte[]]$Wert) {
    $n = $Wert.Length
    $laenge = if ($n -lt 128) { @([byte]$n) } else {
        $lb = @(); $x = $n; while ($x -gt 0) { $lb = @([byte]($x -band 0xFF)) + $lb; $x = $x -shr 8 }
        @([byte](0x80 -bor $lb.Count)) + $lb }
    return ,([byte[]](@($Tag) + $laenge + $Wert))
}
function New-DerInt([byte[]]$Zahl) {
    $i = 0; while ($i -lt $Zahl.Length - 1 -and $Zahl[$i] -eq 0) { $i++ }
    $v = [byte[]]$Zahl[$i..($Zahl.Length - 1)]
    if ($v[0] -band 0x80) { $v = [byte[]](@([byte]0) + $v) }
    return ,(New-DerTlv 0x02 $v)
}
function ConvertTo-Pkcs1Der($Rsa) {
    $p = $Rsa.ExportParameters($true)
    $teile = @((New-DerInt ([byte[]]@(0))), (New-DerInt $p.Modulus), (New-DerInt $p.Exponent), (New-DerInt $p.D), (New-DerInt $p.P),
               (New-DerInt $p.Q), (New-DerInt $p.DP), (New-DerInt $p.DQ), (New-DerInt $p.InverseQ))
    $inhalt = New-Object Collections.Generic.List[byte]
    foreach ($t in $teile) { $inhalt.AddRange([byte[]]$t) }
    return ,(New-DerTlv 0x30 $inhalt.ToArray())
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
    $hinweis = @(Get-WildcardApexHint -Certificate $wild.Cert)
    Check "[Wildcard] *.contoso.com ohne contoso.com: ein INFO-Hinweis ($($hinweis.Count))" ($hinweis.Count -eq 1 -and $hinweis[0].Status -eq 'INFO' -and
        $hinweis[0].Message -match 'exactly one label' -and $hinweis[0].Message -match 'contoso\.com itself')
    $r = Pruefe (Save-TestPfx 'wild2' @($wild.Cert, $interPub))
    Check '[Wildcard] Hinweis steht im Prüfergebnis, Urteil bleibt OK' (@($r.Results | Where-Object { $_.Status -eq 'INFO' -and $_.Message -match 'exactly one label' }).Count -eq 1 -and $r.Status -eq 'OK')
    $mitApex = New-TestCert -Subject "CN=$cn" -Dns '*.contoso.com', 'contoso.com' -Issuer $inter.Cert
    Check '[Wildcard] *.contoso.com mit contoso.com: kein Hinweis' (-not @(Get-WildcardApexHint -Certificate $mitApex.Cert).Count)
    $script:Log.Clear(); $null = Write-SanCheck -Certificate $wild.Cert
    Check '[Wildcard] Hinweis auch beim Erzeugen' (@($script:Log | Where-Object { $_ -match '^INFO .*exactly one label' }).Count -eq 1)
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
        $altOid = [byte[]](0x2A, 0x86, 0x48, 0x86, 0xF7, 0x0D, 0x01, 0x01, 0x0B)
        for ($i = 0; $i -le $der.Length - $altOid.Length; $i++) {
            $gleich = $true
            for ($k = 0; $k -lt $altOid.Length; $k++) { if ($der[$i + $k] -ne $altOid[$k]) { $gleich = $false; break } }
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

    # --- 11. Erzeugen, echt: Schlüssel als PKCS#1-PEM, kein Ersatz für Container oder Export.
    #     Unter PowerShell 7 der Weg über CopyWithPrivateKey, unter 5.1 der CSP-Container [Erzeugen].
    $arbeit = Join-Path $tmp 'arbeit'
    $null = New-Item -ItemType Directory -Path $arbeit
    foreach ($z in @(@{ N = 'gut'; Z = $gut }, @{ N = 'nurcn'; Z = $nurCn })) {
        Save-Pem (Join-Path $arbeit "$($z.N).crt") 'CERTIFICATE' $z.Z.Cert.RawData
        Save-Pem (Join-Path $arbeit "$($z.N).key") 'RSA PRIVATE KEY' (ConvertTo-Pkcs1Der $z.Z.Key)
    }
    Save-Pem (Join-Path $arbeit 'int.crt') 'CERTIFICATE' $inter.Cert.RawData
    Save-Pem (Join-Path $arbeit 'root.crt') 'CERTIFICATE' $root.Cert.RawData
    foreach ($fall in @(@{ Name = 'nur CN'; N = 'nurcn'; Soll = 'WARN' }, @{ Name = 'CN im SAN'; N = 'gut'; Soll = 'OK' })) {
        $script:Log.Clear()
        $aus = Join-Path $arbeit "bau-$($fall.N).p12"
        $e = $null
        $fehler = try { $e = New-PfxFromFiles -CertPath (Join-Path $arbeit "$($fall.N).crt") -KeyPath (Join-Path $arbeit "$($fall.N).key") `
                        -ChainPath (Join-Path $arbeit 'int.crt') -OutPath $aus -PfxPassword $sec -AutoChain $false; '' } catch { $_.Exception.Message }
        $warnung = @($script:Log | Where-Object { $_ -match '^WARN .*Subject Alternative Name' }).Count
        Check "[Erzeugen] Erzeugen, $($fall.Name): läuft durch ($fehler)" (-not $fehler -and (Test-Path $aus))
        Check "Erzeugen, $($fall.Name): SanStatus $($fall.Soll), Warnung im Protokoll: $warnung" ($e -and $e.SanStatus -eq $fall.Soll -and
            (($fall.Soll -eq 'WARN') -eq ($warnung -gt 0)))
        if ($fall.N -eq 'gut') {
            $r = Pruefe $aus
            Check '[Erzeugen] gebaute PFX besteht die eigene Prüfung' ($r.Status -eq 'OK')
            Check '[Kette] Stamm unbekannt: keine Meldung "intermediate missing"' (-not @($script:Log | Where-Object { $_ -match 'WARN .*incomplete' }).Count)
        }
    }
    # Beim Erzeugen hat der Lauf den Stamm nicht (nur int.crt): Hinweis statt Warnung.
    $script:Log.Clear()
    $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'gut.crt') -KeyPath (Join-Path $arbeit 'gut.key') -ChainPath (Join-Path $arbeit 'int.crt') `
                             -OutPath (Join-Path $arbeit 'bau-ohnestamm.p12') -PfxPassword $sec -AutoChain $false
    $text = $script:Log -join "`n"
    Check '[Kette] Erzeugen ohne lokalen Stamm: INFO "not known on this machine", keine WARN zur Kette' (
        $text -match 'INFO .*not known on this machine' -and $text -notmatch 'WARN .*(incomplete|intermediate)')
    $script:Log.Clear()
    $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'gut.crt') -KeyPath (Join-Path $arbeit 'gut.key') `
                             -OutPath (Join-Path $arbeit 'bau-ohnekette.p12') -PfxPassword $sec -AutoChain $false
    Check '[Kette] Erzeugen ohne Zwischenzertifikat: WARN "issuer of the certificate ... is missing"' (($script:Log -join "`n") -match 'WARN .*issuer of the certificate.*missing')

    # --- 12. Kette im Prüfmodus: Stamm unbekannt vs. Zwischenzertifikat fehlt [Kette]
    $script:Log.Clear()
    $r = Test-PfxFile -Path (Join-Path $tmp 'gut.p12') -Password $sec
    $k = @($r.Results | Where-Object Check -eq 'Chain')[0]
    Check "[Kette] Prüfen ohne Stamm: Chain INFO, Gesamturteil OK ($($k.Status))" ($k.Status -eq 'INFO' -and $k.Message -match 'not known on this machine' -and $r.Status -eq 'OK')
    $k = @((Test-PfxFile -Path (Join-Path $tmp 'ohnekette.p12') -Password $sec).Results | Where-Object Check -eq 'Chain')[0]
    Check '[Kette] Prüfen ohne Zwischenzertifikat: Chain WARN' ($k.Status -eq 'WARN' -and $k.Message -match 'holds no intermediate')

    # --- 13. Kennwort [Kennwort]
    $f = try { $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'gut.crt') -KeyPath (Join-Path $arbeit 'gut.key') -OutPath (Join-Path $arbeit 'leer.p12') -AutoChain $false; '' } catch { $_.Exception.Message }
    Check '[Kennwort] New-PfxFromFiles ohne Kennwort: Abbruch, keine Datei' ($f -match 'No PFX password' -and -not (Test-Path (Join-Path $arbeit 'leer.p12')))
    $leer = New-Object System.Security.SecureString
    $f = try { $null = Get-NewPfxPassword -Password $leer -Given $true; '' } catch { $_.Exception.Message }
    Check '[Kennwort] leeres Kennwort angegeben: abgelehnt' ($f -match 'empty PFX password')
    # Read-Host ist durchgehend nachgebildet: ohne Antworten in der Schlange wirft es, statt auf die Konsole zu warten.
    $script:Antworten = New-Object Collections.Queue
    function Read-Host { param($Prompt, [switch]$AsSecureString) $script:Gefragt++; $a = $script:Antworten.Dequeue(); if ($a) { ConvertTo-SecureString $a -AsPlainText -Force } else { New-Object System.Security.SecureString } }
    $script:Gefragt = 0
    $f = try { $null = Get-NewPfxPassword -Given $false -Interactive $false; '' } catch { $_.Exception.Message }
    Check '[Kennwort] ohne Bediener: keine Rückfrage' ($script:Gefragt -eq 0)
    Check '[Kennwort] ohne Kennwort, ohne Bediener: Abbruch mit -PfxPassword im Text' ($f -match '-PfxPassword')
    $script:Gefragt = 0; foreach ($a in 'eins', 'zwei', '', 'drei', 'drei') { $script:Antworten.Enqueue($a) }
    $pw = Get-NewPfxPassword -Given $false -Interactive $true
    Check '[Kennwort] interaktiv: zweimal fragen, Abweichung und leer werden wiederholt' ((ConvertFrom-SecureStringPlain $pw) -eq 'drei' -and $script:Gefragt -eq 5)
    Remove-Item function:Read-Host

    # --- 14. Vorhandene Zieldatei [Ziel]
    $ziel = Join-Path $arbeit 'bau-gut.p12'
    $vorher = (Get-Item $ziel).Length
    $f = try { $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'nurcn.crt') -KeyPath (Join-Path $arbeit 'nurcn.key') -OutPath $ziel -PfxPassword $sec -AutoChain $false; '' } catch { $_.Exception.Message }
    Check '[Ziel] vorhandene Datei: Abbruch mit Hinweis auf -Force, Datei unverändert' ($f -match '-Force' -and (Get-Item $ziel).Length -eq $vorher)
    $f = try { $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'nurcn.crt') -KeyPath (Join-Path $arbeit 'nurcn.key') -OutPath $ziel -PfxPassword $sec -AutoChain $false -Force; '' } catch { $_.Exception.Message }
    Check '[Ziel] mit -Force überschrieben' (-not $f -and (Get-Item $ziel).Length -ne $vorher)

    # --- 15. PEM-codierte .p7b [P7B]
    $p7 = New-Object "$X.X509Certificate2Collection"
    [void]$p7.Add((Get-Oeffentlich $gut.Cert)); [void]$p7.Add($interPub)
    Save-Pem (Join-Path $arbeit 'kette.p7b') 'PKCS7' $p7.Export([System.Security.Cryptography.X509Certificates.X509ContentType]::Pkcs7)
    $n = try { @(Import-Certificates -Path (Join-Path $arbeit 'kette.p7b')).Count } catch { "Fehler: $($_.Exception.Message)" }
    Check "[P7B] PEM-.p7b liefert beide Zertifikate ($n)" ($n -eq 2)
    Save-Pem (Join-Path $arbeit 'csr.pem') 'CERTIFICATE REQUEST' ([byte[]](1, 2, 3))
    $f = try { $null = Import-Certificates -Path (Join-Path $arbeit 'csr.pem'); '' } catch { $_.Exception.Message }
    Check '[P7B] ohne Zertifikat: Meldung nennt den gefundenen Block' ($f -match 'found: CERTIFICATE REQUEST')

    # --- 16. ECC und Passphrase [EC] [Passphrase]
    Save-Pem (Join-Path $arbeit 'ec.key') 'EC PRIVATE KEY' ([byte[]](0x30, 0x74, 0x02, 0x01, 0x01, 0x04, 0x20) + [byte[]](1..32))
    $f = try { $null = Import-PrivateKey -Path (Join-Path $arbeit 'ec.key'); '' } catch { $_.Exception.Message }
    Check "[EC] EC-Schlüssel: 'RSA keys only' ($f)" ($f -match 'RSA keys only')
    $ec = [System.Security.Cryptography.ECDsa]::Create()
    $ecReq = New-Object "$X.CertificateRequest"("CN=$cn", $ec, [System.Security.Cryptography.HashAlgorithmName]::SHA256)
    Save-Pem (Join-Path $arbeit 'ec.crt') 'CERTIFICATE' $ecReq.CreateSelfSigned((Get-Date).AddDays(-1), (Get-Date).AddDays(30)).RawData
    $f = try { $null = New-PfxFromFiles -CertPath (Join-Path $arbeit 'ec.crt') -KeyPath (Join-Path $arbeit 'gut.key') -OutPath (Join-Path $arbeit 'ec.p12') -PfxPassword $sec -AutoChain $false; '' } catch { $_.Exception.Message }
    Check "[EC] EC-Zertifikat: 'RSA keys only'" ($f -match 'RSA keys only')
    Set-Content -LiteralPath (Join-Path $arbeit 'enc.key') -Value ("-----BEGIN RSA PRIVATE KEY-----`nProc-Type: 4,ENCRYPTED`nDEK-Info: AES-256-CBC,00112233445566778899AABBCCDDEEFF`n`nAAAA`n-----END RSA PRIVATE KEY-----")
    $f = try { $null = Import-PrivateKey -Path (Join-Path $arbeit 'enc.key'); '' } catch { $_.Exception.Message }
    Check '[Passphrase] verschlüsselter Schlüssel ohne Passphrase: nennt -KeyPassword' ($f -match '-KeyPassword')

    # --- 17. Gesamturteil bei fehlendem SAN [Urteil], Kennwort fehlt statt falsch [PfxKennwort]
    $script:Log.Clear()
    $null = Pruefe (Join-Path $tmp 'nurcn.p12')
    $zeile = @($script:Log | Where-Object { $_ -match 'Result:' })[0]
    Check "[Urteil] SAN fehlt: Gesamtzeile sagt 'clients reject', nicht 'usable' ($zeile)" ($zeile -match 'clients reject' -and $zeile -notmatch 'usable')
    $f = try { $null = Test-PfxFile -Path (Join-Path $tmp 'gut.p12'); '' } catch { $_.Exception.Message }
    Check '[PfxKennwort] ohne Kennwort: "without a password" statt "password is wrong"' ($f -match 'without a password' -and $f -notmatch 'password is wrong')

    # --- 18. Get-Help: jeder Parameter hat einen eigenen Text
    $hilfe = $baum.GetHelpContent()
    $ohne = @($baum.ParamBlock.Parameters | ForEach-Object { $_.Name.VariablePath.UserPath } |
              Where-Object { -not $hilfe.Parameters.ContainsKey($_.ToUpper()) -or -not "$($hilfe.Parameters[$_.ToUpper()])".Trim() })
    Check "[Hilfe] jeder Parameter mit Beschreibung (fehlt: $($ohne -join ', '))" (-not $ohne.Count)

    # --- 19. Als eigener Prozess: relative Pfade [Pfade], Exit-Codes [Exit], -File ohne Kennwort [Kennwort], -NoAutoChain [NoAutoChain]
    $exe = (Get-Process -Id $PID).Path
    $skript = Join-Path $Quelle 'New-PfxFile.ps1'
    $pwText = "(ConvertTo-SecureString '$kennwort' -AsPlainText -Force)"
    function Start-Kind([string]$Befehl) {
        # Prozessordner ist $tmp, der PowerShell-Ort $arbeit: genau der Fall, in dem [IO.File] danebengreift.
        $voll = "Set-Location -LiteralPath '$arbeit'; $Befehl; exit `$LASTEXITCODE"
        $alt = [Environment]::CurrentDirectory
        [Environment]::CurrentDirectory = $tmp
        try { $aus = & $exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -Command $voll 2>&1 | Out-String }
        finally { [Environment]::CurrentDirectory = $alt }
        [pscustomobject]@{ Code = $LASTEXITCODE; Text = $aus }
    }
    $k = Start-Kind "& '$skript' -CertPath gut.crt -KeyPath gut.key -ChainPath int.crt -OutPath rel.p12 -PfxPassword $pwText -NoAutoChain | Out-Null"
    Check "[Pfade] relative Pfade: Datei im PowerShell-Ort, nicht im Prozessordner (Exit $($k.Code))" ($k.Code -eq 0 -and
        (Test-Path (Join-Path $arbeit 'rel.p12')) -and -not (Test-Path (Join-Path $tmp 'rel.p12')))
    $k = Start-Kind "& '$skript' -TestPfx rel.p12 -PfxPassword $pwText -ChainPath root.crt | Out-Null"
    Check "[Pfade] [Exit] -TestPfx relativ, mit Stamm über -ChainPath: Exit 0 ($($k.Code))" ($k.Code -eq 0)
    $k = Start-Kind "& '$skript' -TestPfx '$(Join-Path $tmp 'nurcn.p12')' -PfxPassword $pwText -ChainPath root.crt | Out-Null"
    Check "[Exit] WARN: Exit 2 ($($k.Code))" ($k.Code -eq 2)
    $k = Start-Kind "& '$skript' -TestPfx '$(Join-Path $tmp 'alt.p12')' -PfxPassword $pwText | Out-Null"
    Check "[Exit] ERROR: Exit 1 ($($k.Code))" ($k.Code -eq 1)
    $altOhne = Save-TestPfx 'alt-ohnekennwort' @($alt.Cert, $interPub) ''
    $aus = & $exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $skript -TestPfx $altOhne 2>&1 | Out-String
    Check "[Exit] über -File: ERROR ergibt Exit 1 ($LASTEXITCODE)" ($LASTEXITCODE -eq 1 -and $aus -match 'Expired')
    $aus = & $exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $skript -TestPfx (Join-Path $tmp 'gibtsnicht.p12') 2>&1 | Out-String
    Check "[Exit] über -File: Abbruch (Datei fehlt) ergibt Exit 1 ($LASTEXITCODE)" ($LASTEXITCODE -eq 1 -and $aus -match 'not found')
    $nopw = Join-Path $arbeit 'nopw.p12'
    $aus = & $exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File $skript -CertPath (Join-Path $arbeit 'gut.crt') -KeyPath (Join-Path $arbeit 'gut.key') -OutPath $nopw -NoAutoChain 2>&1 | Out-String
    Check "[Kennwort] [NoAutoChain] -File ohne -PfxPassword, mit -NoAutoChain: Exit 1, keine Datei, Meldung zum Kennwort ($LASTEXITCODE)" ($LASTEXITCODE -eq 1 -and
        -not (Test-Path $nopw) -and $aus -match 'No PFX password')
    # --- 20. Sprache: Anzeige zweisprachig, Daten stabil [Sprache]
    #     Rückbau-Gegenprobe: baut man Get-ToolText auf "immer Englisch" zurück oder entfernt die
    #     Sprachwahl, schlagen die de-Prüfpunkte fehl.
    Check '[Sprache] Windows-Deutsch -> de' ((Resolve-ToolLanguage 'de-DE') -eq 'de' -and (Resolve-ToolLanguage 'de') -eq 'de')
    Check '[Sprache] alles andere -> en' ((Resolve-ToolLanguage 'en-US') -eq 'en' -and (Resolve-ToolLanguage 'fr-FR') -eq 'en')
    $script:ToolLanguage = 'de'
    Check '[Sprache] de: Get-ToolText nimmt den deutschen Text' ((Get-ToolText 'Zertifikat' 'Certificate') -eq 'Zertifikat')
    $script:ToolLanguage = 'en'
    Check '[Sprache] en: Get-ToolText nimmt den englischen Text' ((Get-ToolText 'Zertifikat' 'Certificate') -eq 'Certificate')
    # Die interaktive Kennwortabfrage folgt der Sprache (Anzeige); das Protokoll und die Prüftexte nicht (Daten).
    $script:ToolLanguage = 'de'
    $script:Prompts = New-Object Collections.ArrayList
    function Read-Host { param($Prompt, [switch]$AsSecureString) [void]$script:Prompts.Add($Prompt); ConvertTo-SecureString 'gleich' -AsPlainText -Force }
    $null = Get-NewPfxPassword -Given $false -Interactive $true
    Remove-Item function:Read-Host
    Check '[Sprache] de: Kennwortabfrage erscheint deutsch' (@($script:Prompts | Where-Object { $_ -match 'Kennwort für die neue PFX' }).Count -ge 1)
    $script:ToolLanguage = 'en'
    $script:Prompts = New-Object Collections.ArrayList
    function Read-Host { param($Prompt, [switch]$AsSecureString) [void]$script:Prompts.Add($Prompt); ConvertTo-SecureString 'gleich' -AsPlainText -Force }
    $null = Get-NewPfxPassword -Given $false -Interactive $true
    Remove-Item function:Read-Host
    Check '[Sprache] en: Kennwortabfrage erscheint englisch' (@($script:Prompts | Where-Object { $_ -match 'Password for the new PFX' }).Count -ge 1)
} finally {
    Remove-Item -LiteralPath $tmp -Recurse -Force -ErrorAction SilentlyContinue
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen, {2} übersprungen" -f $script:pass, $script:fail, $script:skip)
if ($script:fail) { exit 1 }
