<#
.SYNOPSIS
    Regressionstest fuer den gemeinsamen ZIP-Helfer (build/New-RelativeZip.ps1) unter einem
    8.3-Kurznamen-Quellpfad.

.DESCRIPTION
    Resolve-Path stellt einen 8.3-Kurznamen anders dar als Get-ChildItem.FullName (kurz vs.
    lang). Wer die ZIP-Eintragsnamen per Substring auf dem Resolve-Path-Pfad bildet, schneidet
    dann an der falschen Stelle, und die Eintraege tragen ein Pfad-Fragment statt eines sauberen
    relativen Namens. Auf GitHub-Runnern ist das real: TEMP ist dort C:\Users\RUNNER~1\...
    Der Helfer bildet die Namen ueber Get-ChildItem -Name und ist davon unabhaengig.

    Scharf ist schon die Hauptpruefung: laeuft der Helfer gegen einen 8.3-Quellpfad und liefert
    saubere relative Namen, dann wuerde die alte Substring-Form hier Fragmente erzeugen und der
    Test faellt. Zusaetzlich wird die alte Form direkt gegengeprobt.

    Quelle in dieser Reihenfolge: (A) ein eigener Ordner unter %TEMP% mit per fsutil gesetztem
    Kurznamen (wo 8dot3 am Laufwerk an ist, etwa der CI-Runner); (B) ein kleiner Unterordner
    unter C:\PROGRA~1 (bestehender 8.3-Pfad, nur gelesen). Laesst sich keiner herstellen, wird
    der Test uebersprungen und das gemeldet - die Laufwerkseinstellung wird NICHT geaendert.
#>
[CmdletBinding()]
param()
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
. (Join-Path $hier 'New-RelativeZip.ps1')

$script:pass = 0; $script:fail = 0; $script:skip = 0
function Ok([string]$Name, $Bedingung) {
    if ($Bedingung) { $script:pass++; Write-Output "  OK   $Name" }
    else { $script:fail++; Write-Output "  FEHL $Name" }
}
# Die alte, fragile Namensbildung - fuer die direkte Gegenprobe.
function Get-AltName([string]$Root, [string]$Full) {
    $r = (Resolve-Path -LiteralPath $Root).ProviderPath.TrimEnd('\') + '\'
    if ($Full.Length -lt $r.Length) { return $Full }
    $Full.Substring($r.Length).Replace('\', '/')
}
function Test-Mismatch([string]$ShortSource) {
    # Liefert die erste (lange) Datei unter $ShortSource, wenn Resolve-Path den Pfad kurz
    # haelt, die FullName aber lang ist - sonst $null (kein 8.3-Mismatch vorhanden).
    $res = (Resolve-Path -LiteralPath $ShortSource).ProviderPath.TrimEnd('\') + '\'
    $erste = Get-ChildItem -LiteralPath $ShortSource -Recurse -File -Force -ErrorAction SilentlyContinue | Select-Object -First 1
    if ($erste -and -not $erste.FullName.StartsWith($res, [System.StringComparison]::OrdinalIgnoreCase)) { $erste.FullName } else { $null }
}

$belegGemacht = $false

# --- Weg A: eigener Ordner unter %TEMP% mit gesetztem Kurznamen (beschreibbar) -------------
$basis = Join-Path $env:TEMP ("zip83-" + [guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    $lang = Join-Path $basis 'quelle-mit-einem-langen-namen'
    $null = New-Item -ItemType Directory -Force (Join-Path $lang 'lib\tief')
    'a' | Set-Content (Join-Path $lang 'a.ps1')
    'b' | Set-Content (Join-Path $lang 'lib\tief\b.txt')
    & cmd /c "fsutil file setshortname `"$lang`" QUELLE~1" > $null 2>&1
    $kurz = (New-Object -ComObject Scripting.FileSystemObject).GetFolder($lang).ShortPath
    $langFull = if ($kurz -and $kurz -ne $lang) { Test-Mismatch $kurz } else { $null }
    if ($langFull) {
        $zip = Join-Path $basis 'paket.zip'
        $null = New-RelativeZip -Source $kurz -Path $zip
        Add-Type -AssemblyName System.IO.Compression.FileSystem
        $a = [IO.Compression.ZipFile]::OpenRead($zip); try { $namen = @($a.Entries.FullName) } finally { $a.Dispose() }
        Ok "Weg A (eigener 8.3-Ordner $kurz): ZIP enthaelt 'a.ps1' und 'lib/tief/b.txt'" (($namen -contains 'a.ps1') -and ($namen -contains 'lib/tief/b.txt'))
        Ok "Weg A: kein Eintrag mit Backslash oder Laufwerk (saubere relative Namen)" (@($namen | Where-Object { $_ -match '[\\:]' }).Count -eq 0)
        $alt = Get-AltName -Root $kurz -Full $langFull
        Ok "Weg A Gegenprobe: alte Substring-Form ergibt keinen der korrekten Namen ($alt)" ($alt -notin $namen)
        $belegGemacht = $true
    }
}
finally { Remove-Item -LiteralPath $basis -Recurse -Force -ErrorAction SilentlyContinue }

# --- Weg B: kleiner Unterordner unter C:\PROGRA~1 (bestehender 8.3-Pfad, nur gelesen) -------
if (-not $belegGemacht) {
    $pf = 'C:\PROGRA~1'
    if (Test-Path -LiteralPath $pf) {
        $klein = Get-ChildItem -LiteralPath $pf -Directory -ErrorAction SilentlyContinue |
            Where-Object { @(Get-ChildItem -LiteralPath $_.FullName -Recurse -File -Force -ErrorAction SilentlyContinue | Select-Object -First 41).Count -in 1..40 } |
            Select-Object -First 1
        if ($klein) {
            $srcShort = Join-Path $pf $klein.Name    # kurzer Pfad: C:\PROGRA~1\<klein>
            $langFull = Test-Mismatch $srcShort
            if ($langFull) {
                # Nur die Namensbildung pruefen (kein ZIP schreiben, keine fremden Dateien oeffnen).
                $eintraege = @(Get-RelativeZipEntry -Source $srcShort)
                Ok "Weg B (8.3-Pfad $srcShort, read-only): Helfer liefert $($eintraege.Count) relative Eintraege" ($eintraege.Count -gt 0)
                Ok "Weg B: kein Eintrag mit Backslash oder Laufwerk (saubere relative Namen)" (@($eintraege.Eintrag | Where-Object { $_ -match '[\\:]' }).Count -eq 0)
                $alt = Get-AltName -Root $srcShort -Full $langFull
                Ok "Weg B Gegenprobe: alte Substring-Form ergibt keinen der korrekten Namen ($alt)" ($alt -notin $eintraege.Eintrag)
                $belegGemacht = $true
            }
        }
    }
}

if (-not $belegGemacht) {
    $script:skip++
    Write-Output "  SKIP kein 8.3-Quellpfad herstellbar (8dot3 am Laufwerk aus, kein bestehender 8.3-Pfad gefunden) - auf dem CI-Runner (8dot3 an) laeuft der Test"
}

Write-Output ("  {0} bestanden, {1} fehlgeschlagen, {2} uebersprungen" -f $script:pass, $script:fail, $script:skip)
if ($script:fail) { exit 1 }
