<#
.SYNOPSIS
    Prüft die Skripte auf Aufrufmuster, die Virenscanner und EDR typischerweise beanstanden.

.DESCRIPTION
    Geprüft wird am Syntaxbaum, nicht am Text - Kommentare zählen nicht. Regeln:
      R2  Invoke-Expression / iex - in Werkzeugskripten verboten, in <Werkzeug>\tests\ erlaubt.
      R3  -EncodedCommand als Prozessargument (Base64-Ausführung).
      R4  powershell.exe / pwsh mit -WindowStyle Hidden (Zeichenkette oder Start-Process).
      R5  Add-Type mit C#-Quelltext (-TypeDefinition, -MemberDefinition, -Source oder
          positionell) und DllImport (P/Invoke).
    lib\Posh-ACME (Fremdbibliothek) und .git werden nicht geprüft.

    Bewusst ohne Begriffsliste für AMSI-Eingriffe o. Ä.: Ein Prüfskript, das solche Wörter
    enthält, bewertet der Virenscanner beim Start selbst als Angriff. Aus demselben Grund
    werden die Proben nur im Speicher geparst, nie als Datei geschrieben oder ausgeführt.

    $Bekannt führt heutige Treffer je "Regel|Datei" mit Begründung. Wie KnownGaps im
    Prolog-Test schlägt die Prüfung auch fehl, wenn ein Eintrag erledigt ist und
    stehenbleibt - jeder Abbau wird hier sichtbar.

    Vor der Prüfung des Repos läuft ein Selbsttest: jede Regel muss an ihrem Gegenbeispiel
    anschlagen, das gute Beispiel muss durchgehen, und ein erledigter $Bekannt-Eintrag
    muss gemeldet werden.

    Ausgabe über Write-Output statt Write-Host, damit sie in Protokollen landet.
#>
[CmdletBinding()]
param([string]$Repo)
if (-not $Repo) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Repo = Split-Path $hier -Parent
}
$ErrorActionPreference = 'Stop'

$Bekannt = @{
    'R2|AcmeExchange\AcmeExchangeSetup.ps1'                        = 'lädt zwei Hilfsfunktionen aus dem AST der Engine; Ersatz: eigene .ps1 dot-sourcen'
    'R3|ExchangeQueueViewer\Exchange Queue Viewer replacement.ps1' = 'Export-Message per SYSTEM-Aufgabe auf entferntem Server; Ersatz: Exchange-Remote-PowerShell'
    'R4|AcmeExchange\AcmeExchangeSetup.ps1'                        = 'GUI startet die Engine versteckt; Ersatz: Runspace im selben Prozess'
    'R4|LogViewer\LogViewer.ps1'                                   = 'Dateizuordnung startet das Skript versteckt; Ersatz: LogViewer.exe registrieren'
    'R5|AcmeExchange\AcmeExchangeSetup.ps1'                        = 'SendMessage für Platzhaltertext (kosmetisch); Ersatz: reines WinForms'
    'R5|AcmeExchange\Invoke-AcmeExchangeCert.ps1'                  = 'GetLongPathName für 8.3-Kurznamen'
    'R5|ExchangeLogAnalyzer\Exchange Log Analyzer.ps1'             = 'C#-Parser für Protokolle im GB-Bereich (Tempo)'
    'R5|LogViewer\LogViewer.ps1'                                   = 'C#-Blockleser (Tempo) und Fenstersymbol per shell32/user32'
    'R5|build\Test-ExeSmoke.ps1'                                   = 'EnumWindows für den EXE-Starttest; nur Build/CI, wird nicht ausgeliefert'
}

function Get-EdrDateien {
    # Liefert (Datei relativ, Syntaxbaum) für alle Skripte unter $Root.
    param([string]$Root)
    # Über DirectoryInfo aufzählen: Dateipfade tragen dann genau die Schreibweise der Wurzel
    # (auf dem CI-Runner ist TEMP ein 8.3-Kurzname, ein Substring verrutscht sonst still).
    $wurzel = New-Object System.IO.DirectoryInfo ($Root.TrimEnd('\'))
    $praefix = $wurzel.FullName.TrimEnd('\') + '\'
    $dateien = @($wurzel.GetFiles('*.ps1', [System.IO.SearchOption]::AllDirectories)) +
               @($wurzel.GetFiles('*.psm1', [System.IO.SearchOption]::AllDirectories))
    foreach ($f in $dateien) {
        if ($f.FullName -match '\\lib\\Posh-ACME\\|\\\.git\\') { continue }
        if (-not $f.FullName.StartsWith($praefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Pfad '$($f.FullName)' liegt nicht unter '$praefix' - relative Pfade wären falsch."
        }
        $rel = $f.FullName.Substring($praefix.Length)
        if ($rel -eq 'build\Test-EdrMuster.ps1') { continue }
        $err = $null
        [pscustomobject]@{ Datei = $rel; Baum = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$err) }
    }
}

function Get-EdrFunde {
    param($Skripte)
    $funde = New-Object System.Collections.Generic.List[object]
    foreach ($sk in $Skripte) {
        $rel = $sk.Datei
        $imTest = $rel -match '^[^\\]+\\tests\\'
        $knoten = $sk.Baum.FindAll({ param($a)
            $a -is [System.Management.Automation.Language.CommandAst] -or
            $a -is [System.Management.Automation.Language.StringConstantExpressionAst] -or
            $a -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)
        foreach ($a in $knoten) {
            $neu = $null
            if ($a -is [System.Management.Automation.Language.CommandAst]) {
                $name = $a.GetCommandName()
                if (-not $name) { continue }
                $params = @($a.CommandElements |
                            Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] } |
                            ForEach-Object { $_.ParameterName })
                if ($name -match '^(Invoke-Expression|iex)$' -and -not $imTest) {
                    $neu = @('R2', 'Invoke-Expression')
                }
                elseif ($name -match '^(powershell|pwsh)(\.exe)?$' -and
                        ($params | Where-Object { $_ -match '^(EncodedCommand|enc|ec|e)$' })) {
                    $neu = @('R3', '-EncodedCommand als Prozessargument')
                }
                elseif ($name -eq 'Start-Process' -and $a.Extent.Text -match '(powershell|pwsh)(\.exe)?\b' -and
                        $a.Extent.Text -match '-WindowStyle\s+[''"]?Hidden\b') {
                    $neu = @('R4', 'Start-Process PowerShell mit -WindowStyle Hidden')
                }
                elseif ($name -eq 'Add-Type') {
                    $quelle = $params | Where-Object { $_ -match '^(TypeDefinition|MemberDefinition|Source)$' }
                    $erstes = if ($a.CommandElements.Count -gt 1) { $a.CommandElements[1] } else { $null }
                    $positionell = $erstes -and $erstes -isnot [System.Management.Automation.Language.CommandParameterAst]
                    if ($quelle -or $positionell) { $neu = @('R5', 'Add-Type mit C#-Quelltext') }
                }
            }
            else {
                # Zeichenketten, auch Here-Strings mit C#. Befehlsnamen ohne Anführungszeichen
                # sind ebenfalls StringConstants - die prüft der Zweig oben.
                if ($a.Parent -is [System.Management.Automation.Language.CommandAst] -and
                    [object]::ReferenceEquals($a.Parent.CommandElements[0], $a)) { continue }
                $v = $a.Value
                if ($v -match '(^|\s)-(EncodedCommand|enc|ec)\s') { $neu = @('R3', '-EncodedCommand als Prozessargument') }
                elseif ($v -match '(powershell|pwsh)(\.exe)?\b' -and $v -match '-(WindowStyle|w)\s+Hidden\b') { $neu = @('R4', 'PowerShell mit -WindowStyle Hidden') }
                elseif ($v -match 'DllImport') { $neu = @('R5', 'P/Invoke (DllImport)') }
            }
            if ($neu) {
                $funde.Add([pscustomobject]@{ Regel = $neu[0]; Datei = $rel; Zeile = $a.Extent.StartLineNumber; Grund = $neu[1] })
            }
        }
    }
    return ,$funde
}

function Test-Bekannt {
    # Gegenüberstellung Funde <-> Liste: unbekannte Funde und erledigte Einträge.
    param($Funde, [hashtable]$Liste)
    $zeilen = New-Object System.Collections.Generic.List[string]
    $mitFund = @{}
    foreach ($f in $Funde) {
        $schluessel = "$($f.Regel)|$($f.Datei)"
        $mitFund[$schluessel] = $true
        if (-not $Liste.ContainsKey($schluessel)) {
            $zeilen.Add(("FEHL {0} {1} Zeile {2}: {3}" -f $f.Regel, $f.Datei, $f.Zeile, $f.Grund))
        }
    }
    foreach ($k in $Liste.Keys) {
        if (-not $mitFund.ContainsKey($k)) {
            $zeilen.Add(("FEHL {0} steht in `$Bekannt, ist aber erledigt - Eintrag entfernen" -f $k))
        }
    }
    return ,$zeilen
}

# --------------------------------------------------------------------------- Selbsttest
$proben = [ordered]@{
    'gut\werkzeug.ps1'     = @{ Soll = ''; Code = @'
Add-Type -AssemblyName System.Windows.Forms
Add-Type -Path "$PSScriptRoot\lib\x.dll"
# Kommentar: Invoke-Expression, -EncodedCommand, DllImport, -WindowStyle Hidden zählen hier nicht
Start-Process powershell.exe -ArgumentList '-NoProfile -File x.ps1'
Start-Process notepad.exe -WindowStyle Hidden
$b = [Convert]::FromBase64String($jwt)
$hilfe = 'Das Werkzeug kennt keinen Schalter -encoding'
'@ }
    'gut\tests\Test-X.ps1' = @{ Soll = ''; Code = @'
Invoke-Expression $def.Extent.Text
'@ }
    'r2iex\a.ps1'          = @{ Soll = 'R2'; Code = @'
iex $text
'@ }
    'r2lang\a.ps1'         = @{ Soll = 'R2'; Code = @'
Invoke-Expression -Command $text
'@ }
    'r3string\a.ps1'       = @{ Soll = 'R3'; Code = @'
$argumente = "-NoProfile -EncodedCommand $b64"
'@ }
    'r3befehl\a.ps1'       = @{ Soll = 'R3'; Code = @'
powershell.exe -NoProfile -enc $b64
'@ }
    'r4string\a.ps1'       = @{ Soll = 'R4'; Code = @'
$cmd = 'powershell.exe -NoProfile -WindowStyle Hidden -File "x.ps1"'
'@ }
    'r4start\a.ps1'        = @{ Soll = 'R4'; Code = @'
Start-Process powershell.exe -ArgumentList $a -WindowStyle Hidden
'@ }
    'r5typedef\a.ps1'      = @{ Soll = 'R5'; Code = @'
Add-Type -TypeDefinition 'public class A { }'
'@ }
    'r5positionell\a.ps1'  = @{ Soll = 'R5'; Code = @'
Add-Type 'public class B { }'
'@ }
    'r5dllimport\a.ps1'    = @{ Soll = 'R5'; Code = @'
$quelle = '[DllImport("user32.dll")] public static extern System.IntPtr GetForegroundWindow();'
'@ }
}

$fail = 0
$skripte = foreach ($pfad in $proben.Keys) {
    [pscustomobject]@{ Datei = $pfad; Baum = [System.Management.Automation.Language.Parser]::ParseInput($proben[$pfad].Code, [ref]$null, [ref]$null) }
}
$probeFunde = Get-EdrFunde -Skripte $skripte
foreach ($pfad in $proben.Keys) {
    $ist = (@($probeFunde | Where-Object { $_.Datei -eq $pfad } | ForEach-Object { $_.Regel } | Sort-Object -Unique)) -join ','
    $soll = $proben[$pfad].Soll
    if ($ist -eq $soll) { Write-Output ("  OK   Selbsttest {0}: '{1}'" -f $pfad, $ist) }
    else {
        $fail++
        Write-Output ("  FEHL Selbsttest {0}: Regeln '{1}', erwartet '{2}'" -f $pfad, $ist, $soll)
        $probeFunde | Where-Object { $_.Datei -eq $pfad } | ForEach-Object { Write-Output ("         {0} Zeile {1}: {2}" -f $_.Regel, $_.Zeile, $_.Grund) }
    }
}
# Liste: ein passender Eintrag schweigt, ein erledigter wird gemeldet.
$listeProbe = @{ 'R2|r2iex\a.ps1' = 'Probe'; 'R5|gut\werkzeug.ps1' = 'erledigt' }
$zeilen = Test-Bekannt -Funde @($probeFunde | Where-Object { $_.Datei -eq 'r2iex\a.ps1' -or $_.Datei -like 'gut\*' }) -Liste $listeProbe
if ($zeilen.Count -eq 1 -and $zeilen[0] -like '*R5|gut\werkzeug.ps1 steht in*') {
    Write-Output '  OK   Selbsttest $Bekannt: erledigter Eintrag gemeldet, passender schweigt'
}
else { $fail++; Write-Output ("  FEHL Selbsttest `$Bekannt: {0}" -f ($zeilen -join ' / ')) }

# --------------------------------------------------------------------------- Repo
$funde = Get-EdrFunde -Skripte @(Get-EdrDateien -Root $Repo)
foreach ($z in (Test-Bekannt -Funde $funde -Liste $Bekannt)) { $fail++; Write-Output "  $z" }
foreach ($k in ($Bekannt.Keys | Sort-Object)) {
    $n = @($funde | Where-Object { "$($_.Regel)|$($_.Datei)" -eq $k }).Count
    if ($n) { Write-Output ("  bekannt {0} ({1} Stellen): {2}" -f $k, $n, $Bekannt[$k]) }
}
Write-Output ("  {0} Funde im Repo, {1} Meldungen" -f $funde.Count, $fail)
if ($fail -gt 0) { exit 1 }
