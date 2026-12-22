<#
.SYNOPSIS
    Prüft, dass SecureStrings nur so in Klartext gewandelt werden, dass kein nicht
    verwalteter Zwischenspeicher liegen bleibt.

.DESCRIPTION
    [Marshal]::SecureStringToBSTR legt den Klartext in nicht verwaltetem Speicher ab.
    Ohne ZeroFreeBSTR bleibt er dort bis zum Prozessende - ein Speicherabbild enthält ihn
    auch lange nach dem Lauf. Regeln (am Syntaxbaum):
      S1  Das Ergebnis von SecureStringToBSTR wird einer Variablen zugewiesen, und in
          derselben Funktion bzw. demselben Skript steht ZeroFreeBSTR(<diese Variable>)
          in einem finally.
      S2  SecureStringToBSTR verschachtelt (Ergebnis nicht in einer Variablen) ist
          verboten - dann kann es niemand mehr freigeben.
      S3  PtrToStringAuto ist verboten (auf einem BSTR ist PtrToStringBSTR richtig).
      S4  certutil mit -p: das Kennwort stünde auf der Befehlszeile und damit in Prozess-
          listen und Befehlszeilen-Protokollen. Ohne -p fragt certutil selbst verdeckt.
    Empfohlen ist ohnehin
        (New-Object PSCredential('x', $sec)).GetNetworkCredential().Password
    - dort gibt .NET den Zwischenspeicher selbst frei.

    Verhaltenstest: Jeder Ausdruck ...GetNetworkCredential().Password in den Werkzeugen
    wird mit einem SecureString aus Umlauten, ß und € ausgewertet und muss genau diesen
    Text liefern.

    Selbsttest mit Proben (nur im Speicher geparst): jede Regel muss an ihrem
    Gegenbeispiel anschlagen, das gute Beispiel muss durchgehen.

.PARAMETER Rueckbau
    Ersetzt im Verhaltenstest die Umwandlung durch eine falsche (ANSI statt Unicode) und
    erwartet, dass die Prüfung FEHLSCHLÄGT.
#>
[CmdletBinding()]
param([string]$Repo, [switch]$Rueckbau)
if (-not $Repo) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Repo = Split-Path $hier -Parent
}
$ErrorActionPreference = 'Stop'

function Get-Skripte {
    param([string]$Root)
    # Über DirectoryInfo aufzählen: Pfade tragen dann genau die Schreibweise der Wurzel.
    $wurzel = New-Object System.IO.DirectoryInfo ($Root.TrimEnd('\'))
    $praefix = $wurzel.FullName.TrimEnd('\') + '\'
    foreach ($f in $wurzel.GetFiles('*.ps1', [System.IO.SearchOption]::AllDirectories)) {
        if ($f.FullName -match '\\lib\\Posh-ACME\\|\\\.git\\') { continue }
        if (-not $f.FullName.StartsWith($praefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Pfad '$($f.FullName)' liegt nicht unter '$praefix'."
        }
        $rel = $f.FullName.Substring($praefix.Length)
        if ($rel -eq 'build\Test-SecureString.ps1') { continue }
        $err = $null
        [pscustomobject]@{ Datei = $rel; Baum = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$err) }
    }
}

function Get-Umgebung($ast) {
    # Nächste umschließende Funktion, sonst das ganze Skript.
    $p = $ast.Parent
    while ($p) {
        if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { return $p }
        if ($null -eq $p.Parent) { return $p }
        $p = $p.Parent
    }
    return $ast
}

function Test-ImFinally($ast) {
    $kind = $ast; $p = $ast.Parent
    while ($p) {
        if ($p -is [System.Management.Automation.Language.TryStatementAst] -and [object]::ReferenceEquals($p.Finally, $kind)) { return $true }
        $kind = $p; $p = $p.Parent
    }
    return $false
}

function Get-SecureStringFunde {
    param($Skripte)
    $funde = New-Object System.Collections.Generic.List[object]
    foreach ($sk in $Skripte) {
        $aufrufe = $sk.Baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $a.Static }, $true)
        foreach ($a in $aufrufe) {
            $m = $a.Member.Extent.Text
            if ($m -eq 'PtrToStringAuto') {
                $funde.Add([pscustomobject]@{ Regel = 'S3'; Datei = $sk.Datei; Zeile = $a.Extent.StartLineNumber; Grund = 'PtrToStringAuto' })
                continue
            }
            if ($m -ne 'SecureStringToBSTR') { continue }
            # Direkt einer Variablen zugewiesen?  $x = [Marshal]::SecureStringToBSTR(...)
            $ziel = $null
            $p = $a.Parent
            if ($p -is [System.Management.Automation.Language.CommandExpressionAst]) { $p = $p.Parent }
            if ($p -is [System.Management.Automation.Language.AssignmentStatementAst] -and
                $p.Left -is [System.Management.Automation.Language.VariableExpressionAst]) { $ziel = $p.Left.VariablePath.UserPath }
            if (-not $ziel) {
                $funde.Add([pscustomobject]@{ Regel = 'S2'; Datei = $sk.Datei; Zeile = $a.Extent.StartLineNumber; Grund = 'SecureStringToBSTR ohne Variable - nicht freigebbar' })
                continue
            }
            $umgebung = Get-Umgebung $a
            $frei = @($umgebung.FindAll({ param($b)
                $b -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                $b.Member.Extent.Text -eq 'ZeroFreeBSTR' -and
                @($b.Arguments).Count -eq 1 -and
                $b.Arguments[0] -is [System.Management.Automation.Language.VariableExpressionAst] -and
                $b.Arguments[0].VariablePath.UserPath -eq $ziel }, $true) | Where-Object { Test-ImFinally $_ })
            if ($frei.Count -eq 0) {
                $funde.Add([pscustomobject]@{ Regel = 'S1'; Datei = $sk.Datei; Zeile = $a.Extent.StartLineNumber; Grund = "ZeroFreeBSTR(`$$ziel) fehlt in einem finally" })
            }
        }
        # S4: certutil mit Kennwortparameter
        foreach ($c in $sk.Baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            if ($c.GetCommandName() -notmatch '^certutil(\.exe)?$') { continue }
            $kp = @($c.CommandElements | Where-Object { $_ -is [System.Management.Automation.Language.CommandParameterAst] -and $_.ParameterName -eq 'p' })
            if ($kp.Count) { $funde.Add([pscustomobject]@{ Regel = 'S4'; Datei = $sk.Datei; Zeile = $c.Extent.StartLineNumber; Grund = 'certutil -p: Kennwort auf der Befehlszeile' }) }
        }
    }
    return ,$funde
}

$fail = 0

# --------------------------------------------------------------------------- Selbsttest
$proben = [ordered]@{
    'gut_acme'         = @{ Soll = ''; Code = @'
function F([securestring]$pw) {
    $bstr = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw)
    try { $plain = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($bstr) }
    finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($bstr) }
}
'@ }
    'gut_certutil'     = @{ Soll = ''; Code = @'
& certutil.exe -csp 'Microsoft RSA SChannel Cryptographic Provider' -importpfx $pfxPath
'@ }
    'schlecht_certutilKennwort' = @{ Soll = 'S4'; Code = @'
certutil -p $klartext -importpfx $pfxPath
'@ }
    'gut_credential'   = @{ Soll = ''; Code = @'
$k = (New-Object System.Management.Automation.PSCredential('x', $sec)).GetNetworkCredential().Password
'@ }
    'schlecht_alt'     = @{ Soll = 'S2,S3'; Code = @'
$p1 = [Runtime.InteropServices.Marshal]::PtrToStringAuto([Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw))
'@ }
    'schlecht_ohneFinally' = @{ Soll = 'S1'; Code = @'
$b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw)
$t = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b)
[Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b)
'@ }
    'schlecht_andereVariable' = @{ Soll = 'S1'; Code = @'
$b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw)
try { $t = [Runtime.InteropServices.Marshal]::PtrToStringBSTR($b) } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($c) }
'@ }
    'schlecht_andereFunktion' = @{ Soll = 'S1'; Code = @'
function A { $b = [Runtime.InteropServices.Marshal]::SecureStringToBSTR($pw) }
function B { try { } finally { [Runtime.InteropServices.Marshal]::ZeroFreeBSTR($b) } }
'@ }
}
$skripte = foreach ($n in $proben.Keys) {
    [pscustomobject]@{ Datei = $n; Baum = [System.Management.Automation.Language.Parser]::ParseInput($proben[$n].Code, [ref]$null, [ref]$null) }
}
$probeFunde = Get-SecureStringFunde -Skripte $skripte
foreach ($n in $proben.Keys) {
    $ist = (@($probeFunde | Where-Object { $_.Datei -eq $n } | ForEach-Object { $_.Regel } | Sort-Object -Unique)) -join ','
    if ($ist -eq $proben[$n].Soll) { Write-Output ("  OK   Selbsttest {0}: '{1}'" -f $n, $ist) }
    else { $fail++; Write-Output ("  FEHL Selbsttest {0}: Regeln '{1}', erwartet '{2}'" -f $n, $ist, $proben[$n].Soll) }
}

# --------------------------------------------------------------------------- Repo, Regeln
# Bekannte Stellen je "Regel|Datei" mit Begründung. Ein erledigter Eintrag macht die
# Prüfung rot, damit die Liste nicht still veraltet.
$Bekannt = @{
    'S4|AcmeExchange\Invoke-AcmeExchangeCert.ps1' = 'KSP-Ausweichimport läuft unbeaufsichtigt (Aufgabe/WinRM) - keine Konsole für die Kennwortabfrage'
}
$alle = @(Get-Skripte -Root $Repo)
$mitFund = @{}
foreach ($f in (Get-SecureStringFunde -Skripte $alle)) {
    $schluessel = "$($f.Regel)|$($f.Datei)"
    $mitFund[$schluessel] = $true
    if ($Bekannt.ContainsKey($schluessel)) { Write-Output ("  bekannt {0} Zeile {1}: {2}" -f $schluessel, $f.Zeile, $Bekannt[$schluessel]); continue }
    $fail++
    Write-Output ("  FEHL {0} {1} Zeile {2}: {3}" -f $f.Regel, $f.Datei, $f.Zeile, $f.Grund)
}
foreach ($k in $Bekannt.Keys) {
    if (-not $mitFund.ContainsKey($k)) { $fail++; Write-Output ("  FEHL {0} steht in `$Bekannt, ist aber erledigt - Eintrag entfernen" -f $k) }
}

# --------------------------------------------------------------------------- Verhalten
# Jeder Ausdruck <...>.GetNetworkCredential().Password in den Werkzeugen (ohne tests\)
# wird mit Umlauten ausgewertet. Alle darin vorkommenden Variablen bekommen denselben
# SecureString - die Ausdrücke selbst haben keine Nebenwirkungen.
$text = 'Größe-Übermaß-ä€ß'
$sec = New-Object System.Security.SecureString
foreach ($ch in $text.ToCharArray()) { $sec.AppendChar($ch) }
$sec.MakeReadOnly()
$ausdruecke = 0
foreach ($sk in ($alle | Where-Object { $_.Datei -notmatch '^[^\\]+\\tests\\' })) {
    $treffer = $sk.Baum.FindAll({ param($a)
        $a -is [System.Management.Automation.Language.MemberExpressionAst] -and
        $a.Member.Extent.Text -eq 'Password' -and
        $a.Expression -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
        $a.Expression.Member.Extent.Text -eq 'GetNetworkCredential' }, $true)
    foreach ($t in $treffer) {
        $ausdruecke++
        $code = $t.Extent.Text
        $vars = @($t.FindAll({ param($v) $v -is [System.Management.Automation.Language.VariableExpressionAst] }, $true) |
                  ForEach-Object { $_.VariablePath.UserPath } | Sort-Object -Unique)
        if ($Rueckbau) {
            $code = "[Runtime.InteropServices.Marshal]::PtrToStringAnsi([Runtime.InteropServices.Marshal]::SecureStringToGlobalAllocUnicode(`$$($vars[0])))"
        }
        $ergebnis = & {
            foreach ($v in $vars) { Set-Variable -Name $v -Value $sec }
            & ([scriptblock]::Create($code))
        }
        if ($ergebnis -ceq $text) { Write-Output ("  OK   Umwandlung {0} Zeile {1}" -f $sk.Datei, $t.Extent.StartLineNumber) }
        else { $fail++; Write-Output ("  FEHL Umwandlung {0} Zeile {1}: '{2}' statt '{3}'" -f $sk.Datei, $t.Extent.StartLineNumber, $ergebnis, $text) }
    }
}
if ($ausdruecke -lt 3) { $fail++; Write-Output "  FEHL nur $ausdruecke Umwandlungen gefunden, erwartet mindestens 3 (TestMailboxFiller 1, ExchangeCertFix 2)" }

Write-Output ("  {0} Skripte geprüft, {1} Umwandlungen getestet, {2} Funde" -f $alle.Count, $ausdruecke, $fail)
if ($Rueckbau) {
    if ($fail -gt 0) { Write-Output '  Gegenprobe: Prüfung schlägt beim Rückbau an - gut.'; exit 0 }
    Write-Output '  Gegenprobe FEHL: Prüfung bleibt beim Rückbau grün.'; exit 1
}
if ($fail -gt 0) { exit 1 }
