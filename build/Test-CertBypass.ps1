<#
.SYNOPSIS
    Prüft, dass kein Skript die Zertifikatsprüfung pauschal abschaltet.

.DESCRIPTION
    [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true }
    (oder ::CertificatePolicy = TrustAll) gilt für jede Anfrage im ganzen Prozess,
    auch für Anmeldungen bei Microsoft. Genau diese Zeile steht außerdem in fast
    jedem bekannten Angriffsskript - EDR-Produkte stufen Skripte, die sie enthalten,
    deshalb als schädlich ein und blockieren sie beim Anwender.

    Erste Wahl ist die Ausnahme pro Anfrage:
        if ($ignoreCert) { $req.ServerCertificateValidationCallback = $acceptAnyCert }

    Wo eine Bibliothek keinen Rückruf je Anfrage kennt (EWS Managed API), ist der
    prozessweite Rückruf erlaubt, aber nur in dieser Form - geprüft am Syntaxbaum,
    nicht am Text:
      1. Die Zuweisung liegt in einem  if ($SkipCertificateCheck) { ... }  - direkt
         oder in einer Funktion, deren JEDER Aufruf in einem solchen if steht.
      2. Der Rückruf vergleicht den Host der Anfrage (RequestUri ... Host) und gibt
         nicht pauschal $true zurück.
      3. Dasselbe Werkzeug setzt den Rückruf in einem finally zurück - direkt oder in
         einer Funktion, deren Aufrufe in einem finally stehen.
    Immer verboten: ::CertificatePolicy, C#-Quelltext mit ICertificatePolicy oder
    ServicePointManager.ServerCertificateValidationCallback, CompileAssemblyFromSource,
    sowie += / -= auf den Rückruf.

    Vor der Prüfung des Repos läuft ein Selbsttest mit Probe-Skripten: jede Regel muss
    an ihrem Gegenbeispiel anschlagen und das gute Beispiel durchlassen. Wird eine Regel
    abgeschwächt, wird die Prüfung rot.

    $Bekannt führt Altlasten mit Begründung. Wie KnownGaps im Prolog-Test schlägt
    die Prüfung auch fehl, wenn ein Eintrag erledigt ist und stehenbleibt.

    Ausgabe über Write-Output statt Write-Host, damit sie in Protokollen landet.
#>
[CmdletBinding()]
param([string]$Repo)
# $PSScriptRoot kommt beim Start ueber -File in manchen Shells leer an; dann den
# eigenen Pfad anders ermitteln, sonst scheitert schon die Parameterbindung.
if (-not $Repo) {
    $hier = if ($PSScriptRoot) { $PSScriptRoot }
            elseif ($MyInvocation.MyCommand.Path) { Split-Path $MyInvocation.MyCommand.Path -Parent }
            else { (Get-Location).Path }
    $Repo = Split-Path $hier -Parent
}
$ErrorActionPreference = 'Stop'

$Bekannt = @{}

function Test-Umgebung {
    # Steht $Start (direkt oder über die Aufrufe der umschließenden Funktion) in einem
    # Block, für den $Passt zutrifft? $Passt bekommt (Vorfahr, Kind auf dem Weg dorthin).
    param($Start, [scriptblock]$Passt, $Aufrufe, [int]$Tiefe = 0)
    if ($Tiefe -gt 4) { return $false }
    $kind = $Start
    $p = $Start.Parent
    while ($p) {
        if (& $Passt $p $kind) { return $true }
        if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) {
            # Kein @() um die List[object]: daran scheitert der Binder von PowerShell 5.1.
            $orte = $Aufrufe[$p.Name]
            if ($null -eq $orte -or $orte.Count -eq 0) { return $false }
            foreach ($o in $orte) {
                if (-not (Test-Umgebung -Start $o -Passt $Passt -Aufrufe $Aufrufe -Tiefe ($Tiefe + 1))) { return $false }
            }
            return $true
        }
        $kind = $p
        $p = $p.Parent
    }
    return $false
}

$imSchalterIf = {
    param($p, $kind)
    if ($p -isnot [System.Management.Automation.Language.IfStatementAst]) { return $false }
    foreach ($c in $p.Clauses) {
        if ([object]::ReferenceEquals($c.Item2, $kind)) {
            $bed = $c.Item1.Extent.Text.Trim()
            return ($bed -match '^\(?\s*\$SkipCertificateCheck(\.IsPresent)?\s*\)?$')
        }
    }
    return $false
}

$imFinally = {
    param($p, $kind)
    ($p -is [System.Management.Automation.Language.TryStatementAst]) -and
        [object]::ReferenceEquals($p.Finally, $kind)
}

function Get-CertFunde {
    # Liefert die Funde für alle .ps1 unter $Root. Werkzeug = erster Ordner des Pfads.
    param([string]$Root)
    $funde = New-Object System.Collections.Generic.List[object]
    # Über DirectoryInfo aufzählen: dann tragen alle Dateipfade genau die Schreibweise der
    # Wurzel als Präfix. Get-ChildItem und $env:TEMP können sich in der Form unterscheiden
    # (8.3-Kurzname auf dem CI-Runner), und ein Substring auf die falsche Länge zerlegt
    # den Pfad dann still falsch.
    $wurzel = New-Object System.IO.DirectoryInfo ($Root.TrimEnd('\'))
    $praefix = $wurzel.FullName.TrimEnd('\') + '\'
    $dateien = @($wurzel.GetFiles('*.ps1', [System.IO.SearchOption]::AllDirectories) |
                 Where-Object { $_.FullName -notmatch '\\lib\\Posh-ACME\\|\\\.git\\' })
    $baeume = @{}
    foreach ($f in $dateien) {
        if (-not $f.FullName.StartsWith($praefix, [System.StringComparison]::OrdinalIgnoreCase)) {
            throw "Pfad '$($f.FullName)' liegt nicht unter '$praefix' - relative Pfade wären falsch."
        }
        $rel = $f.FullName.Substring($praefix.Length)
        if ($rel -eq 'build\Test-CertBypass.ps1') { continue }
        $err = $null
        $baeume[$rel] = [System.Management.Automation.Language.Parser]::ParseFile($f.FullName, [ref]$null, [ref]$err)
    }

    # Funktionsaufrufe je Werkzeug, damit Regel 1 und 3 durch Funktionen hindurch sehen.
    $aufrufeJeWerkzeug = @{}
    foreach ($rel in $baeume.Keys) {
        $wz = ($rel -split '\\')[0]
        if (-not $aufrufeJeWerkzeug.ContainsKey($wz)) { $aufrufeJeWerkzeug[$wz] = @{} }
        # Testskripte rufen die Funktionen absichtlich ohne Schalter auf; sie gehören nicht
        # zu den Aufrufstellen des Werkzeugs. Ihre eigenen Zuweisungen werden weiter geprüft.
        if ($rel -match '^[^\\]+\\tests\\') { continue }
        foreach ($c in $baeume[$rel].FindAll({ param($a) $a -is [System.Management.Automation.Language.CommandAst] }, $true)) {
            $n = $c.GetCommandName()
            if (-not $n) { continue }
            if (-not $aufrufeJeWerkzeug[$wz].ContainsKey($n)) { $aufrufeJeWerkzeug[$wz][$n] = New-Object System.Collections.Generic.List[object] }
            $aufrufeJeWerkzeug[$wz][$n].Add($c)
        }
    }

    $gesetzt = @{}; $zurueck = @{}
    function Add-Fund($rel, $ast, $grund) {
        $funde.Add([pscustomobject]@{ Datei = $rel; Zeile = $ast.Extent.StartLineNumber; Grund = $grund })
    }

    foreach ($rel in $baeume.Keys) {
        $wz = ($rel -split '\\')[0]
        $aufrufe = $aufrufeJeWerkzeug[$wz]
        $baum = $baeume[$rel]

        foreach ($s in $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.StringConstantExpressionAst] -or
                                                 $a -is [System.Management.Automation.Language.ExpandableStringExpressionAst] }, $true)) {
            if ($s.Value -match 'ICertificatePolicy|ServicePointManager\s*\.\s*ServerCertificateValidationCallback') {
                Add-Fund $rel $s 'C#-Quelltext schaltet die Zertifikatsprüfung ab'
            }
        }
        foreach ($m in $baum.FindAll({ param($a) $a -is [System.Management.Automation.Language.InvokeMemberExpressionAst] }, $true)) {
            if ($m.Member.Extent.Text -eq 'CompileAssemblyFromSource') { Add-Fund $rel $m 'CompileAssemblyFromSource' }
        }

        $zuweisungen = $baum.FindAll({ param($a)
            $a -is [System.Management.Automation.Language.AssignmentStatementAst] -and
            $a.Left -is [System.Management.Automation.Language.MemberExpressionAst] -and
            $a.Left.Static -and
            $a.Left.Expression -is [System.Management.Automation.Language.TypeExpressionAst] -and
            $a.Left.Expression.TypeName.FullName -match '(^|\.)ServicePointManager$' -and
            $a.Left.Member.Extent.Text -match '^(ServerCertificateValidationCallback|CertificatePolicy)$'
        }, $true)

        foreach ($z in $zuweisungen) {
            if ($z.Left.Member.Extent.Text -eq 'CertificatePolicy') { Add-Fund $rel $z '::CertificatePolicy ist immer verboten'; continue }
            if ($z.Operator -ne [System.Management.Automation.Language.TokenKind]::Equals) { Add-Fund $rel $z '+= / -= auf den Rückruf ist nicht prüfbar'; continue }

            $rechts = $z.Right
            if ($rechts -is [System.Management.Automation.Language.CommandExpressionAst]) { $rechts = $rechts.Expression }
            if ($rechts -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and
                $rechts.Member.Extent.Text -eq 'GetNewClosure') { $rechts = $rechts.Expression }

            if ($rechts -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) {
                $glieder = @($rechts.FindAll({ param($a) $a -is [System.Management.Automation.Language.MemberExpressionAst] }, $true) |
                             ForEach-Object { $_.Member.Extent.Text })
                if (-not (($glieder -contains 'RequestUri') -and ($glieder -contains 'Host'))) {
                    Add-Fund $rel $z 'Rückruf vergleicht nicht den Host der Anfrage (RequestUri.Host)'
                }
                if (-not (Test-Umgebung -Start $z -Passt $imSchalterIf -Aufrufe $aufrufe)) {
                    Add-Fund $rel $z 'Rückruf nicht ausschließlich unter if ($SkipCertificateCheck) gesetzt'
                }
                $gesetzt[$wz] = $rel
            }
            elseif ($rechts -is [System.Management.Automation.Language.VariableExpressionAst]) {
                if (Test-Umgebung -Start $z -Passt $imFinally -Aufrufe $aufrufe) { $zurueck[$wz] = $true }
                else { Add-Fund $rel $z 'Zurücksetzen steht nicht in einem finally' }
            }
            else {
                Add-Fund $rel $z 'Rückruf weder Skriptblock mit Hostvergleich noch Zurücksetzen auf eine Variable'
            }
        }
    }

    foreach ($wz in $gesetzt.Keys) {
        if (-not $zurueck.ContainsKey($wz)) {
            $funde.Add([pscustomobject]@{ Datei = $gesetzt[$wz]; Zeile = 0; Grund = 'Werkzeug setzt den Rückruf, aber nirgends im finally zurück' })
        }
    }
    return ,$funde
}

# --------------------------------------------------------------------------- Selbsttest
$gutRueckruf = '{ param($s, $c, $ch, $e) if ($e -eq ''None'') { return $true }; ($s -as [Net.HttpWebRequest]).RequestUri.Host -eq ''ex.example'' }'
$proben = [ordered]@{
    'gut_direkt' = @{ Soll = 0; Code = @"
`$vorher = [System.Net.ServicePointManager]::ServerCertificateValidationCallback
try {
    if (`$SkipCertificateCheck) { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf }
} finally { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = `$vorher }
"@ }
    'gut_funktion' = @{ Soll = 0; Code = @"
function Enable-X { [Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf.GetNewClosure() }
function Restore-X { [Net.ServicePointManager]::ServerCertificateValidationCallback = `$script:v }
try { if (`$SkipCertificateCheck) { Enable-X } } finally { Restore-X }
"@ }
    'schlecht_true' = @{ Soll = 1; Code = @'
try { if ($SkipCertificateCheck) { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = { $true } } }
finally { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $v }
'@ }
    'schlecht_ohneIf' = @{ Soll = 1; Code = @"
try { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf }
finally { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = `$v }
"@ }
    'schlecht_ifFalsch' = @{ Soll = 1; Code = @"
try { if (-not `$SkipCertificateCheck) { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf } }
finally { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = `$v }
"@ }
    'schlecht_elseZweig' = @{ Soll = 1; Code = @"
try { if (`$SkipCertificateCheck) { } else { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf } }
finally { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = `$v }
"@ }
    'schlecht_einAufrufOhneIf' = @{ Soll = 1; Code = @"
function Enable-X { [Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf }
try { if (`$SkipCertificateCheck) { Enable-X }; Enable-X } finally { [Net.ServicePointManager]::ServerCertificateValidationCallback = `$v }
"@ }
    'schlecht_ohneZuruecksetzen' = @{ Soll = 1; Code = @"
if (`$SkipCertificateCheck) { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf }
"@ }
    'schlecht_zuruecksetzenOhneFinally' = @{ Soll = 2; Code = @"
if (`$SkipCertificateCheck) { [System.Net.ServicePointManager]::ServerCertificateValidationCallback = $gutRueckruf }
[System.Net.ServicePointManager]::ServerCertificateValidationCallback = `$v
"@ }
    'schlecht_trustAll' = @{ Soll = 2; Code = @'
Add-Type 'public class T : System.Net.ICertificatePolicy { public bool CheckValidationResult(System.Net.ServicePoint a, System.Security.Cryptography.X509Certificates.X509Certificate b, System.Net.WebRequest c, int d) { return true; } }'
[System.Net.ServicePointManager]::CertificatePolicy = New-Object T
'@ }
    'schlecht_compile' = @{ Soll = 1; Code = @'
$p = New-Object Microsoft.CSharp.CSharpCodeProvider
$r = $p.CompileAssemblyFromSource($params, $quelle)
'@ }
    'schlecht_plusGleich' = @{ Soll = 1; Code = @'
[System.Net.ServicePointManager]::ServerCertificateValidationCallback += $cb
'@ }
}

$fail = 0
$probeRoot = Join-Path $env:TEMP ('certbypass-' + [guid]::NewGuid().ToString('N'))
try {
    foreach ($name in $proben.Keys) {
        $d = Join-Path $probeRoot $name
        New-Item -ItemType Directory -Path $d -Force | Out-Null
        [IO.File]::WriteAllText((Join-Path $d 'probe.ps1'), $proben[$name].Code, (New-Object Text.UTF8Encoding $true))
    }
    $probeFunde = Get-CertFunde -Root $probeRoot
    $failVorher = $fail
    foreach ($name in $proben.Keys) {
        $ist = @($probeFunde | Where-Object { $_.Datei -like "$name\*" }).Count
        $soll = $proben[$name].Soll
        if ($ist -eq $soll) { Write-Output ("  OK   Selbsttest {0}: {1} Funde" -f $name, $ist) }
        else {
            $fail++
            Write-Output ("  FEHL Selbsttest {0}: {1} Funde, erwartet {2}" -f $name, $ist, $soll)
            $probeFunde | Where-Object { $_.Datei -like "$name\*" } | ForEach-Object { Write-Output ("         Zeile {0}: {1}" -f $_.Zeile, $_.Grund) }
        }
    }
    if ($fail -gt $failVorher) {
        # Ohne diese Zeilen wäre ein Pfadproblem (Funde unter falschem Namen) nicht auffindbar.
        Write-Output ("  Probe-Wurzel: {0}" -f $probeRoot)
        $probeFunde | Select-Object -ExpandProperty Datei -Unique | ForEach-Object { Write-Output ("  Fund unter: {0}" -f $_) }
    }
}
finally { Remove-Item $probeRoot -Recurse -Force -ErrorAction SilentlyContinue }

# --------------------------------------------------------------------------- Repo
$funde = Get-CertFunde -Root $Repo
$mitFund = @{}
foreach ($f in $funde) {
    $mitFund[$f.Datei] = $true
    if ($Bekannt.ContainsKey($f.Datei)) { continue }
    $fail++
    Write-Output ("  FEHL {0} Zeile {1}: {2}" -f $f.Datei, $f.Zeile, $f.Grund)
}
foreach ($k in $Bekannt.Keys) {
    if ($mitFund.ContainsKey($k)) { Write-Output ("  bekannt {0} ({1})" -f $k, $Bekannt[$k]) }
    else {
        $fail++
        Write-Output ("  FEHL {0} steht in `$Bekannt, ist aber erledigt - Eintrag entfernen" -f $k)
    }
}

$anzahl = @(Get-ChildItem $Repo -Filter *.ps1 -Recurse -File | Where-Object { $_.FullName -notmatch '\\lib\\Posh-ACME\\|\\\.git\\' }).Count
Write-Output ("  {0} Skripte geprüft, {1} Funde" -f $anzahl, $fail)
if ($fail -gt 0) { exit 1 }
