# Statische Pruefung: Das Hauptskript darf nichts verwenden, was es erst ab PowerShell 5.0 gibt.
# Windows Server 2012 R2 liefert PowerShell 4.0 mit; dort fehlt unter anderem die statische
# Methode ::new() fuer Typen. Eine PowerShell-4.0-Engine steht in der Suite nicht zur Verfuegung,
# deshalb wird der Syntaxbaum nach den bekannten 5.0-Neuerungen durchsucht.
# Gegenprobe: Find-Ps5Only muss in absichtlich verdorbenem Text jede Gruppe finden.
$ErrorActionPreference = 'Stop'
$root   = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
$script = Join-Path (Split-Path $root -Parent) 'Exchange Log Analyzer.ps1'

$ast5Cmdlets = 'New-Guid', 'Get-Clipboard', 'Set-Clipboard', 'Expand-Archive', 'Compress-Archive',
               'Get-ItemPropertyValue', 'Write-Information', 'ConvertFrom-String', 'Format-Hex',
               'Install-Package', 'Find-Module', 'Install-Module'

function Find-Ps5Only([string]$Text) {
    $tokens = $null; $errors = $null
    $ast = [System.Management.Automation.Language.Parser]::ParseInput($Text, [ref]$tokens, [ref]$errors)
    $funde = New-Object 'System.Collections.Generic.List[string]'
    $req = $ast.ScriptRequirements
    if ($req -and $req.RequiredPSVersion -and $req.RequiredPSVersion -gt [version]'4.0') {
        $funde.Add("#Requires -Version $($req.RequiredPSVersion)")
    }
    $alle = $ast.FindAll({ $true }, $true)
    foreach ($n in $alle) {
        if ($n -is [System.Management.Automation.Language.InvokeMemberExpressionAst] -and $n.Static -and
            $n.Member.Value -eq 'new') { $funde.Add("::new() in Zeile $($n.Extent.StartLineNumber)") }
        if ($n -is [System.Management.Automation.Language.TypeDefinitionAst]) {
            $funde.Add("class/enum in Zeile $($n.Extent.StartLineNumber)")
        }
        if ($n -is [System.Management.Automation.Language.UsingStatementAst]) {
            $funde.Add("using-Anweisung in Zeile $($n.Extent.StartLineNumber)")
        }
        if ($n -is [System.Management.Automation.Language.CommandAst]) {
            $name = $n.GetCommandName()
            if ($name -and ($ast5Cmdlets -contains $name)) { $funde.Add("$name in Zeile $($n.Extent.StartLineNumber)") }
        }
    }
    return @($funde)
}

$global:fail = 0
function Test-Wert([string]$Name, $Erwartet, $Erhalten) {
    $ok = "$Erwartet" -eq "$Erhalten"
    if (-not $ok) { $global:fail++ }
    Write-Output ('[{0}] {1,-52} erwartet {2}  erhalten {3}' -f $(if ($ok) { 'OK  ' } else { 'FAIL' }), $Name, $Erwartet, $Erhalten)
}

# Das echte Skript
$funde = Find-Ps5Only ([IO.File]::ReadAllText($script))
Test-Wert 'Hauptskript ohne 5.0-Konstrukte' 0 $funde.Count
foreach ($f in $funde) { Write-Output "       Fund: $f" }

# Rueckbau: jede Gruppe muss erkannt werden, sonst taugt die Pruefung nichts
Test-Wert 'RUECKBAU ::new() wird gefunden'         1 @(Find-Ps5Only '$l = [System.Collections.Generic.List[string]]::new()').Count
Test-Wert 'RUECKBAU #Requires 5.1 wird gefunden'   1 @(Find-Ps5Only "#Requires -Version 5.1`n`$a = 1").Count
Test-Wert 'RUECKBAU class wird gefunden'           1 @(Find-Ps5Only 'class A { }').Count
Test-Wert 'RUECKBAU enum wird gefunden'            1 @(Find-Ps5Only 'enum E { A }').Count
Test-Wert 'RUECKBAU using namespace wird gefunden' 1 @(Find-Ps5Only 'using namespace System.IO').Count
Test-Wert 'RUECKBAU 5.0-Cmdlet wird gefunden'      1 @(Find-Ps5Only '$g = New-Guid').Count
Test-Wert 'Gegenprobe: New-Object ist erlaubt'     0 @(Find-Ps5Only "#Requires -Version 4.0`n`$l = New-Object 'System.Collections.Generic.List[string]'").Count

if ($global:fail -gt 0) { Write-Output "FEHLGESCHLAGEN: $($global:fail)"; exit 1 }
Write-Output 'ERGEBNIS: alle Pruefungen bestanden'
