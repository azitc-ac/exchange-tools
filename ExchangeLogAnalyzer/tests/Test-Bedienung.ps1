<#
.SYNOPSIS
    Prüft die Bedienung des Log Analyzers: Verzeichnisse, Meldungen, Sortierung, Fehlerfall.

.DESCRIPTION
      - ergänzte Verzeichnisse bleiben beim Abfragewechsel erhalten,
      - ein gesperrter oder fehlender Ordner wird genannt statt "No .log files found.",
      - Zahlen stehen als Zahlen in der Tabelle,
      - nach einem Fehler lässt sich die Auswertung wieder starten.

.PARAMETER Skript
    Anderes Prüfobjekt, für die Gegenprobe mit zurückgebautem Schutz.
#>
[CmdletBinding()]
param([string]$Skript)
$ErrorActionPreference = 'Stop'
# Anzeigesprache fest auf Englisch, damit die geprueften Meldungen unabhaengig von der
# Windows-Sprache gelten (das Skript waehlt die Sprache beim Laden nach der Anzeigesprache).
[Threading.Thread]::CurrentThread.CurrentUICulture = [Globalization.CultureInfo]'en-US'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Skript) { $Skript = Join-Path (Split-Path $hier -Parent) 'Exchange Log Analyzer.ps1' }

$script:pass = 0; $script:fail = 0
function Check([string]$Name, $Ok) {
    if ($Ok) { $script:pass++; Write-Output "  OK   $Name" } else { $script:fail++; Write-Output "  FEHL $Name" }
}

$temp = Join-Path ([IO.Path]::GetTempPath()) ("ela-test-{0}" -f [guid]::NewGuid())
[void](New-Item -ItemType Directory -Path "$temp\logs" -Force)
$ohneFenster = [IO.File]::ReadAllText($Skript).Replace('[void]$form.ShowDialog()', '# im Test kein Fenster')
[IO.File]::WriteAllText("$temp\ela.ps1", $ohneFenster, (New-Object Text.UTF8Encoding $true))
. "$temp\ela.ps1"
$ErrorActionPreference = 'Continue'
function Klick { [Windows.Forms.Control].GetMethod('OnClick', [Reflection.BindingFlags]'Instance,NonPublic').Invoke($ui.BtnStart, @([EventArgs]::Empty)) }
function Waehle([string]$Name) { $ui.QueryBox.SelectedIndex = $ui.QueryBox.Items.IndexOf($Name) }

try {
    Waehle 'IIS Hits by IP'
    $ui.DirList.Items.Clear(); [void]$ui.DirList.Items.Add("$temp\logs")
    Waehle 'IIS Hits by User'
    Check 'Wechsel in derselben Familie behält die Verzeichnisse' ((@($ui.DirList.Items) -join '|') -eq "$temp\logs")
    Waehle 'Mails per Day'; Waehle 'OWA Hits per Day'
    Check 'Umweg über eine andere Familie behält sie auch' ((@($ui.DirList.Items) -join '|') -eq "$temp\logs")

    Klick
    Check 'leerer Ordner: keine Dateien' ($ui.Status.Text -eq 'No .log files found.' -and $ui.BtnStart.Enabled)
    $ui.DirList.Items.Clear(); [void]$ui.DirList.Items.Add("$temp\fehlt"); Klick
    Check 'fehlender Ordner wird genannt' ($ui.Status.Text -match 'not accessible.*fehlt')

    function Get-ChildItem { [CmdletBinding()] param([Alias('LiteralPath')]$Path, $Filter, [switch]$Recurse) if ($Path -match 'gesperrt') { Write-Error 'Zugriff verweigert' -Category PermissionDenied -TargetObject $Path } else { [pscustomobject]@{ FullName = "$Path\u_ex260901.log" } } }
    $ui.DirList.Items.Clear(); [void]$ui.DirList.Items.Add('X:\gesperrt'); Klick
    Check 'gesperrter Ordner: Hinweis auf Administratorrechte' ($ui.Status.Text -eq 'Folder not readable: X:\gesperrt. Run as administrator.')

    function Invoke-IisLogQuery { [pscustomobject]@{ User = 'a'; Hits = [long]9 }, [pscustomobject]@{ User = 'b'; Hits = [long]100 } }
    Waehle 'IIS Hits by User'; [void]$ui.DirList.Items.Add('X:\offen'); Klick
    Check 'teilweise gesperrt: Ergebnis als unvollständig gekennzeichnet' ($ui.Status.Text -match '^Done.*incomplete, 1 folder')
    $ui.Grid.Sort($ui.Grid.Columns['Hits'], [ComponentModel.ListSortDirection]::Descending)
    Check 'Sortierung nach Hits: 100 vor 9' ("$($ui.Grid.Rows[0].Cells['Hits'].Value)" -eq '100')

    function Invoke-IisLogQuery { throw 'Datei defekt' }
    Klick
    Check 'Fehler in der Auswertung: Meldung, Start wieder frei' ($ui.Status.Text -eq 'Analysis failed: Datei defekt' -and $ui.BtnStart.Enabled)
    Check 'SMTP ohne Dateien: Hinweis auf die Protokollierung' ((Get-NoFilesText @() 'Smtp') -match 'protocol logging enabled')
} catch { Check "Ablauf ohne Ausnahme: $($_.Exception.Message)" $false }
finally { Remove-Item function:Get-ChildItem -ErrorAction SilentlyContinue; $ui.Form.Dispose(); Remove-Item $temp -Recurse -Force -ErrorAction SilentlyContinue }

# Sprachwechsel: dieselbe Schluesselmeldung erscheint unter 'en' englisch, unter 'de' deutsch.
# Get-ToolText liest $script:ToolLanguage bei jedem Aufruf, deshalb genuegt das Umschalten.
$script:ToolLanguage = 'en'; $enText = Get-NoFilesText @() 'Track'
$script:ToolLanguage = 'de'; $deText = Get-NoFilesText @() 'Track'
Check "Sprachwechsel: 'No .log files found.' auf Englisch" ($enText -eq 'No .log files found.')
Check "Sprachwechsel: deutsche Fassung weicht ab und ist deutsch" ($deText -ne $enText -and $deText -match 'Keine .log-Dateien')

Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $script:pass, $script:fail)
if ($script:fail) { exit 1 }
