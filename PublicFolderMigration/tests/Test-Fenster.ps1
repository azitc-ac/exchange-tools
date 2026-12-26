<#
.SYNOPSIS
    Bedient das Fenster der Ordnermigration mit nachgebildetem Exchange und nachgebildetem Migrationsskript.

.DESCRIPTION
    Eine Kopie des Fensterskripts läuft ohne Prolog-Prüfung; statt auf einen Bediener zu warten, klickt der Test.
    Exchange-Cmdlets und EWS sind Attrappen. Migrate-PublicFolders.ps1 ist ein Platzhalter mit den echten
    Parametern, der als eigener Prozess läuft und seine Aufrufe mitschreibt. Geprüft wird:
      - ohne Ja im Plan startet nichts; beim Umschalten erst nach dem Eintippen des Postfachnamens,
      - Enter und Esc im Plan bedeuten Abbrechen,
      - Vorschau übergibt immer -WhatIf, ebenso "Preview only" im Plan,
      - gestartet wird genau der angezeigte Befehl, je Quellordner ein Lauf, auch mit Sonderzeichen im Namen,
      - ein gescheiterter Lauf erscheint nicht als Erfolg,
      - Abbrechen: der Kopierlauf bekommt den Stoppwunsch und wird nicht hart beendet, Folgeläufe entfallen,
      - das Fenster bleibt während eines Laufs bedienbar und schließt sich nicht darunter,
      - Unterordner eines gewählten Ordners sind nicht doppelt wählbar,
      - ein nicht vertrautes Zertifikat wird erst nach Ja angenommen.

.PARAMETER Quelle
    Anderer Ordner mit den Skripten, für die Gegenprobe.

.PARAMETER Bild
    Ordner, in den der Test Bilder des Fensters mit den Beispieldaten schreibt.
#>
[CmdletBinding()]
param([string]$Quelle, [string]$Bild)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Quelle) { $Quelle = Split-Path $hier -Parent }

$global:PgPass = 0; $global:PgFail = 0; $global:PgBild = $Bild
function global:Check([string]$Name, $Ok) {
    if ($Ok) { $global:PgPass++; [Console]::WriteLine("  OK   $Name") } else { $global:PgFail++; [Console]::WriteLine("  FEHL $Name") }
}

$ziel = Join-Path ([IO.Path]::GetTempPath()) ("pfmig fenster ' {0}" -f [guid]::NewGuid())
$null = New-Item -ItemType Directory $ziel
$utf8 = New-Object Text.UTF8Encoding $true

# Fensterskript: Prüfung der Exchange-Shell entfällt, der Test übernimmt statt ShowDialog
$text = [IO.File]::ReadAllText((Join-Path $Quelle 'Start-PublicFolderMigration.ps1'))
# Die Sprache sonst automatisch nach der Windows-Anzeigesprache; für den Test fest aus
# PFMIG_TESTLANG (Vorgabe en), damit die englischen Erwartungen unabhängig vom Rechner gelten.
$autoSprache = '$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq ''de'') { ''de'' } else { ''en'' })'
$testSprache = '$script:ToolLanguage = $(if ($env:PFMIG_TESTLANG) { $env:PFMIG_TESTLANG } else { ''en'' })'
$kopie = ($text -replace '(?m)^Initialize-OnPremPrerequisite(?=\r?$)', '').Replace('[void]$form.ShowDialog()', '. $global:PgTreiber').Replace($autoSprache, $testSprache)
if ($kopie -eq $text) { throw 'Fensterskript hat nicht den erwarteten Aufbau.' }
$global:PgLangErsetzt = $kopie.Contains($testSprache)
[IO.File]::WriteAllText((Join-Path $ziel 'Start-PublicFolderMigration.ps1'), $kopie, $utf8)

# Funktionen echt, dahinter Attrappen für alles, was Exchange oder EWS braucht. Sie laufen in der
# Hintergrundsitzung des Fensters; der Zustand steht in einer gemeinsamen Tabelle.
$global:PgWelt = [hashtable]::Synchronized(@{ Zertifikat = $false; Mailboxen = @('PF_Vertrieb') })
[AppDomain]::CurrentDomain.SetData('PgWelt', $global:PgWelt)
[IO.File]::WriteAllText((Join-Path $ziel 'PFmig-Functions.ps1'), [IO.File]::ReadAllText((Join-Path $Quelle 'PFmig-Functions.ps1')) + @'

function Get-Welt { [AppDomain]::CurrentDomain.GetData('PgWelt') }
function Set-ADServerSettings { }
function Get-PublicFolder {
    param($Identity, [switch]$Recurse, $ResultSize)
    foreach ($p in '\Vertrieb', '\Vertrieb\Angebote', '\Vertrieb\Angebote\2024', "\Pers'onal", '\Kaputt', '\Projekte', '\Projekte\Nord') {
        if ($Identity -and $p -ne $Identity -and -not $p.StartsWith("$Identity\")) { continue }
        $i = $p.LastIndexOf('\'); [pscustomobject]@{ Name = $p.Substring($i + 1); ParentPath = $(if ($i) { $p.Substring(0, $i) } else { '\' }); MailEnabled = $p -in '\Vertrieb', '\Vertrieb\Angebote' }
    }
}
function Get-OrganizationalUnit { 'OU=Shared,DC=contoso,DC=com', 'OU=Users,DC=contoso,DC=com' | ForEach-Object { [pscustomobject]@{ DistinguishedName = $_ } } }
function Get-Mailbox { param($Identity) if ("$Identity" -like 'PF_*') { if ((Get-Welt).Mailboxen -contains $Identity) { [pscustomobject]@{ MaxSendSize = 'Unlimited'; MaxReceiveSize = '36 MB (37,748,736 bytes)' } } } else { [pscustomobject]@{ PrimarySmtpAddress = 'admin@contoso.com' } } }
function Load-EWSManagedAPI { }
function Find-EwsUrl { param($MailboxSmtp, $Url, [switch]$SkipCertificateCheck)
    if ((Get-Welt).Zertifikat -and -not $SkipCertificateCheck) { throw (New-Object System.Net.WebException('certificate not trusted', $null, [System.Net.WebExceptionStatus]::TrustFailure, $null)) }
    if ($Url) { $Url } else { 'https://ex01.contoso.com/EWS/Exchange.asmx' } }
function Connect-Exchange { [pscustomobject]@{ HttpHeaders = @{} } }
function Resolve-AutodiscoverUrl { }
function Get-FolderItemSummary { param($Service, $FolderPath, $AdminMailboxSmtp, $AutodiscoverUrl, $MaxItemSize, $MailboxLimit)
    [pscustomobject]@{ Items = 1240; Bytes = [long]1.3GB; Largest = [long]61MB; Over = 2; OverMailbox = $(if ($MailboxLimit) { 5 } else { 0 }) } }
'@, $utf8)

# Platzhalter mit dem echten Parameterblock: ein falscher Parametername fällt auf
$echt = Join-Path $Quelle 'Migrate-PublicFolders.ps1'
$block = [Management.Automation.Language.Parser]::ParseFile($echt, [ref]$null, [ref]$null).ParamBlock
[IO.File]::WriteAllText((Join-Path $ziel 'Migrate-PublicFolders.ps1'), "[CmdletBinding(SupportsShouldProcess = `$true)]`r`n$($block.Extent.Text)`r`n" + @'
$gebunden = [ordered]@{}; foreach ($k in $PSBoundParameters.Keys | Sort-Object) { $gebunden[$k] = "$($PSBoundParameters[$k])" }
[IO.File]::AppendAllText((Join-Path $PSScriptRoot 'aufrufe.txt'), ((ConvertTo-Json $gebunden -Compress) + "`n"))
Write-Host "`nPublic Folder Migration"
Write-Host "Source : $PublicFolderPath ✓ äöü"
if ($PublicFolderPath -eq '\Kaputt') { throw 'Zugriff verweigert' }
if (Test-Path (Join-Path $PSScriptRoot 'langsam')) {
    for ($i = 1; $i -le 300; $i++) {
        Write-Host "Element $i"
        if (Test-Path -LiteralPath $env:PFMIG_STOP_FILE) { Write-Host 'geordnet beendet'; [pscustomobject]@{ Status = 'Stopped'; ItemsCopied = $i }; return }
        Start-Sleep -Milliseconds 100
    }
}
if ($WhatIfPreference) { [pscustomobject]@{ Status = 'OK'; ItemsToCopy = 7 } }
else { [pscustomobject]@{ Status = 'OK'; ItemsCopied = 5; ItemsSkipped = 1; ItemsFailed = 0; ItemsOversized = 2 } }
'@, $utf8)
$global:PgAufrufe = Join-Path $ziel 'aufrufe.txt'

$global:PgTreiber = {
    # Läuft im Fensterskript an der Stelle von ShowDialog; Rückfragen beantwortet der Test
    $global:PgFragen = @(); $global:PgMeldungen = @(); $global:PgPlan = $null; $global:PgJa = $false; $global:PgAntwort = 'Cancel'
    function Show-Question([string]$Text) { $global:PgFragen += $Text; $global:PgJa }
    function Show-Message([string]$Text, [string]$Icon) { $global:PgMeldungen += $Text }
    function Show-Plan([string]$Text, [string]$StartText, [string]$TypeName) { $global:PgPlan = @{ Text = $Text; Start = $StartText; Tippen = $TypeName }; $global:PgAntwort }
    function Warte([scriptblock]$Bis, [int]$Sekunden = 25) {
        $uhr = [Diagnostics.Stopwatch]::StartNew()
        while (-not (& $Bis)) { [System.Windows.Forms.Application]::DoEvents(); [Threading.Thread]::Sleep(15); if ($uhr.Elapsed.TotalSeconds -gt $Sekunden) { return $false } }
        return $true
    }
    function Ruhe { Warte { -not $script:work -and -not $script:run } }
    function Haken([string]$Pfad, [bool]$An = $true) { $tree.Nodes.Find($Pfad, $true)[0].Checked = $An }
    function Aufrufe { @(if (Test-Path -LiteralPath $global:PgAufrufe) { Get-Content -LiteralPath $global:PgAufrufe -Encoding UTF8 | ForEach-Object { ConvertFrom-Json $_ } }) }
    function Leeren { Remove-Item -LiteralPath $global:PgAufrufe -ErrorAction SilentlyContinue; $global:PgPlan = $null; $global:PgMeldungen = @(); $global:PgFragen = @() }
    function Klick($Antwort = 'Cancel') { $global:PgAntwort = $Antwort; $startButton.PerformClick(); Ruhe | Out-Null }
    function Foto([string]$Name, $Fenster = $form) {
        if (-not $global:PgBild) { return }
        [System.Windows.Forms.Application]::DoEvents()
        $bmp = New-Object System.Drawing.Bitmap $Fenster.Width, $Fenster.Height
        $Fenster.DrawToBitmap($bmp, (New-Object System.Drawing.Rectangle 0, 0, $Fenster.Width, $Fenster.Height)); $bmp.Save((Join-Path $global:PgBild "$Name.png")); $bmp.Dispose()
    }
    $form.Show()
    $null = Warte { $tree.Nodes.Count -and -not $script:work }
    Check "Ordnerbaum und OUs geladen ($($statusLabel.Text))" ($tree.GetNodeCount($true) -eq 7 -and $ouBox.Items.Count -eq 2)
    Check 'Vorgabe ist die Vorschau' ((Get-Task) -eq 'Preview' -and $startButton.Text -eq 'Run preview')
    Check 'Sprachzeile des Fensters auf eine feste Vorgabe umgestellt' $global:PgLangErsetzt

    # Auswahl
    Klick; Check 'ohne Ordner: Hinweis, kein Lauf' ($global:PgMeldungen -match 'at least one' -and -not (Aufrufe))
    Haken '\Vertrieb\Angebote'; Haken '\Vertrieb'
    Check 'übergeordneter Ordner ersetzt den Unterordner' ($grid.Rows.Count -eq 1 -and $grid.Rows[0].Cells['source'].Value -eq '\Vertrieb')
    Haken '\Vertrieb\Angebote'
    Check 'Unterordner eines gewählten Ordners ist nicht wählbar' ($grid.Rows.Count -eq 1 -and $statusLabel.Text -match 'included')
    Haken "\Pers'onal"; ($grid.Rows | Where-Object { $_.Cells['source'].Value -eq "\Pers'onal" }).Cells['mailbox'].Value = "PF_Pers'onal"; Haken '\Projekte'
    Check 'geänderter Postfachname bleibt beim Nachwählen' (@($grid.Rows | ForEach-Object { $_.Cells['mailbox'].Value }) -contains "PF_Pers'onal" -and $grid.Rows.Count -eq 3)
    Check 'Vorgabe der Größengrenze ist die von Migrate-PublicFolders.ps1' ((Get-Command $script:migrationScript).ScriptBlock.Ast.ParamBlock.Extent.Text -match "MaxItemSize = $($script:defaultMB)MB")
    Haken '\Projekte' $false

    # Vorschau
    Leeren; Klick; $a = @(Aufrufe)
    Check "Vorschau: je Ordner ein Lauf, beide mit -WhatIf, ohne Plan ($($statusLabel.Text))" ($a.Count -eq 2 -and @($a | Where-Object { $_.WhatIf -eq 'True' }).Count -eq 2 -and -not $global:PgPlan -and $statusLabel.Text -match 'nothing was changed: 14 items to copy')
    Check 'Name mit Hochkomma kommt unverändert an' (@($a.PublicFolderPath) -contains "\Pers'onal" -and @($a.TargetMailboxName) -contains "PF_Pers'onal")
    Check 'Protokoll läuft mit, Umlaute und Haken lesbar, Ergebniszeile verborgen' ([regex]::Matches($logBox.Text, '✓ äöü').Count -eq 2 -and -not $logBox.Text.Contains('PFMIG-RESULT'))

    # Kopieren
    $taskButtons[1].Checked = $true
    Leeren; Klick; Check 'neues Postfach ohne OU: Hinweis, kein Plan' ($global:PgMeldungen -match 'Select the OU' -and -not $global:PgPlan -and -not (Aufrufe))
    $ouBox.Text = 'OU=Shared,DC=contoso,DC=com'; $sizeBox.Value = 60; $rightsBox.SelectedIndex = 1
    Leeren; Klick 'Cancel'
    Check 'Plan abgebrochen: kein Lauf' ($global:PgPlan -and -not (Aufrufe) -and $statusLabel.Text -match 'nothing was changed')
    Check 'Plan nennt größtes Element, Anzahl über der Grenze und Postfachgrenze' ($global:PgPlan.Text -match 'Largest item : 61\.0 MB' -and $global:PgPlan.Text -match '6 item\(s\) over 60\.0 MB' -and $global:PgPlan.Text -match 'Mailbox limit: 36\.0 MB .* 15 item')
    Check 'Plan nennt neues Postfach und weiter mailaktivierte Ordner' ($global:PgPlan.Text -match "\\Pers'onal  ->  PF_Pers'onal  \(new shared mailbox\)" -and $global:PgPlan.Text -match 'not changed, 2 mail-enabled')
    Foto '01-kopieren'
    Leeren; Klick 'Retry'; $a = @(Aufrufe)
    Check '"Preview only" im Plan übergibt -WhatIf' ($a.Count -eq 2 -and @($a | Where-Object { $_.WhatIf -ne 'True' }).Count -eq 0)
    $angezeigt = $commandBox.Text
    Leeren; Klick 'Yes'; $a = @(Aufrufe)
    Check "Kopieren nach Ja mit allen Angaben ($($statusLabel.Text))" ($a.Count -eq 2 -and -not $a[0].WhatIf -and $a[0].OUforMBX -eq 'OU=Shared,DC=contoso,DC=com' -and $a[0].MaxItemSize -eq "$(60MB)" -and $a[0].PermissionMode -eq 'FolderACL' -and $a[0].Url -eq 'https://ex01.contoso.com/EWS/Exchange.asmx' -and -not $a[0].CutoverMailflow)
    Check 'angezeigter Befehl ist der ausgeführte' (@($angezeigt -split "`r`n" | Where-Object { $logBox.Text.Contains("> $_") }).Count -eq 2)
    Check 'Zusammenfassung zählt über alle Läufe' ($statusLabel.Text -match '^10 items copied, 2 copied earlier, 0 failed, 4 over')
    Foto '02-fertig'

    # Fehler
    Haken "\Pers'onal" $false; Haken '\Vertrieb' $false; Haken '\Kaputt'; Haken '\Projekte'
    Leeren; Klick 'Yes'
    Check "gescheiterter Lauf steht als gescheitert da, der nächste läuft trotzdem ($($statusLabel.Text))" (@(Aufrufe).Count -eq 2 -and $statusLabel.Text -match 'Not finished: \\Kaputt failed' -and $statusLabel.ForeColor.Name -eq 'Firebrick' -and $logBox.Text.Contains('Zugriff verweigert'))

    # Abbrechen
    $null = New-Item -ItemType File (Join-Path $script:root 'langsam')
    Haken '\Kaputt' $false; Haken '\Vertrieb'
    Leeren; $global:PgAntwort = 'Yes'; $startButton.PerformClick()
    $null = Warte { $logBox.Text -match 'Element 3' }
    Check 'Fenster bleibt während des Laufs bedienbar, Einstellungen sind gesperrt' ($stopButton.Enabled -and -not $startButton.Enabled -and -not $split.Enabled)
    Foto '03-lauf'
    $form.Close(); [System.Windows.Forms.Application]::DoEvents()
    Check 'Schließen während eines Laufs wird abgelehnt' ($form.Visible -and $global:PgMeldungen -match 'still active')
    $stopButton.PerformClick(); $null = Ruhe
    Check "Stopp: geordnet beendet, zweiter Lauf entfällt ($($statusLabel.Text))" ($logBox.Text.Contains('geordnet beendet') -and @(Aufrufe).Count -eq 1 -and $statusLabel.Text -match 'stopped')
    Remove-Item -LiteralPath (Join-Path $script:root 'langsam')

    # Umschalten
    $taskButtons[2].Checked = $true; $global:PgAntwort = 'Yes'
    Leeren; Klick 'Yes'; Check 'Umschalten nur für einen Ordner' ($global:PgMeldungen -match 'only one source' -and -not (Aufrufe))
    Haken '\Vertrieb' $false
    Leeren; Klick 'Yes'; Check 'Umschalten ohne Postfach: Hinweis, kein Lauf' ($global:PgMeldungen -match 'does not exist yet' -and -not (Aufrufe))
    Haken '\Projekte' $false; Haken '\Vertrieb'
    Leeren; Klick 'Cancel'
    Check 'Umschalten: Plan nennt die Ordner und verlangt den Postfachnamen' ($global:PgPlan.Tippen -eq 'PF_Vertrieb' -and $global:PgPlan.Text -match '2 mail-enabled folder\(s\) are disabled' -and $global:PgPlan.Text -match '\\Vertrieb\\Angebote' -and -not (Aufrufe))
    $planText = $global:PgPlan.Text
    Leeren; Klick 'Yes'; $a = @(Aufrufe)
    Check 'Umschalten nach Bestätigung' ($a.Count -eq 1 -and $a[0].CutoverMailflow -eq 'True' -and -not $a[0].WhatIf)

    # Der echte Plandialog
    $d = New-PlanDialog -Text $planText -StartText 'Switch mail flow' -TypeName 'PF_Vertrieb'
    $d.Show($form); [System.Windows.Forms.Application]::DoEvents()
    $s = $d.Controls['start']; $t = $d.Controls['typed']
    $vorher = $s.Enabled; $t.Text = 'PF_Vertrie'; $halb = $s.Enabled; $t.Text = 'PF_Vertrieb'
    Check 'Start erst nach vollständigem Postfachnamen' (-not $vorher -and -not $halb -and $s.Enabled)
    Check 'Enter und Esc brechen ab, der Fokus liegt auf Cancel' ($d.AcceptButton.Name -eq 'cancel' -and $d.CancelButton.Name -eq 'cancel' -and $d.ActiveControl.Name -eq 'cancel')
    $t.Text = 'PF_Vert'; Foto '04-plan-umschalten' $d
    $d.Close(); $d.Dispose()

    # Rückgängig
    $taskButtons[3].Checked = $true
    $csv = Join-Path $script:root 'PFMig_20260101_120000_addresses.csv'
    Leeren; $undoFile.Text = $csv; Klick 'Yes'; Check 'Rückgängig ohne Datei: Hinweis' ($global:PgMeldungen -match 'address file' -and -not (Aufrufe))
    [pscustomobject]@{ FolderPath = '\Vertrieb'; Address = 'SMTP:vertrieb@contoso.com'; Mailbox = 'x' } | Export-Csv -LiteralPath $csv -NoTypeInformation
    Update-Window; Foto '05-rueckgaengig'
    Leeren; Klick 'Cancel'; Check 'Rückgängig: Plan nennt die Adressen, Abbruch startet nichts' ($global:PgPlan.Text -match 'vertrieb@contoso\.com' -and -not (Aufrufe))
    Leeren; Klick 'Yes'; $a = @(Aufrufe)
    Check 'Rückgängig nach Ja übergibt nur die Datei' ($a.Count -eq 1 -and $a[0].RollbackCutover -eq $csv -and -not $a[0].PublicFolderPath)

    # EWS und Zertifikat
    $taskButtons[1].Checked = $true; $global:PgWelt.Zertifikat = $true
    Leeren; $checkButton.PerformClick(); $null = Ruhe
    Check 'Zertifikat nicht vertraut, Nein: bleibt ausgeschaltet' ($global:PgFragen -match 'not trusted' -and -not $skipCheck.Checked)
    $global:PgJa = $true; $checkButton.PerformClick(); $null = Ruhe
    Check 'Zertifikat nicht vertraut, Ja: Haken gesetzt und im Befehl' ($skipCheck.Checked -and $commandBox.Text -match '-SkipCertificateCheck')
    $checkButton.PerformClick(); $null = Ruhe
    Check 'EWS-Prüfung nennt die Adresse' ($ewsResult.Text -match 'answers: https://ex01')
    $form.Close()
}
$ort = Get-Location
# Eine andere Codepage als UTF-8, damit die Umstellung durch die Läufe auffällt
$konsole = try { [Console]::OutputEncoding } catch { $null }
if ($konsole) { [Console]::OutputEncoding = [Text.Encoding]::GetEncoding(850) }
try {
    & (Join-Path $ziel 'Start-PublicFolderMigration.ps1') 6>$null
    # .NET merkt sich den alten Wert, ein neuer Prozess fragt die Konsole
    if ($konsole) { Check 'Codepage der Konsole ist nachher wie vorher' ("$(powershell.exe -NoProfile -Command '[Console]::OutputEncoding.CodePage')" -eq '850') }
}
finally {
    if ($konsole) { [Console]::OutputEncoding = $konsole }
    Set-Location $ort
    Remove-Item -LiteralPath $ziel -Recurse -Force -ErrorAction SilentlyContinue
}
Write-Output ("  {0} bestanden, {1} fehlgeschlagen" -f $global:PgPass, $global:PgFail)
if ($global:PgFail -or $global:PgPass -lt 30) { exit 1 }
