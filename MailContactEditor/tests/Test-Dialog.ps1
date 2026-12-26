<#
.SYNOPSIS
    Prüft im Bearbeiten-Dialog, dass keine Eingabe still verloren geht, die Vorschau mit Sicherung vor dem
    Speichern und die Nur-Lese-Ansicht synchronisierter Kontakte, dazu Titel und Knöpfe der Liste.
.DESCRIPTION
    Der Prolog mit der Anmeldung wird aus einer Kopie herausgeschnitten, Get-MailContact und
    Set-MailContact sind Funktionen dieses Skripts. Meldungsfenster werden mitgeschrieben statt gezeigt,
    die Fenster stehen außerhalb des Bildschirms.
.PARAMETER Source
    Anderes Skript prüfen (für Gegenproben mit eingebautem Fehler).
#>
param([string]$Source)
$ErrorActionPreference = 'Stop'
$hier = if ($PSScriptRoot) { $PSScriptRoot } else { Split-Path $MyInvocation.MyCommand.Path -Parent }
if (-not $Source) { $Source = Join-Path (Split-Path $hier -Parent) 'Edit-MailContactAddresses.ps1' }

$script:ok = 0; $script:fehler = 0
function Pruefe([string]$Name, [bool]$Bedingung) {
    if ($Bedingung) { $script:ok++; "[OK]   $Name" } else { $script:fehler++; "[FEHL] $Name" }
}

$text = [IO.File]::ReadAllText($Source)
$i = $text.IndexOf('# <prolog:exo '); $j = $text.IndexOf('# </prolog:exo>')
if ($i -lt 0 -or $j -lt 0) { throw 'Prolog nicht gefunden' }
$anmeldung = 'if ($global:AnmeldeFehler) { & $global:AnmeldeFehler }; $script:ExoConnection = [pscustomobject]@{ Organization = "contoso.onmicrosoft.com" }' + "`n"
$text = $text.Substring(0, $i) + $anmeldung + $text.Substring($j)
$text = $text.Replace('[System.Windows.Forms.MessageBox]::Show(', '$global:Meldung.Show(')
$text = [regex]::Replace($text, "StartPosition\s*= 'Center\w+'", "StartPosition = 'Manual'; Location = (New-Object System.Drawing.Point(-3000, 100))")
# Die Anzeigesprache sonst nach der Windows-Kultur bestimmt; für den Test deterministisch
# über $global:TestSprache steuern, damit er auf jedem System gleich läuft.
$sprachZeile = '$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq ''de'') { ''de'' } else { ''en'' })'
if (-not $text.Contains($sprachZeile)) { throw 'Sprachzeile nicht gefunden' }
$text = $text.Replace($sprachZeile, '$script:ToolLanguage = $global:TestSprache')
# Die Sicherung geht in einen Wegwerfordner, nicht in die Dokumente.
$ablage = Join-Path ([IO.Path]::GetTempPath()) ('mce-' + [guid]::NewGuid().ToString('N').Substring(0, 8))
$ort = "[Environment]::GetFolderPath('MyDocuments')"
if (-not $text.Contains($ort)) { throw 'Ort der Sicherung nicht gefunden' }
$text = $text.Replace($ort, "'$ablage'")
$kopie = Join-Path ([IO.Path]::GetTempPath()) ('mce-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.ps1')
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

$global:TestSprache = 'de'
$global:Meldungen = @()
$global:Meldung = New-Object psobject
$global:Meldung | Add-Member ScriptMethod Show { $global:Meldungen += "$($args[0])"; 'OK' }
$original = 'SMTP:max@contoso.com', 'smtp:m.mustermann@contoso.com', 'X500:/o=Contoso/cn=max'
function Get-MailContact { [CmdletBinding()] param($Identity, $ResultSize)
    [pscustomobject]@{ Name = 'Max Mustermann'; Alias = 'max'; Guid = 'g1'; PrimarySmtpAddress = 'max@contoso.com'; ExternalEmailAddress = $(if ($Identity -and $global:Inzwischen) { $global:Inzwischen } else { 'SMTP:max@fabrikam.com' }); EmailAddresses = $original; IsDirSynced = [bool]$global:Synchron } }
function Set-MailContact { [CmdletBinding()] param($Identity, $ExternalEmailAddress, $EmailAddresses)
    $global:DateiBeimSpeichern = Test-Path (Join-Path $ablage '*\*.csv')
    $global:Gespeichert = [pscustomobject]@{ External = $ExternalEmailAddress; Adressen = @($EmailAddresses) } }

# Startet das Werkzeug, öffnet den ersten Kontakt, füllt die Felder und löst Speichern aus wie die
# Enter-Taste: AcceptButton, ohne dass das Feld den Fokus verliert.
function Lauf([string]$Primaer, [string]$Extern, [switch]$Verwerfen) {
    $global:Gespeichert = $null; $global:Meldungen = @(); $global:Bild = @{}
    $uhr = New-Object System.Windows.Forms.Timer; $uhr.Interval = 150
    $global:Stand = @{ Schritt = 0; Primaer = $Primaer; Extern = $Extern; Verwerfen = $Verwerfen }
    $uhr.Add_Tick({
        $offen = @([System.Windows.Forms.Application]::OpenForms)
        $dialog = $offen | Where-Object { $_.Text -match '^Kontakt (bearbeiten|ansehen)' } | Select-Object -First 1
        $liste  = $offen | Where-Object { $_.CancelButton -and ($_.Text -like 'E-Mail-Kontakte*' -or $_.Text -like 'Mail contacts*') } | Select-Object -First 1
        $s = $global:Stand; $s.Schritt++
        $vorschau = $offen | Where-Object { $_.Text -like 'Änderungen speichern*' } | Select-Object -First 1
        if ($s.Schritt -gt 40) { $offen | ForEach-Object { $_.Close() }; return }
        if ($vorschau) {
            $global:Bild.Vorschau = @($vorschau.Controls | Where-Object { $_ -is [System.Windows.Forms.ListView] } | ForEach-Object { $_.Items } | ForEach-Object { @($_.SubItems | ForEach-Object Text) -join ' > ' })
            $global:Bild.Ort = @($vorschau.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] })[0].Text
            $global:Bild.Ja = $vorschau.AcceptButton.Text
            $(if ($s.Verwerfen) { $vorschau.CancelButton } else { $vorschau.AcceptButton }).PerformClick()
        } elseif ($dialog -and -not $s.Gefuellt) {
            $s.Gefuellt = $true
            $global:Bild.Dialog = $dialog.Text
            $global:Bild.Texte = @($dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.Label] } | ForEach-Object Text) -join ' '
            $global:Bild.Aktiv = @($dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.ButtonBase] -and $_.Visible -and $_.Enabled } | ForEach-Object Text) -join ','
            $global:Bild.Schreibbar = @($dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] -and -not $_.ReadOnly }).Count
            $felder = @($dialog.Controls | Where-Object { $_ -is [System.Windows.Forms.TextBox] })
            if ($s.Primaer) { $dialog.ActiveControl = $felder[1]; $felder[1].Text = $s.Primaer }
            if ($s.Extern)  { $dialog.ActiveControl = $felder[2]; $felder[2].Text = $s.Extern }
            $dialog.AcceptButton.PerformClick()
        } elseif ($dialog) { $global:Bild.Offen = $true; $dialog.Close() }
        elseif ($liste -and -not $s.Geoeffnet) {
            $s.Geoeffnet = $true
            $global:Bild.Titel = $liste.Text
            $global:Bild.Knoepfe = @($liste.Controls | ForEach-Object { $_.Controls } | Where-Object { $_ -is [System.Windows.Forms.Button] } | ForEach-Object { $_.Text })
            $global:Bild.Fenster = $offen.Count
            $gitter = $liste.Controls | Where-Object { $_ -is [System.Windows.Forms.DataGridView] }
            $global:Bild.Herkunft = $gitter.Rows[0].Cells['Herkunft'].Value
            $knopf = $liste.Controls | ForEach-Object { $_.Controls } | Where-Object { $_.Text -in 'Bearbeiten...', 'OK' } | Select-Object -First 1
            if ($knopf) { $knopf.PerformClick() }
        } elseif ($liste -and $s.Gefuellt) { $liste.Close() }
    })
    $uhr.Start()
    try { & $kopie } finally { $uhr.Stop(); $uhr.Dispose() }
}
Add-Type -AssemblyName System.Windows.Forms, System.Drawing

try {
    '--- Enter im Adressfeld ---'
    Lauf 'neu@contoso.com' ''
    Pruefe 'neue primäre Adresse wird gespeichert'          ($global:Gespeichert -and $global:Gespeichert.Adressen -ccontains 'SMTP:neu@contoso.com')
    Pruefe 'bisherige bleibt als sekundäre, X500 bleibt'    ($global:Gespeichert.Adressen -ccontains 'smtp:max@contoso.com' -and $global:Gespeichert.Adressen -contains $original[2])
    Pruefe 'Titel nennt die Organisation'                   ($global:Bild.Titel -match 'contoso\.onmicrosoft\.com')
    Pruefe 'Knöpfe sagen, was sie tun'                      ($global:Bild.Knoepfe -contains 'Bearbeiten...' -and $global:Bild.Knoepfe -contains 'Schließen')
    Pruefe 'Ladehinweis ist geschlossen'                    ($global:Bild.Fenster -eq 1)
    Lauf 'M.Mustermann@contoso.com' ''
    Pruefe 'vorhandene sekundäre wird befördert, nicht doppelt' (@($global:Gespeichert.Adressen).Count -eq 3 -and $global:Gespeichert.Adressen -ccontains 'SMTP:m.mustermann@contoso.com')
    Lauf '' 'max@example.com'
    Pruefe 'neue externe Adresse auch in EmailAddresses'    ($global:Gespeichert.External -eq 'max@example.com' -and $global:Gespeichert.Adressen -ccontains 'smtp:max@example.com')

    '--- Vorschau und Sicherung ---'
    Remove-Item -LiteralPath $ablage -Recurse -Force
    Lauf 'neu@contoso.com' '' -Verwerfen
    Pruefe 'Abbrechen in der Vorschau: nichts gespeichert, nichts gesichert' ($null -eq $global:Gespeichert -and $global:Bild.Vorschau -and -not (Test-Path $ablage))
    Pruefe 'danach ist der Bearbeiten-Dialog noch offen'    ([bool]$global:Bild.Offen)
    Lauf 'neu@contoso.com' 'max@example.com'
    $erwartet = 'PrimarySmtpAddress > max@contoso.com > neu@contoso.com', 'ExternalEmailAddress > max@fabrikam.com > max@example.com',
        'EmailAddresses > SMTP:max@contoso.com > smtp:max@contoso.com', 'EmailAddresses > (nicht vorhanden) > SMTP:neu@contoso.com', 'EmailAddresses > (nicht vorhanden) > smtp:max@example.com'
    Pruefe 'Vorschau zeigt genau die Änderungen'            (($global:Bild.Vorschau -join '|') -ceq ($erwartet -join '|'))
    $datei = @(Get-ChildItem -Path $ablage -Recurse -Filter *.csv)
    Pruefe 'Vorschau nennt die Datei und den Knopf Speichern' ($datei.Count -eq 1 -and $global:Bild.Ort -eq $datei[0].FullName -and $global:Bild.Ja -eq 'Speichern')
    Pruefe 'gesichert ist vor Set-MailContact'              ([bool]$global:DateiBeimSpeichern)
    $zeile = @(Import-Csv -LiteralPath $datei[0].FullName -Delimiter ';' -Encoding UTF8)
    Pruefe 'eine Zeile mit den alten Werten'                ($zeile.Count -eq 1 -and $zeile[0].Zeit -and $zeile[0].Guid -eq 'g1' -and $zeile[0].Name -eq 'Max Mustermann' -and $zeile[0].PrimarySmtpAddress -eq 'max@contoso.com' -and $zeile[0].ExternalEmailAddress -eq 'SMTP:max@fabrikam.com')
    Pruefe 'EmailAddresses lassen sich vollständig zurücklesen' ((@($zeile[0].EmailAddresses -split '\|') -join "`n") -ceq ($original -join "`n"))

    '--- Sicherung nicht möglich ---'
    Remove-Item -LiteralPath $ablage -Recurse -Force
    [IO.File]::WriteAllText($ablage, 'Datei statt Ordner')
    Lauf 'neu@contoso.com' ''
    Pruefe 'ohne Sicherung wird nicht gespeichert, die Meldung nennt den Grund' ($null -eq $global:Gespeichert -and $global:Bild.Offen -and ($global:Meldungen -join '') -match 'Sicherung ließ sich nicht schreiben')
    Remove-Item -LiteralPath $ablage -Force

    '--- synchronisierter Kontakt ---'
    Pruefe 'Cloud-Kontakt ist in der Liste so benannt'      ($global:Bild.Herkunft -eq 'Cloud')
    $global:Synchron = $true
    Lauf '' ''
    Pruefe 'Liste kennzeichnet ihn'                         ($global:Bild.Herkunft -eq 'Synchronisiert')
    Pruefe 'Dialog ist nur lesend, nur Schließen geht'      ($global:Bild.Dialog -like 'Kontakt ansehen*' -and $global:Bild.Schreibbar -eq 0 -and $global:Bild.Aktiv -eq 'Schließen')
    Pruefe 'Hinweis sagt, wo zu ändern ist'                 ($global:Bild.Texte -match 'aus dem lokalen Active Directory.*auf dem lokalen Exchange-Server')
    Pruefe 'nichts gespeichert, keine Meldung'              ($null -eq $global:Gespeichert -and $global:Meldungen.Count -eq 0)
    $global:Synchron = $false

    '--- ungültig und unverändert ---'
    Lauf 'kein at' ''
    Pruefe 'ungültige primäre: Meldung, nichts gespeichert, Dialog bleibt offen' ($null -eq $global:Gespeichert -and ($global:Meldungen -join '') -match "Ungültige primäre Adresse: 'kein at'" -and $global:Bild.Offen)
    Lauf '' ''
    Pruefe 'nichts geändert: nichts gespeichert'            ($null -eq $global:Gespeichert -and $global:Meldungen.Count -eq 0)

    $global:Inzwischen = 'SMTP:neu@fabrikam.com'
    Lauf '' ''
    Pruefe 'inzwischen anderswo geändert: der alte Listenstand wird nicht zurückgeschrieben' ($null -eq $global:Gespeichert -and -not $global:Bild.Vorschau)
    $global:Inzwischen = $null

    '--- gescheiterte Anmeldung ---'
    $global:Meldungen = @()
    $global:AnmeldeFehler = { [void][int]::Parse('abgebrochen') }
    $abbruch = try { & $kopie; $false } catch { $true }
    Pruefe 'fremder Fehler wird angezeigt'                  ($abbruch -and $global:Meldungen.Count -eq 1)
    $global:Meldungen = @()
    $global:AnmeldeFehler = { throw 'Das Modul fehlt' }
    $abbruch = try { & $kopie; $false } catch { $true }
    Pruefe 'vom Prolog gemeldeter Fehler erscheint nicht doppelt' ($abbruch -and $global:Meldungen.Count -eq 0)
    Pruefe 'kein Fenster bleibt stehen'                     ([System.Windows.Forms.Application]::OpenForms.Count -eq 0)

    '--- englische Anzeigesprache ---'
    $global:AnmeldeFehler = $null
    $global:TestSprache = 'en'
    Lauf '' ''
    Pruefe 'Englisch: Titel und Knöpfe der Liste wechseln mit der Anzeigesprache' (
        $global:Bild.Titel -match 'Mail contact' -and $global:Bild.Titel -notmatch 'E-Mail-Kontakte' -and
        ($global:Bild.Knoepfe -join ',') -match 'Close' -and ($global:Bild.Knoepfe -join ',') -notmatch 'Schließen')
    $global:TestSprache = 'de'
} finally {
    $global:TestSprache = 'de'
    $global:AnmeldeFehler = $null; $global:Synchron = $false; $global:Inzwischen = $null
    Remove-Item -LiteralPath $ablage -Recurse -Force -ErrorAction SilentlyContinue
    Remove-Item -LiteralPath $kopie -Force
}

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 } else { exit 0 }
