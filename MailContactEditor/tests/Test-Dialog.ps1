<#
.SYNOPSIS
    Prüft im Bearbeiten-Dialog, dass keine Eingabe still verloren geht, dazu Titel und Knöpfe der Liste.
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
$kopie = Join-Path ([IO.Path]::GetTempPath()) ('mce-' + [guid]::NewGuid().ToString('N').Substring(0, 8) + '.ps1')
[IO.File]::WriteAllText($kopie, $text, (New-Object Text.UTF8Encoding $true))

$global:Meldungen = @()
$global:Meldung = New-Object psobject
$global:Meldung | Add-Member ScriptMethod Show { $global:Meldungen += "$($args[0])"; 'OK' }
$original = 'SMTP:max@contoso.com', 'smtp:m.mustermann@contoso.com', 'X500:/o=Contoso/cn=max'
function Get-MailContact { [CmdletBinding()] param($Identity, $ResultSize)
    [pscustomobject]@{ Name = 'Max Mustermann'; Alias = 'max'; Guid = 'g1'; PrimarySmtpAddress = 'max@contoso.com'; ExternalEmailAddress = 'SMTP:max@fabrikam.com'; EmailAddresses = $original } }
function Set-MailContact { [CmdletBinding()] param($Identity, $ExternalEmailAddress, $EmailAddresses)
    $global:Gespeichert = [pscustomobject]@{ External = $ExternalEmailAddress; Adressen = @($EmailAddresses) } }

# Startet das Werkzeug, öffnet den ersten Kontakt, füllt die Felder und löst Speichern aus wie die
# Enter-Taste: AcceptButton, ohne dass das Feld den Fokus verliert.
function Lauf([string]$Primaer, [string]$Extern) {
    $global:Gespeichert = $null; $global:Meldungen = @(); $global:Bild = @{}
    $uhr = New-Object System.Windows.Forms.Timer; $uhr.Interval = 150
    $global:Stand = @{ Schritt = 0; Primaer = $Primaer; Extern = $Extern }
    $uhr.Add_Tick({
        $offen = @([System.Windows.Forms.Application]::OpenForms)
        $dialog = $offen | Where-Object { $_.Text -like 'Kontakt bearbeiten*' } | Select-Object -First 1
        $liste  = $offen | Where-Object { $_.CancelButton -and $_.Text -notlike 'Kontakt bearbeiten*' } | Select-Object -First 1
        $s = $global:Stand; $s.Schritt++
        if ($s.Schritt -gt 40) { $offen | ForEach-Object { $_.Close() }; return }
        if ($dialog -and -not $s.Gefuellt) {
            $s.Gefuellt = $true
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
            ($liste.Controls | ForEach-Object { $_.Controls } | Where-Object { $_.Text -in 'Bearbeiten...', 'OK' } | Select-Object -First 1).PerformClick()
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

    '--- ungültig und unverändert ---'
    Lauf 'kein at' ''
    Pruefe 'ungültige primäre: Meldung, nichts gespeichert, Dialog bleibt offen' ($null -eq $global:Gespeichert -and ($global:Meldungen -join '') -match "Ungültige primäre Adresse: 'kein at'" -and $global:Bild.Offen)
    Lauf '' ''
    Pruefe 'nichts geändert: nichts gespeichert'            ($null -eq $global:Gespeichert -and $global:Meldungen.Count -eq 0)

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
} finally {
    $global:AnmeldeFehler = $null
    Remove-Item -LiteralPath $kopie -Force
}

"$script:ok bestanden, $script:fehler fehlgeschlagen"
if ($script:fehler) { exit 1 } else { exit 0 }
