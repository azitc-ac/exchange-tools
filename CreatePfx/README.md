# CreatePfx

Baut aus Zertifikat, privatem Schlüssel und Kette eine PFX-Datei, ohne OpenSSL und ohne Zusatzmodule, und
prüft vorhandene PFX-Dateien vor dem Import: Passt der Schlüssel, ist die Kette dabei, und steht der Name im
Subject Alternative Name (SAN)?

## Starten

`CreatePfx-<Version>.zip` aus dem [Release](https://github.com/azitc-ac/exchange-tools/releases?q=CreatePfx&expanded=true)
laden und `New-PfxFile.ps1` starten. Ohne Parameter öffnet sich ein Fenster mit zwei Reitern, „Build PFX“ und
„Check existing PFX“. Mit Parametern läuft das Skript auf der Konsole:

```powershell
.\New-PfxFile.ps1                                    # Fenster
.\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -ChainPath intermediate.cer -OutPath mail.pfx   # fragt zweimal nach dem Kennwort
.\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -OutPath mail.pfx -PfxPassword (Read-Host -AsSecureString) -NoAutoChain
.\New-PfxFile.ps1 -TestPfx C:\Temp\mail.contoso.com.pfx  # vorhandene PFX prüfen, fragt nach dem Kennwort
.\New-PfxFile.ps1 -TestPfx .\mail.pfx -PfxPassword $pw -WarnDays 60 -ChainPath .\root.cer
```

Relative Pfade gelten ab dem aktuellen PowerShell-Ordner. Eine PFX ohne Kennwort schreibt das Werkzeug nie:
Fehlt `-PfxPassword`, fragt es zweimal nach, und ohne Bediener (geplante Aufgabe, `-NonInteractive`) bricht
es ab. Ein leeres Kennwort lehnt es ab. Eine vorhandene Zieldatei ersetzt es nur mit `-Force`; im Fenster
fragt es vorher. `-NoAutoChain` schaltet den AIA-Download ab und geht auch mit `powershell.exe -File`, wo
`-AutoChain $false` nicht übergeben werden kann.

Eingelesen werden:

| Eingabe | Formate |
|---|---|
| Zertifikat | `.cer`, `.crt`, `.pem` (PEM oder DER), `.p7b` (DER oder PEM, `BEGIN PKCS7`), auch Dateien mit Zertifikat und Kette |
| Privater Schlüssel | PKCS#1 (`BEGIN RSA PRIVATE KEY`) und PKCS#8 (`BEGIN PRIVATE KEY`), auch mit Passphrase verschlüsselt (`-KeyPassword`). Nur RSA, ein EC-Schlüssel wird mit dieser Meldung abgelehnt |
| Kette | beliebig viele weitere Dateien, oder automatisch aus dem Zertifikatspeicher und über die AIA-Adresse |

„Check only“ im ersten Reiter prüft Zertifikat und Schlüssel, bevor eine PFX entsteht.

## Prüfpunkte

`-TestPfx` bzw. der Reiter „Check existing PFX“ meldet je Punkt OK, WARN oder ERROR und dazu einen Satz, was
zu tun ist. INFO-Zeilen sind Hinweise ohne Urteil.

| Punkt | Geprüft wird |
|---|---|
| Private key | Schlüssel vorhanden und passend zum Zertifikat (Testsignatur wird geprüft) |
| Key size | RSA ab 2048 Bit; ein ECC-Schlüssel wird als WARN gemeldet |
| Exportable | nur Hinweis: Eine PFX speichert nicht, ob der Schlüssel wieder exportierbar ist, das legt der Import fest |
| Validity | abgelaufen oder noch nicht gültig (ERROR), läuft innerhalb von `-WarnDays` Tagen ab (WARN, Vorgabe 30) |
| EKU | Serverauthentifizierung vorhanden; fehlt die Clientauthentifizierung, kommt ein Hinweis für SMTP |
| Chain | Zwischenzertifikate in der PFX. Fehlt der Aussteller des Zertifikats, ist das WARN. Ist nur der Stamm auf diesem Rechner unbekannt (private CA), ist das ein Hinweis; mit `-ChainPath root.cer` bzw. „Root / chain“ im Fenster reicht die Kette bis oben |
| Signature | keine SHA1- oder MD5-Signatur am Zertifikat (ERROR) oder an einem Zwischenzertifikat (WARN) |
| SAN | SAN vorhanden, und jeder CN steht als DNS-Name darin (ein Wildcard für genau eine Ebene zählt). Steht `*.contoso.com` ohne `contoso.com` darin, kommt ein Hinweis |
| Exchange | Hinweis zur Verwendung als SMTP-Zertifikat gegenüber Exchange Online |

**Der SAN ist der wichtigste Punkt.** Gibt es einen SAN, vergleichen TLS-Clients den Hostnamen nur mit dem
SAN, der CN zählt dann nicht ([RFC 2818, 3.1](https://www.rfc-editor.org/rfc/rfc2818#section-3.1)). Neuere
Clients sehen sich den CN gar nicht mehr an ([RFC 9525](https://www.rfc-editor.org/rfc/rfc9525)). Fehlt der
SAN oder fehlt der CN darin, warnt das Werkzeug deutlich. Ein SAN lässt sich nicht nachträglich hinzufügen.
Beim Beantragen gehört der Name des CN deshalb auch in den SAN (`DNS=mail.contoso.com`), dazu alle weiteren
Namen. Fehlt er, muss das Zertifikat neu beantragt werden.

Dieselbe SAN-Prüfung läuft beim Erzeugen einer PFX. Die PFX entsteht trotzdem, denn behoben wird das bei der
Zertifizierungsstelle, nicht in der PFX. Im Prüfmodus bleibt das Gesamturteil dann WARN, mit dem Satz, dass
Clients das Zertifikat für den CN ablehnen.

Ein Wildcard-Name deckt genau eine Ebene ab: `*.contoso.com` passt zu `mail.contoso.com`, aber nicht zu
`contoso.com` selbst und nicht zu `a.b.contoso.com` ([RFC 9525, 6.3](https://www.rfc-editor.org/rfc/rfc9525#section-6.3)).
Fehlt `contoso.com` im SAN, meldet das Werkzeug das als Hinweis, beim Prüfen und beim Erzeugen. In den SAN
gehört der Name nur, wenn ein Dienst unter der nackten Domain erreicht wird.

Für Exchange als SMTP-Zertifikat: Der Sendeconnector legt das Zertifikat vor, das in `TlsCertificateName` als
`<I>Aussteller<S>Antragsteller` steht ([Set-SendConnector](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/set-sendconnector)).
Der Eingangsconnector in Exchange Online kann in `TlsSenderCertificateName` eine Domain verlangen, im Hybrid
der Connector aus dem Hybrid-Assistenten. Laut Microsoft muss sie zum Antragstellernamen oder zum SAN des
Zertifikats passen ([Connectors](https://learn.microsoft.com/en-us/exchange/mail-flow-best-practices/use-connectors-to-configure-mail-flow/set-up-connectors-to-route-mail)).
Der Hinweis nennt die Namen im Zertifikat und die beiden Befehle zum Abgleich:

```powershell
Get-InboundConnector | Format-List Name, TlsSenderCertificateName   # Exchange Online
Get-SendConnector | Format-List Name, TlsCertificateName            # Exchange on-premises
```

## Was sich ändert

Beim Erzeugen entsteht nur die PFX-Datei am gewählten Ort. Unter Windows PowerShell 5.1 liegt der
Schlüssel dafür kurz in einem Schlüsselcontainer des Computers und wird danach wieder entfernt; unter
PowerShell 7 bleibt er nur im Speicher. Mit „Resolve missing chain links
automatically“ (Vorgabe) lädt das Werkzeug ein fehlendes Zwischenzertifikat von der AIA-Adresse des
Zertifikats herunter.

Die Prüfung einer vorhandenen PFX ändert nichts. Die Datei wird nur gelesen, nichts kommt in den
Zertifikatspeicher.

## Ergebnis

Beim Erzeugen eine PFX mit Zertifikat, privatem Schlüssel und Zwischenzertifikaten, ohne Stammzertifikat
(außer mit `-IncludeRoot`). Zum Abschluss öffnet das Werkzeug die geschriebene Datei noch einmal und prüft,
ob der Schlüssel darin ist. Auf der Konsole kommt ein Objekt mit Pfad, Fingerabdruck, Ablauf und
`SanStatus` zurück.

Bei der Prüfung das Protokoll mit allen Punkten und ein Objekt mit `Status` (OK, WARN oder ERROR, der
schlechteste Punkt) und den einzelnen Ergebnissen in `Results`:

```powershell
$r = .\New-PfxFile.ps1 -TestPfx .\mail.pfx -PfxPassword $pw
$r.Results | Where-Object Status -ne 'OK' | Format-Table Check, Status, Message, Fix -Wrap
```

Der Exit-Code (`$LASTEXITCODE`, auch mit `powershell.exe -File`):

| Exit-Code | Bedeutung |
|---|---|
| 0 | PFX geschrieben bzw. Prüfung ohne Befund (OK) |
| 2 | Prüfung mit WARN, aber ohne ERROR |
| 1 | Prüfung mit ERROR, oder der Lauf wurde abgebrochen (Datei fehlt, Kennwort falsch oder fehlt, Zieldatei vorhanden ...) |

## Voraussetzungen

Windows PowerShell 5.1 mit .NET Framework 4.7.2 oder neuer, oder PowerShell 7. Erzeugen und Prüfen laufen in
beiden, das Fenster braucht Windows. Exchange, Zusatzmodule und Administratorrechte braucht die Prüfung nicht.
Die Texte des Werkzeugs sind englisch.

## Versionen

| Version | Änderungen |
|---|---|
| 1.2.0 | Neu: Prüfung vorhandener PFX-Dateien (`-TestPfx`, Reiter „Check existing PFX“) mit OK/WARN/ERROR je Punkt und Exit-Code 0/2/1. SAN-Prüfung auch beim Erzeugen und bei „Check only“, Hinweis bei Wildcard ohne Domain. Ohne `-PfxPassword` fragt das Werkzeug nach, statt eine PFX ohne Kennwort zu schreiben. Relative Pfade gelten ab dem PowerShell-Ordner. PEM-codierte `.p7b`, Erzeugen unter PowerShell 7, `-Force`, `-NoAutoChain`, `-ChainPath` beim Prüfen. Kettenmeldung unterscheidet fehlendes Zwischenzertifikat und unbekannten Stamm. Klare Meldung bei EC-Schlüsseln |
| 1.1.0 | PFX aus Zertifikat, Schlüssel und Kette, mit Fenster oder auf der Konsole |
