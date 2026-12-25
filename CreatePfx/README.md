# CreatePfx

Baut aus Zertifikat, privatem Schlüssel und Kette eine PFX-Datei, ohne OpenSSL und ohne Zusatzmodule, und
prüft vorhandene PFX-Dateien vor dem Import: Passt der Schlüssel, ist die Kette dabei, und steht der Name im
Subject Alternative Name (SAN)?

## Starten

`New-PfxFile.ps1` aus diesem Ordner laden. Ohne Parameter öffnet sich ein Fenster mit zwei Reitern,
„Build PFX“ und „Check existing PFX“. Mit Parametern läuft das Skript auf der Konsole:

```powershell
.\New-PfxFile.ps1                                    # Fenster
.\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -OutPath mail.pfx -PfxPassword (Read-Host -AsSecureString)
.\New-PfxFile.ps1 -CertPath mail.cer -KeyPath mail.key -ChainPath intermediate.cer -OutPath mail.pfx
.\New-PfxFile.ps1 -TestPfx C:\Temp\mail.contoso.com.pfx  # vorhandene PFX prüfen, fragt nach dem Kennwort
.\New-PfxFile.ps1 -TestPfx .\mail.pfx -PfxPassword $pw -WarnDays 60
```

Eingelesen werden:

| Eingabe | Formate |
|---|---|
| Zertifikat | `.cer`, `.crt`, `.pem` (PEM oder DER), `.p7b`, auch Dateien mit Zertifikat und Kette |
| Privater Schlüssel | PKCS#1 (`BEGIN RSA PRIVATE KEY`) und PKCS#8 (`BEGIN PRIVATE KEY`), auch mit Passphrase verschlüsselt. Nur RSA |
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
| Chain | Zwischenzertifikate in der PFX, Kette bis zu einer Stammzertifizierungsstelle |
| Signature | keine SHA1- oder MD5-Signatur am Zertifikat (ERROR) oder an einem Zwischenzertifikat (WARN) |
| SAN | SAN vorhanden, und jeder CN steht als DNS-Name darin (ein Wildcard für genau eine Ebene zählt) |
| Exchange | Hinweis zur Verwendung als SMTP-Zertifikat gegenüber Exchange Online |

**Der SAN ist der wichtigste Punkt.** Gibt es einen SAN, vergleichen TLS-Clients den Hostnamen nur mit dem
SAN, der CN zählt dann nicht ([RFC 2818, 3.1](https://www.rfc-editor.org/rfc/rfc2818#section-3.1)). Neuere
Clients sehen sich den CN gar nicht mehr an ([RFC 9525](https://www.rfc-editor.org/rfc/rfc9525)). Fehlt der
SAN oder fehlt der CN darin, warnt das Werkzeug deutlich. Ein SAN lässt sich nicht nachträglich hinzufügen.
Beim Beantragen gehört der Name des CN deshalb auch in den SAN (`DNS=mail.contoso.com`), dazu alle weiteren
Namen. Fehlt er, muss das Zertifikat neu beantragt werden.

Dieselbe SAN-Prüfung läuft beim Erzeugen einer PFX. Die PFX entsteht trotzdem, denn behoben wird das bei der
Zertifizierungsstelle, nicht in der PFX.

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

Beim Erzeugen entsteht nur die PFX-Datei am gewählten Ort. Der Schlüssel liegt dafür kurz in einem
Schlüsselcontainer des Computers und wird danach wieder entfernt. Mit „Resolve missing chain links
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

## Voraussetzungen

Windows PowerShell 5.1 mit .NET Framework 4.7.2 oder neuer. Exchange, Zusatzmodule und Administratorrechte
braucht die Prüfung nicht. Die Texte des Werkzeugs sind englisch.

## Versionen

| Version | Änderungen |
|---|---|
| 1.2.0 | Neu: Prüfung vorhandener PFX-Dateien (`-TestPfx`, Reiter „Check existing PFX“) mit OK/WARN/ERROR je Punkt. SAN-Prüfung auch beim Erzeugen und bei „Check only“ |
| 1.1.0 | PFX aus Zertifikat, Schlüssel und Kette, mit Fenster oder auf der Konsole |
