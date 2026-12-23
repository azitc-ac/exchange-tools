# ExchangeCertFix

Zwei Werkzeuge für die Fälle, in denen Exchange ein Zertifikat **nicht** so behandelt, wie man es
erwartet: das neue lässt sich nicht als SMTP-Standard durchsetzen, oder das alte lässt sich nicht
löschen. Beide laufen auf dem Exchange-Server.

## Starten

| Skript | Wofür |
|---|---|
| `Repair-ExchangeSmtpCertificate.ps1` | Das neue Zertifikat wird nicht zum SMTP-Standard – Ursachen finden und beheben |
| `Remove-SupersededExchangeCertificate.ps1` | Das alte Zertifikat lässt sich nicht entfernen, weil ein Connector auf denselben Namen verweist |

Auf dem betroffenen Exchange-Server per Rechtsklick „Mit PowerShell ausführen“ oder in der
Exchange-Verwaltungsshell. Zum Ansehen, ohne etwas zu ändern:

```powershell
.\Repair-ExchangeSmtpCertificate.ps1 -DiagnoseOnly
```

Beide Skripte fordern bei Bedarf Administratorrechte an und fragen nach dem Zertifikat, wenn keines angegeben ist.

## Was sich ändert

Ohne Zustimmung nichts: `Repair-ExchangeSmtpCertificate.ps1` fragt vor jedem Schritt einzeln,
`Remove-SupersededExchangeCertificate.ps1` einmal vor dem Löschen. Ohne Bediener bleibt alles, wie es ist, ebenso mit
`-DiagnoseOnly` (nur `Repair-ExchangeSmtpCertificate.ps1`).

**`Repair-ExchangeSmtpCertificate.ps1`** ändert auf diesem Server, je nach Befund:

- den privaten Schlüssel: Export in eine PFX-Datei im Ordner `-WorkingFolder` (Vorgabe `%TEMP%`), Neuimport in
  einen Legacy-CSP, danach wird die Datei gelöscht. Der Fingerabdruck kann sich dabei ändern
- das Leserecht für NETWORK SERVICE auf der Schlüsseldatei
- die Dienste des Zielzertifikats: SMTP, auf Wunsch auch IIS, IMAP und POP. Mit IIS wechselt die Bindung der Default Web Site
- abgelaufene, nicht selbstsignierte Zertifikate mit SMTP-Kennung: Ihnen werden alle Dienste entzogen, gelöscht werden sie nicht
- das Standard-SMTP-Zertifikat im Active Directory; auf Wunsch entsteht dafür ein neues selbstsigniertes Zertifikat
- die Bindung der Website „Exchange Back End“ (Port 444)
- `TlsCertificateName` an Receive-Connectors dieses Servers
- die Dienste `MSExchangeTransport` und `MSExchangeFrontEndTransport`: Neustart, der Mailfluss steht dabei kurz

**`Remove-SupersededExchangeCertificate.ps1`** löscht die gewählten alten Zertifikate von diesem Server. Dafür
leert es kurz `TlsCertificateName` an den verweisenden Send- und Receive-Connectors und trägt den Wert wieder ein.

## Ergebnis

**`Repair-ExchangeSmtpCertificate.ps1`** zeigt den Stand vorher und nachher, dazwischen die Befunde
(`Issues found`), das Änderungsprotokoll (`Change log`) und unter `Not checked`, was sich nicht abfragen ließ. Zum
Schluss steht der Befehl, mit dem du das vorgezeigte Zertifikat von außen prüfst.

**`Remove-SupersededExchangeCertificate.ps1`** nennt jedes entfernte Zertifikat und jeden wiederhergestellten
Connector. `NOT restored` heißt: Dort `TlsCertificateName` von Hand setzen, der Wert steht in der Meldung.

Alles steht nur in der Konsole, eine Berichtsdatei gibt es nicht.

## Voraussetzungen

Exchange Server 2013 oder neuer, Windows PowerShell 5.1, Ausführung **auf dem Server**.
Beide Skripte starten sich bei Bedarf selbst neu mit Administratorrechten und laden das
Exchange-Snap-in, „Mit PowerShell ausführen“ genügt also.

## Repair-ExchangeSmtpCertificate

```powershell
.\Repair-ExchangeSmtpCertificate.ps1 -DiagnoseOnly          # nur ansehen, nichts ändern
.\Repair-ExchangeSmtpCertificate.ps1 -Thumbprint <40 Hex>   # gezielt ein Zertifikat behandeln
.\Repair-ExchangeSmtpCertificate.ps1                        # Auswahl aus einer nummerierten Liste
.\Repair-ExchangeSmtpCertificate.ps1 -KeepDefaultSmtp       # SMTP setzen, Standard-SMTP-Zertifikat behalten
.\Repair-ExchangeSmtpCertificate.ps1 -RestoreSelfSignedDefault  # Standard zurück auf das selbstsignierte (oder neu anlegen)
```

Der Ablauf ist immer derselbe: Ist-Zustand aufnehmen → Diagnose → Zusammenfassung → Behebung nur
nach Bestätigung → Änderungsprotokoll → Vorher/Nachher-Vergleich → Prüfung. Mit `-DiagnoseOnly`
endet er nach der Zusammenfassung.

Ohne `-Thumbprint` nimmt Enter das neueste gültige Zertifikat einer Zertifizierungsstelle. Kann niemand
antworten, etwa in einer geplanten Aufgabe, läuft nur die Diagnose, und `-Thumbprint` ist Pflicht. Ein
Abbruch mit `a` nennt, was schon geändert ist und ob der Neustart der Transportdienste noch fehlt.

Scheitert eine Abfrage, steht der Punkt mit dem Grund unter „Not checked“ statt als OK. Beim Beheben
bleibt dann unverändert, was von dieser Abfrage abhängt, und die Meldung sagt es.

Geprüft und behoben werden die Ursachen, die in der Praxis dahinterstecken:

1. **Privater Schlüssel im CNG-Speicher (KSP) statt im Legacy-CSP.** Der Transportdienst kommt mit
   CNG-Schlüsseln nicht zuverlässig zurecht – das Zertifikat wird zugewiesen und trotzdem nicht
   verwendet. Microsoft dokumentiert das ausdrücklich nur für OWA/ECP unter Exchange 2013
   (KB 3032024); Lösung dort wie hier: Neuimport in einen CSP, z. B.
   *Microsoft RSA SChannel Cryptographic Provider*.
2. **Fehlende Berechtigung auf dem privaten Schlüssel** für NETWORK SERVICE. Gemessen auf Exchange
   SE: `Import-ExchangeCertificate` setzt sie **nicht**, erst `Enable-ExchangeCertificate -Services
   SMTP` – auch dann, wenn die Rückfrage danach mit Nein beantwortet wird.
3. **Das Standard-SMTP-Zertifikat** (internes Transportzertifikat, `msExchServerInternalTLSCert`).
   Das Skript zeigt, worauf es zeigt, meldet einen kaputten Standard (Zertifikat nicht mehr im
   Speicher oder abgelaufen, Transport-Ereignis 12013) und fragt beim Aktivieren mit Empfehlung,
   ob es überschrieben werden soll (siehe unten).
4. **Receive-Connectors mit fest eingetragenem `TlsCertificateName`**, der weiter auf das alte
   Zertifikat zeigt, also auf eines gleichen Namens von einem früheren Aussteller oder auf eines, das
   abgelaufen ist oder fehlt. Nennt ein Connector ein anderes gültiges Zertifikat, wird das nur
   angezeigt und nicht geändert. Dasselbe gilt für Connectoren anderer Server.
5. **Die Website „Exchange Back End“ (Port 444)** hängt an einem abgelaufenen oder gelöschten
   Zertifikat – typisch, wenn das selbstsignierte Zertifikat nach 5 Jahren abläuft. Das Skript
   bindet sie auf Wunsch an ein gültiges selbstsigniertes Zertifikat um (nur Port 444).
6. **Abgelaufene Zertifikate, die noch die SMTP-Kennung tragen.** Das Skript nimmt sie ihnen auf Wunsch ab,
   selbstsignierte bleiben unberührt.

### Standard-SMTP-Zertifikat – was soll es sein?

`Enable-ExchangeCertificate -Services SMTP` fragt *„Overwrite the existing default SMTP
certificate?“*. **Ja** (oder `-Force`) macht das neue Zertifikat zum internen Transportzertifikat
für TLS zwischen den Exchange-Servern. Für SMTP mit Exchange Online bzw. aus dem Internet ist das
nicht nötig – dort wählt Exchange über `TlsCertificateName` bzw. FQDN des Connectors.

Microsoft (Cmdlet-Referenz zu `Enable-ExchangeCertificate`): *„Typically, you don't need to
replace the default certificate with a certificate from a commercial CA for the purpose of
encrypting internal SMTP traffic.“* Das Skript empfiehlt deshalb:

| Der Standard zeigt auf … | Empfehlung |
|---|---|
| das gültige selbstsignierte Exchange-Zertifikat | **behalten** |
| ein öffentliches Zertifikat, und ein gültiges selbstsigniertes ist da | **zurück auf das selbstsignierte** |
| ein öffentliches Zertifikat, kein gültiges selbstsigniertes da | **aufs neue Zielzertifikat mitnehmen** |
| ein abgelaufenes oder gelöschtes Zertifikat (Ereignis 12013) | **selbstsigniertes nehmen – oder neu anlegen** |

Beim Aktivieren fragt das Skript mit dieser Empfehlung: behalten, Zielzertifikat, vorhandenes
selbstsigniertes oder neues selbstsigniertes. `-KeepDefaultSmtp` lässt den Standard unverändert,
`-RestoreSelfSignedDefault` holt ihn zurück auf das selbstsignierte Zertifikat (bevorzugt das am
Back End gebundene) – auch wenn sonst nichts zu beheben ist.

> **Zusammen mit AcmeExchange:** [AcmeExchange](../AcmeExchange/) macht sein Zertifikat bei jeder
> Erneuerung wieder zum Standard (`Enable-ExchangeCertificate -Force`). Wer hier auf das selbstsignierte
> zurückstellt, setzt dort „Standard-SMTP-Zertifikat unverändert lassen“
> (`Exchange.KeepDefaultSmtpCertificate`), dann bleibt es dabei.

**Nach 5 Jahren:** Microsoft erneuert per `Get-ExchangeCertificate <Thumbprint> |
New-ExchangeCertificate -Force -PrivateKeyExportable $true`. Der Klon übernimmt aber die Dienste
des alten Zertifikats, bei IIS womöglich auch die Bindung der vorderen Website. Das Skript legt ein
neues **ohne** Dienste an (`CN=<Server>`, SAN Server und FQDN, wie Setup) und weist SMTP und Port
444 gezielt zu.

## Remove-SupersededExchangeCertificate

```powershell
.\Remove-SupersededExchangeCertificate.ps1
.\Remove-SupersededExchangeCertificate.ps1 -NewThumbprint <40 Hex> -OldThumbprint <40 Hex>
```

Für Erneuerungen unter gleichem Namen (gleicher Aussteller, gleicher Antragsteller). Genau dann
verweigert `Remove-ExchangeCertificate` den Dienst: Ein Connector verweist über
`TlsCertificateName` auf `<I>Aussteller<S>Antragsteller` – und dieser Name gehört nach der
Erneuerung zu beiden Zertifikaten.

Das Skript fragt nach dem neuen Zertifikat (Vorschlag: das mit dem spätesten Ablauf) und bietet als alte
nur an, was sich gefahrlos entfernen lässt. Dann prüft es, fragt, entfernt und stellt wieder her:

- **Prüfungen vorab**: gleicher Name wie das neue Zertifikat, das neue läuft später ab und ist gültig,
  das alte ist nicht mehr für IIS aktiv, das neue ist für SMTP aktiv, und das zu löschende ist nicht
  das interne Transportzertifikat des Servers.
- **Zustimmung**: Vor dem Löschen steht eine Frage mit der Vorgabe Nein, auch wenn beide Fingerabdrücke
  übergeben sind. Ohne jemanden an der Tastatur wird nichts gelöscht.
- **Kein Löschen auf Verdacht**: Lässt sich eine dieser Prüfungen oder die Liste der Connectoren nicht
  abfragen, bricht das Skript vor der Rückfrage ab und ändert nichts.
- **Danach**: `TlsCertificateName` auf allen verweisenden Send- und Receive-Connectors leeren,
  Zertifikate entfernen, Werte wieder eintragen – die Wiederherstellung steht in einem `finally`,
  läuft also auch nach einem Fehler.

> Änderungen an Send-Connectors gelten organisationsweit und betreffen alle Quellserver. Solange
> `TlsCertificateName` geleert ist, kann ausgehendes TLS ein anderes Zertifikat vorzeigen als das,
> welches die Gegenstelle erwartet – deshalb in einer ruhigen Zeit ausführen.

## Verwandt

- [AcmeExchange](../AcmeExchange/) – Ausstellung und Verteilung, inklusive Import eines fertigen PFX
- [ImportExchangePfx](../ImportExchangePfx/) – der einzelne Handgriff „PFX importieren"
