# DeliveryDiagnostics

Werkzeuge für die Frage „warum kommt die Mail nicht ins Postfach" – und für das, was man
dabei regelmäßig wissen muss: welches Zertifikat SMTP tatsächlich vorzeigt.

## Starten

`Start-DeliveryDiagnostics.ps1` fragt, worum es geht, und ruft das passende Skript auf – im Explorer
per Rechtsklick „Mit PowerShell ausführen“ oder in der Exchange-Verwaltungsshell:

```powershell
.\Start-DeliveryDiagnostics.ps1
```

Jedes Skript lässt sich auch direkt starten. Fehlt eine nötige Angabe, wird sie abgefragt; danach
steht der fertige Befehl für das nächste Mal da. Mit Parametern kommt keine Rückfrage. In geplanten
Aufgaben wird nie gefragt, das Skript bricht dann ab und nennt den fehlenden Parameter.

Blockt Windows die Dateien als „aus dem Internet“: `Get-ChildItem *.ps1 | Unblock-File`.

| Skript | |
|---|---|
| `Start-DeliveryDiagnostics.ps1` | Auswahl nach Anliegen |
| `Save-DeliveryEvidence.ps1` | Sichert den Laufzeitzustand, solange der Fehler noch da ist |
| `Test-MailboxDelivery.ps1` | Vergleicht einen auffälligen Server mit einem funktionierenden |
| `Get-SmtpCertificate.ps1` | Überblick über alle Server: zugewiesen, intern, tatsächlich vorgezeigt |
| `Get-SmtpTlsCertificate.ps1` | Einzelprüfung im Detail, mit Kettenexport |

## Was sich ändert

Nur lesend: An Exchange, am Active Directory und an den Diensten ändert keines der Skripte etwas. Für
die Prüfung öffnen sie SMTP-Verbindungen zu den Servern, eine Mail verschicken sie nicht. Geschrieben
werden nur diese Dateien:

| Skript | Datei |
|---|---|
| `Save-DeliveryEvidence.ps1` | `DeliveryEvidence_<Server>_<Datum_Zeit>.txt` unter `%TEMP%\DeliveryEvidence` (`-OutFolder`) |
| `Test-MailboxDelivery.ps1` | `MailboxDelivery_<BadServer>_<Datum_Zeit>.txt` unter `%TEMP%\MailboxDelivery` (`-OutFolder`) |
| `Get-SmtpTlsCertificate.ps1` | nur mit `-ExportPath`: das Zertifikat als `.cer` und `.pem`, mit `-ExportChain` die Kette als `.p7b` |
| `Get-SmtpCertificate.ps1`, `Start-DeliveryDiagnostics.ps1` | keine |

## Ergebnis

**`Test-MailboxDelivery.ps1`:** Jeder Punkt wird als OK, WARN oder BAD ausgegeben; am Ende stehen die Auffälligkeiten
gesammelt, dazu der nächste Schritt, wenn Port 475 nicht erreichbar ist oder der TLS-Handshake
scheitert. Mit `-SkipRemote` übersprungene Prüfungen zählen nicht als Befund, das Ergebnis wird aber
als unvollständig bezeichnet. Eine gescheiterte Abfrage steht als „nicht prüfbar“ mit dem Grund unter WARN.

**`Save-DeliveryEvidence.ps1`** bewertet nichts. Es legt die Textdatei an und nennt am Ende ihren Pfad und
die nächsten Schritte.

**`Get-SmtpCertificate.ps1`** und **`Get-SmtpTlsCertificate.ps1`** zeigen die Zertifikate in der Konsole. Wie
das Ergebnis zu lesen ist, steht unten bei den beiden Skripten.

## Voraussetzungen

Ein Exchange-Server oder ein Rechner mit den Exchange-Verwaltungswerkzeugen für `Test-MailboxDelivery`,
`Save-DeliveryEvidence` und `Get-SmtpCertificate`; das Snap-in laden sie selbst. Für Protokolle über die
administrative Freigabe und für entfernte Server mit Administratorrechten starten. `Get-SmtpTlsCertificate` braucht nur
Windows PowerShell 5.1.

## Der Zustellweg, um den es geht

Seit Exchange 2013 nimmt der Transportdienst eine Nachricht nicht selbst ins Postfach auf. Er
reicht sie an **Port 475** des Servers weiter, auf dem die aktive Kopie der Datenbank liegt –
per SMTP über `X-ANONYMOUSTLS`, abgesichert mit dem **internen Transportzertifikat**. Dieses
steht nicht im Zertifikatsspeicher zur freien Wahl, sondern im AD-Attribut
`msExchServerInternalTLSCert` des Serverobjekts.

Daraus folgt der häufigste Befund: Die Zustellung scheitert nur, wenn eine bestimmte
Datenbankkopie aktiv ist – nämlich auf dem Server, dessen internes Transportzertifikat nicht
(mehr) stimmt. Genau darauf zielen diese Skripte.

## Wenn der Fehler gerade auftritt

```powershell
.\Save-DeliveryEvidence.ps1
.\Save-DeliveryEvidence.ps1 -Server EX02 -OutFolder D:\Beweise -EventHours 24
```

Zuerst dieses Skript, dann alles andere. Es hält fest, was nach einem Neustart weg ist:
Warteschlangen, Transportprozesse und -dienste, Verbindungen und Portbereiche, Ereignisse und die
letzten Zeilen der Zustellprotokolle – alles in eine
Textdatei unter `%TEMP%\DeliveryEvidence`. Die Datei wächst mit jedem Abschnitt, ein Abbruch kostet
also nur den Rest. Wie viele Protokollzeilen je Datei hineinkommen, legt `-LogTailLines` fest (Standard 60). Ohne Exchange-Verwaltungsshell entfallen Warteschlangen und Zustellprotokolle,
alles andere wird trotzdem gesichert; die Lücke steht in der Datei. Ein Neustart behebt solche Fälle oft und vernichtet
dabei jeden Beleg.

## Test-MailboxDelivery

```powershell
.\Test-MailboxDelivery.ps1                                    # fragt nach den Servern
.\Test-MailboxDelivery.ps1 -BadServer EX02
.\Test-MailboxDelivery.ps1 -BadServer EX02 -GoodServer EX01
.\Test-MailboxDelivery.ps1 -BadServer EX02 -SkipRemote -EventHours 24
```

| Parameter | |
|---|---|
| `-BadServer` | der Server, auf dem die Zustellung scheitert. Ohne Angabe: Auswahl aus einer Liste. Vorgeschlagen wird der Server, auf dem die Datenbank mit den meisten wartenden Nachrichten aktiv ist |
| `-GoodServer` | ein funktionierender Server zum Vergleich – die Unterschiede sind der Befund |
| `-EventHours` | wie weit die Ereignisprotokolle zurück ausgewertet werden (Standard 6) |
| `-OutFolder` | Ordner für den Bericht (Standard `%TEMP%\MailboxDelivery`) |
| `-SkipRemote` | nur lokal Prüfbares, wenn kein WinRM zum Zielserver besteht |

Alles steht zusätzlich in der Datei, ihr Pfad am Ende der Ausgabe. Lässt sich die Datei nicht schreiben, läuft die Prüfung trotzdem durch und
meldet es.

## Die beiden Zertifikatsskripte

Sie beantworten verschiedene Fragen und ergänzen sich:

**`Get-SmtpCertificate.ps1`** – der Überblick über die Organisation:

```powershell
.\Get-SmtpCertificate.ps1                                  # alle Mailbox-Server
.\Get-SmtpCertificate.ps1 -Server EX02,EX01
.\Get-SmtpCertificate.ps1 -ExternalHost mail.example.com -Ports 25,587
```

Stellt vier Dinge nebeneinander: was bei einem echten STARTTLS-Handshake auf Port 25 und 587
tatsächlich geliefert wird, was im AD-Attribut für den internen Transport steht, welche Zertifikate die
SMTP-Kennung tragen, und welche Connectoren per `TlsCertificateName` ein bestimmtes erzwingen. Das interne Transportzertifikat darf ein anderes sein als das
vorgezeigte, es ist meist selbstsigniert. Ein Befund ist es, wenn Port 25 oder 587 nicht das
Zertifikat zeigt, das du für SMTP vorgesehen hast, oder eines der beiden abgelaufen ist.

**`Get-SmtpTlsCertificate.ps1`** – die Einzelprüfung:

```powershell
.\Get-SmtpTlsCertificate.ps1                                  # fragt nach Server und Port
.\Get-SmtpTlsCertificate.ps1 -Server mail.example.com         # Port 587
.\Get-SmtpTlsCertificate.ps1 -Server mail.example.com -Port 465 -Mode ImplicitTls
.\Get-SmtpTlsCertificate.ps1 -Server EX01 -Port 25 -ExportPath C:\Temp\smtp.cer -ExportChain
```

Ein Ziel, dafür genau: `-Mode` unterscheidet STARTTLS von implizitem TLS (`Auto` entscheidet
anhand des Ports), `-ExportPath` schreibt das Zertifikat als `.cer` und `.pem`, `-ExportChain` dazu die Kette, wie
dieser Rechner sie gebildet hat (nur zusammen mit `-ExportPath`).
Läuft von jedem Rechner aus, auch gegen fremde Server – das ist die Antwort, die zählt, wenn
eine Gegenstelle sich über das Zertifikat beschwert.

## Verwandt

- [ExchangeCertFix](../ExchangeCertFix/) – wenn das Zertifikat sich nicht austauschen oder löschen lässt
- [ExchangeQueueViewer](../ExchangeQueueViewer/) – wenn Nachrichten in der Warteschlange liegen bleiben
