# exchange-tools

Werkzeuge für den Betrieb von Exchange – on-premises und Exchange Online. Ein Ordner je
Werkzeug, jeder für sich lauffähig, ohne Installation.

## Was brauchst du?

| Frage oder Problem | Werkzeug | |
|---|---|---|
| Mails kommen nicht im Postfach an, eine Warteschlange zu einer Datenbank steht | [DeliveryDiagnostics](DeliveryDiagnostics/) | [laden](../../releases?q=DeliveryDiagnostics&expanded=true) |
| Mails stauen sich, ich will Warteschlangen ansehen und aufräumen | [ExchangeQueueViewer](ExchangeQueueViewer/) | [laden](../../releases?q=ExchangeQueueViewer&expanded=true) |
| Ich will ein SMTP-Protokoll im Wortlaut lesen | [LogViewer](LogViewer/) | [laden](../../releases?q=LogViewer&expanded=true) |
| Wer liefert noch über meinen Server ein? | [ExchangeLogAnalyzer](ExchangeLogAnalyzer/) | [laden](../../releases?q=ExchangeLogAnalyzer&expanded=true) |
| Outlook findet Exchange nicht, oder eine Hybrid-Migration startet nicht | [ExchangeTester](ExchangeTester/) | [laden](../../releases?q=ExchangeTester&expanded=true) |
| Frei/Gebucht fehlt zwischen on-premises und Exchange Online | [ExchangeTester](ExchangeTester/) zeigt, in welche Richtung; danach [HybridFreeBusyCheck](HybridFreeBusyCheck/) auf dem Server | [laden](../../releases?q=ExchangeTester&expanded=true) |
| Zertifikat regelmäßig erneuern oder ein PFX auf alle Server verteilen | [AcmeExchange](AcmeExchange/) | [laden](../../releases?q=AcmeExchange&expanded=true) |
| Ein PFX auf einem Server importieren | [ImportExchangePfx](ImportExchangePfx/) | [laden](../../releases?q=ImportExchangePfx&expanded=true) |
| Aus Zertifikat und Schlüssel ein PFX bauen, oder ein PFX vor dem Import prüfen (Schlüssel, Kette, SAN) | [CreatePfx](CreatePfx/) | [laden](../../releases?q=CreatePfx&expanded=true) |
| Das neue Zertifikat wird nicht benutzt, das alte lässt sich nicht löschen | [ExchangeCertFix](ExchangeCertFix/) | [laden](../../releases?q=ExchangeCertFix&expanded=true) |
| Eine Datenbank lässt sich nicht entfernen | [MailboxDatabaseCheck](MailboxDatabaseCheck/) | [laden](../../releases?q=MailboxDatabaseCheck&expanded=true) |
| Öffentliche Ordner in Postfächer überführen | [PublicFolderMigration](PublicFolderMigration/) | [laden](../../releases?q=PublicFolderMigration&expanded=true) |
| Wie ist diese Exchange-Organisation eingerichtet? | [ExchangeDocumentation](ExchangeDocumentation/) | [laden](../../releases?q=ExchangeDocumentation&expanded=true) |
| Ist unser Mailschutz in Microsoft 365 gut eingestellt? | [EopMdoHardening](EopMdoHardening/) | [laden](../../releases?q=EopMdoHardening&expanded=true) |
| Wer sendet in meinem Namen, kann ich auf `p=reject` gehen? | [DmarcReportAnalyzer](DmarcReportAnalyzer/) | [laden](../../releases?q=DmarcReportAnalyzer&expanded=true) |
| E-Mail-Kontakte in Exchange Online ändern | [MailContactEditor](MailContactEditor/) | [laden](../../releases?q=MailContactEditor&expanded=true) |
| Stimmen die Exchange-Attribute im AD mit Exchange Online überein? | [AttributeWritebackCheck](AttributeWritebackCheck/) | [laden](../../releases?q=AttributeWritebackCheck&expanded=true) |
| `extensionAttribute1–15` nach dem Wechsel zur Cloud-Verwaltung weiter im AD pflegen | [ExtensionAttributeSync](ExtensionAttributeSync/) | **ungetestet**, kein Release |
| Ich brauche ein gefülltes Testpostfach | [TestMailboxFiller](TestMailboxFiller/) | [laden](../../releases?q=TestMailboxFiller&expanded=true) |

Eine einzelne Mail suchst du am schnellsten mit `Get-MessageTrackingLog`, dafür gibt es hier kein Werkzeug.

## Herunterladen und starten

1. Oben auf „laden“ klicken und `<Werkzeug>-<Version>.zip` herunterladen. „Source code (zip)“ ist das ganze
   Sammelrepo und dafür nicht nötig.
2. Vor dem Entpacken entsperren, sonst blockiert Windows die Skripte:
   `Unblock-File .\<Werkzeug>-<Version>.zip`
3. Entpacken und starten. Manche Werkzeuge gibt es zusätzlich als EXE.

Meldet Windows, dass die Skriptausführung deaktiviert ist:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\<Skript>.ps1
```

**Ohne Parameter starten geht immer.** Fehlt eine Angabe, fragt das Werkzeug danach und schlägt einen Wert vor.
Werkzeuge, die etwas ändern, tun das erst nach einer Bestätigung. In geplanten Aufgaben fragt nichts nach: Dort
bricht der Lauf ab und nennt den fehlenden Parameter.

Die EXE-Dateien sind **nicht signiert**: Windows SmartScreen meldet sich beim ersten Start, und manche Virenscanner
stufen mit ps2exe erzeugte Dateien als verdächtig ein. Wer das vermeiden will, startet das Skript aus dem ZIP.

## Voraussetzungen

Windows PowerShell 5.1. Alles Weitere prüfen die Werkzeuge selbst und sagen, was fehlt.

| Braucht | Werkzeuge |
|---|---|
| Exchange-Verwaltungsshell, am besten auf dem Server | `AcmeExchange`, `DeliveryDiagnostics`, `ExchangeCertFix`, `ExchangeDocumentation` (on-premises), `ExchangeQueueViewer`, `HybridFreeBusyCheck`, `ImportExchangePfx`, `MailboxDatabaseCheck`, `PublicFolderMigration` |
| Modul `ExchangeOnlineManagement` ab 3.6.0 | `AttributeWritebackCheck` und `ExtensionAttributeSync` (beide dazu das Modul `ActiveDirectory`), `EopMdoHardening`, `ExchangeDocumentation` (online), `MailContactEditor`, `DmarcReportAnalyzer` nur mit `-MessageTrace` |
| nichts davon | `CreatePfx`, `ExchangeLogAnalyzer`, `ExchangeTester`, `LogViewer`, `TestMailboxFiller` (mit `-Delegated` das Modul `Microsoft.Graph.Authentication`), `Get-SmtpTlsCertificate` aus `DeliveryDiagnostics` |

Fehlende Module aus der PowerShell Gallery installieren die Werkzeuge (außer `ExtensionAttributeSync`) selbst, nur für den angemeldeten Benutzer und ohne
Administratorrechte. Fehlt nach der Anmeldung ein Cmdlet, ist das eine Frage der RBAC-Rolle und wird so gemeldet.

## Alle Werkzeuge

| Ordner | Werkzeug | Kurz |
|---|---|---|
| [LogViewer](LogViewer/) | Log-Betrachter | CMTrace, CSV, W3C und Text; Live-Aktualisierung, Suche, Filter. Zweisprachig, als EXE verfügbar |
| [AcmeExchange](AcmeExchange/) | Zertifikats-Lebenszyklus | Let's Encrypt über DNS-01 samt Verteilung auf die Exchange-Server, oder Import eines anderswo ausgestellten PFX |
| [ExchangeCertFix](ExchangeCertFix/) | Zertifikatsprobleme | Wenn das neue Zertifikat nicht SMTP-Standard wird oder das alte sich nicht löschen lässt |
| [DeliveryDiagnostics](DeliveryDiagnostics/) | Zustellung ins Postfach | Zustellweg über Port 475 prüfen, Laufzeitzustand sichern, SMTP-Zertifikate von innen und außen |
| [ExchangeDocumentation](ExchangeDocumentation/) | Bestandsaufnahme | Organisation vollständig als CSV herausschreiben – on-premises und Exchange Online |
| [PublicFolderMigration](PublicFolderMigration/) | Öffentliche Ordner → Postfächer | Struktur, Inhalte und Berechtigungen per EWS, inkrementell, einzeln oder als Stapel |
| [ExchangeTester](ExchangeTester/) | Erreichbarkeit und Hybrid | AutoDiscover wie Outlook, MRS-Proxy, Hybrid-Endpunkte und Frei/Gebucht über die Grenze hinweg |
| [ExchangeLogAnalyzer](ExchangeLogAnalyzer/) | Protokollauswertung | Wertet SMTP-Protokolle, Nachrichtenverfolgung und IIS-Protokolle aus: wer liefert ein, wie oft, über welchen Connector |
| [ExchangeQueueViewer](ExchangeQueueViewer/) | Warteschlangen | Ersatz für den Queue Viewer der Toolbox – Warteschlangen und Nachrichten ansehen und bearbeiten |
| [ImportExchangePfx](ImportExchangePfx/) | PFX-Import | Kleines Hilfsskript: PFX auswählen und auf dem lokalen Server importieren |
| [CreatePfx](CreatePfx/) | PFX bauen und prüfen | PFX aus Zertifikat, Schlüssel und Kette ohne OpenSSL; prüft vorhandene PFX auf Schlüssel, Kette, Ablauf, EKU, SHA1 und ob der CN im SAN steht |
| [EopMdoHardening](EopMdoHardening/) | EOP- und Defender-Assessment | 120 Prüfpunkte für Exchange Online Protection und Defender for Office 365: Ist-Zustand auslesen, Abweichungen begründen, Baseline setzen |
| [MailboxDatabaseCheck](MailboxDatabaseCheck/) | Datenbank leer? | Alle Postfacharten einer Datenbank finden – auch Archive, Arbitration, AuditLog – mit Befehl zum Entfernen; vor `Remove-MailboxDatabase` oder dem Rückbau des letzten Servers |
| [HybridFreeBusyCheck](HybridFreeBusyCheck/) | Hybrid-Frei/Gebucht | Prüft auf dem Exchange-Server Schritt für Schritt, was Frei/Gebucht nach Exchange Online braucht, und nennt je Befund den Befehl |
| [MailContactEditor](MailContactEditor/) | E-Mail-Kontakte (Exchange Online) | Kontakt aus filterbarer Liste wählen, primäre und externe Adresse ändern |
| [AttributeWritebackCheck](AttributeWritebackCheck/) | Writeback der Exchange-Attribute | Empfängertyp, `mail` und primäre Adresse jedes synchronisierten Postfachs zwischen Exchange Online und AD vergleichen, jede Abweichung erklären, ein Urteil – vor und nach dem Einrichten des Writebacks |
| [ExtensionAttributeSync](ExtensionAttributeSync/) | Spiegel AD → Exchange Online | **Noch ungetestet.** Überträgt `extensionAttribute1–15` cloud-verwalteter Postfächer einseitig vom AD nach Exchange Online |
| [DmarcReportAnalyzer](DmarcReportAnalyzer/) | DMARC-Reports | Aggregate-Reports aus Ordner, Gruppenpostfach oder Postfach auswerten: wer sendet in meinem Namen, hängt der Pass an DKIM oder nur an SPF, ist die Domain reif für `p=reject` |
| [TestMailboxFiller](TestMailboxFiller/) | Testdaten im Postfach | Postfach mit rückdatierten Nachrichten füllen – für Retention Policies, OST-Zwischenspeicherung und Kontingente; on-premises über EWS, Exchange Online über Graph |

Bauen, Releases und Prüfungen stehen in [build/README.md](build/README.md).

## Lizenz

MIT, soweit in den einzelnen Ordnern nicht anders angegeben.
