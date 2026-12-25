# Exchange Log Analyzer

Wertet die Protokolle eines Exchange-Servers aus, ohne dass man sich durch Textdateien arbeiten
muss: SMTP-Empfangsprotokolle, Nachrichtenverfolgung und IIS-Protokolle. Der Reiter **Statistics**
zählt aus, der Reiter **Message search** findet einzelne Mails und zeigt ihren Weg über alle Server.

![Reiter Message search: oben die gefundenen Mails, unten der Weg der gewählten Mail](images/message-search.png)

## Starten

`ExchangeLogAnalyzer.exe` vom [Release](https://github.com/azitc-ac/exchange-tools/releases)
doppelklicken oder das Skript starten:

```powershell
powershell.exe -ExecutionPolicy Bypass -File ".\Exchange Log Analyzer.ps1"
```

Auf dem Exchange-Server als Administrator starten, sonst sind die Protokollordner meist gesperrt.

Die Exchange-Verwaltungsshell wird **nicht** gebraucht – gelesen werden nur Dateien. Läuft daher
auch auf einer Kopie der Protokolle abseits des Servers.

## Was sich ändert

Nur lesend. Das Werkzeug liest Protokolldateien und, für **All Exchange servers**, die Serverliste aus dem
Active Directory. **Reverse DNS** stellt Anfragen an den DNS-Server. Eine Datei entsteht nur, wenn du eine
Tabelle als CSV speicherst; den Ort wählst du dabei selbst.

## Ergebnis

- **Statistics** zeigt eine Tabelle je Abfrage. Der Zusatz „incomplete“ heißt: Mindestens ein Ordner ließ sich nicht lesen.
- **Message search** zeigt je Mail eine Zeile mit dem Ausgang und darunter ihren Weg. Was die Ausgänge bedeuten, steht unter
  [Nachrichtensuche](#nachrichtensuche-reiter-message-search).
- **CSV Export** speichert die angezeigte Tabelle.

## Voraussetzungen

Windows PowerShell 4.0 oder neuer (also auch Windows Server 2012 R2 mit Exchange 2016).
Leserecht auf den Protokollverzeichnissen.

## Auswertungen (Reiter Statistics)

| Abfrage | Grundlage | Ergebnis |
|---|---|---|
| SMTP-Receive Hits | ProtocolLog\SmtpReceive | Gegenstellen nach IP, getrennt nach EHLO und HELO |
| Server Statistics | MessageTracking | Aufkommen je Server |
| Mails per Day | MessageTracking | Nachrichten je Tag |
| Top 20 Recipients / Senders | MessageTracking | häufigste Empfänger bzw. Absender |
| IIS Hits by IP / by User | IIS-W3C-Protokolle | Zugriffe je Adresse bzw. Konto |
| MAPI/HTTP, EAS, OWA Hits per Day | IIS-W3C-Protokolle | je Protokoll: Treffer, Konten und anonyme Treffer je Tag |
| MAPI/HTTP, EAS, OWA Hits by User | IIS-W3C-Protokolle | je Protokoll: Treffer je Konto im Zeitraum, aktive Tage, zuletzt gesehen |

**Abfragen je Protokoll** zeigen, wer Outlook (MAPI/HTTP, `/mapi/`), ActiveSync
(`/Microsoft-Server-ActiveSync`) oder OWA (`/owa`) noch nutzt, zum Beispiel vor einer Migration
oder vor dem Abschalten eines Protokolls. Den Zeitraum legt **Date Filter** fest. Damit die
Zahlen stimmen, wird Folgendes weggelassen:

- **Backend-Zugriffe (Port 444):** Jede Anfrage steht einmal im Frontend-Protokoll (Port 443,
  `W3SVC1`) und noch einmal im Backend (`W3SVC2`). Gezählt wird nur das Frontend.
- **Exchange-eigene Tests:** Konten `HealthMailbox…` und der User-Agent `AMProbe/…`. Auf einem
  Server mit wenig Benutzern ist das der größte Teil aller Zugriffe.
- **Anonyme Zugriffe** zählen nicht als Treffer. Sie stehen in der Tagesansicht in einer eigenen
  Spalte. Dazu gehören die 401-Aufforderungen vor jeder Anmeldung, Prüfungen eines Load Balancers
  und OWA-Seiten vor dem Login.

Outlook Mobile über die Cloud (User-Agent `OutlookServiceMrsAgent`) steht im IIS-Protokoll mit
der **SID** statt mit dem Kontonamen. Die Auswertung je Konto übersetzt die SID, wenn das möglich
ist, und zeigt dann `DOMÄNE\konto (S-1-5-…)`. Ohne Domänenzugriff, also auf einer Kopie der
Protokolle außerhalb der Domäne, bleibt die SID stehen.

Hinweis: Schreibt das IIS-Protokoll bei Modern Auth (OAuth) keinen Kontonamen, landen diese
Zugriffe unter „Anonymous“. Ob das bei Hybrid Modern Auth so ist, ist nicht geprüft.

**SMTP-Receive Hits** beantwortet die Frage, wer über einen Connector tatsächlich einliefert –
etwa vor dem Abschalten eines Relay-Connectors. Die Trennung nach EHLO und HELO zeigt nebenbei,
welche Gegenstellen noch mit altem SMTP sprechen.

## Bedienung (Reiter Statistics)

- **Log Directories** werden beim Wechsel der Abfrage automatisch vorbelegt: die Protokollpfade
  unter `TransportRoles\Logs\...` (FrontEnd, Hub, Edge) bzw. `inetpub\logs\LogFiles` auf allen
  festen Laufwerken. Eigene Pfade lassen sich ergänzen, auch UNC; sie bleiben beim Wechsel der
  Abfrage erhalten. Vorbelegt werden nur die Standard-Unterpfade unter dem erkannten Exchange-Ordner;
  ist ein Protokollpfad vom Standard weg verschoben (`Set-TransportService` / `Set-FrontendTransportService
  -ReceiveProtocolLogPath` o.ä.), wird er nicht automatisch gefunden und muss hier von Hand angegeben werden.
  Ist ein Ordner gesperrt oder nicht da, nennt ihn die Statuszeile, und ein
  Ergebnis aus den übrigen Ordnern trägt den Zusatz „incomplete“.
- **Include Subdirectories** ist voreingestellt und nötig, damit die `W3SVC*`-Ordner der
  IIS-Websites mitkommen.
- **Reverse DNS** löst die gefundenen Adressen auf – hilfreich zum Zuordnen, kostet aber Zeit.
- **Connector Filter** (Teilzeichenfolge, Groß-/Kleinschreibung egal, Vorgabe `Relay`) und
  **Date Filter** grenzen ein. Beide Häkchen sind ab Werk aus (anders als Include Subdirectories
  und Reverse DNS) und müssen erst gesetzt werden, damit der jeweilige Filter überhaupt wirkt.
  Der Zeitraum greift zweistufig: zuerst über die Dateinamen
  (`…yyyyMMdd-n.LOG` bzw. `u_exYYMMDD.log`), dann zeilenweise.
- **CSV Export** schreibt das angezeigte Ergebnis heraus.

## Nachrichtensuche (Reiter Message search)

Sucht in den MessageTracking-Protokollen nach Absender, Empfänger, Betreff, Message-ID oder
Client-IP, einzeln oder zusammen. Oben steht je Mail eine Zeile, darunter der Weg der markierten Mail.

**Suchen**

- Eine vollständige Adresse gilt genau, ein Teil (`@contoso.com`, `anna`) als Teilzeichenfolge.
  Groß- und Kleinschreibung ist egal. Beim Empfänger zählen auch Verteilergruppen und umgeleitete
  Adressen. Eine IP gilt ganz, mit Punkt am Ende (`192.0.2.`) als Netz.
- Der Zeitraum ist Ortszeit, die Protokolle führen UTC. Die Vorgaben reichen bis jetzt; wer ein
  Datum ändert, landet bei **Custom**. **Any time** liest alle Dateien.
- Gelesen wird zweimal: erst die passenden Mails, dann alle Einträge dieser Mails. So sind auch die
  anderen Empfänger dabei und eine Zustellung bis drei Tage nach dem Zeitraum.
- Angezeigt werden höchstens 5000 Mails, die neuesten zuerst. Gibt es mehr, steht das in der
  Statuszeile, ebenso jede Datei und jeder Ordner, der sich nicht lesen ließ.
- **All Exchange servers** liest die Server aus dem Active Directory und trägt ihre Protokollordner
  ein, über die Verwaltungsfreigabe (`\\EX02\D$\...`). Dafür sind Administratorrechte auf den Servern
  nötig. Was nicht erreichbar ist, nennt die Statuszeile.

**Von Mail zu Mail**

- **Doppelklick** auf Message-ID, Absender, Empfänger, Betreff oder Client-IP sucht danach. Eine
  Message-ID wird ohne Zeitraum gesucht. Bei mehreren Empfängern steht jeder zur Wahl.
- **Back** und **Forward** holen frühere Suchen samt Ergebnis zurück, ohne neu zu lesen.
- **Strg+C** kopiert die dunkler markierte Zelle. Per Rechtsklick lassen sich Zelle oder Zeile
  kopieren und die Tabelle als CSV speichern.
- **Rechtsklick auf die Kopfzeile** blendet Spalten ein und aus. **All fields** zeigt jedes Feld des
  markierten Eintrags, so wie es im Protokoll steht.

**Ergebnis lesen**

| Ergebnis | Bedeutung |
|---|---|
| Delivered | im Postfach zugestellt (`DELIVER`) |
| Delivered 3 of 4, 1 failed | je Empfänger gezählt |
| Sent to mx.fabrikam.com | von einem fremden Server angenommen; was danach geschah, steht nicht im Protokoll |
| Handed to EX03, no delivery in these logs | intern übergeben, die Zustellung fehlt – meist fehlt der Protokollordner dieses Servers |
| Failed / Delayed / Dropped | mit dem Grund aus dem Protokoll |
| No result in these logs | angenommen, aber kein Ende im Protokoll |

**Reihenfolge des Verlaufs:** Exchange schreibt eine Übergabe (`SEND`, `SUBMIT`) erst, wenn die
Gegenseite bestätigt hat, also oft nach deren `RECEIVE` oder `DELIVER`. Die Suche stellt die Übergabe
vor den Empfang, lässt ihre Uhrzeit stehen und hinterlegt die Zeile gelb. Auch Server mit falsch
gehender Uhr landen so an der richtigen Stelle; die Spalte **Note** nennt die Abweichung. Ein Klick
auf **Time** sortiert strikt nach Uhrzeit, ein Klick auf **#** stellt den Ablauf wieder her.

Einträge ohne Message-ID (zum Beispiel `NOTIFYMAPI`) lassen sich keiner Mail zuordnen und fehlen.

## Zum Tempo

Gelesen und gezählt wird in .NET, parallel über alle Kerne; die Oberfläche bleibt dabei bedienbar.
Der Balken folgt den gelesenen **Bytes**, die Textzeile den fertigen Dateien – bei IIS-Protokollen
liegen zwischen der kleinsten und der größten Datei leicht zwei Zehnerpotenzen, eine Anzeige nach
Dateien würde dort springen. Zwei Dinge sparen den Großteil der Zeit:

- **Ein Durchgang füllt alle Sichten einer Familie.** Teuer ist das Lesen und Zerlegen der Zeile,
  nicht das Zählen – also entstehen Server, Tage, Empfänger und Absender gemeinsam, ebenso die
  beiden IIS-Auswertungen.
- **Die Zählwerke bleiben stehen.** Ein Wechsel der Abfrage im selben Zeitraum zeigt sofort an,
  ohne noch einmal zu lesen. Der Schlüssel enthält jede Datei mit Größe und Änderungszeit sowie
  Zeitraum und Connector-Filter: wächst eine Datei oder kommt eine dazu, wird von selbst neu
  gelesen. Die letzten drei Stände je Familie werden gehalten, sodass auch das Hin und Her
  zwischen zwei Zeiträumen ohne Wartezeit auskommt. Aufgelöste Namen (Reverse DNS) bleiben
  ebenfalls stehen – nur neue Adressen kosten Zeit.

Gemessen auf einem Exchange-Server (Windows Server 2025, 32 Kerne):

| Datenbestand | Dauer |
|---|---|
| 366 MB Message Tracking, erste Abfrage | 0,9 s |
| dieselben Daten, alle vier Abfragen | 1,0 s |
| 74 MB SMTP-Receive, 217 Dateien | 0,6 s |
| 220 MB IIS, beide Auswertungen | 0,8 s |

Bei gleichem Zählwert entscheidet der Name über die Reihenfolge, damit eine Auswertung zweimal
dasselbe liefert.

## Test

```powershell
powershell.exe -STA -ExecutionPolicy Bypass -File .\tests\Test-AnalyzerCore.ps1
```

Legt kleine Protokolldateien mit von Hand nachgerechneten Werten an und lässt den echten Code
darauf laufen: alle vier Tracking-Sichten, die beiden Tücken des Formats (ein Betreff mit Komma
verschiebt jedes Feld dahinter; ein Eintrag kann mehrere Empfänger tragen), EHLO/HELO samt
Connector-Filter, IIS nach Adresse und Konto, IIS je Protokoll (samt Backend-, Monitoring- und
Anonym-Filter), Zeitraumfilter und das Verhalten des
Zwischenspeichers vor und nach einer Dateiänderung.

`tests\Test-Nachrichtensuche.ps1` prüft die Nachrichtensuche an erfundenen Protokollen zweier Server:
Treffer, Ergebnis je Empfänger, Reihenfolge des Verlaufs samt Uhrenversatz, Folgesuche, Zurück und
Vor, Kopieren, CSV und die Meldungen zu Unlesbarem.
