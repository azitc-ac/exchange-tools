# LogViewer

Betrachter für Protokolldateien: CMTrace, CSV, W3C (IIS) und einfacher Text. Mit Live-
Aktualisierung, Suche und Filter. Läuft eigenständig – keine Exchange-Shell, keine Installation.

![LogViewer mit gelben Warnungen, roten Fehlern und einer eigenen Farbe für STARTTLS](images/logviewer.png)

## Starten

```powershell
.\LogViewer.exe                                   # leer starten, Datei über "Öffnen" wählen
.\LogViewer.exe -Path "D:\Logs\app.log"
.\LogViewer.exe -Path "D:\Logs\iis.log" -Mode W3C -Language de
```

Ohne EXE genauso mit `LogViewer.ps1`:

```powershell
powershell.exe -ExecutionPolicy Bypass -File .\LogViewer.ps1 -Path "D:\Logs\app.log"
```

| Parameter | |
|---|---|
| `-Path` | Datei, die geöffnet werden soll. Gibt es sie nicht, erscheint ein Hinweis |
| `-Mode` | `CSV`, `CMTrace`, `DateTime`, `W3C`, `Text` oder `Auto` (Standard: erkennt das Format). Gilt für die mit `-Path` geöffnete Datei |
| `-Language` | `de`, `en` oder `auto` (Standard: folgt der Anzeigesprache von Windows, sonst Englisch) |
| `-Register` / `-Unregister` | Trägt die Dateitypen ein bzw. entfernt sie, ohne das Fenster zu öffnen |

## Was sich ändert

Protokolldateien werden nur gelesen. Geschrieben wird in die Registry des angemeldeten Benutzers:

- `HKCU\Software\LogViewer` merkt sich deine eigenen Farben, den Schalter **Warnungen/Fehler markieren** und dass die
  Frage nach den Dateitypen beantwortet ist
- unter `HKCU\Software\Classes` stehen Kontextmenü und „Öffnen mit“, aber nur, wenn du zustimmst oder `-Register`
  verwendest, siehe [Dateitypen eintragen](#dateitypen-eintragen). `-Unregister` entfernt sie wieder

## Ergebnis

Ein Fenster mit den Zeilen der Datei in Spalten. Die Statuszeile nennt Zeilenzahl, Format und bei gesetztem Filter,
wie viele Zeilen passen. Ausgewählte Zeilen lassen sich kopieren; am Protokoll selbst ändert sich nichts.

## Voraussetzungen

Windows PowerShell 5.1 und .NET Framework 4.x – beides auf jedem aktuellen Windows vorhanden.

## Was es kann

- **Fünf Formate.** CMTrace mit farbiger Kennzeichnung von Warnungen und Fehlern, CSV nach
  RFC 4180 (auch Felder mit Zeilenumbrüchen), W3C mit den Spalten aus der `#Fields`-Zeile,
  Zeitstempel/Text und reiner Text.
- **Format je Datei.** Bei jeder Datei wird das Format neu erkannt. Ein Klick auf einen Modus in der
  Werkzeugleiste gilt nur für die gerade geöffnete Datei und bleibt, wenn sie neu geladen wird.
- **Farben.** Warnungen sind gelb, Fehler rot. Für Texte deiner Wahl legst du eigene Farben fest, siehe unten.
- **Passende Spalten.** Nach dem Öffnen ist jede Spalte so breit wie ihr Inhalt, aber höchstens 40 % des Fensters. Bleibt
  Platz, geht er an die gekürzten Spalten. Der volle Text der gewählten Zeile steht im Feld darunter.
- **Live.** Wächst die Datei, werden nur die neuen Zeilen nachgeladen – ab dem zuletzt gelesenen
  Byte, nicht die ganze Datei erneut. Auto-Scroll hält das Ende im Blick. Wird die Datei
  abgeschnitten oder rotiert, lädt der Betrachter sie neu. Beim Öffnen muss die Datei schon da
  sein, darf aber noch leer sein – etwa das Protokoll eines gerade gestarteten MSI-Setups: Die
  Codierung wird bestimmt, sobald genug dasteht.
- **Suchen und filtern** über alle Spalten. Bei großen Dateien blockweise mit Fortschritt,
  geschätzter Restzeit und Abbrechen.
- **SMTP-Protokolle direkt aus Exchange öffnen**, siehe unten.
- **Zweisprachig** (Deutsch/Englisch), Umschaltung über `-Language`.

## SMTP-Protokolle aus Exchange

**Exchange-SMTP…** fragt Exchange nach den Ordnern der Sende- und Empfangsprotokolle
(`Get-TransportService`, `Get-FrontendTransportService`) und listet sie für alle Server auf.
**Neuestes öffnen** lädt das aktuelle Protokoll des gewählten Ordners, **Datei wählen…** zeigt alle.
Weil die Pfade aus Exchange kommen, stimmen sie auch bei verschobenen Protokollen. Ordner anderer
Server werden über die administrative Freigabe des jeweiligen Laufwerks geöffnet – bei einem Protokoll
auf `C:` als `\\Server\C$\…`, auf einem anderen Laufwerk entsprechend `\\Server\D$\…`.

**Was das ist – und was nicht.** Das sind die rohen SMTP-Unterhaltungen (Send- und Receive-Protokoll:
jeder Befehl und jede Antwort zwischen den Servern), **nicht** der Zustellstatus je Nachricht. Die
Frage „wurde diese eine Mail zugestellt oder abgelehnt, und warum" beantwortet das Message-Tracking
(`Get-MessageTrackingLog`), das LogViewer nicht öffnet. Hinzu kommt: Die SMTP-Protokollierung ist an
vielen Sende- und Empfangsconnectoren standardmäßig **aus** (`ProtocolLoggingLevel None`) und muss
erst eingeschaltet werden (`Set-ReceiveConnector`/`Set-SendConnector -ProtocolLoggingLevel Verbose`) –
sonst sind die Ordner leer oder zeigen nur alte Einträge.

Das geht nur auf einem Exchange-Server oder einem Rechner mit den Exchange-Verwaltungswerkzeugen. Für
den Zugriff auf die Ordner braucht es in der Regel Administratorrechte. Alles andere funktioniert ohne
Exchange.

## Farben

### Warnungen und Fehler

Im CMTrace-Format färbt der Betrachter Zeilen anhand der Typspalte: gelb für Warnungen, rot für
Fehler. Andere Protokolle haben keine solche Spalte – dort tragen die Zeilen ihre Schwere im Text:

| Farbe | Erkannt an |
|---|---|
| rot | `ERROR`, `FEHLER`, `FATAL`, `CRITICAL`, `SEVERE` – dazu `*ERROR*`, wie der Hybrid Configuration Wizard seine Fehler schreibt |
| gelb | `WARN`, `WARNING`, `WARNUNG` |

Gesucht wird ohne Rücksicht auf Groß- und Kleinschreibung, aber an Wortgrenzen – `Terrorliste`,
`Warner` oder `errorhandling.dll` färben also nicht. Enthält eine Zeile beides, gewinnt Rot.

Der Schalter **Warnungen/Fehler markieren** in der Werkzeugleiste stellt das ab; der LogViewer merkt sich
die Wahl. CMTrace-Dateien behalten ihre Färbung unabhängig davon.

### Eigene Farben

**Eigene Farben…** in der Werkzeugleiste verknüpft einen Text mit einer Farbe, zum Beispiel `STARTTLS` mit
Blau. Jede Zeile, die den Text enthält, bekommt diese Farbe, in jedem Format und ohne Rücksicht auf Groß-
und Kleinschreibung.

- Passen mehrere Texte, gilt der oberste in der Liste. Eigene Farben gehen vor Gelb und Rot.
- Eine Farbe änderst du, indem du denselben Text mit der neuen Farbe noch einmal hinzufügst.
- Die Farben gelten für alle Dateien und bleiben nach dem Schließen erhalten.

## Verhalten bei großen Dateien

Das Lesen und Zerlegen erledigt ein eingebetteter .NET-Kern, nicht PowerShell. Gemessen auf einem
Exchange-Server (Windows Server 2025):

| Datei | Laden | Filtern |
|---|---|---|
| 300.000 Zeilen CMTrace (48 MB) | 2,0 s | 0,17 s |
| 2.000.000 Zeilen CMTrace (283 MB) | 15 s | 2,6 s |

Der Speicherbedarf liegt bei rund 500 MB je Million Zeilen, weil alle Zeilen gehalten werden –
das hält Suche und Filter schnell.

## Dateitypen eintragen

Beim ersten Start fragt der LogViewer einmalig, ob er für `.log`, `.csv` und `.txt` angeboten
werden soll. Nach einem Ja steht „Mit LogViewer öffnen“ im Kontextmenü und der LogViewer
unter „Öffnen mit“. Nachholen oder rückgängig machen:

```powershell
.\LogViewer-register.ps1
.\LogViewer-register.ps1 -Remove
```

Eingetragen wird die `LogViewer.exe`, auch wenn das Skript die Registrierung ausführt und die EXE
im selben Ordner liegt. Ohne EXE wird das Skript eingetragen; dann bleibt beim Öffnen ein
Konsolenfenster sichtbar, und die Ausführungsrichtlinie des Rechners gilt. Einträge älterer
Fassungen stellt der LogViewer beim nächsten Start selbst um.

Alles landet unter `HKCU` – keine Administratorrechte nötig. Welches Programm beim **Doppelklick**
startet, entscheidet Windows selbst; das lässt sich von außen nicht setzen und muss einmalig über
"Öffnen mit > Andere App auswählen" gewählt werden.

## Selbst bauen

Die `LogViewer.exe` steht in `.gitignore` und kommt deshalb **nicht per `git pull` mit**. Sie
hängt fertig am [Release](https://github.com/azitc-ac/exchange-tools/releases) – oder man baut
sie aus dem Wurzelverzeichnis des Repositorys selbst:

```powershell
.\build\Build-ToolExe.ps1 -Tool LogViewer   # braucht ps2exe (Install-Module ps2exe -Scope CurrentUser)
.\build\Build-ToolExe.ps1                   # alle Werkzeuge des Repos auf einmal
.\LogViewer\New-LogViewerIcon.ps1           # zeichnet LogViewer.ico neu
```

Die Versionsnummer steht in `LogViewer.ps1` (`$script:Version`) und wird beim Bauen von dort
übernommen.

## Test

```powershell
powershell.exe -STA -ExecutionPolicy Bypass -File .\tests\Test-GrowingUtf16.ps1
powershell.exe -STA -ExecutionPolicy Bypass -File .\tests\Test-GrowingUtf16.ps1 -Rueckbau
```

Der Test lädt den echten Code (nur ohne Fenster) und lässt eine UTF-16-Datei wachsen, die beim
Öffnen noch leer war. Mit `-Rueckbau` werden die beiden Gegenmaßnahmen im geladenen Code
zurückgenommen – dann muss er fehlschlagen, sonst prüft er nichts.

`Test-Farben.ps1` bedient das echte Fenster: Farben, eigene Farben und Spaltenbreiten.
