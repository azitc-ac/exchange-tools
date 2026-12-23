# Exchange Queue Viewer (Ersatz)

Alternative zum Queue Viewer der Exchange-Toolbox: Warteschlangen und Nachrichten ansehen und
bearbeiten. Eine einzelne EXE ohne MMC, mit Aktionen auf mehrere markierte Einträge, Wahl des NDR beim
Leeren sowie Export als EML und CSV.

## Starten

`ExchangeQueueViewer.exe` vom [Release](https://github.com/azitc-ac/exchange-tools/releases) auf einem
Exchange-Server doppelklicken; sie fordert erhöhte Rechte an. Oder das Skript:

```powershell
powershell.exe -ExecutionPolicy Bypass -File ".\Exchange Queue Viewer replacement.ps1"
```

Das Exchange-Snap-in wird selbst geladen. Fehlt es oder die Berechtigung, sagt das ein Fenster.

## Was es kann

**Warteschlangen**

- Liste aller Warteschlangen eines Servers mit Anzahl, Status, letztem Fehler
- Server aus `Get-ExchangeServer` wählbar, vorgewählt ist der eigene; fällt die Abfrage aus, lässt
  sich der Name eintippen
- Automatische Aktualisierung in wählbarem Abstand (Vorgabe 30 s). Sortierung und Auswahl bleiben
  erhalten; ist der Server nicht erreichbar, steht das in der Statuszeile
- Anhalten, Fortsetzen, sofortiger Zustellversuch (`Suspend-`, `Resume-`, `Retry-Queue`), auch für
  mehrere markierte Warteschlangen auf einmal. Vor dem Anhalten nennt ein Dialog die Warteschlangen;
  angehalten wird nur mit **Suspend**, Enter und Esc brechen ab. Die Mails bleiben darin liegen, bis
  jemand **Resume Queue** wählt

**Nachrichten**

- Nachrichten einer Warteschlange mit Absender, Empfänger, Betreff, Größe und Status
- Eigenschaften einer einzelnen Nachricht im Detail
- Anhalten und Fortsetzen einzelner Nachrichten
- Export als EML-Datei. Dafür wird die Nachricht kurz angehalten und danach fortgesetzt; war sie
  schon angehalten, bleibt sie es. Liegt sie auf einem anderen Server, läuft der Export über dessen
  Exchange-Remote-PowerShell (HTTP, Kerberos)
- Löschen einzelner Nachrichten, und Leeren der ganzen Warteschlange

Schlägt eine Aktion bei einzelnen Einträgen fehl, läuft sie für die übrigen weiter; danach nennt ein
Fenster die betroffenen Einträge mit Grund.

## Hinweis zum Löschen

Beim Leeren zeigt ein Dialog die markierten Warteschlangen und die Anzahl der Nachrichten.
Ein Häkchen legt fest, ob die Absender einen Unzustellbarkeitsbericht (NDR) bekommen; gelöscht wird
nur mit **Delete**. Für einzeln ausgewählte Nachrichten gibt es zwei Befehle, mit und ohne NDR.
Ohne NDR erfährt der Absender nichts von der Löschung.

## Voraussetzungen

Exchange Server 2013 oder neuer, Exchange-Verwaltungsshell auf demselben Rechner. Die Rechte
richten sich nach RBAC: Ansehen genügt `View-Only Organization Management`, zum Bearbeiten braucht es
`Transport Queues` (enthalten in `Organization Management` und `Server Management`).
