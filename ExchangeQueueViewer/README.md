# Exchange Queue Viewer (Ersatz)

Ersatz für den Queue Viewer aus der Exchange-Toolbox: Warteschlangen und Nachrichten ansehen und
bearbeiten. Die Toolbox gibt es seit Exchange 2016 nicht mehr – die Cmdlets dahinter schon.

## Starten

In der **Exchange Management Shell**:

```powershell
powershell.exe -STA -ExecutionPolicy Bypass -File ".\Exchange Queue Viewer replacement.ps1"
```

Das Skript prüft beim Start, ob `Get-Queue` verfügbar ist, und bricht sonst mit einem Hinweis ab.

## Was es kann

**Warteschlangen**

- Liste aller Warteschlangen eines Servers mit Anzahl, Status, letztem Fehler
- Server wird über `Get-ExchangeServer` vorbelegt und ist wählbar; fällt das aus, lässt sich der
  Name eintippen
- Automatische Aktualisierung in wählbarem Abstand (Vorgabe 30 s)
- Anhalten, Fortsetzen, sofortiger Zustellversuch (`Suspend-`, `Resume-`, `Retry-Queue`), auch für
  mehrere markierte Warteschlangen auf einmal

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

Exchange Server 2013 oder neuer, Exchange-Verwaltungsshell, Start mit `-STA`. Die Rechte richten
sich nach RBAC: Ansehen genügt `View-Only Organization Management`, zum Bearbeiten braucht es
`Transport Queues` (enthalten in `Organization Management` und `Server Management`).
