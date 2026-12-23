# MailboxDatabaseCheck

Ist die Postfachdatenbank wirklich leer? `Remove-MailboxDatabase` und die Deinstallation des
letzten Exchange-Servers scheitern, solange noch irgendein Postfach darin liegt – und „irgendein“
heißt mehr als Benutzerpostfächer. Das Skript sucht alle Arten zusammen und schlägt für jeden Rest
den Befehl vor, der ihn entfernt.

## Starten

```powershell
.\Test-MailboxDatabaseEmpty.ps1                          # Auswahl im Dialog, auf Server Core als nummerierte Liste
.\Test-MailboxDatabaseEmpty.ps1 -Database DB01, DB02     # ohne Dialog, auch auf Server Core
.\Test-MailboxDatabaseEmpty.ps1 -Database DB01 -PassThru | Export-Csv rest.csv -NoTypeInformation -Encoding UTF8
```

Ohne Parameter fragt das Skript, welche Datenbanken es prüfen soll, und nennt danach den Befehl für
das nächste Mal. In einer geplanten Aufgabe fragt es nie: Ohne `-Database` endet es dort mit Exitcode 2.

## Was sich ändert

Nur lesend. Die vorgeschlagenen Befehle führt das Skript nicht aus.

Die laufende PowerShell-Sitzung wird auf den ganzen Forest gestellt (`Set-ADServerSettings -ViewEntireForest $true`),
sonst fehlen bei mehreren Domänen Postfächer aus den anderen. Das betrifft
nur diese Sitzung.

## Ergebnis

Je Datenbank eine Tabelle (Typ, Detail, Name, Blockiert), die Anzahl der blockierenden und der unklaren
Postfächer und darunter die Befehle zum Kopieren. Hinweise stehen in eigenen Zeilen mit `#`.
Mit `-PassThru` kommen die Funde zusätzlich als Objekte mit `Database`, `Typ`, `Detail`, `Name`,
`Identity`, `Blockiert`, `Befehl` und `Hinweis`. `Befehl` ist leer, wo nur ein Hinweis passt.

| Exitcode | Bedeutung |
|---|---|
| 0 | keine blockierenden Postfächer in den gewählten Datenbanken |
| 1 | mindestens ein Postfach blockiert oder ist unklar |
| 2 | nichts geprüft: keine Auswahl getroffen oder Datenbank unbekannt |
| 3 | mindestens eine Datenbank ist nicht prüfbar, weil eine Abfrage gescheitert ist |

Blockiert in einer anderen Datenbank ein Postfach, gilt 1 vor 3. Welche Datenbank nicht prüfbar war, steht dann in
der Ausgabe.

Scheitert eine Abfrage, steht dort „NICHT PRÜFBAR“ mit dem Grund, nie „Leer“. Eine nicht eingehängte
Datenbank wird ebenfalls nicht als leer gemeldet: Getrennte Postfächer lassen sich dann nicht lesen.

## Voraussetzungen

Windows PowerShell 5.1 mit der Exchange-Verwaltungsshell, Exchange 2013 bis SE. Der gemeinsame
Prolog prüft Snap-in und Cmdlets vorab.

## Was geprüft wird

Gibt es eine weitere eingehängte Datenbank, die nicht mitgeprüft wird, lautet der Vorschlag Umzug mit
`New-MoveRequest`. Das Ziel darin ist nur ein Vorschlag. Die Spalte „Vorschlag“ gilt, wenn keine
andere Datenbank bleibt, also beim Rückbau des letzten Servers.

| Typ | Abfrage | Blockiert | Vorschlag |
|---|---|---|---|
| Postfach | `Get-Mailbox -Database` | ja | nach Exchange Online migrieren, sonst `Disable-Mailbox` |
| Discovery | dieselbe Abfrage, `RecipientTypeDetails = DiscoveryMailbox` – einmal gezählt | ja | `Remove-Mailbox` |
| Archiv | `Get-Mailbox -Archive -Database` **und** jedes Postfach, dessen `ArchiveDatabase` hierher zeigt | ja | `Disable-Mailbox -Archive` |
| PublicFolder | `Get-Mailbox -PublicFolder` | ja | `Remove-Mailbox -PublicFolder` (nach der PF-Migration) |
| Arbitration | `Get-Mailbox -Arbitration` | ja | `Remove-Mailbox -Arbitration -RemoveArbitrationMailboxWithOABsAllowed -RemoveLastArbitrationMailboxAllowed` |
| AuditLog | `Get-Mailbox -AuditLog` | ja | `Remove-Mailbox -AuditLog` |
| Monitoring | `Get-Mailbox -Monitoring` | unklar | `Disable-Mailbox` |
| SoftDeleted, Disabled | `Get-MailboxStatistics`, nur bei eingehängter Datenbank | nein | Inhalt geht mit der Datenbank verloren |

Grundlage für „blockiert“ ist Microsofts Liste in
[Error when you try to remove a mailbox database](https://learn.microsoft.com/en-us/troubleshoot/exchange/administration/error-remove-a-mailbox-database):
User-, Archive-, Public-Folder-, Arbitration- und AuditLog-Postfächer. Monitoring-Postfächer stehen
dort nicht – deshalb „unklar“ statt einer Behauptung.

Archive fragt Microsofts Anleitung auf zwei Wegen ab: `Get-Mailbox -Archive -Database` und alle
Postfächer, deren `ArchiveDatabase` auf die Datenbank zeigt. Das Skript übernimmt beide und zählt
Doppelte einmal. Für den zweiten Weg wird die Organisation einmal gelesen, nicht je Datenbank.

## Tests

`tests\Test-OccupantLogik.ps1` prüft die Sammellogik mit Attrappen statt Exchange: Discovery nur
einmal, Archive über beide Wege ohne Doppelte, Befehle je Typ, getrennte Postfächer nicht
blockierend, keine Statistikabfrage bei ausgehängter Datenbank, Quoting von Apostrophen.
`tests\Test-Abfragefehler.ps1` lässt jede Abfrage einzeln scheitern. `tests\Test-Vorschlaege.ps1` prüft
Auswahl, Urteil und dass jede vorgeschlagene Zeile gültiges PowerShell ist.
