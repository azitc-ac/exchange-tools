# ExchangeDocumentation

Nimmt eine Exchange-Organisation vollständig auf und schreibt sie als CSV- und Textdateien
heraus – einmal für on-premises, einmal für Exchange Online. Gedacht für Übernahmen, vor
Migrationen und als regelmäßige Bestandsaufnahme.

## Starten

| Skript | Ziel |
|---|---|
| `Get-ExchangeDocumentation.ps1` | Exchange on-premises, läuft in der Verwaltungsshell auf einem Server |
| `Get-ExchangeOnlineDocumentation.ps1` | Exchange Online, verbindet sich bei Bedarf selbst |

```powershell
# on-premises
.\Get-ExchangeDocumentation.ps1
.\Get-ExchangeDocumentation.ps1 -includeMailboxFolderPermissions -includeInboxRules -includeMobileDevices

# Exchange Online
.\Get-ExchangeOnlineDocumentation.ps1
.\Get-ExchangeOnlineDocumentation.ps1 -IncludeMailboxFolderPermissions $true -IncludeRecipients $false
```

Ohne Parameter fragt die on-prem-Fassung zuerst nach dem Umfang (Standard, Standard plus die langsamen Teile,
oder jeden Teil einzeln), die Online-Fassung nach jedem langsamen Teil einzeln; beide nennen den fertigen Befehl
fürs nächste Mal und bieten am Ende an, den Ausgabeordner zu öffnen. Ohne Bediener läuft der Standardumfang ohne Frage.

Der Ausgabeordner (`EXOnprem-Doku` bzw. `EXO-Documentation\<Tenant>` neben dem Skript) wird nicht geleert:
Dateien gleichen Namens überschreibt ein neuer Lauf, aber Dateien aus früheren Läufen, die diesmal nicht
entstehen (abgewählte Teile oder inzwischen gelöschte Postfächer), bleiben liegen und mischen sich mit dem
neuen Stand. Für einen reinen Stand den Ordner vor dem Lauf selbst leeren.

Die drei Schalter der on-prem-Fassung sind bewusst nicht voreingestellt: Ordnerrechte,
Posteingangsregeln und Mobilgeräte werden je Postfach einzeln abgefragt und dauern bei großen
Organisationen entsprechend lange. Die Online-Fassung nimmt dieselbe Entscheidung als `[bool]`
entgegen – Postfachrechte und Empfänger sind dort an, Ordnerrechte aus.

Die on-prem-Fassung liest die ganze Gesamtstruktur, auch weitere Domänen, und schreibt nach `EXOnprem-Doku` neben dem
Skript. Die Online-Fassung meldet sich an, wenn noch keine Verbindung zu Exchange Online besteht – eine offene
Exchange-Verwaltungsshell zählt nicht als solche –, und legt ihre Ausgabe unter `EXO-Documentation\<Tenant>\` neben dem Skript ab.

## Was sich ändert

Nur lesend: Beide Skripte ändern nichts an der Organisation, weder auf dem Server noch im Tenant.

- Sie schreiben ihre Dateien in den Ausgabeordner neben dem Skript. Ein neuer Lauf überschreibt die Dateien des vorigen;
  willst du einen Stand behalten, kopiere den Ordner vorher weg.
- Die Online-Fassung installiert das Modul `ExchangeOnlineManagement` für deinen Benutzer, falls es fehlt oder zu alt ist.
- Die on-prem-Fassung stellt nur die eigene Sitzung auf die ganze Gesamtstruktur um und am Ende wieder zurück.

## Ergebnis

On-prem rund 50 Dateien je Lauf, thematisch gruppiert (die Online-Fassung deckt dieselben Themen ab, benennt sie aber anders):

| Gruppe | Inhalt |
|---|---|
| Infrastructure | Server, Datenbanken, DAG, Zertifikate |
| Org | Akzeptierte Domänen, Adresslisten, Adressbuchrichtlinien, OAB, Organisationskonfiguration |
| Mailboxes | Postfächer, Statistiken, Archive, Vollzugriff, SendAs, SendOnBehalf, Weiterleitungen |
| Groups | Verteilergruppen samt Mitgliedern, dynamische Gruppen |
| Transport | Send- und Receive-Connectors, Transportregeln, Journalregeln |
| Policies | Aufbewahrung samt Tags, OWA, Mobilgeräte, IRM |
| Hybrid | Hybridkonfiguration, Verbundvertrauensstellung, Organisationsbeziehungen, AuthServer, IntraOrg-Connector |
| Recipients | Kontakte, MailUser, Ressourcen |

Mehrwertige Felder stehen in einer Zelle, getrennt durch `§`. Das Zeichen wird im Skript aus
seinem Zeichencode gebaut, damit die Datei selbst reines ASCII bleibt und eine falsche Kodierung
beim Kopieren nichts kaputt macht.

## Voraussetzungen

Windows PowerShell 5.1. On-prem: Exchange-Verwaltungsshell auf dem Server. Online: Modul
`ExchangeOnlineManagement` ab 3.6.0 (fehlt es, wird es für deinen Benutzer installiert) und ein Konto mit Leserechten in der Organisation.

## Wenn eine Abfrage scheitert

Ist die Organisation selbst nicht lesbar, brechen beide Skripte ab, bevor eine Datei entsteht. Scheitert später eine
einzelne Abfrage, läuft das on-prem-Skript weiter und zeigt die Lücke an:

- `Hybrid_Summary.txt` nennt `NOT DETERMINED` mit dem Grund statt `NO` oder `DISABLED`.
- Eine sonst leere CSV enthält die Zeile `NOT DETERMINED: <Abfrage>: <Grund>`. Kam ein Teil der Daten an,
  bleibt er erhalten, und die Konsole nennt die Datei `INCOMPLETE`.
- `NotDetermined.csv` listet alle gescheiterten Abfragen mit Anzahl und erstem Ziel.

Die Online-Fassung hält es genauso: `NOT DETERMINED: <Abfrage>: <Grund>` in der sonst leeren Datei, `INCOMPLETE` in der
Konsole bei Teilergebnissen und eine Liste in `<Tenant>_Errors.csv`. Diese Datei entsteht bei jedem Lauf; ist alles
beantwortet, steht dort `All queries were answered`.

Bei den MX-Einträgen steht in beiden Skripten `(no MX record)` nur, wenn der DNS-Server das so beantwortet,
sonst `(not determined: <Grund>)`.

## Versionsstand

Beide Skripte nennen beim Start ihren internen Stand (on-prem v3.2, online v3.1). Die
Release-Version des Pakets steht in `$script:Version` der on-prem-Fassung.
