# DmarcReportAnalyzer

Wertet DMARC-Aggregate-Reports (RUA) aus und zeigt in einem Bericht, wer in deinem Namen sendet und ob
das DMARC besteht. Er sagt auch, woran es hängt – an DKIM oder nur an SPF – und ob die Domain reif
für die nächste Policy-Stufe ist.

![DMARC-Bericht mit Fazit, Übersicht je Domain, Empfehlungen und Verlauf je Tag](images/bericht.png)

## Starten

```powershell
.\Invoke-DmarcReportAnalyzer.ps1                                               # fragt Quelle und Zeitraum ab
.\Invoke-DmarcReportAnalyzer.ps1 -Path C:\Reports                              # Ordner mit .xml/.gz/.zip
.\Invoke-DmarcReportAnalyzer.ps1 -GroupMailbox dmarc@contoso.onmicrosoft.com   # Microsoft-365-Gruppe
.\Invoke-DmarcReportAnalyzer.ps1 -Mailbox dmarc-reports@contoso.com -Days 14   # (freigegebenes) Postfach
.\Invoke-DmarcReportAnalyzer.ps1 -Path C:\Reports -MessageTrace               # dazu die Mails aus dem Message Trace
```

| Parameter | Bedeutung |
|---|---|
| `-Path` | Ordner, Unterordner eingeschlossen, oder eine einzelne Datei |
| `-GroupMailbox` | Gruppenpostfach einer Microsoft-365-Gruppe; delegiert `Group.Read.All` (einmalig Administratorzustimmung, siehe Voraussetzungen) |
| `-Mailbox` | persönliches oder freigegebenes Postfach mit Vollzugriff; delegiert `Mail.Read.Shared` |
| `-Days` | Zeitraum, Standard 30 |
| `-OutputPath` | HTML-Datei; die CSV entsteht daneben. Fehlende Ordner werden angelegt. Standard: `DMARC-Bericht-<Datum>.html` im aktuellen Ordner, mit Uhrzeit, wenn es den Bericht schon gibt |
| `-UseDeviceCode` | Anmeldung per Gerätecode statt im Browser |
| `-AccessToken`, `-Tenant` | vorhandenes Graph-Token bzw. Tenant für die Anmeldung |
| `-NoReverseDns` | keine PTR-Abfragen – schneller, aber ohne Zuordnung zu Diensten |
| `-NoRuaCheck` | rua-Ziele nicht prüfen. Standard: DMARC-Eintrag per DNS lesen und bei Zielen auf fremden Domains die Freigabe `<domain>._report._dmarc.<ziel>` prüfen (RFC 9990); fehlt sie, kommen keine Berichte an |
| `-NoMicrosoftRanges` | die Adressbereiche von Exchange Online nicht laden; Microsoft 365 wird dann nur am Rückwärtsnamen erkannt |
| `-MessageTrace` | zu jeder auffälligen Quelle die passenden Mails aus dem Message Trace suchen, siehe Ergebnis; braucht `ExchangeOnlineManagement`, das Skript installiert es bei Bedarf für den angemeldeten Benutzer |

## Was sich ändert

Nichts: Das Skript **liest nur**. Es verschiebt, löscht und markiert keine Mails und ändert weder den
Tenant noch das DNS. Auf dem Rechner entstehen die Berichtsdateien (siehe Ergebnis).

Die Reports werden dort gelesen, wo sie ohnehin ankommen. Ein externer Dienst ist nicht nötig, und
ihr Inhalt wird nirgends hochgeladen. Nach außen gehen nur diese Abfragen:

- DNS: Rückwärtsnamen der Quell-IP-Adressen (abschaltbar mit `-NoReverseDns`) und der DMARC-Eintrag
  samt rua-Freigabe (`-NoRuaCheck`)
- die öffentliche Liste der Exchange-Online-Adressbereiche von Microsoft (`-NoMicrosoftRanges`)
- bei `-GroupMailbox`, `-Mailbox` und `-MessageTrace` die Anmeldung und das Lesen bei Microsoft 365

Zwei Dinge können bleiben: die Administratorzustimmung für die App bei `-GroupMailbox` und bei
`-MessageTrace` das Modul `ExchangeOnlineManagement`, installiert für den angemeldeten Benutzer.

## Ergebnis

Ein **HTML-Bericht** und daneben eine **CSV** mit allen Einzeldatensätzen, mit `-MessageTrace` dazu
`<Bericht>.trace.csv` mit den gefundenen Mails. Den Ort legt `-OutputPath` fest.

**Exitcodes.** `0` = Bericht geschrieben, `1` = Abbruch, `2` = keine DMARC-Daten im Zeitraum. Bei `2` sagt die
Meldung, wie viele Reports gelesen wurden und welcher Zeitraum den neuesten einschließt. Ohne Quelle fragt
das Skript nach; in einer geplanten Aufgabe bricht es dann ab.

### Den Bericht lesen

Die Lesehilfe steht auch im Bericht selbst, aufklappbar unter „So liest du den Bericht“.

- **Fazit:** steht ganz oben und sagt je Domain, was bei dir zu tun ist, was zu klären ist und was du
  liegen lassen kannst.
- **Übersicht je Domain:** Anteil der Mails mit DMARC-Pass, Policy, Zeitraum, Reporter.
- **Empfehlungen:** nach Dringlichkeit sortiert, eine Zeile je Ursache und nicht je IP-Adresse. Jede nennt
  die Tage und verlinkt die betroffenen Quellen. Die Spalte **Wo** schätzt ein, wo die Ursache liegt:
  „bei dir“, „beim Empfänger“ oder „unklar“.
- **Quellen:** je Domain und IP-Adresse. Sie zeigen Zeitraum, Mengen, ob DKIM bzw. SPF zur Absenderdomain passt (Alignment), das
  rohe DKIM-Ergebnis und die Spalte **Auffällig**. Auffällige Zeilen sind gelb hinterlegt.
  Quellen in den Adressbereichen von Exchange Online heißen „Microsoft 365“, auch ohne
  passenden Rückwärtsnamen.
- **Einzelheiten:** unter jeder auffälligen Quelle aufklappbar, je Datensatz Tag, Melder, Anzahl,
  Empfängerdomain (falls der Melder sie angibt), SPF, DKIM mit Selektor, Return-Path und der vom
  Empfänger gemeldete Grund (etwa `forwarded`). Ein Report nennt weder Uhrzeit noch
  Empfängeradresse noch Betreff; mehr als den Tag und den empfangenden Anbieter gibt er nicht her.

| Auffällig | Bedeutung | Was tun |
|---|---|---|
| kein DKIM, nur SPF | Der Versandweg signiert nicht mit der eigenen Domain | DKIM einrichten oder über einen signierenden Dienst senden |
| DKIM gebrochen, nur SPF | Signiert, aber die Mail wurde danach verändert | „Bei dir“: das verändernde System (Signatur-/Disclaimer-Gateway, Scanner, Verteiler) vor das Signieren legen. „Beim Empfänger“: nichts |
| gültig signiert, alte Signatur ungültig | Zwei Signaturen der eigenen Domain, eine davon gültig; meist hat ein Gateway die Mail nach der ersten Signatur verändert | nichts, DMARC besteht |
| Weiterleitung | Ein bekannter Weiterleiter (Google, GMX/WEB.DE) hat die Mail weitergereicht, oder der Empfänger meldet als Grund `forwarded`, `mailing_list` bzw. `trusted_forwarder` | nichts – vom Absender aus nicht zu beheben |
| DMARC fail | Nicht bestanden | Dienst identifizieren: gewollt → DKIM/SPF einrichten, sonst Missbrauch. Mit einer ungültigen Signatur der eigenen Domain eher eine veränderte Weiterleitung |

**Wann heißt es „beim Empfänger“?** Eine ungültige Signatur sagt nur, dass die Mail nach dem
Signieren verändert wurde, nicht von wem. Der Bericht nennt den Empfänger als Ursache, wenn die
Daten dafür sprechen: Er meldet je Tag genauso viele gültige wie ungültige Signaturen (dann zählt er
jede Mail vermutlich zweimal, vor und nach einem eigenen System), oder er ist der einzige mit
ungültigen Signaturen, während mindestens drei andere Empfängerdomains gültige melden. Sind drei
oder mehr Empfängerdomains betroffen, heißt es „bei dir“, sonst „unklar“. Das bleibt eine
Einschätzung. Empfänger, die keine Empfängerdomain melden, lassen sich so nicht zuordnen.

### Welche Mail war es? (`-MessageTrace`)

Mit dem Schalter sucht das Skript zu jeder auffälligen
Quelle (DMARC fail, nur SPF, DKIM gebrochen) im Message Trace von Exchange Online die Mails mit
Absender `@Domain` an den Tagen des Befunds. Oben stehen die zugestellten Mails an Empfänger, die
zum Melder passen: die Empfängerdomain aus dem Report, sonst die bekannten
Postfach-Domains des Anbieters (etwa von Google). „Enterprise Outlook“ (Microsoft 365) lässt sich keiner Domain zuordnen,
dann stehen alle Mails des Tages da. Das ist eine Kandidatenliste, kein Nachweis. Der Message
Trace kennt nur Mails, die durch den eigenen Tenant liefen, und reicht 90 Tage zurück. Das Skript
nutzt eine bestehende Verbindung (`Connect-ExchangeOnline`), sonst meldet es sich selbst an; nötig
ist ein Recht zum Lesen des Message Trace. Je Lauf fragt es höchstens 40 Tage ab. Die Kandidaten
stehen im HTML unter „Einzelheiten“ und zusätzlich in `<Bericht>.trace.csv`.

Unter jeder Empfehlung steht das Ergebnis des Abgleichs:

| Ergebnis | Bedeutung |
|---|---|
| Passende Mail im eigenen Message Trace | Am gemeldeten Tag gibt es eine passende Mail: Absender deiner Domain, Empfänger beim Melder. Das spricht dafür, dass sie aus deiner Organisation kam |
| Nicht im eigenen Message Trace gefunden | **Kein Beweis für eine Fälschung.** Die Mail kann über einen Dienst gegangen sein, der nicht durch deinen Tenant läuft, oder weitergeleitet worden sein |
| Im Message Trace nicht prüfbar | Tag älter als 90 Tage, Empfängerdomain unbekannt, Empfänger ist die eigene Domain, mehr als 5000 Mails am Tag, Abfrage gescheitert oder Grenze von 40 Abfragen erreicht. Der Grund steht dabei |

Ohne `-MessageTrace` fragt das Skript beim Start ohne Parameter nach, ob es abgleichen soll (Vorgabe
Nein). Ohne deine Zustimmung meldet es sich nie an Exchange Online an. `Get-MessageTraceV2` braucht
das Modul `ExchangeOnlineManagement` ab 3.7.0.

### Policy-Empfehlung und Subdomains

Stufen nach RFC 9989: `p=none` → `p=quarantine; t=y` → `p=quarantine` →
`p=reject; t=y` → `p=reject`. `t=y` ist ein Testmodus ohne Durchsetzung (Empfänger wenden eine Stufe
milder an); einen prozentualen Teilrollout gibt es nicht mehr, `pct` ist historisch und wird ignoriert.
Der nächste Schritt wird erst
empfohlen, wenn über mindestens 14 Tage 98 % bzw. 99 % bestehen **und** keine Mail mehr allein an
SPF hängt. Was beim Empfänger entsteht, zählt dabei nicht mit. Unter einer strengeren Policy würde eine solche Mail nach jeder Weiterleitung
abgewiesen.

`sp` legt die Policy für Subdomains ohne eigenen DMARC-Eintrag fest; fehlt es, gilt `p`
(RFC 7489, Abschnitt 6.3). Ist `sp` schwächer als `p`, etwa `p=reject; sp=none`, nennt der Bericht die Lücke:
Fremde können dann mit beliebigen Subdomains als Absender auftreten.

## Voraussetzungen

- Windows PowerShell 5.1; für Ordner und Dateien (`-Path`) sonst nichts
- `-GroupMailbox`, `-Mailbox`: ein Benutzer mit Zugriff auf die Gruppe bzw. das Postfach
- `-MessageTrace`: `ExchangeOnlineManagement` ab 3.7.0 und ein Recht zum Lesen des Message Trace

**Anmeldung.** Bei `-GroupMailbox` und `-Mailbox` öffnet das Skript den Browser zur Anmeldung,
und zwar mit der App *Microsoft Graph Command Line Tools*. Die Antwort nimmt es auf
`http://localhost` an einem freien Port entgegen; der Port lauscht nur lokal, braucht keine
Adminrechte und keine Firewall-Freigabe und schließt nach der Anmeldung wieder. Der Ablauf ist
der Autorisierungscode mit PKCE. Öffnet sich kein Browser, steht die Adresse auch im Fenster.
Nach 5 Minuten ohne Anmeldung bricht das Skript mit einem Hinweis ab.

Auf Rechnern ohne Browser, etwa auf einem Server Core oder in einer Sitzung ohne Desktop, gibt
es den Gerätecode als Ausweichweg mit `-UseDeviceCode`. Dann meldest du dich auf einem
beliebigen Gerät unter microsoft.com/devicelogin mit dem angezeigten Code an. Der Code gilt etwa
15 Minuten.

Anmelden muss sich in beiden Fällen **der Benutzer, der Zugriff auf die Gruppe bzw. das Postfach
hat**, kein Administrator. Ein Graph-Modul ist nicht nötig.

**Einmalige Administratorzustimmung bei `-GroupMailbox`.** `Group.Read.All` braucht laut
Microsoft auch delegiert eine Administratorzustimmung. Hat im Tenant noch niemand der App
*Microsoft Graph Command Line Tools* dieses Recht gewährt, muss ein Administrator einmal
zustimmen, z. B. bei seiner eigenen ersten Anmeldung mit „Im Namen der Organisation zustimmen“.
Danach genügt jedem berechtigten Benutzer die eigene Anmeldung. `Mail.Read.Shared` für
`-Mailbox` braucht keine Administratorzustimmung.

Beide Anmeldewege laufen bewusst über REST statt über das Graph-Modul, weil `Connect-MgGraph` in
Hosts ohne Konsole mit „An error occurred when writing to a listener“ scheitert.

## Wie oft auswerten?

Wöchentlich, solange an der Policy gedreht wird. Sonst monatlich und nach jeder
Änderung am Mailfluss, etwa an einem Connector, einem Gateway oder einem neuen Versanddienst.

## Sicherheit

Report-Inhalte sind Fremddaten, jeder kann einen Report an die RUA-Adresse schicken. Das Skript
liest XML deshalb ohne DTD-Verarbeitung (kein XXE) und HTML-kodiert alles, was in den Bericht
geht. Der Bericht ist eine einzelne Datei ohne externe Skripte, Schriften oder Bilder.

## Tests

```powershell
.\tests\Test-DmarcAnalyse.ps1
```

Die Tests arbeiten mit künstlichen Reports, also Beispieldomains und Dokumentations-Adressen nach
RFC 5737, als `.xml`, `.gz` und `.zip`, ohne Netz und ohne Postfach. Den Message Trace ersetzt
eine Attrappe, die die Abfragen mitschreibt. Echte Report-Daten gehören
nicht ins Repo. Die Browser-Anmeldung wird ohne Browser und ohne Microsoft geprüft: PKCE gegen
den Testvektor aus RFC 7636, und der lokale Port mit einer simulierten Rückkehr. Die echte
Anmeldung bei Microsoft deckt der Test nicht ab.

## Release

Bei jeder neuen Versionsnummer in `$script:Version` entsteht automatisch ein Release mit dem
Ordner als ZIP (`DmarcReportAnalyzer/v<Version>`).
