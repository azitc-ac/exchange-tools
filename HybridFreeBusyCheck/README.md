# HybridFreeBusyCheck

Prüft auf dem Exchange-Server Schritt für Schritt, was Frei/Gebucht von **on-premises nach
Exchange Online** braucht – im Modell mit der **Dedicated Exchange Hybrid App**, das seit dem
31.10.2025 Pflicht ist. Für jeden Befund nennt es den
nächsten Handgriff, wo es geht als fertigen Befehl.

## Starten

```powershell
.\Test-HybridFreeBusy.ps1                                   # fragt nach den beiden Postfächern
.\Test-HybridFreeBusy.ps1 -OnPremMailbox anna@contoso.com -ExoMailbox ben@contoso.com
.\Test-HybridFreeBusy.ps1 -OnPremMailbox anna@contoso.com -OutputPath C:\Temp\fb-check.csv
```

| Parameter | Bedeutung |
|---|---|
| `-OnPremMailbox` | on-prem-Postfach für `Test-OAuthConnectivity` (Schritt 7). Ohne Angabe wird der Token-Test übersprungen |
| `-ExoMailbox` | Postfach in Exchange Online, geprüft wird sein Remote-Mailbox-Objekt (Schritt 2). Filtert auch das EWS-Log, und zwar über diese Adresse, die primäre und die Routing-Adresse (im Log steht die Routing-Adresse) |
| `-OutputPath` | alle Ergebnisse zusätzlich als CSV |
| `-SkipNetwork` | keine TCP-443-Tests |
| `-EwsLogFiles` | wie viele der neuesten EWS-Logdateien durchsucht werden, Standard 3. Exchange beginnt etwa stündlich eine neue |
| `-PassThru` | Ergebnisobjekte zurückgeben |

**Ohne Parameter** fragt das Skript nach beiden Postfächern und schlägt für den Token-Test das Postfach
des angemeldeten Benutzers vor. Enter ohne Vorschlag überspringt den Teil. Danach zeigt es den fertigen
Befehl für das nächste Mal. Mit Parametern oder ohne Bediener (geplante Aufgabe) fragt es nichts.

In der Exchange-Verwaltungsshell auf dem Exchange-Server ausführen, am besten als Administrator. Auch „Mit PowerShell
ausführen“ geht, das Fenster bleibt dann bis Enter offen.

## Was sich ändert

Nur lesend. Befehle, die einen Befund beheben, zeigt das Skript an und führt sie nicht aus. Es fordert ein Token an
(`Test-OAuthConnectivity`) und öffnet Testverbindungen auf Port 443. Eine Datei entsteht nur mit `-OutputPath`; fehlt der
Ordner, wird er angelegt.

## Ergebnis

Eine Tabelle mit Schritt, Status, Prüfung und Befund, darunter unter `What to do` die Handgriffe zu jedem `FAIL` und `WARN`.
Die Ausgabe ist englisch.

Die letzte Zeile fasst zusammen: `RESULT: first broken step is 5 (…)` nennt den Schritt, der zuerst zu
beheben ist. Ohne Fehler steht dort, was **nicht geprüft** wurde, etwa der Token-Test ohne Postfach.

| Status | Bedeutung |
|---|---|
| `OK` | in Ordnung |
| `INFO` | Hinweis, kein Handlungsbedarf |
| `WARN` | ansehen, kann stören |
| `FAIL` | verhindert Frei/Gebucht oder ließ sich nicht abfragen |
| `SKIP` | nicht geprüft, der Grund steht dabei |

**Exitcode** `0` = kein FAIL, `1` = mindestens ein FAIL.

## Voraussetzungen

Exchange Server 2016, 2019 oder SE, Windows PowerShell 5.1 und die Exchange-Verwaltungsshell; das Snap-in lädt das
Skript selbst. Ohne Administratorrechte ist das EWS-Log meist nicht lesbar: Dessen Prüfungen erscheinen dann als `SKIP`,
alle anderen Ergebnisse bleiben. Fehlt ein nötiges Cmdlet, reicht die RBAC-Rolle des Kontos nicht, und das Skript nennt es.

## Was geprüft wird

Die Schrittnummern entsprechen dem Entscheidungsbaum: Bedingung erfüllt → nächster Schritt,
sonst Abbruch an dieser Stelle.

| Schritt | Prüfung | Quelle der Daten |
|---|---|---|
| 2 | Das Ziel ist ein Remote-Postfach mit Routing nach `<tenant>.mail.onmicrosoft.com` | `Get-RemoteMailbox` |
| 3 | IntraOrganizationConnector aktiv und mit der Tenant-Domain. Ohne ihn fällt Exchange auf Organization Relationship und DAuth zurück, und dieser Weg führt nicht mehr nach Exchange Online | `Get-IntraOrganizationConnector` |
| 4 | Build je Mailbox-Server: unterstützt er die Dedicated App, und kann er Graph (ab 15.2.2562.41)? | `ExSetup.exe` auf diesem Server, sonst `AdminDisplayVersion` |
| 5 | Override der Section `ExchangeOnpremAsThirdPartyAppId` mit `Enabled=true`, organisationsweit, älter als 60 Minuten | `Get-SettingOverride` |
| 6 | EvoSts-AuthServer mit der App-ID der Dedicated App, nicht der gemeinsamen First-Party-App | `Get-AuthServer` |
| 7 | Token für genau diese App (`L:<appId>-AS:` in `Detail.FullId`), Auth-Zertifikat gültig, `login.microsoftonline.com` erreichbar | `Test-OAuthConnectivity`, `Get-AuthConfig` |
| 8 | Weg nach Exchange Online: Graph-Override und Build, **tatsächlich benutzter Weg** der letzten Abfrage (`Target-…` in `AS.ReqStats`), Erreichbarkeit von `graph.microsoft.com`, `outlook.office365.com`, `autodiscover-s.outlook.com`, Fehler im EWS-Log (`EXNL`, `ErrorProxy`, `Forbidden`) | `Get-SettingOverride`, TCP, `Logging\Ews` |

Die Schritte 1 und 9 sind die Sicht des Clients: Erreicht Outlook sein EWS, und enthält die Antwort
Daten? Dafür ist der [ExchangeTester](../ExchangeTester/) da, Schaltfläche „Free/busy is
missing“, Richtung On-Prem → EXO.

**Drei Dinge, die man leicht übersieht:**

- **Der HCW legt die Dedicated App in Entra an, schaltet sie aber nicht ein.** Dafür ist der
  Override aus Schritt 5 nötig. Das Skript sucht ihn über die Section, nicht über den Namen,
  weil der Name frei wählbar ist. `Get-SettingOverride -Identity <Name>` findet ihn deshalb
  nicht immer.
- **`AdminDisplayVersion` zeigt keine Hotfix-Updates.** Für den eigenen Server liest das Skript
  deshalb die Dateiversion von `ExSetup.exe`. Für andere Server meldet es einen zu niedrigen
  Anzeige-Build nur als WARN.
- **Ein gesetzter Graph-Override heißt nicht, dass Graph schon benutzt wird.** Der Client sieht den
  Weg nicht. Das Skript liest ihn aus der letzten Zeile `GetUserAvailability` im EWS-Log:
  `graph.microsoft.com` ist der Graph-Weg, `outlook.office365.com` der EWS-Weg. Weicht das von der
  Konfiguration ab, gibt es eine WARN. Ohne passende Zeile erst eine Abfrage On-Prem → EXO auslösen.

Token-Test, Auth-Zertifikat und EWS-Log betreffen **diesen** Server. Laut Microsoft holt der
Server das Token, auf dem die Shell läuft. Deshalb auf jedem Mailbox-Server laufen lassen, der
Verfügbarkeitsanfragen beantwortet. Die TCP-Tests gehen direkt hinaus. Ist am Server ein
`InternetWebProxy` gesetzt, ist ein fehlgeschlagener Direkttest nur eine Warnung.

**Was das Skript nicht prüfen kann:** ob das Auth-Zertifikat an der App in Entra hinterlegt ist und
ob die API-Berechtigungen zugestimmt sind. Dafür braucht es eine Anmeldung bei Entra. Schlägt
Schritt 7 fehl, nennt das Skript diese Punkte als nächste Kandidaten.

Microsofts eigenes Konfigurationsskript heißt `ConfigureExchangeHybridApplication.ps1`
([aka.ms/ConfigureExchangeHybridApplication](https://aka.ms/ConfigureExchangeHybridApplication)).
Die Builds, der Override und der Token-Test stammen aus
[Deploy dedicated Exchange hybrid app](https://learn.microsoft.com/en-us/exchange/hybrid-deployment/deploy-dedicated-hybrid-app)
auf Microsoft Learn.

## Tests

```powershell
.\tests\Test-FreeBusyLogik.ps1
```

Die Bewertungsfunktionen werden per AST aus dem Skript gelöst und mit nachgebauten Objekten
gefüttert, also ohne Exchange und ohne Netz.

## Release

Bei jeder neuen Versionsnummer in `$script:Version` entsteht automatisch ein Release mit dem
Ordner als ZIP (`HybridFreeBusyCheck/v<Version>`).
