# TestMailboxFiller

Füllt ein Postfach mit Testnachrichten, deren Zustell- und Sendezeitpunkt über einen Zeitraum
zurückdatiert sind. Damit lassen sich Dinge prüfen, die am Datum oder an der Größe hängen:
Retention Policies, OST-Zwischenspeicherung, Postfachgröße gegen ein Kontingent.

![Version](https://img.shields.io/badge/Version-1.0.2-informational)

Gegen **Exchange Server** über EWS, gegen **Exchange Online** über Microsoft Graph – EWS gegen
Exchange Online wird von Microsoft nicht mehr unterstützt.

## Starten

Ohne Parameter fragt das Skript, was es braucht: füllen oder wieder löschen, wo das Postfach liegt, wie viel
(klein zum Ausprobieren, Aufbewahrungsrichtlinien, Kontingent oder eigene Werte) und welcher Ordner. Es zeigt den Plan,
legt erst nach deinem Ja an und nennt den fertigen Befehl fürs nächste Mal – ohne Secret.

```powershell
.\Populate-TestMailbox.ps1
```

Mit Parametern läuft es ohne Rückfrage. Fehlt dann eine nötige Angabe, wird nur sie abgefragt; ohne Bediener bricht
der Lauf ab und nennt den Parameter.

```powershell
.\Populate-TestMailbox.ps1 -TargetMailbox test.user@contoso.com
.\Populate-TestMailbox.ps1 -TargetMailbox test@contoso.com -NumDaysBack 30 -MsgsPerDay 20 -MsgSize 5MB
.\Populate-TestMailbox.ps1 -TargetMailbox test@contoso.com -Remove
.\Populate-TestMailbox.ps1 -TargetMailbox test@contoso.com -Online -TenantId <GUID> -ClientId <GUID>
.\Populate-TestMailbox.ps1 -TargetMailbox user@contoso.com -Delegated
```

| Parameter | |
|---|---|
| `-TargetMailbox` | SMTP-Adresse des Postfachs; mit `-Delegated` entbehrlich |
| `-NumDaysBack` | Wie viele Tage zurück (Standard: 120) |
| `-MsgsPerDay` | Nachrichten je Tag (Standard: 5) |
| `-MsgSize` | Größe der Anlage, z. B. `100KB`, `5MB` oder `5242880` (Standard: 1000KB); über Graph höchstens 3 MB |
| `-Folder` | `Inbox`, `SentItems`, `DeletedItems`, `JunkEmail` oder `Drafts` (Standard: Inbox) |
| `-Unread` | Nachrichten als ungelesen ablegen |
| `-Remove` | Löscht die vom Skript erzeugten Nachrichten wieder |
| `-EwsUrl` | EWS-Endpunkt, falls Autodiscover nicht greift |
| `-Credential` | Anderes Konto als das angemeldete |
| `-Impersonate` | Über Impersonation statt Vollzugriff |
| `-SkipCertificateCheck` | Nimmt ein ungültiges (z. B. selbstsigniertes) Zertifikat an – nur für den Exchange-Host (EWS-URL bzw. Autodiscover), andere Ziele bleiben geprüft; am Ende zurückgesetzt |
| `-Online` | Gegen Exchange Online über Graph, mit `-TenantId`, `-ClientId`, `-ClientSecret` |
| `-Delegated` | Gegen Exchange Online über Graph, aber nur in das **eigene** Postfach – ohne App-Registrierung und ohne Adminrechte |

## Was sich ändert

| Wo | Was |
|---|---|
| Zielordner im Postfach | Legt Testnachrichten an, mit `-Remove` löscht es sie wieder. Versendet wird nichts |
| Dein Rechner | Lädt nach Rückfrage die EWS Managed API nach `lib` neben dem Skript; installiert für `-Delegated` das Modul `Microsoft.Graph.Authentication` für deinen Benutzer, falls es fehlt |

Rechte, App-Registrierungen und Einstellungen in Exchange oder im Tenant ändert das Skript nicht.

### Füllen und Aufräumen

`-Remove` findet die Nachrichten am vollständigen Betreff (`Date / Time Test Day #<Tag> / <Nummer>`) und löscht sie,
über EWS per HardDelete, über Graph mit einem normalen `DELETE`. Antworten wie „RE: …“ und ähnlich benannte Nachrichten
bleiben liegen. Bei Litigation Hold oder Single Item Recovery, über Graph auch sonst, können die gelöschten Nachrichten
noch in Recoverable Items liegen – dann ist der Platz nicht sofort frei.

Gesucht wird nur in dem Ordner aus `-Folder`. Nach dem Füllen steht der passende Befehl zum Löschen in der Ausgabe.

## Ergebnis

Im Zielordner liegen `-NumDaysBack` × `-MsgsPerDay` Nachrichten, deren Zustell- und Sendezeit über die Tage verteilt ist,
jede mit einer Anlage in der Größe `-MsgSize`. Vor dem Anlegen steht der Plan mit der Gesamtmenge in der Konsole, am Ende
die Zahl der angelegten und gescheiterten Nachrichten und der Befehl zum Löschen. Eine Berichtsdatei gibt es nicht. Scheitert
eine Nachricht, endet das Skript mit Exitcode 1.

## Voraussetzungen

Windows PowerShell 5.1.

- **Exchange Server:** `Microsoft.Exchange.WebServices.dll` liegt auf jedem Exchange-Server unter
  `<ExchangeInstallPath>\Bin`. Anderswo bietet das Skript an, sie aus dem offiziellen NuGet-Paket nach `lib` neben dem
  Skript zu laden, und benutzt sie nur mit gültiger Signatur von Microsoft.
- **Exchange Online mit `-Delegated`:** Das Modul `Microsoft.Graph.Authentication` wird bei Bedarf für deinen Benutzer
  installiert.
- **Exchange Online mit `-Online`:** nur Netzzugang.

## Berechtigungen

**Exchange Server:** Vollzugriff auf das Postfach genügt. Alternativ `-Impersonate` mit der
RBAC-Rolle `ApplicationImpersonation`.

```powershell
Add-MailboxPermission -Identity <Postfach> -User <Konto> -AccessRights FullAccess -InheritanceType All
```

**Exchange Online:** App-Registrierung mit der **Application**-Berechtigung `Mail.ReadWrite`
und Administratorzustimmung. Das Secret wird abgefragt, wenn `-ClientSecret` fehlt – es gehört
nicht in eine Skriptdatei.

**Exchange Online, delegiert (`-Delegated`):** gar keine eigene App-Registrierung, kein Secret,
keine Adminrolle. Es genügt die **delegierte** Berechtigung `Mail.ReadWrite`, der jede Person
für sich selbst zustimmen kann; verwendet wird die Erstanbieter-App *Microsoft Graph Command
Line Tools*. Geschrieben wird ausschließlich nach `/me` – ein fremdes Postfach ist in diesem
Modus technisch nicht erreichbar. Wird `-TargetMailbox` angegeben, muss es der angemeldeten Person
entsprechen, sonst bricht das Skript ab.

Fehlt eine Anmeldung, öffnet das Skript sie im Browser. Geht das nicht, vorher einmalig in derselben Sitzung:

```powershell
Connect-MgGraph -Scopes Mail.ReadWrite -UseDeviceAuthentication
```

Eine bereits bestehende Anmeldung wird übernommen – auch eine per `Connect-MgGraph
-AccessToken` aus einem selbst geholten Token. Das Skript meldet sich dann nicht erneut an.

> Erzwingt der Tenant zertifikatsbasierte Anmeldung (CBA), landet die Gerätecode-Anmeldung auf
> einer Zertifikatsauswahl. Über **„Sign in another way" → „Use my password"** kommt man zurück
> zur Kennwortanmeldung.

## Was beim Füllen passiert

Die Nachrichten werden direkt im Zielordner abgelegt, nicht versendet. Zurückdatiert wird über
MAPI-Eigenschaften, die EWS und Graph gleichermaßen setzen können:

| Eigenschaft | |
|---|---|
| `PR_MESSAGE_DELIVERY_TIME` (0x0E06) | Zustellzeitpunkt |
| `PR_CLIENT_SUBMIT_TIME` (0x0039) | Sendezeitpunkt |
| `PR_MESSAGE_FLAGS` (0x0E07) | gelesen/ungelesen; löscht zugleich `MSGFLAG_UNSENT` |

Das letzte ist nicht optional: ohne gelöschtes `MSGFLAG_UNSENT` zeigt Outlook die Nachricht als
unversandten Entwurf ohne Zeitstempel.

Auch **Graph** übernimmt diese Eigenschaften und überschreibt sie nicht: Die angeforderten
Zeitpunkte erscheinen als `receivedDateTime`. Eine Nachricht ohne diese Eigenschaften trägt
dagegen den Zeitpunkt des Anlegens.

Die Anlage besteht aus **Zufallsdaten**, nicht aus Nullbytes. Eine Datei voller Nullen wird beim
Transport und in der Datenbank weggedrückt – für einen Größentest käme dann eine falsche Zahl
heraus. Gemessen auf Exchange SE: 50 KB Füllmaterial ergeben 55.100 Byte Nachrichtengröße.

Die Nachrichten eines Tages werden über den Arbeitstag verteilt (ab 8:00), damit nicht alle
denselben Zeitstempel tragen.

## Zwei Fallen auf dem Exchange-Server

**401 beim Zugriff über den Namen des Lastausgleichs.** Läuft das Skript auf dem Exchange-Server
selbst, sperrt Windows den Zugriff über einen anderen Namen als den Computernamen
(NTLM-Loopback). Dann `-EwsUrl` mit dem Servernamen angeben.

**„Connection did not succeed. Try again later."** Das liest sich wie ein Netzwerkproblem, heißt
aber meist fehlende Berechtigung. Das Skript erkennt beide Fälle und nennt die Ursache samt
passendem Befehl.

## Herkunft

Nach `Populate-TestMailboxByDate.ps1` von Joe Palarchio, neu geschrieben: ohne hartcodierte
DLL-Pfade und ohne Secret im Code, Exchange Online über Graph statt EWS, Zufallsdaten statt
Nullbytes, Impersonation optional, mit Löschweg.
