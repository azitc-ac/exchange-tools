# MailContactEditor

Kleiner Dialog für Exchange Online: E-Mail-Kontakt aus einer filterbaren Liste wählen,
`PrimarySmtpAddress` und `ExternalEmailAddress` ansehen und ändern. Ersetzt das übliche
`Get-MailContact | Out-GridView -PassThru` samt anschließendem `Set-MailContact` von Hand.

![Liste der E-Mail-Kontakte, synchronisierte Kontakte sind grau](images/liste.png)

## Starten

```powershell
.\Edit-MailContactAddresses.ps1 -UserPrincipalName admin@example.com
```

`-UserPrincipalName` ist optional; ohne Angabe fragt die Anmeldung nach dem Konto. Besteht in der
Sitzung schon eine aktive Verbindung zu Exchange Online, wird sie weiterverwendet und nicht neu
angemeldet. Weitere Angaben braucht es nicht: Fehlt das Modul `ExchangeOnlineManagement` oder ist es zu
alt, wird es beim Start für den angemeldeten Benutzer installiert. Bis die Liste steht, zeigt ein kleines
Fenster, was gerade geschieht.

Der Titel der Liste nennt die Organisation, mit der du verbunden bist. Prüfe ihn, wenn du mehrere Mandanten
verwaltest.

## Was sich ändert

Ansehen ändert nichts. Erst **Speichern** im Fenster mit Vorher und Nachher schreibt, und zwar:

- **in Exchange Online** am gewählten Kontakt: `EmailAddresses` samt primärer Adresse und `ExternalEmailAddress`, nur
  die geänderten Felder. Synchronisierte Kontakte lassen sich nicht ändern
- **auf diesem Rechner** vorher die bisherigen Adressen in eine CSV-Datei, siehe [Sicherung und Rückweg](#sicherung-und-rückweg)

![Fenster mit Vorher und Nachher vor dem Speichern](images/vorher-nachher.png)

Fehlt das Modul `ExchangeOnlineManagement`, installiert das Werkzeug es beim Start für den angemeldeten Benutzer.

## Ergebnis

Der Kontakt hat die neuen Adressen, die Zeile in der Liste zeigt den neu gelesenen Stand, und unten steht kurz
„✔ Kontakt … gespeichert“. Der vorige Stand liegt in der Sicherungsdatei. Lehnt Exchange die Änderung ab, nennt ein
Fenster den Grund, und der Dialog bleibt offen.

## Voraussetzungen

Windows PowerShell 5.1 und das Modul `ExchangeOnlineManagement` ab 3.6.0 (wird bei Bedarf installiert). Rechte zum Ändern von E-Mail-Kontakten, etwa über die Rolle `Mail Recipients`
(enthalten in `Organization Management` und `Recipient Management`).

## Bedienung

**Liste**

- Filterzeile über alle Spalten (Name, Alias, beide Adressen, Herkunft), filtert beim Tippen
- Die Spalte *Herkunft* unterscheidet `Cloud` und `Synchronisiert`. Synchronisierte Kontakte stammen aus dem
  lokalen Active Directory, stehen grau in der Liste und lassen sich nur ansehen, siehe unten
- `Esc` oder ✕ leert den Filter, `↓` springt in die Liste
- Doppelklick, `Enter` oder **Bearbeiten...** öffnet den Bearbeiten-Dialog; die Liste bleibt offen, mehrere
  Kontakte lassen sich nacheinander ändern. **Schließen** beendet das Werkzeug

**Bearbeiten**

- Beide Adressen werden vor dem Speichern auf gültiges Format geprüft; bei einer
  ungültigen Adresse wird nichts gespeichert. Auch `Enter` direkt im Adressfeld übernimmt die Eingabe
- **Speichern...** zeigt zuerst, was sich ändert (Vorher und Nachher) und wohin die bisherigen Werte gesichert
  werden. Erst **Speichern** in diesem Fenster ändert den Kontakt, **Abbrechen** führt zurück zum Bearbeiten
- An Exchange gehen nur die Felder, die sich tatsächlich geändert haben
- Option *Neue externe Adresse auch in EmailAddresses eintragen* (Vorgabe: an), siehe Hintergrund

**EmailAddresses direkt bearbeiten**

Der Bearbeiten-Dialog zeigt die vollständige Adress-Sammlung des Kontakts mit ihrem Typ und
lässt sie bearbeiten:

- **Hinzufügen / Ändern / Entfernen** für SMTP-Adressen. Format und Dubletten werden schon bei
  der Eingabe geprüft, nicht erst beim Speichern
- **Als primär** macht die gewählte Adresse zur primären (groß geschriebenes `SMTP:`); die
  bisherige wird automatisch zur sekundären. Es gibt damit immer genau eine primäre
- Das Feld *PrimarySmtpAddress* und die Liste halten sich gegenseitig aktuell – es kann keinen
  Zustand geben, in dem beide etwas Verschiedenes behaupten. Trägt man oben eine Adresse ein,
  die schon als sekundäre existiert, wird sie befördert statt doppelt angelegt
- **`X500:`- und `SIP:`-Einträge** werden grau angezeigt und sind gegen Ändern und Entfernen
  gesperrt. Sie stammen meist aus Migrationen; wer sie löscht, bricht Antworten auf alte
  Nachrichten und die Teams-Zuordnung. Beim Speichern gehen sie unverändert mit
- Die primäre Adresse lässt sich nicht ersatzlos entfernen – erst eine andere zur primären
  machen, dann die alte löschen

Gespeichert wird die vollständige Sammlung in einem Zug (`Set-MailContact -EmailAddresses`).
Das setzt zugleich die primäre Adresse, ein separates `-WindowsEmailAddress` ist dafür nicht nötig.

## Sicherung und Rückweg

Vor jeder Änderung schreibt das Werkzeug die bisherigen Adressen des Kontakts in eine CSV-Datei, eine Datei je
Sitzung: `Dokumente\MailContactEditor\Sicherung_<Datum>_<Uhrzeit>.csv`. Die Spalten sind Zeit, Guid, Name,
`PrimarySmtpAddress`, `WindowsEmailAddress`, `ExternalEmailAddress` und `EmailAddresses` (mehrere Adressen durch
`|` getrennt). Lässt sich die Datei nicht schreiben, etwa weil sie in Excel offen ist, wird nichts gespeichert und
eine Meldung nennt den Grund. Lehnt Exchange eine Änderung ab, steht die Zeile trotzdem in der Datei.

Zurück geht es in einer PowerShell mit Verbindung zu Exchange Online. Suche zuerst die Zeile mit dem richtigen
Kontakt und der richtigen Zeit, dann setze die alten Werte:

```powershell
$datei = "$([Environment]::GetFolderPath('MyDocuments'))\MailContactEditor\Sicherung_2026-01-15_093000.csv"
$zeilen = Import-Csv $datei -Delimiter ';' -Encoding UTF8
$zeilen | Format-Table Zeit, Name, PrimarySmtpAddress, ExternalEmailAddress

$alt = $zeilen | Where-Object { $_.Name -eq 'Max Mustermann' } | Select-Object -First 1
Set-MailContact -Identity $alt.Guid -ExternalEmailAddress $alt.ExternalEmailAddress -EmailAddresses ($alt.EmailAddresses -split '\|')
```

`-First 1` nimmt den ältesten Stand der Sitzung, `-Last 1` den vor der letzten Änderung. Die Adressen werden
vollständig ersetzt: Was nach der Sicherung dazukam, entfällt.

## Synchronisierte Kontakte

Kontakte, die Entra Connect oder Cloud Sync aus dem lokalen Active Directory überträgt (`IsDirSynced`), werden dort
verwaltet. Ändere sie auf dem lokalen Exchange-Server mit `Set-MailContact` oder im Exchange Admin Center; die nächste
Synchronisierung überträgt die Änderung. Soll ein Kontakt künftig in der Cloud verwaltet werden, beschreibt Microsoft
die [Übertragung der Source of Authority für Kontakte](https://learn.microsoft.com/entra/identity/hybrid/how-to-user-source-of-authority-configure#configure-contact-soa).

## Hintergrund

`Set-MailContact` kennt in Exchange Online keinen Parameter `-PrimarySmtpAddress`. Das Skript setzt
die primäre Adresse deshalb über die vollständige `EmailAddresses`-Sammlung mit genau einem groß
geschriebenen `SMTP:`-Eintrag; Exchange zieht `PrimarySmtpAddress` daraus mit. Die bisherige
primäre Adresse bleibt als Zusatzadresse (`smtp:`) erhalten.

`ExternalEmailAddress` ist das Zustellziel, `EmailAddresses` sind die Adressen, unter denen
Exchange den Kontakt erkennt. Eine geänderte externe Adresse landet deshalb nicht von selbst in
`EmailAddresses`. Die Option im Dialog trägt sie zusätzlich ein – sinnvoll, wenn Mails an genau
diese Adresse im Tenant als Kontakt aufgelöst werden sollen.
