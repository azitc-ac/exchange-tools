# ExtensionAttributeSync

> **Noch ungetestet.** Das Skript ist bisher nicht gegen ein echtes Active Directory oder Exchange Online gelaufen,
> nur gegen Attrappen. Zuerst mit `-WhatIf` und einem einzelnen Testbenutzer ausprobieren, nicht produktiv einsetzen.

Überträgt `extensionAttribute1–15` aus dem lokalen AD nach Exchange Online (`CustomAttribute1–15`), und zwar für
Postfächer, deren Exchange-Attribute in der Cloud verwaltet werden (`IsExchangeCloudManaged`). Bei ihnen kommen
Änderungen aus dem AD sonst nicht mehr in Exchange Online an.

## Starten

**Vorher** `extensionAttribute1–15` aus dem Attribute Mapping des Cloud-Sync-Jobs „EXO to AD attribute sync“
entfernen. Sonst kann der Writeback einen neuen AD-Wert mit dem alten Cloud-Wert überschreiben, bevor das Skript läuft.
Das Skript prüft das Mapping nicht.

```powershell
.\Sync-ExtensionAttributeToExo.ps1 -Identity test.user@contoso.com -WhatIf   # Vorschau für einen Benutzer
.\Sync-ExtensionAttributeToExo.ps1 -Identity test.user@contoso.com           # schreiben, mit Rückfrage
.\Sync-ExtensionAttributeToExo.ps1 -All -WhatIf                              # Vorschau für alle
```

| Parameter | Bedeutung |
|---|---|
| `-AttributeNumber` | nur bestimmte Attribute, z. B. `2,5`; Vorgabe alle 15 |
| `-MaxChanges` | Obergrenze geänderter Postfächer, Vorgabe 25; darüber schreibt das Skript nichts |
| `-AdServer` | Domänen oder Domänencontroller; Vorgabe alle Domänen des Forests |
| `-LogPath` | Pfad der CSV-Datei |
| `-AppId`, `-CertificateThumbprint`, `-Organization` | App-Anmeldung mit Zertifikat; `-Organization` als `*.onmicrosoft.com` |
| `-Confirm:$false` | ohne Rückfrage, etwa für eine geplante Aufgabe |

## Was sich ändert

**Das AD gewinnt immer.** Jede Abweichung wird in Exchange Online überschrieben, und **ein leerer Wert im AD löscht den
Wert in Exchange Online**. Werte, die nur in Exchange Online gepflegt wurden, gehen dabei verloren; die Vorschau zeigt sie.

Das Skript schreibt nie ins AD und lässt Postfächer aus, die nicht synchronisiert oder nicht cloud-verwaltet sind. Vor dem
ersten Schreiben legt es eine CSV-Datei mit altem und neuem Wert neben dem Skript an, auch bei `-WhatIf`.

## Ergebnis

Die Ausgabe ist englisch und nennt je Postfach alten und neuen Wert.

| Exitcode | Bedeutung |
|---|---|
| 0 | fertig, auch wenn nichts zu tun war |
| 1 | mindestens ein Postfach übersprungen (kein eindeutiges AD-Konto) oder nicht geschrieben, oder Abbruch |
| 2 | mehr Postfächer als `-MaxChanges`, nichts geschrieben |

## Voraussetzungen

Windows PowerShell 5.1, das Modul `ExchangeOnlineManagement` ab 3.6.0 und das AD-Modul aus den RSAT. Beide Module müssen
installiert sein. Gebraucht werden Leserechte im AD und in Exchange Online das Recht, `Set-Mailbox` auszuführen.

Offen ist, ob die App-Anmeldung die Attribute cloud-verwalteter Postfächer schreiben darf und ob das geänderte Mapping
dauerhaft bestehen bleibt. Das Verfahren ist kein von Microsoft dokumentierter Weg.

## Tests

`tests\Test-Sync.ps1` prüft Vergleich, Vorschau, Obergrenze und Fehlerfälle mit Attrappen statt AD und Exchange Online.
