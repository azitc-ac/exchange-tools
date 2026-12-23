# import-ExchangePFX

Der immer gleiche Handgriff: PFX auswählen, Kennwort eingeben, Zertifikat auf dem lokalen Server
importieren. Spart das Tippen von `[System.IO.File]::ReadAllBytes(...)` auf der Konsole.

## Starten

`ImportExchangePfx.exe` aus dem [Release](https://github.com/azitc-ac/exchange-tools/releases) starten,
oder das Skript mit „Mit PowerShell ausführen“ bzw. in der Exchange Management Shell:

```powershell
.\import-ExchangePFX.ps1
.\import-ExchangePFX.ps1 -PfxPath C:\Temp\mail.pfx   # ohne Dateidialog
```

Administratorrechte fordert das Werkzeug selbst an. Der Ablauf:

1. Datei wählen.
2. Kennwort eingeben (der Benutzername darin wird nicht verwendet). Passt es nicht, fragt das
   Werkzeug noch einmal. Eine Datei ohne privaten Schlüssel wird abgelehnt.
3. Name, Ablauf und Fingerabdruck prüfen und bestätigen. Vorgabe ist Nein: Vorher ändert sich nichts.

Importiert wird mit `-PrivateKeyExportable $true`, damit sich das Zertifikat später auf weitere
Server verteilen lässt.

## Danach

Das Zertifikat ist importiert, aber noch keinem Dienst zugewiesen. Der zweite Schritt bleibt
bewusst von Hand, weil `Enable-ExchangeCertificate` bei SMTP den Dienstneustart und die Bindung an
die Connectoren berührt. Der fertige Befehl steht in der Abschlussmeldung und liegt in der
Zwischenablage:

```powershell
Get-ExchangeCertificate | Format-List Thumbprint, Subject, NotAfter, Services
Enable-ExchangeCertificate -Thumbprint <Fingerabdruck> -Services IIS,SMTP
```

Für den vollständigen, unbeaufsichtigten Ablauf – Import auf allen Servern, Zuweisung, Protokoll –
gibt es in diesem Repo [AcmeExchange](../AcmeExchange/) mit dem Schalter `-ImportPfx`.

Für das selbstsignierte Standard-SMTP-Zertifikat und Fälle, in denen das neue Zertifikat nicht benutzt
wird, ist [ExchangeCertFix](../ExchangeCertFix/) da.

## Voraussetzungen

Exchange-Verwaltungsshell auf dem Zielserver. Das Skript lädt das Snap-In selbst nach und
importiert immer auf `$env:COMPUTERNAME`.
