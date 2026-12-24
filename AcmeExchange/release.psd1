@{
    Main         = 'AcmeExchangeSetup.ps1'
    Exe          = 'Setup.exe'
    Title        = 'Exchange ACME Certificate Setup'
    Description  = 'Setup und Verwaltung der Zertifikatserneuerung'
    RequireAdmin = $true
    Icon         = 'icon.ico'
    SmokeTest    = $false
    SmokeSkipGrund = 'fordert erhoehte Rechte an (UAC-Dialog)'
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Das ZIP vollständig entpacken: Setup.exe braucht Invoke-AcmeExchangeCert.ps1 und lib\ im selben Ordner. Auf einem Exchange-Server mit erhöhten Rechten starten.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.1'
    Changes      = @(
        'Die geplante Aufgabe startet aus C:\Program Files\AcmeExchange statt aus dem entpackten Ordner. Zu tun: Aufgabe einmal neu anlegen.'
        'Vor dem Installieren und vor dem Anlegen der Aufgabe nennt das Fenster Postfachserver, die in der Liste fehlen.'
        'Ohne Empfänger für Warnmails fragt das Fenster nach, bevor es weitergeht.'
        'Einrichtung, Zertifikatslauf und PFX-Import laufen im Fenster statt in einer Konsole. Am Ende steht, ob es geklappt hat.'
        'Behoben: Bei anderen DNS-Anbietern als Azure zeigte Schritt 1 den Text für Azure, und die Aufgabe ließ sich ohne Zugangsdaten anlegen.'
        'Behoben: War ein Server nicht erreichbar, installierte jeder weitere Lauf auch auf den fertigen Servern neu, mit iisreset. Die Fehlermeldung nennt fertige und offene Server.'
    )
}
