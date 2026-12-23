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
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Neu: Ein vorhandenes PFX lässt sich in der Oberfläche importieren. Vor dem Installieren zeigt sie Zertifikat, Server, Dienste und was entfernt wird.'
        'Neu: Das Standard-SMTP-Zertifikat bleibt auf Wunsch unverändert (Exchange.KeepDefaultSmtpCertificate). Vorgabe ist das bisherige Verhalten.'
        'Neu: -ImportPfx -PlanOnly prüft die Datei und installiert nichts.'
        'Verhaltensänderung: Ohne Parameter erscheint ein Menü statt einer sofortigen Erneuerung. Unbeaufsichtigt bricht ein Aufruf ohne Modus ab. Geplante Aufgaben sind nicht betroffen.'
        'Verhaltensänderung: Mit Staging wird nie installiert.'
        'Das PFX-Kennwort steht nie auf einer Befehlszeile, und die Prüfung einer PFX-Datei hinterlässt keinen privaten Schlüssel im Benutzerprofil.'
        'Alte Zertifikate bleiben liegen, wenn sich nicht prüfen lässt, ob sie noch gebraucht werden.'
        'Nach einem Wechsel zwischen Let''s Encrypt und PFX die geplante Aufgabe neu anlegen.'
    )
}
