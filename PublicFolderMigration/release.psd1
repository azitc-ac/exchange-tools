@{
    Main         = 'Migrate-PublicFolders.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Migration öffentlicher Ordner per EWS. Alle Skripte des Ordners werden gebraucht; Start-PublicFolderMigration.ps1 öffnet das Fenster. Verhaltensänderung ab 1.1.0: Das Serverzertifikat wird geprüft; selbstsignierte Exchange-Zertifikate brauchen jetzt -SkipCertificateCheck (gilt nur für den Exchange-Host).'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: Start-PublicFolderMigration.ps1, ein Fenster für Vorschau, Kopieren, Umschalten des Mailflusses und Rückgängig, mit Plan vor jeder Änderung.'
        'Neu: -RollbackCutover gibt den Ordnern ihre Adressen zurück. Send-As-Rechte der Ordner stellt er nicht her.'
        'Verhaltensänderung: -MaxItemSize ist 48 MB statt 10 MB. Bisher übersprungene Elemente dazwischen kopiert der nächste Lauf nach.'
        'Verhaltensänderung: Vollzugriff auf das Postfach gibt es nur bei vollen Rechten in jedem Ordner, sonst Rechte je Ordner. Übergeordnete Ordner sind sichtbar, aber nicht lesbar.'
        '-CutoverMailflow sichert die Adressen als CSV, überträgt sie samt X500-Adresse und prüft das Ergebnis. Scheitert die Übernahme, bekommt der Ordner seine Adressen zurück.'
        '-WhatIf ändert nichts und zeigt je Ordner Anzahl und Größe. Gescheiterte und zu große Elemente werden beim nächsten Lauf erneut versucht.'
        'Das Serverzertifikat wird geprüft; selbstsignierte Exchange-Zertifikate brauchen -SkipCertificateCheck.'
        'Vor dem ersten Kopieren immer die Vorschau ansehen und mit einem kleinen Ordner beginnen.'
    )
}
