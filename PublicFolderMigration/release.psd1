@{
    Main         = 'Migrate-PublicFolders.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Migration öffentlicher Ordner per EWS. Alle Skripte des Ordners werden gebraucht; Start-PublicFolderMigration.ps1 öffnet das Fenster. Verhaltensänderung ab 1.1.0: Das Serverzertifikat wird geprüft; selbstsignierte Exchange-Zertifikate brauchen jetzt -SkipCertificateCheck (gilt nur für den Exchange-Host).'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.4.0'
    Changes      = @(
        'Ausgabe, Oberfläche und Rückfragen aller Skripte sind jetzt zweisprachig (Deutsch und Englisch).'
        'Das Fenster und die Stapel- und Einzelskripte tragen die Blog-Adresse blog.zarenko.net in der Titelzeile.'
        'Exchange-Fachbegriffe, Cmdlets, Statuscodes, Feldnamen der Berichte und erzeugte Postfach-/Batchnamen bleiben unverändert englisch.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
