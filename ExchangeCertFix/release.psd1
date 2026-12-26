@{
    Main         = 'Repair-ExchangeSmtpCertificate.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Hilfsskripte für Zertifikatsprobleme. Auf dem betroffenen Exchange-Server in der Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.4.0'
    Changes      = @(
        'Beide Skripte geben Diagnose, Rückfragen und Meldungen jetzt auf Deutsch oder Englisch aus, je nach Windows-Anzeigesprache.'
        'Exchange-Fachbegriffe, Cmdlets, Zertifikats- und Dienstkennungen bleiben unverändert englisch.'
        'In der Titelzeile des Konsolenfensters steht jetzt die Blog-Adresse blog.zarenko.net.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
