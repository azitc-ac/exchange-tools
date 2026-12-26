@{
    Main         = 'Test-MailboxDatabaseEmpty.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe, Exitcode und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Prüft, ob eine Postfachdatenbank leer ist, und schlägt für jeden Rest den Befehl zum Entfernen vor. In der Exchange-Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Statusmeldungen und Rückfragen erscheinen jetzt zweisprachig auf Deutsch oder Englisch.'
        'Die Sprache richtet sich nach der Windows-Anzeigesprache: deutsches Windows zeigt Deutsch, sonst Englisch.'
        'Die Fundtypen, die Blockiert-Werte und die vorgeschlagenen Befehle bleiben unverändert, damit Export und Weiterverarbeitung gleich bleiben.'
        'In der Titelzeile steht jetzt die Blog-Adresse blog.zarenko.net.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
