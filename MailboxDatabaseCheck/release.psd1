@{
    Main         = 'Test-MailboxDatabaseEmpty.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe, Exitcode und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Prüft, ob eine Postfachdatenbank leer ist, und schlägt für jeden Rest den Befehl zum Entfernen vor. In der Exchange-Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Eine Datenbank gilt nur als leer, wenn jede Abfrage beantwortet ist. Sonst steht dort „NICHT PRÜFBAR“ mit Grund.'
        'Verhaltensänderung: neuer Exitcode 3 für nicht prüfbar.'
        'Ohne Parameter fragt das Skript, welche Datenbank geprüft werden soll.'
    )
}
