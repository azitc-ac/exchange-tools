@{
    Main         = 'Populate-TestMailbox.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    # Ohne Exe muss das Release den Ordner als Archiv ausliefern, sonst wäre es leer.
    Bundle       = $true
    Notes        = 'Füllt ein Postfach mit rückdatierten Testnachrichten - Exchange Server über EWS, Exchange Online über Graph. Zum Prüfen von Retention Policies, OST-Zwischenspeicherung und Kontingenten.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Ohne Parameter fragt das Skript Ziel und Mengenprofil ab, zeigt den Umfang und fragt vor dem Schreiben nach.'
        'Am Ende steht der Befehl zum Aufräumen.'
        '-Remove löscht nur Nachrichten mit dem vollständigen eigenen Betreff und nennt, was sich nicht löschen ließ.'
    )
}
