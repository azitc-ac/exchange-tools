@{
    Main         = 'Populate-TestMailbox.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    # Ohne Exe muss das Release den Ordner als Archiv ausliefern, sonst wäre es leer.
    Bundle       = $true
    Notes        = 'Füllt ein Postfach mit rückdatierten Testnachrichten - Exchange Server über EWS, Exchange Online über Graph. Zum Prüfen von Retention Policies, OST-Zwischenspeicherung und Kontingenten.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Oberfläche jetzt auf Deutsch und Englisch, mit automatischer Sprachwahl nach der Windows-Anzeigesprache.'
        'Die Blog-Adresse blog.zarenko.net steht in der Titelzeile des Konsolenfensters.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
