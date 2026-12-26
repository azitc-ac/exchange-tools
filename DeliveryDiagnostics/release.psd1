@{
    Main         = 'Test-MailboxDelivery.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Mehrere Skripte zur Zustelldiagnose. Auf einem Exchange-Server in der Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Alle Skripte der Zustelldiagnose geben jetzt wahlweise Deutsch oder Englisch aus (Menü, Prüfungen, Berichte, Rückfragen).'
        'Die Sprache richtet sich automatisch nach der Windows-Anzeigesprache: Deutsch auf deutschem Windows, sonst Englisch.'
        'Exchange-Fachbegriffe und Cmdlets bleiben englisch; Status- und Ergebnis-Codes sowie die erzeugten Dateinamen und -felder sind unverändert.'
        'Die Titelzeile des Fensters zeigt den Werkzeugnamen und die Blog-Adresse blog.zarenko.net.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
