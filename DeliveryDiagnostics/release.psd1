@{
    Main         = 'Test-MailboxDelivery.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Mehrere Skripte zur Zustelldiagnose. Auf einem Exchange-Server in der Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Neu: Start-DeliveryDiagnostics.ps1 führt über ein Menü nach Anliegen zum passenden Skript.'
        'Neu: Test-MailboxDelivery schreibt das Ergebnis zusätzlich in eine Textdatei (-OutFolder).'
        'Behoben: Get-SmtpTlsCertificate zeigt das Zertifikat der Gegenstelle wieder an.'
        'Behoben: Laufende Dienste und fehlende Back-Pressure-Ereignisse auf entfernten Servern gelten nicht mehr als Störung, Routinemeldungen der Exchange-Überwachung auch nicht.'
        'Gescheiterte Abfragen stehen mit Grund als „nicht prüfbar“ in der Ausgabe statt als OK.'
        'Ohne Parameter fragen die Skripte die nötigen Angaben ab.'
    )
}
