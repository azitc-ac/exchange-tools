@{
    Main         = 'Exchange Queue Viewer replacement.ps1'
    Exe          = 'ExchangeQueueViewer.exe'
    Title        = 'Exchange Queue Viewer'
    Description  = 'Warteschlangen und Nachrichten ansehen und bearbeiten'
    RequireAdmin = $true
    SmokeTest    = $true
    Artifacts    = @('ExchangeQueueViewer.exe')
    Bundle       = $true
    Notes        = 'Gehört auf einen Exchange-Server: braucht die Exchange-Verwaltungsshell und erhöhte Rechte.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        '„Suspend Queue“ fragt vorher nach und nennt die betroffenen Warteschlangen.'
        '„Delete All Messages“ fragt mit eigenem Dialog, der NDR ist ein Häkchen. Erfasst werden auch mehr als 1000 Nachrichten.'
        'Aktionen gelten für alle markierten Einträge, Fehler werden je Eintrag genannt.'
        'Der EML-Export kommt ohne geplante Aufgabe aus und erreicht auch Nachrichten auf anderen Servern.'
        'Die Nachrichtenliste zeigt die Empfänger, und die Auswahl bleibt beim Aktualisieren erhalten.'
    )
}
