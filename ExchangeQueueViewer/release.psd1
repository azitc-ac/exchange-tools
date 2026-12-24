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
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: Unter der Liste steht der vollständige letzte Fehler der gewählten Warteschlange, markierbar und kopierbar. In der Liste zeigt ihn ein Tooltip.'
        'Neu: „Copy Last Error“ und „Copy Row“ im Kontextmenü der Warteschlangen und der Nachrichten.'
        'In den Nachrichtendetails lässt sich jeder Text markieren und kopieren.'
        'Ein Rechtsklick wählt die Zeile unter der Maus. Vorher galt das Kontextmenü für die zuvor markierte Zeile.'
    )
}
