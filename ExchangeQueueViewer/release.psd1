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
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Die Oberfläche ist jetzt zweisprachig: Fenstertitel, Knöpfe, Kontextmenüs, Dialoge und Meldungen erscheinen auf Deutsch oder Englisch.'
        'Die Sprache richtet sich nach der Windows-Anzeigesprache: deutsches Windows zeigt Deutsch, sonst Englisch.'
        'Exchange-Begriffe und die Spaltenköpfe der Warteschlangen und Nachrichten bleiben englisch, damit sie zu Exchange und zum CSV-Export passen.'
        'In der Titelzeile steht jetzt die Blog-Adresse blog.zarenko.net.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
