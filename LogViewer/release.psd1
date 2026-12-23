@{
    Main         = 'LogViewer.ps1'
    Exe          = 'LogViewer.exe'
    Title        = 'Log Viewer'
    Description  = 'Log Viewer für CSV, CMTrace, W3C und Textprotokolle'
    Icon         = 'LogViewer.ico'
    SmokeTest    = $true
    # Der erste Start fragt einmalig nach der Dateizuordnung.
    SmokeDialogTitel = 'LogViewer für Protokolldateien registrieren\?|Register LogViewer for log files\?'
    Artifacts    = @('LogViewer.exe')
    Bundle       = $true
    Notes        = 'Eigenständig - weder LogViewer.ps1 noch eine Ausführungsrichtlinie nötig.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '3.2.0'
    Changes      = @(
        'Neu: „Exchange-SMTP…“ öffnet die SMTP-Protokolle aller Exchange-Server, auf Wunsch gleich das neueste.'
        'Das Format wird bei jeder Datei neu erkannt. Ein von Hand gewählter Modus und -Mode gelten nur für diese Datei.'
        'Die Dateizuordnung öffnet LogViewer.exe, alte Einträge werden beim Start umgestellt. Der Eintrag im Kontextmenü heißt „Mit LogViewer öffnen“.'
        'Kommas in Anführungszeichen verschieben in W3C-Dateien keine Spalten mehr.'
    )
}
