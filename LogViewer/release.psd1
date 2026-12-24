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
    ChangesVersion = '3.3.0'
    Changes      = @(
        'Zeilen mit Warnungen sind jetzt von selbst gelb, Zeilen mit Fehlern rot. Der Schalter in der Werkzeugleiste stellt das ab und wird gemerkt.'
        'Neu: „Eigene Farben…“ verknüpft einen Text deiner Wahl mit einer Farbe, zum Beispiel STARTTLS mit Blau. Das gilt in jedem Format und bleibt gespeichert.'
        'Nach dem Öffnen richten sich die Spalten nach ihrem Inhalt, höchstens 40 % der Fensterbreite.'
        'Behoben: Das Eintragen der Dateitypen löschte bei .log, .csv und .txt die Einträge anderer Programme unter „Öffnen mit“. Zu tun: Fehlt dort ein Programm, einmal über „Andere App auswählen“ neu wählen.'
    )
}
