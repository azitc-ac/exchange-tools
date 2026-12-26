@{
    Main         = 'Exchange Log Analyzer.ps1'
    Exe          = 'ExchangeLogAnalyzer.exe'
    Title        = 'Exchange Log Analyzer'
    Description  = 'SMTP-, Tracking- und IIS-Protokolle auswerten, einzelne Mails suchen und ihren Weg über alle Server zeigen'
    SmokeTest    = $true
    Artifacts    = @('ExchangeLogAnalyzer.exe')
    Bundle       = $true
    Notes        = 'Wertet Protokolldateien aus und braucht dafür keine Exchange-Verbindung - läuft auch auf einem Arbeitsplatz.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Neu: eine dauerhaft sichtbare Zeile zeigt, wie weit die vorhandenen Logdateien in den gewählten Ordnern zurückreichen (älteste bis neueste Datei), unabhängig vom Zeitfilter.'
        'Das Datum je Datei kommt aus dem Dateinamen (Tracking/SMTP vierstelliges Jahr, IIS u_ex… zweistellig), sonst aus der Datei-Schreibzeit.'
        'Die Oberfläche ist jetzt zweisprachig (Deutsch/Englisch): Fenster, Schaltflächen, Beschriftungen, Menüs, Spaltenüberschriften und Meldungen.'
        'Die ausgewerteten Werte, Exchange-Feld- und Servernamen sowie die Spalten der CSV-Ausgabe bleiben unverändert.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
