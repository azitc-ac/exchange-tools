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
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: Reiter „Message search“. Er findet Mails nach Absender, Empfänger, Betreff, Message-ID oder Client-IP über alle Exchange-Server.'
        'Je Mail steht das Ergebnis im Klartext, darunter ihr Weg mit Millisekunden in der tatsächlichen Reihenfolge.'
        'Doppelklick auf Message-ID, Absender, Empfänger, Betreff oder IP sucht danach. Zurück und Vor gehen ohne erneutes Lesen.'
        'Zellen und Zeilen kopieren, Spalten ein- und ausblenden, alle Protokollfelder anzeigen, CSV-Export.'
        '„All Exchange servers“ trägt die Protokollordner aller Server aus dem Active Directory ein.'
        'Kommas innerhalb eines Feldes verschieben keine Spalten mehr, Zahlen sortieren als Zahlen, gesperrte Ordner werden genannt.'
    )
}
