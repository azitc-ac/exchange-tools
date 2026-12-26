@{
    Main         = 'ExchangeTester.ps1'
    Exe          = 'ExchangeTester.exe'
    Title        = 'Exchange Tester'
    Description  = 'AutoDiscover, MRS-Proxy, Hybrid-Endpunkte und Frei/Gebucht prüfen'
    SmokeTest    = $true
    Artifacts    = @('ExchangeTester.exe')
    Bundle       = $true
    Notes        = 'Nimmt bewusst die Sicht des Clients ein und läuft deshalb auch auf einem Arbeitsplatzrechner ohne Exchange.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Die Oberfläche spricht jetzt Deutsch und Englisch: Fenstertitel, Schaltflächen, Beschriftungen, Spaltenköpfe, Kontextmenüs, QuickInfos, Dateidialoge und Meldungsfenster.'
        'Die Blog-Adresse blog.zarenko.net steht in der Titelzeile des Startfensters.'
        'Die diagnostischen Protokoll- und XML-Ausgaben, die Ergebniszeilen und die Prüfcodes (PASS, FAIL, WARN, INFO, SKIP) bleiben wie bisher englisch; die Anmelde- und Gerätecode-Dialoge ebenfalls.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
