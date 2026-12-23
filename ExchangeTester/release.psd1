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
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Der Startbildschirm fragt nach dem Anliegen, Fehlschläge nennen den nächsten Schritt.'
        'Free/Busy von Exchange Online nach on-premises läuft über Microsoft Graph statt EWS.'
        'Ein Token für Exchange Online geht nur noch an Exchange Online. Vor einer Anmeldung an einem fremden Host fragt das Werkzeug nach. Zu tun: ältere Versionen durch diese ersetzen.'
        'Verhaltensänderung: OK gibt es nur noch, wenn jeder Schritt bestätigt ist. AutoDiscover zählt nur mit echten Einstellungen, Umleitungen werden verfolgt.'
        '„Verify from Exchange Online“ liefert ein Ergebnis.'
        'Die eigene App-Registrierung liegt unter „Advanced“, „On-Prem Mailbox“ ist nicht mehr vorbelegt. „Register App“ fordert weniger Rechte an.'
    )
}
