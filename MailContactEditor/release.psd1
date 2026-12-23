@{
    Main         = 'Edit-MailContactAddresses.ps1'
    Exe          = 'MailContactEditor.exe'
    Title        = 'Mail Contact Editor'
    Description  = 'E-Mail-Kontakte in Exchange Online bearbeiten'
    SmokeTest    = $false
    SmokeSkipGrund = 'oeffnet beim Start die Anmeldung an Exchange Online'
    Artifacts    = @('MailContactEditor.exe')
    Bundle       = $true
    Notes        = 'Benötigt das Modul ExchangeOnlineManagement ab 3.6.0 auf dem Zielrechner.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: Vor dem Speichern zeigt ein Fenster Vorher und Nachher. Die bisherigen Adressen werden in eine CSV-Datei unter Dokumente\MailContactEditor gesichert, ohne Sicherung wird nicht gespeichert.'
        'Neu: Aus dem lokalen Active Directory synchronisierte Kontakte sind gekennzeichnet und nur lesbar.'
        'Behoben: Wurde ein Kontakt nach dem Laden der Liste an anderer Stelle geändert, schreibt der Dialog die alte externe Adresse nicht mehr zurück.'
        'Enter übernimmt die Eingabe, beim Start erscheint ein Ladehinweis.'
    )
}
