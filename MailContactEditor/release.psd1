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
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Neu: Die Oberfläche ist jetzt zweisprachig, Deutsch und Englisch. Die Sprache richtet sich automatisch nach der Windows-Anzeigesprache (Deutsch auf deutschem Windows, sonst Englisch).'
        'Neu: Die Blog-Adresse blog.zarenko.net steht in der Titelzeile des Hauptfensters.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
