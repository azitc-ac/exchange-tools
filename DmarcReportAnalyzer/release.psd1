@{
    Main         = 'Invoke-DmarcReportAnalyzer.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Wertet DMARC-Aggregate-Reports aus Ordner, Gruppenpostfach oder Postfach aus und schreibt einen HTML-Bericht samt CSV. Je auffälliger Quelle Einzelheiten (Tag, Melder, Empfängerdomain, Selektor, Grund), Microsoft 365 auch über die Adressbereiche erkannt, mit -MessageTrace die passenden Mails aus dem Message Trace. Anmeldung im Browser (PKCE), mit -UseDeviceCode per Gerätecode. Braucht kein Modul, nur -MessageTrace nutzt ExchangeOnlineManagement.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.6.0'
    Changes      = @(
        'Ausgabe und HTML-Bericht sind jetzt zweisprachig: deutsche oder englische Oberfläche je nach Windows-Anzeigesprache. Fachbegriffe (DMARC, SPF, DKIM, p=reject) und die CSV-Spaltennamen bleiben unverändert.'
        'Die Blog-Adresse blog.zarenko.net steht jetzt in der Titelzeile des Konsolenfensters.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
