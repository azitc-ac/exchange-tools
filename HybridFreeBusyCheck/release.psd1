@{
    Main         = 'Test-HybridFreeBusy.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug fuer die Exchange-Verwaltungsshell gewinnt nichts
    # durch eine EXE - Parameter, Ausgabe, Exitcode und CSV bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Prüft auf dem Exchange-Server Schritt für Schritt, was Frei/Gebucht von on-premises nach Exchange Online braucht: Dedicated Hybrid App, Build, Override, AuthServer, Token, Graph oder EWS, Erreichbarkeit, EWS-Log. Nur lesend, in der Exchange-Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Oberfläche jetzt auf Deutsch und Englisch, mit automatischer Sprachwahl nach der Windows-Anzeigesprache.'
        'Die Blog-Adresse blog.zarenko.net steht in der Titelzeile des Fensters.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
