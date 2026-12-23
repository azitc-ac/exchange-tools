@{
    Main         = 'Test-HybridFreeBusy.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug fuer die Exchange-Verwaltungsshell gewinnt nichts
    # durch eine EXE - Parameter, Ausgabe, Exitcode und CSV bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Prüft auf dem Exchange-Server Schritt für Schritt, was Frei/Gebucht von on-premises nach Exchange Online braucht: Dedicated Hybrid App, Build, Override, AuthServer, Token, Graph oder EWS, Erreichbarkeit, EWS-Log. Nur lesend, in der Exchange-Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Ohne Parameter fragt das Skript die nötigen Angaben ab und nennt danach den fertigen Befehl.'
        'Eine Ergebniszeile fasst zusammen, was in Ordnung, gescheitert oder nicht geprüft ist.'
        'Eine gescheiterte Abfrage gilt nicht mehr als leere Antwort. Das neueste EWS-Protokoll wird am Dateinamen erkannt.'
    )
}
