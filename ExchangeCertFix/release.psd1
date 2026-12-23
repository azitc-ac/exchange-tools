@{
    Main         = 'Repair-ExchangeSmtpCertificate.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Hilfsskripte für Zertifikatsprobleme. Auf dem betroffenen Exchange-Server in der Verwaltungsshell ausführen.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Remove-SupersededExchangeCertificate bricht ab, wenn altes und neues Zertifikat vertauscht sind, das alte noch benutzt wird oder sich die Verweise nicht prüfen lassen.'
        'Repair-ExchangeSmtpCertificate nennt nicht prüfbare Punkte und ändert nichts, was von einer gescheiterten Abfrage abhängt.'
        'Gültige andere Bindungen an Connectoren bleiben unberührt.'
        'PFX-Kennwörter stehen nicht mehr auf der Befehlszeile. certutil fragt das Kennwort im Ausweichweg selbst ab.'
        'Ohne Parameter fragen die Skripte die nötigen Angaben ab. Ohne Bediener wird nichts gelöscht.'
    )
}
