@{
    Main         = 'New-PfxFile.ps1'
    # Kein Exe-Eintrag: Das Fenster lädt seine Funktionen per Parser aus der eigenen .ps1 in einen
    # Hintergrund-Runspace. In einer ps2exe-EXE gibt es diese Datei nicht.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Läuft mit Windows PowerShell 5.1 oder PowerShell 7, braucht weder Exchange noch OpenSSL. Das Fenster braucht Windows.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: -TestPfx bzw. Reiter "Check existing PFX" prüft eine vorhandene PFX: Schlüssel, Schlüssellänge, Ablauf, EKU, Kette, SHA1 und SAN, je Punkt OK, WARN oder ERROR mit Abhilfe. Exit-Code 0 OK, 2 WARN, 1 ERROR oder Abbruch.'
        'Fehlt der SAN oder steht der CN nicht darin, warnt das Werkzeug deutlich, auch beim Erzeugen und bei "Check only". Steht *.domain.tld ohne domain.tld im SAN, kommt ein Hinweis.'
        'Ohne -PfxPassword fragt das Werkzeug zweimal nach und bricht ohne Bediener ab, statt eine PFX ohne Kennwort zu schreiben. Eine vorhandene Zieldatei ersetzt es nur mit -Force.'
        'Relative Pfade gelten ab dem aktuellen PowerShell-Ordner. PEM-codierte .p7b werden gelesen. Erzeugen geht auch unter PowerShell 7.'
        'Die Kettenmeldung unterscheidet ein fehlendes Zwischenzertifikat von einem hier unbekannten Stamm; beim Prüfen nimmt -ChainPath den Stamm einer privaten CA an.'
        'Neu -NoAutoChain, auch mit -File nutzbar. Klare Meldungen bei EC-Schlüsseln und fehlender Passphrase (-KeyPassword). Get-Help beschreibt jeden Parameter.'
        'Hinweis zur Verwendung als SMTP-Zertifikat gegenüber Exchange Online (TlsCertificateName, TlsSenderCertificateName).'
    )
}
