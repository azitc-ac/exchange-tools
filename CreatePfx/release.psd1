@{
    Main         = 'New-PfxFile.ps1'
    # Kein Exe-Eintrag: Das Fenster lädt seine Funktionen per Parser aus der eigenen .ps1 in einen
    # Hintergrund-Runspace. In einer ps2exe-EXE gibt es diese Datei nicht.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Läuft auf jedem Windows-Rechner mit Windows PowerShell 5.1, braucht weder Exchange noch OpenSSL.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Neu: -TestPfx bzw. Reiter "Check existing PFX" prüft eine vorhandene PFX: Schlüssel, Schlüssellänge, Ablauf, EKU, Kette, SHA1 und SAN, je Punkt OK, WARN oder ERROR mit Abhilfe.'
        'Fehlt der SAN oder steht der CN nicht darin, warnt das Werkzeug deutlich, auch beim Erzeugen und bei "Check only".'
        'Hinweis zur Verwendung als SMTP-Zertifikat gegenüber Exchange Online (TlsCertificateName, TlsSenderCertificateName).'
    )
}
