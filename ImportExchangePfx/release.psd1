@{
    Main         = 'import-ExchangePFX.ps1'
    Exe          = 'ImportExchangePfx.exe'
    Title        = 'Import Exchange PFX'
    Description  = 'PFX auswählen und auf dem lokalen Server importieren'
    RequireAdmin = $true
    SmokeTest    = $true
    # Dieses Werkzeug beginnt absichtlich mit dem Dateiauswahl-Dialog - es hat keine
    # eigene Oberflaeche davor. Ohne diesen Schalter meldet build/Test-ExeSmoke.ps1
    # den Dialog als unerwartet.
    SmokeAllowDialog = $true
    Artifacts    = @('ImportExchangePfx.exe')
    Bundle       = $true
    Notes        = 'Gehört auf einen Exchange-Server: braucht die Exchange-Verwaltungsshell und erhöhte Rechte.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Das Kennwort wird vor dem Import geprüft, bei einem Tippfehler fragt das Werkzeug erneut.'
        'Vor dem Import zeigt es Name, Ablauf und Fingerabdruck und fragt nach. Ohne privaten Schlüssel wird nicht importiert.'
        'Danach liegt der Befehl für die Zuweisung an die Dienste in der Zwischenablage.'
        'Neuer Parameter -PfxPath. Fehlen Administratorrechte, startet sich das Werkzeug damit neu.'
    )
}
