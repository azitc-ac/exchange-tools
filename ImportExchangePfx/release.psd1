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
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Die Oberfläche spricht jetzt Deutsch und Englisch. Die Sprache richtet sich automatisch nach der Windows-Anzeigesprache.'
        'Die Blog-Adresse blog.zarenko.net steht in der Titelzeile der Dialoge.'
    )
}
