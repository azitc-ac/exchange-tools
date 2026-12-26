@{
    Main         = 'New-PfxFile.ps1'
    # Kein Exe-Eintrag: Das Fenster lädt seine Funktionen per Parser aus der eigenen .ps1 in einen
    # Hintergrund-Runspace. In einer ps2exe-EXE gibt es diese Datei nicht.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Läuft mit Windows PowerShell 5.1 oder PowerShell 7, braucht weder Exchange noch OpenSSL. Das Fenster braucht Windows.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Das Fenster und die interaktiven Abfragen erscheinen auf Deutsch oder Englisch, je nach Anzeigesprache von Windows; die Titelzeile nennt blog.zarenko.net.'
        'Die Prüfergebnisse, das Protokoll und die Exit-Codes bleiben in jeder Sprache gleich, damit Skripte und Auswertungen unverändert weiterlaufen.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
