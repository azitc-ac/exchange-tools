@{
    Main         = 'Get-ExchangeDocumentation.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Schreibt die Organisation als CSV heraus - je ein Skript für on-premises und Exchange Online.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.2.0'
    Changes      = @(
        'Die Fortschritts- und Abschlussmeldungen beider Skripte (on-premises und Exchange Online) erscheinen jetzt auf Deutsch oder Englisch. Der Inhalt der erzeugten Dateien bleibt unverändert: CSV-Spalten, Feld- und Typnamen, Zustandswerte wie YES/NO/NOT DETERMINED und die Dateinamen sind weiterhin englisch, damit die Dokumentation vergleichbar bleibt.'
        'Die Blog-Adresse blog.zarenko.net steht in der Titelzeile des Konsolenfensters.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
