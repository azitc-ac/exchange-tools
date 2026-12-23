@{
    Main         = 'Get-ExchangeDocumentation.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Schreibt die Organisation als CSV heraus - je ein Skript für on-premises und Exchange Online.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Nicht ermittelbare Angaben stehen als NOT DETERMINED mit Grund in der Ausgabe, gesammelt in NotDetermined.csv.'
        'Behoben: Die CSV-Dateien enthalten Texte und Listen statt „System.Object[]“.'
        'Behoben: Fehler bei genau einem Postfach.'
        'Ohne Parameter fragt das Skript die nötigen Angaben ab. Ist die Organisation nicht lesbar, bricht es mit Grund ab.'
    )
}
