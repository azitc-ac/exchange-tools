@{
    Main         = 'Migrate-PublicFolders.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Migration öffentlicher Ordner per EWS. Alle Skripte des Ordners werden gebraucht; Start-PublicFolderMigration.ps1 öffnet das Fenster. Verhaltensänderung ab 1.1.0: Das Serverzertifikat wird geprüft; selbstsignierte Exchange-Zertifikate brauchen jetzt -SkipCertificateCheck (gilt nur für den Exchange-Host).'
}
