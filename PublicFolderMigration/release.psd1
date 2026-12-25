@{
    Main         = 'Migrate-PublicFolders.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Migration öffentlicher Ordner per EWS. Alle Skripte des Ordners werden gebraucht; Start-PublicFolderMigration.ps1 öffnet das Fenster. Verhaltensänderung ab 1.1.0: Das Serverzertifikat wird geprüft; selbstsignierte Exchange-Zertifikate brauchen jetzt -SkipCertificateCheck (gilt nur für den Exchange-Host).'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.3.0'
    Changes      = @(
        'Fehlerbehebung: Werden mehrere Ordner in dieselbe Mailbox migriert, wird die Adresse des obersten Ordners zur primären (bisher die des zuletzt verarbeiteten).'
        'Schutz: Das Umschalten des Mailflusses für einen Unterordner-Pfad ohne ausdrückliches -TargetMailboxName bricht ab, statt in eine nicht vorhandene Mailbox zu schalten.'
        'Der Batch-Hinweis nennt je mailaktiviertem Ordner den vollständigen Cutover-Befehl samt -TargetMailboxName der Level-1-Mailbox.'
        'Temporärer Admin-Vollzugriff auf ein neu erstelltes Zielpostfach wird am Ende wieder entfernt.'
        'Das Batch-Skript reicht -CopyOnly, -PermissionMode und -AdditionalAdminSam an das Einzelskript durch.'
        'Zu tun: Bei früheren Migrationen prüfen, ob die primäre Adresse zum obersten Ordner gehört und ob auf einem neu erstellten Zielpostfach noch ein Admin-Vollzugriff offen steht; beides bei Bedarf von Hand korrigieren.'
    )
}
