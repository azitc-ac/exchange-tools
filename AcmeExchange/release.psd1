@{
    Main         = 'AcmeExchange.ps1'
    Exe          = 'AcmeExchange.exe'
    Title        = 'AcmeExchange'
    Description  = 'Zertifikate für Exchange Server einrichten und erneuern'
    RequireAdmin = $true
    Icon         = 'icon.ico'
    # Steckt in der EXE. Der Ordner ist nur für Administratoren beschreibbar.
    Package      = @{
        Name   = 'AcmeExchange.pkg'
        Folder = '%ProgramFiles%\AcmeExchange'
        Files  = @('Invoke-AcmeExchangeCert.ps1', 'lib', 'LICENSE', 'THIRD-PARTY-NOTICES.md', 'icon.ico')
    }
    SmokeTest    = $false
    SmokeSkipGrund = 'fordert erhöhte Rechte an (UAC-Dialog) und schreibt nach C:\Program Files'
    Artifacts    = @('AcmeExchange.exe')
    Bundle       = $true
    Notes        = 'AcmeExchange.exe auf einem Exchange-Server mit erhöhten Rechten starten, mehr braucht es nicht. Das ZIP enthält dasselbe als Skripte, auch für die Kommandozeile.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '2.0.0'
    Changes      = @(
        'Eine einzelne Datei: AcmeExchange.exe ersetzt Setup.exe samt entpacktem Ordner. Die Programmdateien liegen unter C:\Program Files\AcmeExchange, dort darf nur ein Administrator schreiben.'
        'Zu tun beim Umstieg von 1.x: AcmeExchange.exe auf dem Server mit der geplanten Aufgabe starten und in der Übersicht auf „Umstellen“ klicken. Bis dahin läuft nachts die alte Version weiter. Einstellungen, Namen, Zertifikat und Azure-App bleiben, danach nennt die Seite den Ordner, der weg darf.'
        'Ein Assistent führt in sechs Schritten zum Zertifikat, mit einer eigenen PFX-Datei in fünf. Server, Namen und DNS-Anbieter liest er aus. Der Probelauf ändert an den Servern nichts.'
        'Die Zusammenfassung nennt vorher, was passiert: neues Zertifikat oder nur Einstellungen, Server, Connectors und die alten Zertifikate mit Aussteller und Fingerabdruck.'
        'Eine Übersicht zeigt mit Ampel, ob Server, Erneuerung, Aufgabe, Warnmails und der Zugang zum DNS in Ordnung sind, und was zu tun ist.'
        'Schlägt etwas fehl, steht da, was in diesem Lauf an den Servern geändert wurde und was du tun kannst. „Wiederholen“ berührt fertige Server nicht und bestellt kein zweites Zertifikat.'
        'Deutsch und Englisch, umschaltbar unten links.'
        'Behoben: Geänderte Namen oder ein anderer DNS-Anbieter wirkten bei der Erneuerung nicht, solange es ein altes Zertifikat gab.'
        'Behoben: War ein Server nicht erreichbar, brachen Status und tägliche Prüfung ganz ab. Jetzt wird er mit Grund genannt, die übrigen werden normal geprüft, und die Mail heißt nicht mehr „läuft bald ab“.'
        'Behoben: Ein Stern und ein davon abgedeckter Einzelname zusammen führten zu einer unklaren Ablehnung durch Let''s Encrypt. Das wird jetzt vor der Bestellung gemeldet.'
        'Für Skripte: -Renew -PlanOnly nennt, ob ein neues Zertifikat nötig ist. -Discover, -Events und -DnsOnly sind neu.'
    )
}
