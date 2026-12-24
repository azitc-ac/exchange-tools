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
    ChangesVersion = '2.1.0'
    Changes      = @(
        'Neue Warnung, wenn Exchange Namen benutzt, die im Zertifikat fehlen: in der Übersicht, bei -Status und einmalig per Mail. Lässt du einen Namen im Assistenten ohne Haken, gilt er als gewollt und wird nicht mehr gemeldet.'
        'Der Assistent findet mehr Namen: autodiscover der akzeptierten Domänen, wenn der Name auf deine Exchange-Server zeigt, dazu die Namen der Connectors sowie von POP und IMAP. Bei jedem steht, wofür er benutzt wird.'
        'Neue Warnung, wenn auf einem der Server noch eine win-acme-Aufgabe aktiv ist. Sie könnte dein Zertifikat durch ein eigenes ersetzen.'
        'Einstellungen: „Namen ohne Warnung“ und ein Schalter für die win-acme-Warnung.'
        'Umstieg von 2.0: neue AcmeExchange.exe auf dem Server mit der geplanten Aufgabe starten, sie aktualisiert die Programmdateien. Deine Einstellungen bleiben.'
    )
}
