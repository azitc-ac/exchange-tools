@{
    Main         = 'Invoke-EopAudit.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Audit- und Hardening-Skript samt Checkliste und Guide. Benötigt das Modul ExchangeOnlineManagement ab 3.6.0.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.0'
    Changes      = @(
        'Neu: Vor -Execute werden die bisherigen Werte in eine JSON-Datei gesichert. Lässt sich ein Wert nicht lesen oder die Sicherung nicht schreiben, wird nichts geändert. Der Rückweg steht im README.'
        'Neu: Die Vorschau zeigt je Einstellung Ist und Soll. Geändert wird nur, was abweicht.'
        'Verhaltensänderung: -Execute zeigt zuerst die Vorschau und fragt dann nach.'
        'Von Microsoft verwaltete Policies (Built-In, Standard, Strict) werden ausgelassen und genannt.'
        'Audit: SPF wird nach dem tatsächlichen Ende des Eintrags bewertet, mehrere SPF- oder DMARC-Einträge werden gemeldet, p=reject mit schwächerem sp zählt nicht mehr als vollständiger Schutz.'
        'Audit: Gescheiterte Abfragen stehen als „Nicht prüfbar“ im Bericht statt als OK. DKIM wird je Domäne mit Status bewertet.'
        'Verhaltensänderung: Texte in der CSV-Datei haben jetzt Umlaute. Filter auf Kategorien oder Hinweise bitte anpassen; Spaltennamen und der Wert „Nicht pruefbar“ sind unverändert.'
        'Guide und Checkliste nennen je Prüfpunkt die Empfehlung direkt. Die Checkliste hat dadurch eine Spalte weniger.'
        'Vor -Execute immer zuerst die Vorschau ansehen.'
    )
}
