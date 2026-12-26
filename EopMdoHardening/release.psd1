@{
    Main         = 'Invoke-EopAudit.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Audit- und Hardening-Skript samt Checkliste und Guide. Benötigt das Modul ExchangeOnlineManagement ab 3.6.0.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.2'
    Changes      = @(
        'Oberfläche, Statusmeldungen und der HTML-Bericht sind jetzt zweisprachig (Deutsch/Englisch).'
        'Unverändert bleiben die Prüflogik, die Bewertungen, die Soll-Werte, die Richtlinien- und Feldnamen, die CSV-Spalten und die Befund-IDs - nur die lesbaren Texte sind übersetzt.'
        'Die Sprache richtet sich automatisch nach der Windows-Anzeigesprache (Deutsch, sonst Englisch).'
        'Die Titelzeile der Konsole zeigt die Blog-Adresse blog.zarenko.net.'
        'Es ist nichts zu tun; die Sprache wird beim Start automatisch gewählt.'
    )
}
