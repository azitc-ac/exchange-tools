@{
    Main         = 'Invoke-EopAudit.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Audit- und Hardening-Skript samt Checkliste und Guide. Benötigt das Modul ExchangeOnlineManagement ab 3.6.0.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.1'
    Changes      = @(
        'Korrektur: ASO-04 verlangt für die automatische Weiterleitung nach extern jetzt Off. Automatic gilt nicht mehr als OK, weil der Wert in älteren Organisationen On bedeuten kann.'
        'Verhaltensänderung: -Execute setzt AutoForwardingMode auf Off statt auf Automatic. Off stoppt auch gewollte Weiterleitungen nach extern.'
        'Zu tun: Audit erneut ausführen. Steht ASO-04 auf Automatic, gewollte Weiterleitungen erfassen, dafür eine eigene ausgehende Richtlinie nur für diese Postfächer anlegen und in den übrigen Richtlinien Off setzen.'
        'Guide und Checkliste nennen Off als Empfehlung.'
    )
}
