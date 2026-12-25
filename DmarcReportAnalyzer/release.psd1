@{
    Main         = 'Invoke-DmarcReportAnalyzer.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Wertet DMARC-Aggregate-Reports aus Ordner, Gruppenpostfach oder Postfach aus und schreibt einen HTML-Bericht samt CSV. Je auffälliger Quelle Einzelheiten (Tag, Melder, Empfängerdomain, Selektor, Grund), Microsoft 365 auch über die Adressbereiche erkannt, mit -MessageTrace die passenden Mails aus dem Message Trace. Anmeldung im Browser (PKCE), mit -UseDeviceCode per Gerätecode. Braucht kein Modul, nur -MessageTrace nutzt ExchangeOnlineManagement.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.5.0'
    Changes      = @(
        'Jede Domäne beginnt mit einer Gesamteinordnung („Insgesamt: … steht sauber bzw. Handlungsbedarf, so viele Punkte offen“).'
        'Neu: Zu jeder Richtlinien-Empfehlung ein „Nächster Schritt“ mit konkretem DNS-Eintrag – welcher _dmarc-Eintrag und was daran zu ändern ist.'
        'Neu: aufklappbare „Technische Details“ je Domäne mit der Ausrichtung (adkim/aspf, relaxed oder strict) und der vollen veröffentlichten Richtlinie.'
        'Eine niedrige Pass-Quote wird nur noch rot dargestellt, wenn wirklich Mail abgewiesen wurde; bei harmlosen Weiterleitungen bleibt sie gelb.'
        'Fehlerbehebung: Ein Abbruch endet mit einer klaren Meldung statt mit einem rohen PowerShell-Stacktrace.'
        'Fehlerbehebung: Die Ausrichtung (adkim/aspf) wurde intern verworfen und immer als „relaxed“ angezeigt – jetzt korrekt.'
        'Sind die neuesten Reports älter als 400 Tage, sagt das Werkzeug das, statt wortlos nichts zu finden.'
        'Die CSV enthält zusätzlich Np, Adkim und Aspf.'
    )
}
