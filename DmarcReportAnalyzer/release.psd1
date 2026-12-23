@{
    Main         = 'Invoke-DmarcReportAnalyzer.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Wertet DMARC-Aggregate-Reports aus Ordner, Gruppenpostfach oder Postfach aus und schreibt einen HTML-Bericht samt CSV. Je auffälliger Quelle Einzelheiten (Tag, Melder, Empfängerdomain, Selektor, Grund), Microsoft 365 auch über die Adressbereiche erkannt, mit -MessageTrace die passenden Mails aus dem Message Trace. Anmeldung im Browser (PKCE), mit -UseDeviceCode per Gerätecode. Braucht kein Modul, nur -MessageTrace nutzt ExchangeOnlineManagement.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.4.0'
    Changes      = @(
        'Der Bericht beginnt mit einem Fazit und fasst je Ursache zusammen statt je IP-Adresse. Er nennt, ob die Ursache auf der eigenen Seite, beim Empfänger oder unklar liegt.'
        'Neu: Abgleich auffälliger Mails mit dem eigenen Message Trace, mit -MessageTrace oder nach Zustimmung. Dafür ist das Modul ExchangeOnlineManagement ab 3.7.0 nötig.'
        'Neu: Der Bericht nennt die Lücke bei Subdomains, wenn sp schwächer ist als p.'
        'Der Verlauf je Tag zeigt immer den ganzen Zeitraum.'
        'Ohne Parameter fragt das Skript die nötigen Angaben ab, -Path nimmt auch eine einzelne Datei.'
        'Verhaltensänderung: Die Texte in der CSV-Spalte „Auffaellig“ sind neu, am Ende stehen zusätzlich SubPolicy, TraceStatus und TraceGrund.'
    )
}
