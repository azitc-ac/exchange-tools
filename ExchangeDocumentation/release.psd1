@{
    Main         = 'Get-ExchangeDocumentation.ps1'
    # Kein Exe-Eintrag: ein Konsolenwerkzeug gewinnt nichts durch eine EXE -
    # Parameter, Ausgabe und Pipeline bleiben am Skript brauchbarer.
    Artifacts    = @()
    Bundle       = $true
    Notes        = 'Schreibt die Organisation als CSV heraus - je ein Skript für on-premises und Exchange Online.'
    # Neu in dieser Version; erscheint in den Release-Notizen. Mit jeder Version neu schreiben.
    ChangesVersion = '1.1.1'
    Changes      = @(
        'Behoben: In der Exchange Management Shell scheiterten die Abfragen zu Vollzugriff, Postfach- und Archivgröße, Ordnern, Gruppenmitgliedern, Ressourcen, Posteingangsregeln, Mobilgeräten und Senden als bei öffentlichen Ordnern. Zu tun: Dokumentation neu erstellen.'
        'Behoben: Senden als wird on-premises mit Get-ADPermission gelesen. Get-RecipientPermission gibt es nur in Exchange Online. Die Datei nennt zusätzlich geerbte und verweigerte Rechte.'
        'Behoben: Größen in Byte und die Gesamtgröße waren in der Exchange Management Shell leer oder 0.'
        'Die Datei Hybrid_OnPremisesOrganization.csv entfällt, die Abfrage dazu gibt es nur in Exchange Online.'
        'Exchange Online: Das eigene Konto des Postfachs (NT AUTHORITY\SELF) erscheint nicht mehr unter Senden als.'
    )
}
