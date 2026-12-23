<#
    Welches Werkzeug trägt welchen Prolog.

    Die Werkzeuge bleiben einzeln lauffähig: der Prolog wird in das Hauptskript
    einkopiert, nicht zur Laufzeit geladen. build/Sync-Prolog.ps1 schreibt ihn
    zwischen die Marker, build/Test-Prolog.ps1 meldet jede Abweichung.

    Nicht eingetragen sind Werkzeuge mit eigener, reicherer Verbindungslogik
    (EopMdoHardening: Tenant-Kontrolle, -ForceNewConnection, Connect-IPPSSession).
    Für die prüft Test-Prolog.ps1 nur, dass sie die Mindestversion erzwingen.
#>
@{
    MinimumExoModuleVersion = '3.6.0'

    # Hauptskript -> Prolog-Art
    Tools = @(
        @{ Tool = 'MailContactEditor'; Main = 'Edit-MailContactAddresses.ps1';          Prolog = 'exo' }
        @{ Tool = 'ExchangeQueueViewer'; Main = 'Exchange Queue Viewer replacement.ps1'; Prolog = 'onprem' }
        @{ Tool = 'ImportExchangePfx'; Main = 'import-ExchangePFX.ps1';                  Prolog = 'onprem' }
        @{ Tool = 'DeliveryDiagnostics'; Main = 'Get-SmtpCertificate.ps1';               Prolog = 'onprem' }
        @{ Tool = 'DeliveryDiagnostics'; Main = 'Save-DeliveryEvidence.ps1';             Prolog = 'onprem' }
        @{ Tool = 'DeliveryDiagnostics'; Main = 'Test-MailboxDelivery.ps1';              Prolog = 'onprem' }
        @{ Tool = 'ExchangeCertFix'; Main = 'Remove-SupersededExchangeCertificate.ps1';  Prolog = 'onprem' }
        @{ Tool = 'MailboxDatabaseCheck'; Main = 'Test-MailboxDatabaseEmpty.ps1';      Prolog = 'onprem' }
        @{ Tool = 'AttributeWritebackCheck'; Main = 'Test-ExchangeAttributeWriteback.ps1'; Prolog = 'exo' }
        @{ Tool = 'HybridFreeBusyCheck'; Main = 'Test-HybridFreeBusy.ps1';             Prolog = 'onprem' }
        @{ Tool = 'PublicFolderMigration'; Main = 'Migrate-PublicFolders.ps1';           Prolog = 'onprem' }
        @{ Tool = 'PublicFolderMigration'; Main = 'Migrate-PublicFolders-BatchLevel1.ps1'; Prolog = 'onprem' }
        @{ Tool = 'PublicFolderMigration'; Main = 'Start-PublicFolderMigration.ps1';     Prolog = 'onprem' }
        @{ Tool = 'ExchangeDocumentation'; Main = 'Get-ExchangeDocumentation.ps1';       Prolog = 'onprem' }
        @{ Tool = 'ExchangeDocumentation'; Main = 'Get-ExchangeOnlineDocumentation.ps1'; Prolog = 'exo' }
    )

    # Skripte mit dem Start-Prolog: Rückfragen, Nachinstallieren von Modulen, Fenster offen halten.
    # Er steht vor dem exo- bzw. onprem-Prolog, weil beide seine Funktionen benutzen.
    StartProlog = @(
        'MailContactEditor\Edit-MailContactAddresses.ps1'
        'ExchangeQueueViewer\Exchange Queue Viewer replacement.ps1'
        'ImportExchangePfx\import-ExchangePFX.ps1'
        'DeliveryDiagnostics\Start-DeliveryDiagnostics.ps1'
        'DeliveryDiagnostics\Get-SmtpCertificate.ps1'
        'DeliveryDiagnostics\Get-SmtpTlsCertificate.ps1'
        'DeliveryDiagnostics\Save-DeliveryEvidence.ps1'
        'DeliveryDiagnostics\Test-MailboxDelivery.ps1'
        'ExchangeCertFix\Remove-SupersededExchangeCertificate.ps1'
        'ExchangeCertFix\Repair-ExchangeSmtpCertificate.ps1'
        'MailboxDatabaseCheck\Test-MailboxDatabaseEmpty.ps1'
        'AttributeWritebackCheck\Test-ExchangeAttributeWriteback.ps1'
        'HybridFreeBusyCheck\Test-HybridFreeBusy.ps1'
        'DmarcReportAnalyzer\Invoke-DmarcReportAnalyzer.ps1'
        'EopMdoHardening\Invoke-EopAudit.ps1'
        'EopMdoHardening\Invoke-EopHardening.ps1'
        'ExchangeDocumentation\Get-ExchangeDocumentation.ps1'
        'ExchangeDocumentation\Get-ExchangeOnlineDocumentation.ps1'
        'PublicFolderMigration\Migrate-PublicFolders.ps1'
        'PublicFolderMigration\Migrate-PublicFolders-BatchLevel1.ps1'
        'PublicFolderMigration\Start-PublicFolderMigration.ps1'
        'TestMailboxFiller\Populate-TestMailbox.ps1'
        'AcmeExchange\Invoke-AcmeExchangeCert.ps1'
    )

    # Werkzeuge gegen Exchange Online mit eigener Verbindungslogik: nur die
    # Mindestversion wird geprüft, der Rest bleibt wie er ist.
    ExoOwnLogic = @(
        @{ Tool = 'EopMdoHardening'; Main = 'Invoke-EopAudit.ps1' }
        @{ Tool = 'EopMdoHardening'; Main = 'Invoke-EopHardening.ps1' }
    )

    # Skripte mit Exchange-Cmdlets, die die Voraussetzung auf eigene Weise prüfen.
    EigenePruefung = @(
        @{ Datei = 'Repair-ExchangeSmtpCertificate.ps1'; Grund = 'eigene Prüfung Test-ExchangeShell mit Meldung in der Diagnose' }
        @{ Datei = 'PFmig-Functions.ps1';                Grund = 'Funktionsbibliothek, die aufrufenden Skripte tragen den Prolog' }
    )

    # Noch nicht umgestellt. Diese Liste darf nur kürzer werden:
    # build/Test-Prolog.ps1 schlägt fehl, wenn ein Werkzeug dazukommt, das hier nicht
    # steht - und ebenso, wenn ein Eintrag überflüssig geworden ist, aber stehenblieb.
    # Jede Zeile nennt den Grund, nicht nur die Datei.
    KnownGaps = @(
        @{ Datei = 'AcmeExchangeSetup.ps1';       Grund = 'GUI des Bundles: laedt das Snap-in erst beim Ausfuehren einer Aktion, nicht beim Start - ein Prolog wuerde die Oberflaeche auf Rechnern ohne Exchange gar nicht erst oeffnen' }
        @{ Datei = 'Invoke-AcmeExchangeCert.ps1'; Grund = 'Engine des Bundles mit eigener Protokollierung; laeuft auch in Teilen ohne Exchange (reine PFX-Ausstellung)' }
        @{ Datei = 'ExchangeTester.ps1';          Grund = 'laeuft bewusst auf einem Arbeitsplatz ohne Exchange - er nimmt die Sicht des Clients ein; die Verbindung ist dort optional' }
    )
}
