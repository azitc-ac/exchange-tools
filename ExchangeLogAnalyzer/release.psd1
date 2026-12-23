@{
    Main         = 'Exchange Log Analyzer.ps1'
    Exe          = 'ExchangeLogAnalyzer.exe'
    Title        = 'Exchange Log Analyzer'
    Description  = 'SMTP-, Tracking- und IIS-Protokolle auswerten, einzelne Mails suchen und ihren Weg über alle Server zeigen'
    SmokeTest    = $true
    Artifacts    = @('ExchangeLogAnalyzer.exe')
    Bundle       = $true
    Notes        = 'Wertet Protokolldateien aus und braucht dafür keine Exchange-Verbindung - läuft auch auf einem Arbeitsplatz.'
}
