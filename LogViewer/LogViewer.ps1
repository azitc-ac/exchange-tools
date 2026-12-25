#Requires -Version 5.1

<#
.SYNOPSIS
    Log Viewer mit CSV-, CMTrace-, DateTime-, W3C- und Text-Modus, Live-Updates, Suche und Filter.

.DESCRIPTION
    Das Lesen, Zerlegen, Filtern und Suchen erledigt ein eingebetteter .NET-Kern (LogCore), nicht
    PowerShell. Grund: pro Zeile ein PowerShell-Funktionsaufruf samt Regex und PSCustomObject
    kostet rund 180 Mikrosekunden - bei 300.000 Zeilen also knapp eine Minute. Derselbe Ablauf in
    C# braucht dafür ein bis zwei Sekunden.

    Live-Updates laden ab dem zuletzt gelesenen Byte-Offset nach, auch im CSV-Modus. So wird bei
    einer Dateiänderung nur das Neue gelesen statt alle 500 ms die komplette Datei.

.PARAMETER Path
    Pfad zur Datei (optional - ohne Angabe startet der Betrachter leer).
.PARAMETER Mode
    Modus für die mit -Path geöffnete Datei: CSV, CMTrace, DateTime, W3C, Text oder Auto (Standard).
    Bei jeder weiteren Datei wird das Format neu erkannt.
.PARAMETER Language
    Oberflächensprache: de, en oder auto (Standard). "auto" folgt der Anzeigesprache von Windows
    und fällt auf Englisch zurück, wenn diese nicht Deutsch ist.
.PARAMETER Register
    Trägt die Dateitypen ein (Kontextmenü und "Öffnen mit") und beendet sich wieder.
.PARAMETER Unregister
    Entfernt diese Einträge wieder und beendet sich.
.PARAMETER Extensions
    Dateiendungen für -Register/-Unregister und für die Rückfrage beim ersten Start.
#>
Param(
    [string]$Path = '',
    [ValidateSet('CSV', 'CMTrace', 'DateTime', 'W3C', 'Text', 'Auto')]
    [string]$Mode = 'Auto',
    [ValidateSet('de', 'en', 'auto')]
    [string]$Language = 'auto',
    [switch]$Register,
    [switch]$Unregister,
    [string[]]$Extensions = @('.log', '.csv', '.txt'),
    [string]$TargetPath = ''   # Programm, das registriert werden soll (Standard: dieses)
)

# Beim Aufruf über "powershell.exe -File" kommt eine Liste als EINE Zeichenkette an
# (".log,.csv,.txt"). Deshalb hier auftrennen - so funktionieren beide Aufrufformen.
$Extensions = @($Extensions | ForEach-Object { $_ -split ',' } | ForEach-Object { $_.Trim() } | Where-Object { $_ })

# ── Sprache ───────────────────────────────────────────────────────────────────
# Alle sichtbaren Texte stehen hier; Deutsch nur, wenn Windows auf Deutsch läuft.
$script:Lang = if ($Language -eq 'auto') {
    if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' }
} else { $Language }

$script:TextTable = @{
    de = @{
        WindowTitle    = 'Log Viewer'
        Open           = 'Öffnen…'
        MenuOpen       = 'Mit LogViewer öffnen'
        Smtp           = 'Exchange-SMTP…'
        SmtpTip        = 'Liest die Ordner der SMTP-Protokolle aus Exchange und öffnet das neueste Protokoll.'
        SmtpTitle      = 'SMTP-Protokolle aus Exchange'
        SmtpServer     = 'Server';      SmtpService = 'Dienst'
        SmtpDirection  = 'Richtung';    SmtpFolder  = 'Ordner'
        SmtpReceive    = 'Empfang';     SmtpSend    = 'Versand'
        SmtpNewest     = 'Neuestes öffnen'
        SmtpChoose     = 'Datei wählen…'
        SmtpReading    = 'Protokollordner werden aus Exchange gelesen…'
        SmtpNoShell    = "Auf diesem Rechner ist keine Exchange-Verwaltungsshell installiert.`n`nDie Protokollordner lassen sich nur auf einem Exchange-Server oder einem Rechner mit den Exchange-Verwaltungswerkzeugen auslesen. Protokolldateien kannst du weiterhin über 'Öffnen…' laden."
        SmtpNoRight    = "Die Exchange-Verwaltungsshell ist geladen, aber '{0}' fehlt. Das ist eine Frage der Exchange-Berechtigung (RBAC)."
        SmtpNoFolder   = 'Exchange nennt keinen Ordner für SMTP-Protokolle.'
        SmtpFailed     = "Die Protokollordner konnten nicht aus Exchange gelesen werden:`n{0}"
        SmtpEmpty      = 'Keine Protokolldatei vorhanden. Ist die Protokollierung am Connector eingeschaltet?'
        SmtpUnreadable = 'Ordner nicht lesbar, eventuell fehlen Administratorrechte: {0}'
        ModeLabel      = 'Modus:'
        ModeDateTime   = 'Datum/Text'
        AutoScroll     = 'Auto-Scroll'
        MarkLevels     = 'Warnungen/Fehler markieren'
        MarkLevelsTip  = 'Färbt Zeilen, die WARN/WARNUNG (gelb) oder ERROR/FEHLER/FATAL (rot) enthalten. Im CMTrace-Format wird ohnehin nach der Typspalte gefärbt.'
        Rules          = 'Eigene Farben…'
        RulesTip       = 'Zeilen mit einem Text deiner Wahl in einer eigenen Farbe zeigen, zum Beispiel STARTTLS in Blau.'
        RulesTitle     = 'Eigene Farben'
        RulesIntro     = 'Zeilen, die den Text enthalten, bekommen die Farbe. Groß- und Kleinschreibung ist egal. Passen mehrere, gilt die oberste. Eigene Farben gehen vor Gelb und Rot.'
        RulesText      = 'Text:'
        RulesColor     = 'Farbe…'
        RulesAdd       = 'Hinzufügen'
        RulesRemove    = 'Entfernen'
        RulesUp        = 'Nach oben'
        RulesDown      = 'Nach unten'
        RulesSaveError = "Die Farben gelten nur bis zum Schließen, sie konnten nicht gespeichert werden:`n{0}"
        SearchLabel    = 'Suchen:'
        SearchNext     = 'Weiter ▶'
        FilterLabel    = 'Filter:'
        FilterApply    = 'Anwenden'
        FilterClearTip = 'Filter aufheben'
        CopyRows       = 'Ausgewählte Zeilen kopieren'
        NoFile         = 'Keine Datei geladen.  Öffnen-Button oder Drag & Drop verwenden.'
        NotFoundTitle  = 'Suchen'
        NotFound       = "'{0}' nicht gefunden."
        ReadError      = "Die Datei konnte nicht gelesen werden:`n{0}"
        PathNotFound   = "Datei nicht gefunden:`n{0}"
        Rows           = '{0} Zeilen'
        RowsFiltered   = '{0} von {1} Zeilen (gefiltert)'
        StatusMode     = 'Modus: {0}'
        StatusDelim    = "Trennzeichen: '{0}'"
        StatusColumns  = 'Spalten: {0}'
        FileFilter     = 'Log & CSV (*.log;*.csv;*.txt)|*.log;*.csv;*.txt|Alle Dateien (*.*)|*.*'
        ColDate        = 'Datum';       ColTime    = 'Zeit'
        ColType        = 'Typ';         ColComp    = 'Komponente'
        ColMessage     = 'Nachricht';   ColThread  = 'Thread'
        ColTimestamp   = 'Zeitstempel'; ColLine    = 'Zeile'
        TypeInfo       = 'Info';        TypeWarn   = 'Warnung';  TypeError = 'Fehler'
        AssocTitle     = 'LogViewer für Protokolldateien registrieren?'
        AssocQuestion  = @'
Soll LogViewer künftig für {0} angeboten werden?

Dann erscheint "Mit LogViewer öffnen" im Kontextmenü, und LogViewer steht unter "Öffnen mit" zur Auswahl.

Hinweis: Welches Programm beim Doppelklick startet, entscheidet Windows selbst - das lässt sich von außen nicht mehr setzen. Bei Bedarf stellst du das einmalig über "Öffnen mit > Andere App auswählen" um.
'@
        AssocDone      = 'Eingetragen für: {0}'
        AssocFailed    = 'Das Eintragen ist fehlgeschlagen:{0}{1}'
        AssocRemoved   = 'Einträge entfernt für: {0}'
        About          = 'Über'
        AboutTitle     = 'Über LogViewer'
        AboutVersion   = 'Version {0}'
        AboutText      = 'Log-Betrachter für CMTrace-, CSV-, W3C- und Textprotokolle.{0}Live-Aktualisierung, Suche und Filter.'
        AboutBlog      = 'Blog:'
        AboutClose     = 'Schließen'
        Cancel         = 'Abbrechen'
        FilterProgress = 'Filtern…'
        SearchProgress = 'Suchen…'
        ProgressRows   = '{0:N0} von {1:N0} Zeilen'
        RemainSoon     = 'gleich fertig'
        RemainSec      = 'noch ca. {0} s'
        RemainMin      = 'noch ca. {0} min'
    }
    en = @{
        WindowTitle    = 'Log Viewer'
        Open           = 'Open…'
        MenuOpen       = 'Open with LogViewer'
        Smtp           = 'Exchange SMTP…'
        SmtpTip        = 'Reads the SMTP log folders from Exchange and opens the newest log.'
        SmtpTitle      = 'SMTP logs from Exchange'
        SmtpServer     = 'Server';      SmtpService = 'Service'
        SmtpDirection  = 'Direction';   SmtpFolder  = 'Folder'
        SmtpReceive    = 'Receive';     SmtpSend    = 'Send'
        SmtpNewest     = 'Open newest'
        SmtpChoose     = 'Choose file…'
        SmtpReading    = 'Reading log folders from Exchange…'
        SmtpNoShell    = "The Exchange Management Shell is not installed on this computer.`n`nThe log folders can only be read on an Exchange server or a computer with the Exchange management tools. You can still load log files with 'Open…'."
        SmtpNoRight    = "The Exchange Management Shell is loaded, but '{0}' is missing. This is a matter of Exchange permissions (RBAC)."
        SmtpNoFolder   = 'Exchange does not report any folder for SMTP logs.'
        SmtpFailed     = "The log folders could not be read from Exchange:`n{0}"
        SmtpEmpty      = 'No log file found. Is protocol logging enabled on the connector?'
        SmtpUnreadable = 'Folder not readable, administrator rights may be missing: {0}'
        ModeLabel      = 'Mode:'
        ModeDateTime   = 'Date/Text'
        AutoScroll     = 'Auto-scroll'
        MarkLevels     = 'Mark warnings/errors'
        MarkLevelsTip  = 'Colours lines containing WARN/WARNING (yellow) or ERROR/FATAL (red). CMTrace files are coloured by their type column anyway.'
        Rules          = 'Custom colours…'
        RulesTip       = 'Shows lines containing a text of your choice in a colour of their own, for example STARTTLS in blue.'
        RulesTitle     = 'Custom colours'
        RulesIntro     = 'Lines containing the text get the colour. Upper and lower case do not matter. If several match, the topmost wins. Custom colours take precedence over yellow and red.'
        RulesText      = 'Text:'
        RulesColor     = 'Colour…'
        RulesAdd       = 'Add'
        RulesRemove    = 'Remove'
        RulesUp        = 'Move up'
        RulesDown      = 'Move down'
        RulesSaveError = "The colours apply until you close the window, they could not be saved:`n{0}"
        SearchLabel    = 'Find:'
        SearchNext     = 'Next ▶'
        FilterLabel    = 'Filter:'
        FilterApply    = 'Apply'
        FilterClearTip = 'Clear filter'
        CopyRows       = 'Copy selected rows'
        NoFile         = 'No file loaded.  Use the Open button or drag and drop.'
        NotFoundTitle  = 'Find'
        NotFound       = "'{0}' not found."
        ReadError      = "The file could not be read:`n{0}"
        PathNotFound   = "File not found:`n{0}"
        Rows           = '{0} rows'
        RowsFiltered   = '{0} of {1} rows (filtered)'
        StatusMode     = 'Mode: {0}'
        StatusDelim    = "Delimiter: '{0}'"
        StatusColumns  = 'Columns: {0}'
        FileFilter     = 'Log & CSV (*.log;*.csv;*.txt)|*.log;*.csv;*.txt|All files (*.*)|*.*'
        ColDate        = 'Date';        ColTime    = 'Time'
        ColType        = 'Type';        ColComp    = 'Component'
        ColMessage     = 'Message';     ColThread  = 'Thread'
        ColTimestamp   = 'Timestamp';   ColLine    = 'Line'
        TypeInfo       = 'Info';        TypeWarn   = 'Warning'; TypeError = 'Error'
        AssocTitle     = 'Register LogViewer for log files?'
        AssocQuestion  = @'
Would you like LogViewer to be offered for {0}?

"Open with LogViewer" will then appear in the context menu, and LogViewer becomes selectable under "Open with".

Note: which program starts on a double click is decided by Windows itself and can no longer be set from outside. Change it once via "Open with > Choose another app" if you want that.
'@
        AssocDone      = 'Registered for: {0}'
        AssocFailed    = 'Registration failed:{0}{1}'
        AssocRemoved   = 'Entries removed for: {0}'
        About          = 'About'
        AboutTitle     = 'About LogViewer'
        AboutVersion   = 'Version {0}'
        AboutText      = 'Log viewer for CMTrace, CSV, W3C and plain text logs.{0}Live updates, search and filter.'
        AboutBlog      = 'Blog:'
        AboutClose     = 'Close'
        Cancel         = 'Cancel'
        FilterProgress = 'Filtering…'
        SearchProgress = 'Searching…'
        ProgressRows   = '{0:N0} of {1:N0} rows'
        RemainSoon     = 'almost done'
        RemainSec      = 'about {0} s left'
        RemainMin      = 'about {0} min left'
    }
}
$script:T = $script:TextTable[$script:Lang]

Add-Type -AssemblyName System.Windows.Forms
Add-Type -AssemblyName System.Drawing

# ── Dateitypen ────────────────────────────────────────────────────────────────
# Eintragen, Prüfen und Entfernen liegen hier zusammen; LogViewer-register.ps1 ruft nur noch
# dieses Programm auf, damit es keine zweite Fassung derselben Logik gibt.
$script:Version  = '3.3.0'
$script:BlogUrl  = 'https://blog.zarenko.net'
$script:ProgId   = 'LogViewer.LogFile'
$script:StateKey = 'HKCU:\Software\LogViewer'

function Get-LauncherCommand {
    <#
      Liefert den Startbefehl für die Dateitypen. Eingetragen wird die EXE: die laufende, die mit
      -TargetPath genannte oder eine LogViewer.exe neben dem Skript. Nur wenn es keine gibt, wird
      das Skript selbst eingetragen - dann bleibt beim Öffnen ein Konsolenfenster sichtbar, und
      es gilt die Ausführungsrichtlinie des Rechners.
      -TargetPath nutzt der Wrapper, um die EXE zu registrieren, während die Registrierung selbst
      im Skript läuft (in einer ps2exe-EXE beendet sich der Vorgang nicht zuverlässig von selbst).
    #>
    $ziel = $TargetPath
    if (-not $ziel) {
        $proc = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
        $isExe = ([IO.Path]::GetFileNameWithoutExtension($proc)) -notin @('powershell', 'pwsh', 'powershell_ise')
        $ziel = if ($isExe) { $proc } elseif ($PSCommandPath) { $PSCommandPath } else { $MyInvocation.MyCommand.Path }
    }
    if ($ziel -notlike '*.exe') {
        $exe = Join-Path (Split-Path $ziel -Parent) 'LogViewer.exe'
        if (Test-Path -LiteralPath $exe) { $ziel = $exe }
    }
    if ($ziel -like '*.exe') {
        return [pscustomobject]@{ Command = ('"{0}" -Path "%1"' -f $ziel); Icon = "$ziel,0"; Target = $ziel }
    }
    return [pscustomobject]@{
        Command = ('powershell.exe -NoProfile -STA -File "{0}" -Path "%1"' -f $ziel)
        Icon    = 'powershell.exe'
        Target  = $ziel
    }
}

function Get-AssocKeys {
    param([string[]]$Ext)
    @(foreach ($e in $Ext) { "HKCU:\Software\Classes\SystemFileAssociations\$e\shell\OpenWithLogViewer" })
}

function Test-FileTypesRegistered {
    param([string[]]$Ext)
    foreach ($k in (Get-AssocKeys $Ext)) { if (-not (Test-Path $k)) { return $false } }
    return $true
}

function Register-FileTypes {
    param([string[]]$Ext)
    $l = Get-LauncherCommand
    # 1. Eigene ProgId - damit taucht LogViewer unter "Öffnen mit" auf.
    $progRoot = "HKCU:\Software\Classes\$script:ProgId"
    New-Item -Path "$progRoot\shell\open\command" -Force | Out-Null
    New-Item -Path "$progRoot\DefaultIcon" -Force | Out-Null
    Set-ItemProperty -Path $progRoot -Name '(default)' -Value $script:T.WindowTitle
    Set-Item -Path "$progRoot\shell\open\command" -Value $l.Command
    Set-Item -Path "$progRoot\DefaultIcon" -Value $l.Icon
    # 2. Kontextmenü je Endung + ProgId als Angebot eintragen
    foreach ($e in $Ext) {
        $k = "HKCU:\Software\Classes\SystemFileAssociations\$e\shell\OpenWithLogViewer"
        New-Item -Path "$k\command" -Force | Out-Null
        Set-ItemProperty -Path $k -Name 'MUIVerb' -Value $script:T.MenuOpen
        Set-ItemProperty -Path $k -Name 'Icon' -Value $l.Icon
        Set-Item -Path "$k\command" -Value $l.Command
        $owp = "HKCU:\Software\Classes\$e\OpenWithProgids"
        # Hier stehen auch die Einträge anderer Programme; New-Item -Force würde sie löschen.
        if (-not (Test-Path $owp)) { New-Item -Path $owp -Force | Out-Null }
        New-ItemProperty -Path $owp -Name $script:ProgId -Value ([byte[]]@()) -PropertyType None -Force | Out-Null
    }
}

function Update-OutdatedRegistration {
    # Fassungen bis 3.1.2 trugen das Skript mit unsichtbarem Fenster ein. Solche Einträge auf
    # den heutigen Startbefehl umstellen; wer nichts eingetragen hat, bekommt auch nichts.
    param([string[]]$Ext)
    $alt = @(foreach ($e in $Ext) {
        $k = Get-Item -Path "$(Get-AssocKeys $e)\command" -ErrorAction SilentlyContinue
        if ($k -and "$($k.GetValue(''))" -match '-WindowStyle\s') { $e }
    })
    if ($alt.Count) { Register-FileTypes -Ext $alt }
    return $alt.Count
}

function Unregister-FileTypes {
    param([string[]]$Ext)
    foreach ($e in $Ext) {
        $k = "HKCU:\Software\Classes\SystemFileAssociations\$e\shell\OpenWithLogViewer"
        if (Test-Path $k) { Remove-Item $k -Recurse -Force }
        $owp = "HKCU:\Software\Classes\$e\OpenWithProgids"
        if (Test-Path $owp) { Remove-ItemProperty -Path $owp -Name $script:ProgId -ErrorAction SilentlyContinue }
    }
    $progRoot = "HKCU:\Software\Classes\$script:ProgId"
    if (Test-Path $progRoot) { Remove-Item $progRoot -Recurse -Force }
}

# Nicht-interaktive Wege: eintragen bzw. entfernen und beenden.
# "exit" reicht dafür nicht: in einer mit ps2exe erzeugten EXE läuft das Skript danach weiter
# und öffnet das Fenster. Deshalb zusätzlich ein Schalter, der den Start der Oberfläche verhindert.
$script:HeadlessOnly = $false
if ($Register -or $Unregister) {
    $script:HeadlessOnly = $true
    try {
        if ($Unregister) {
            Unregister-FileTypes -Ext $Extensions
            Write-Host ($script:T.AssocRemoved -f ($Extensions -join ', '))
        } else {
            Register-FileTypes -Ext $Extensions
            Write-Host ($script:T.AssocDone -f ($Extensions -join ', '))
            Write-Host ("  {0}" -f (Get-LauncherCommand).Command)
        }
        # [Environment]::Exit beendet den Prozess sofort - "exit" allein wirkt in einer mit
        # ps2exe erzeugten EXE nicht und das Programm liefe danach weiter.
        [Environment]::Exit(0)
    } catch {
        Write-Host ($script:T.AssocFailed -f ' ', $_.Exception.Message) -ForegroundColor Red
        [Environment]::Exit(1)
    }
}

# ── Kern ──────────────────────────────────────────────────────────────────────
# Liest blockweise ab einem Byte-Offset, damit die Oberfläche zwischendurch den Fortschritt
# zeichnen kann und Live-Updates nur das Neue lesen.
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.IO;
using System.Text;
using System.Text.RegularExpressions;

public class LogChunk
{
    public List<string[]> Rows;
    public long EndOffset;
    public bool Eof;
    public string[] Headers;      // nur beim W3C-Modus belegt
    public string Delimiter;      // nur bei CSV/W3C belegt
    public Encoding Encoding;     // was der Leser tatsächlich benutzt hat (siehe Load)
}

public static class LogCore
{
    const int BufferSize = 1 << 16;

    static readonly Regex CmTrace = new Regex(
        "<!\\[LOG\\[(?<msg>.*?)\\]LOG\\]!><time=\"(?<time>[^\"]+)\" date=\"(?<date>[^\"]+)\" component=\"(?<comp>[^\"]*)\" context=\"[^\"]*\" type=\"(?<type>\\d)\" thread=\"(?<thread>[^\"]*)\"",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);
    static readonly Regex TzSuffix = new Regex("[+-]\\d+$", RegexOptions.Compiled);
    static readonly Regex DtA = new Regex(
        @"^(?<dt>\d{1,4}[-./]\d{1,2}[-./]\d{1,4}[\sT]\d{2}:\d{2}:\d{2}(?:\.\d+)?(?:[+-]\d{2}:?\d{2}|Z)?):?\s+(?<msg>.*)$",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);
    static readonly Regex DtB = new Regex(
        @"^\[(?<dt>[^\]]+)\]\s*(?:\[\d+\])?\s*(?<msg>.*)$",
        RegexOptions.Compiled | RegexOptions.CultureInvariant);
    static readonly Regex W3cSpace = new Regex(" +", RegexOptions.Compiled);

    /// <summary>Beschriftung der CMTrace-Typen (Index 1..3). Wird beim Start aus der
    /// Sprachtabelle gesetzt, damit die Umschaltung keine Kosten pro Zeile verursacht.</summary>
    public static string[] TypeNames = { "", "Info", "Warning", "Error" };

    // ---------------------------------------------------------------- Dateiinfo
    public static Encoding DetectEncoding(string path)
    {
        try
        {
            var buf = new byte[4];
            int n;
            using (var fs = File.OpenRead(path)) { n = fs.Read(buf, 0, 4); }
            if (n >= 2 && buf[0] == 0xFF && buf[1] == 0xFE) return Encoding.Unicode;
            if (n >= 2 && buf[0] == 0xFE && buf[1] == 0xFF) return Encoding.BigEndianUnicode;
            if (n >= 3 && buf[0] == 0xEF && buf[1] == 0xBB && buf[2] == 0xBF) return new UTF8Encoding(true);
            if (n >= 4 && buf[1] == 0 && buf[3] == 0) return Encoding.Unicode;
        }
        catch { }
        return new UTF8Encoding(false);
    }

    public static string[] FirstLines(string path, Encoding enc, int count)
    {
        var res = new List<string>();
        try
        {
            using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, BufferSize))
            using (var sr = new StreamReader(fs, enc, true))
            {
                string line;
                while (res.Count < count && (line = sr.ReadLine()) != null) res.Add(line);
            }
        }
        catch { }
        return res.ToArray();
    }

    public static string[] ReadW3cFields(string path, Encoding enc, out string delimiter)
    {
        delimiter = " ";
        try
        {
            foreach (var line in FirstLines(path, enc, 50))
            {
                var t = line.TrimEnd();
                if (!t.TrimStart().StartsWith("#")) break;
                var m = Regex.Match(t, @"(?i)^#Fields:\s+(.+)$");
                if (m.Success)
                {
                    var fp = m.Groups[1].Value.Trim();
                    delimiter = fp.Contains(",") ? "," : " ";
                    var parts = delimiter == " " ? W3cSpace.Split(fp) : fp.Split(',');
                    var list = new List<string>();
                    foreach (var p in parts) { var v = p.Trim(); if (v.Length > 0) list.Add(v); }
                    return list.ToArray();
                }
            }
        }
        catch { }
        return new string[0];
    }

    // ---------------------------------------------------------------- CSV
    // Eigener RFC-4180-Leser. Er beherrscht Felder in Anführungszeichen samt eingebetteten
    // Zeilenumbrüchen und doppelten Anführungszeichen - und ist um ein Vielfaches schneller als
    // der TextFieldParser aus Microsoft.VisualBasic.
    static List<string> ParseCsvRecord(TextReader sr, char delim, ref bool eof)
    {
        var fields = new List<string>();
        var sb = new StringBuilder(64);
        bool inQuotes = false, any = false;
        while (true)
        {
            int ci = sr.Read();
            if (ci < 0) { eof = true; break; }
            char c = (char)ci;
            any = true;
            if (inQuotes)
            {
                if (c == '"')
                {
                    if (sr.Peek() == '"') { sr.Read(); sb.Append('"'); }
                    else inQuotes = false;
                }
                else sb.Append(c);
            }
            else
            {
                if (c == '"' && sb.Length == 0) inQuotes = true;
                else if (c == delim) { fields.Add(sb.ToString()); sb.Length = 0; }
                else if (c == '\r') { if (sr.Peek() == '\n') sr.Read(); break; }
                else if (c == '\n') break;
                else sb.Append(c);
            }
        }
        if (!any && fields.Count == 0 && sb.Length == 0) return null;
        fields.Add(sb.ToString());
        return fields;
    }

    // Exchange schreibt W3C-Köpfe, trennt aber mit Komma und setzt Felder mit Komma in
    // Anführungszeichen. Ohne Anführungszeichen genügt das schnelle Split.
    static string[] SplitW3cLine(string line, string delimiter)
    {
        if (delimiter == " ") return W3cSpace.Split(line);
        if (line.IndexOf('"') < 0) return line.Split(delimiter[0]);
        bool eof = false;
        using (var r = new StringReader(line)) { return ParseCsvRecord(r, delimiter[0], ref eof).ToArray(); }
    }

    public static char DetectCsvDelimiter(string path, Encoding enc)
    {
        var lines = FirstLines(path, enc, 1);
        if (lines.Length > 0 && lines[0].Contains(";") && !lines[0].Contains(",")) return ';';
        return ',';
    }

    // ---------------------------------------------------------------- Laden
    public static LogChunk Load(string path, string mode, Encoding enc, long startOffset,
                                int maxLines, string[] w3cHeaders, string w3cDelimiter, char csvDelimiter)
    {
        var res = new LogChunk { Rows = new List<string[]>(), EndOffset = startOffset, Eof = true,
                                 Delimiter = w3cDelimiter, Encoding = enc };
        using (var fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, BufferSize))
        {
            if (startOffset > fs.Length) startOffset = 0;
            fs.Seek(startOffset, SeekOrigin.Begin);
            using (var sr = new StreamReader(fs, enc, startOffset == 0))
            {
                int n = 0;
                if (mode == "CSV")
                {
                    bool eof = false;
                    while (n < maxLines)
                    {
                        var rec = ParseCsvRecord(sr, csvDelimiter, ref eof);
                        if (rec == null) break;
                        // eine letzte leere Zeile am Dateiende nicht als Datensatz zählen
                        if (eof && rec.Count == 1 && rec[0].Length == 0) break;
                        res.Rows.Add(rec.ToArray());
                        n++;
                        if (eof) break;
                    }
                    res.Eof = eof || sr.EndOfStream;
                }
                else
                {
                    string line;
                    while (n < maxLines && (line = sr.ReadLine()) != null)
                    {
                        switch (mode)
                        {
                            case "CMTrace":
                            {
                                var m = CmTrace.Match(line);
                                if (m.Success)
                                {
                                    int t; int.TryParse(m.Groups["type"].Value, out t);
                                    res.Rows.Add(new string[] {
                                        m.Groups["date"].Value,
                                        TzSuffix.Replace(m.Groups["time"].Value, ""),
                                        (t >= 0 && t < TypeNames.Length) ? TypeNames[t] : "",
                                        m.Groups["comp"].Value,
                                        m.Groups["msg"].Value,
                                        m.Groups["thread"].Value,
                                        t.ToString() });
                                    n++;
                                }
                                else if (line.Trim().Length > 0)
                                {
                                    res.Rows.Add(new string[] { "", "", "", "", line, "", "1" });
                                    n++;
                                }
                                break;
                            }
                            case "W3C":
                            {
                                if (line.Length == 0 || line[0] == '#' || line.Trim().Length == 0) break;
                                var parts = SplitW3cLine(line, w3cDelimiter);
                                int want = w3cHeaders.Length;
                                var row = new string[want];
                                for (int i = 0; i < want; i++) row[i] = i < parts.Length ? parts[i] : "";
                                res.Rows.Add(row);
                                n++;
                                break;
                            }
                            case "Text":
                                res.Rows.Add(new string[] { line });
                                n++;
                                break;
                            default:
                            {
                                var m = DtA.Match(line);
                                if (!m.Success) m = DtB.Match(line);
                                if (m.Success) { res.Rows.Add(new string[] { m.Groups["dt"].Value, m.Groups["msg"].Value }); n++; }
                                else if (line.Trim().Length > 0) { res.Rows.Add(new string[] { "", line }); n++; }
                                break;
                            }
                        }
                    }
                    res.Eof = sr.EndOfStream;
                }
                // Ab Offset 0 darf der Leser die Codierung am BOM selbst bestimmen - er kann also
                // eine andere benutzen als die uebergebene. Diese hier zurueckmelden, sonst liest
                // der naechste Chunk (ohne BOM-Erkennung) mit der falschen und die Byteposition
                // unten wird ebenfalls falsch berechnet.
                res.Encoding = sr.CurrentEncoding;
                // Position des Lesers, nicht des Streams - der StreamReader puffert voraus.
                res.EndOffset = GetReaderPosition(sr, fs, sr.CurrentEncoding);
            }
        }
        return res;
    }

    // Der StreamReader liest in Blöcken voraus; fs.Position zeigt deshalb zu weit. Die tatsächlich
    // verarbeitete Byte-Position ergibt sich aus Streamposition minus dem, was noch im Puffer liegt.
    static long GetReaderPosition(StreamReader sr, FileStream fs, Encoding enc)
    {
        try
        {
            var t = sr.GetType();
            var charLen = (int)t.GetField("charLen", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).GetValue(sr);
            var charPos = (int)t.GetField("charPos", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).GetValue(sr);
            var charBuffer = (char[])t.GetField("charBuffer", System.Reflection.BindingFlags.NonPublic | System.Reflection.BindingFlags.Instance).GetValue(sr);
            int pending = enc.GetByteCount(charBuffer, charPos, charLen - charPos);
            return fs.Position - pending;
        }
        catch { return fs.Position; }
    }

    // ---------------------------------------------------------------- Filter und Suche
    public static int Filter(List<string[]> src, List<string[]> dst, string needle, int columns)
    {
        dst.Clear();
        if (string.IsNullOrEmpty(needle)) return 0;
        foreach (var row in src)
        {
            int n = Math.Min(columns, row.Length);
            for (int c = 0; c < n; c++)
            {
                var v = row[c];
                if (v != null && v.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0) { dst.Add(row); break; }
            }
        }
        return dst.Count;
    }

    /// <summary>Filtert nur den Abschnitt [from, from+count) und hängt Treffer an dst an.
    /// Gibt den nächsten Startindex zurück, damit die Oberfläche zwischendurch zeichnen,
    /// eine Restzeit schätzen und abbrechen kann.</summary>
    public static int FilterRange(List<string[]> src, List<string[]> dst, string needle, int columns, int from, int count)
    {
        if (string.IsNullOrEmpty(needle)) return src.Count;
        int end = Math.Min(from + count, src.Count);
        for (int i = from; i < end; i++)
        {
            var row = src[i];
            int n = Math.Min(columns, row.Length);
            for (int c = 0; c < n; c++)
            {
                var v = row[c];
                if (v != null && v.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0) { dst.Add(row); break; }
            }
        }
        return end;
    }

    /// <summary>Sucht nur im Abschnitt [from, from+count) - für abbrechbare Suchläufe.
    /// Rückgabe: Trefferindex, oder -1 wenn im Abschnitt nichts gefunden wurde.</summary>
    public static int FindRange(List<string[]> rows, string needle, int from, int count, int columns)
    {
        if (string.IsNullOrEmpty(needle)) return -1;
        int total = rows.Count;
        if (total == 0) return -1;
        for (int k = 0; k < count; k++)
        {
            int idx = (from + k) % total;
            if (Matches(rows[idx], needle, columns)) return idx;
        }
        return -1;
    }

    public static bool Matches(string[] row, string needle, int columns)
    {
        if (string.IsNullOrEmpty(needle)) return true;
        int n = Math.Min(columns, row.Length);
        for (int c = 0; c < n; c++)
        {
            var v = row[c];
            if (v != null && v.IndexOf(needle, StringComparison.OrdinalIgnoreCase) >= 0) return true;
        }
        return false;
    }

    /// <summary>Sucht ab startIndex und läuft einmal umlaufend durch. -1 = nicht gefunden.</summary>
    public static int Find(List<string[]> rows, string needle, int startIndex, int columns)
    {
        int count = rows.Count;
        if (count == 0 || string.IsNullOrEmpty(needle)) return -1;
        for (int i = 0; i < count; i++)
        {
            int idx = (startIndex + i) % count;
            if (Matches(rows[idx], needle, columns)) return idx;
        }
        return -1;
    }
}

// Fenstersymbol-Aufrufe. Stehen bewusst HIER und nicht in einem zweiten Add-Type:
// jeder Add-Type-Aufruf startet einen eigenen Compilerdurchlauf, dessen Fixkosten
// die Codemenge weit ueberwiegen. Ein zweiter Aufruf verlaengert den Start um
// rund 165 ms.
namespace Native
{
    public class WinIcon
    {
        [System.Runtime.InteropServices.DllImport("shell32.dll", CharSet = System.Runtime.InteropServices.CharSet.Unicode)]
        public static extern uint ExtractIconEx(string file, int index, out System.IntPtr large, out System.IntPtr small, uint count);
        [System.Runtime.InteropServices.DllImport("user32.dll")]
        public static extern System.IntPtr SendMessage(System.IntPtr hWnd, int msg, System.IntPtr wParam, System.IntPtr lParam);
    }
}
'@ -Language CSharp

# Typbeschriftungen an den Kern durchreichen (einmalig, nicht pro Zeile)
[LogCore]::TypeNames = [string[]]@('', $script:T.TypeInfo, $script:T.TypeWarn, $script:T.TypeError)

# ── Zustand ───────────────────────────────────────────────────────────────────
$s = [PSCustomObject]@{
    FilePath      = [string]''
    Mode          = 'CSV'
    Delimiter     = ','
    ByteOffset    = 0L
    LastWriteTime = [datetime]::MinValue
    LastLength    = -1L
    ManualMode    = $false
    W3cDelimiter  = ' '
    W3cHeaders    = [string[]]@()
    Encoding      = [System.Text.Encoding]::UTF8
    EncodingProvisional = $false   # true, solange die Datei zum Erkennen noch zu kurz war
    VirtualRows   = [System.Collections.Generic.List[string[]]]::new()
    FilteredRows  = [System.Collections.Generic.List[string[]]]::new()
    FilterActive  = $false
    SearchFrom    = 0
    Loading       = $false
}
# Direkt gehaltene Referenz auf die gerade angezeigte Liste: CellValueNeeded feuert pro Zelle,
# ein Funktionsaufruf an dieser Stelle kostet spürbar Zeit.
$script:CurrentRows = $s.VirtualRows
if ($null -ne $script:LevelCache) { $script:LevelCache.Clear() }

function Set-GridRowCount {
    <#
      Setzt die Zeilenzahl des Grids - beim VERKLEINERN immer über den Zwischenschritt 0.

      Grund (gemessen): Das DataGridView entfernt im VirtualMode jede wegfallende Zeile einzeln.
      Von 2.000.000 auf 400.000 direkt dauert das rund 173 Sekunden, über 0 nur 0,14 Sekunden.
      Ohne den Zwischenschritt hinge die Anwendung nach einem Filterlauf scheinbar endlos.
    #>
    param([int]$Count)
    if ($Count -lt $grid.RowCount) { $grid.RowCount = 0 }
    $grid.RowCount = $Count
}

function Set-CurrentRows {
    # ACHTUNG: "$x = if (...) { $liste }" gibt die Liste durch die Pipeline und PowerShell entrollt
    # sie dabei zu einem Array-Schnappschuss. Die Anzeige hinge dann an einer Kopie und bekäme
    # nachgeladene Zeilen nie zu sehen. Deshalb zwei getrennte Zuweisungen.
    if ($s.FilterActive) { $script:CurrentRows = $s.FilteredRows }
    else                 { $script:CurrentRows = $s.VirtualRows }
    # Nach Filtern oder Moduswechsel zeigt derselbe Zeilenindex auf eine andere Zeile -
    # ein stehengebliebener Puffer würde die Farben verschieben.
    if ($null -ne $script:LevelCache) { $script:LevelCache.Clear() }
}
# Aus demselben Grund gibt es keine Get-Rows-Funktion: Ein Rückgabewert würde bei jedem
# Aufruf die komplette Liste kopieren. Überall wird direkt $script:CurrentRows verwendet.

# ── Modus erkennen ───────────────────────────────────────────────────────────
function Get-AutoMode([string]$path) {
    $ext = [System.IO.Path]::GetExtension($path).ToLower()
    if ($ext -eq '.csv') { return 'CSV' }
    try {
        $enc = [LogCore]::DetectEncoding($path)
        $head = [LogCore]::FirstLines($path, $enc, 20)
        if ($head.Count -eq 0) { return 'Text' }
        $first = $head[0]
        if ($first -match '<!\[LOG\[') { return 'CMTrace' }
        if ($first.StartsWith('#')) {
            foreach ($l in $head) { if ($l -match '^#Fields:') { return 'W3C' } }
        }
        if ($first -match '^\d{1,4}[-./]\d{1,2}[-./]\d{1,4}[\sT]\d{2}:\d{2}:\d{2}' -or $first -match '^\[') { return 'DateTime' }
    } catch {}
    return 'Text'
}

# ── Grid-Spalten ──────────────────────────────────────────────────────────────
function New-Column([string]$name, [int]$width, [bool]$fill = $false) {
    $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
    $col.HeaderText = $name; $col.Name = $name
    $col.AutoSizeMode = if ($fill) { 'Fill' } else { 'None' }
    $col.Width = $width
    $col.SortMode = 'NotSortable'
    return $col
}
function Set-CsvColumns([string[]]$h) {
    $grid.Columns.Clear(); foreach ($n in $h) { [void]$grid.Columns.Add((New-Column $n 150)) }
}
function Set-CmTraceColumns {
    $grid.Columns.Clear()
    foreach ($c in @(@{N=$script:T.ColDate;W=85}, @{N=$script:T.ColTime;W=100}, @{N=$script:T.ColType;W=65},
                     @{N=$script:T.ColComp;W=120}, @{N=$script:T.ColMessage;W=600}, @{N=$script:T.ColThread;W=60})) {
        [void]$grid.Columns.Add((New-Column $c.N $c.W))
    }
}
function Set-DateTimeColumns {
    $grid.Columns.Clear()
    [void]$grid.Columns.Add((New-Column $script:T.ColTimestamp 175))
    [void]$grid.Columns.Add((New-Column $script:T.ColMessage 200 $true))
}
function Set-W3cColumns([string[]]$h) {
    $grid.Columns.Clear(); foreach ($n in $h) { [void]$grid.Columns.Add((New-Column $n 120)) }
}

function Get-FittedWidths {
    <#
      Verteilt den Platz: Jede Spalte bekommt die Breite ihres Inhalts, höchstens $Cap. Bleibt
      danach Platz im Fenster, geht er an die gekürzten Spalten, die schmalste Lücke zuerst.
    #>
    param([int[]]$Wanted, [int]$Available, [int]$Cap)
    $breite = @($Wanted | ForEach-Object { [Math]::Min($_, $Cap) })
    $frei = $Available - ($breite | Measure-Object -Sum).Sum
    foreach ($i in @(0..($Wanted.Count - 1) | Where-Object { $Wanted[$_] -gt $Cap } | Sort-Object { $Wanted[$_] })) {
        if ($frei -le 0) { break }
        $mehr = [Math]::Min($frei, $Wanted[$i] - $breite[$i])
        $breite[$i] += $mehr; $frei -= $mehr
    }
    return $breite
}

function Set-FittedColumns {
    <#
      Passt die Spalten an den Inhalt an, wie ein Doppelklick auf den rechten Rand, aber mit
      Höchstbreite. Gemessen werden Anfang, Ende und eine Auswahl dazwischen: alle Zeilen einer
      großen Datei zu messen, würde Minuten dauern. Spalten, die den Rest füllen, bleiben so.
    #>
    $rows = $s.VirtualRows
    $anzahl = $rows.Count; $spalten = $grid.Columns.Count
    if (-not $anzahl -or -not $spalten) { return }
    $zeilen = New-Object 'System.Collections.Generic.SortedSet[int]'
    for ($i = 0; $i -lt [Math]::Min(200, $anzahl); $i++) { [void]$zeilen.Add($i); [void]$zeilen.Add($anzahl - 1 - $i) }
    $schritt = [Math]::Max(1, [int]($anzahl / 200))
    for ($i = 0; $i -lt $anzahl; $i += $schritt) { [void]$zeilen.Add($i) }

    $flags = [System.Windows.Forms.TextFormatFlags]'NoPrefix, SingleLine'
    $gross = New-Object System.Drawing.Size([int]::MaxValue, [int]::MaxValue)
    $platz = $grid.ClientSize.Width - [System.Windows.Forms.SystemInformation]::VerticalScrollBarWidth - 2
    $index = @(); $wunsch = @()
    for ($c = 0; $c -lt $spalten; $c++) {
        if ($grid.Columns[$c].AutoSizeMode -eq 'Fill') { $platz -= $grid.Columns[$c].MinimumWidth; continue }
        # Nur die längsten Texte messen; bei Proportionalschrift ist der längste nicht immer der breiteste.
        $texte = @{}
        foreach ($z in $zeilen) {
            $row = $rows[$z]
            if ($c -lt $row.Length -and $row[$c]) { $w = $row[$c]; if ($w.Length -gt 400) { $w = $w.Substring(0, 400) }; $texte[$w] = $w.Length }
        }
        $breit = [System.Windows.Forms.TextRenderer]::MeasureText($grid.Columns[$c].HeaderText, $grid.Font, $gross, $flags).Width + 14
        foreach ($w in @($texte.Keys | Sort-Object { $texte[$_] } -Descending | Select-Object -First 8)) {
            $breit = [Math]::Max($breit, [System.Windows.Forms.TextRenderer]::MeasureText($w, $grid.Font, $gross, $flags).Width + 8)
        }
        $index += $c; $wunsch += [Math]::Max(40, $breit)
    }
    if (-not $index.Count) { return }
    $breiten = @(Get-FittedWidths -Wanted $wunsch -Available $platz -Cap ([Math]::Max(300, [int]($grid.ClientSize.Width * 0.4))))
    for ($i = 0; $i -lt $index.Count; $i++) { $grid.Columns[$index[$i]].Width = $breiten[$i] }
}

# ── Laden ─────────────────────────────────────────────────────────────────────
function Invoke-FullLoad {
    if ($s.Loading) { return }
    $s.Loading = $true
    $form.Cursor = [System.Windows.Forms.Cursors]::AppStarting
    $progressBar.Height = 10
    $pbChunk.Height = 10; $pbChunk.Width = 0
    [System.Windows.Forms.Application]::DoEvents()

    $grid.RowCount = 0
    $s.VirtualRows.Clear()
    $s.FilteredRows.Clear()
    $s.FilterActive = $false
    $s.ByteOffset = 0L
    $s.SearchFrom = 0
    $filterBox.Text = ''
    Set-CurrentRows

    try {
        $s.Encoding = [LogCore]::DetectEncoding($s.FilePath)
        $fileSize = (New-Object System.IO.FileInfo($s.FilePath)).Length
        # Bei einer Datei, die gerade erst angelegt wurde, ist noch nichts zu erkennen. Die
        # Entscheidung gilt dann nur vorläufig und wird beim Nachladen wiederholt - sonst bliebe
        # ein UTF-16-Protokoll ohne BOM (msiexec schreibt so) dauerhaft 8-bittig gelesen.
        $s.EncodingProvisional = ($fileSize -lt 4)

        switch ($s.Mode) {
            'CSV' {
                $s.Delimiter = [LogCore]::DetectCsvDelimiter($s.FilePath, $s.Encoding)
                # Kopfzeile separat lesen, damit die Spalten stehen, bevor Daten kommen.
                $head = [LogCore]::Load($s.FilePath, 'CSV', $s.Encoding, 0, 1, @(), ' ', $s.Delimiter)
                if ($head.Rows.Count -gt 0) { Set-CsvColumns $head.Rows[0] } else { $grid.Columns.Clear() }
                $s.ByteOffset = $head.EndOffset
                if ($head.Encoding) { $s.Encoding = $head.Encoding }
            }
            'CMTrace' { Set-CmTraceColumns }
            'W3C' {
                $delim = ' '
                $s.W3cHeaders = [LogCore]::ReadW3cFields($s.FilePath, $s.Encoding, [ref]$delim)
                $s.W3cDelimiter = $delim
                if ($s.W3cHeaders.Count -gt 0) { Set-W3cColumns $s.W3cHeaders } else { $grid.Columns.Clear() }
            }
            'Text' {
                $grid.Columns.Clear()
                [void]$grid.Columns.Add((New-Column $script:T.ColLine 200 $true))
            }
            default { Set-DateTimeColumns }
        }

        if ($s.Mode -ne 'W3C' -or $s.W3cHeaders.Count -gt 0) {
            # Blockweise lesen: schnell, aber die Oberfläche kann zwischendurch zeichnen.
            $chunkSize = 50000
            while ($true) {
                $chunk = [LogCore]::Load($s.FilePath, $s.Mode, $s.Encoding, $s.ByteOffset, $chunkSize,
                                         $s.W3cHeaders, $s.W3cDelimiter, $s.Delimiter)
                if ($chunk.Rows.Count -gt 0) { $s.VirtualRows.AddRange($chunk.Rows) }
                $s.ByteOffset = $chunk.EndOffset
                # Der erste Block liest ab Offset 0 und erkennt die Codierung am BOM selbst.
                # Sie muss übernommen werden, sonst liest jeder weitere Block falsch.
                if ($chunk.Encoding) { $s.Encoding = $chunk.Encoding }
                if ($fileSize -gt 0) {
                    $pbChunk.Width = [int]($progressBar.Width * [Math]::Min(1.0, [double]$s.ByteOffset / $fileSize))
                }
                [System.Windows.Forms.Application]::DoEvents()
                if ($chunk.Eof -or $chunk.Rows.Count -eq 0) { break }
            }
        }
    } catch {
        [System.Windows.Forms.MessageBox]::Show(($script:T.ReadError -f $_.Exception.Message),
            $script:T.WindowTitle, 'OK', 'Warning') | Out-Null
    }

    Set-CurrentRows
    Set-GridRowCount $s.VirtualRows.Count
    Set-FittedColumns
    $pbChunk.Width = $progressBar.Width
    $progressBar.Height = 0
    $form.Cursor = [System.Windows.Forms.Cursors]::Default
    $s.Loading = $false
    Update-Status
    Invoke-AutoScroll
}

function Invoke-Append {
    if ($s.Loading) { return }
    try {
        if ($s.EncodingProvisional) {
            # Die Datei war beim Öffnen noch leer. Jetzt, wo etwas drinsteht, neu bestimmen.
            $len = (New-Object System.IO.FileInfo($s.FilePath)).Length
            if ($len -ge 4) {
                $enc = [LogCore]::DetectEncoding($s.FilePath)
                $s.EncodingProvisional = $false
                if ($enc.CodePage -ne $s.Encoding.CodePage) {
                    # Andere Codierung als angenommen: von vorn lesen, sonst bleiben die
                    # bereits angezeigten Zeilen und die Byteposition falsch.
                    Invoke-FullLoad
                    return
                }
            }
        }
        $chunk = [LogCore]::Load($s.FilePath, $s.Mode, $s.Encoding, $s.ByteOffset, [int]::MaxValue,
                                 $s.W3cHeaders, $s.W3cDelimiter, $s.Delimiter)
        if ($chunk.Rows.Count -eq 0) { return }
        $s.ByteOffset = $chunk.EndOffset
        if ($chunk.Encoding) { $s.Encoding = $chunk.Encoding }
        $warLeer = $s.VirtualRows.Count -eq 0
        $s.VirtualRows.AddRange($chunk.Rows)
        if ($s.FilterActive) {
            $needle = $filterBox.Text
            $cols = $grid.Columns.Count
            foreach ($row in $chunk.Rows) {
                if ([LogCore]::Matches($row, $needle, $cols)) { $s.FilteredRows.Add($row) }
            }
        }
        Set-GridRowCount $script:CurrentRows.Count
        # Nur bei den ersten Zeilen: später würden von Hand gezogene Breiten verloren gehen.
        if ($warLeer) { Set-FittedColumns }
        Update-Status
        Invoke-AutoScroll
    } catch {}
}

# ── Filter / Suche ────────────────────────────────────────────────────────────
# Ab dieser Zeilenzahl wird blockweise gearbeitet und ein Fortschrittsfenster gezeigt.
$script:ProgressThreshold = 150000
$script:ChunkRows         = 50000

function New-ProgressDialog {
    <# Kleines Fenster mit Balken, Restzeit und Abbrechen. Gibt die Steuerelemente zurück. #>
    param([string]$Caption)
    $p = New-Object System.Windows.Forms.Form
    $p.Text = $Caption
    $p.FormBorderStyle = 'FixedDialog'
    $p.MaximizeBox = $false; $p.MinimizeBox = $false; $p.ControlBox = $false
    $p.StartPosition = 'CenterParent'
    $p.ClientSize = New-Object System.Drawing.Size(420, 120)
    $p.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $bar = New-Object System.Windows.Forms.ProgressBar
    $bar.Location = New-Object System.Drawing.Point(16, 18)
    $bar.Size = New-Object System.Drawing.Size(388, 20)
    $bar.Minimum = 0; $bar.Maximum = 1000

    $lbl = New-Object System.Windows.Forms.Label
    $lbl.Location = New-Object System.Drawing.Point(16, 46)
    $lbl.Size = New-Object System.Drawing.Size(388, 20)
    $lbl.ForeColor = [System.Drawing.Color]::DimGray

    $btn = New-Object System.Windows.Forms.Button
    $btn.Text = $script:T.Cancel
    $btn.Size = New-Object System.Drawing.Size(110, 28)
    $btn.Location = New-Object System.Drawing.Point(294, 76)
    $btn.Add_Click({ $script:CancelRequested = $true })

    $p.Controls.AddRange(@($bar, $lbl, $btn))
    $p.Show($form)
    [System.Windows.Forms.Application]::DoEvents()
    return [pscustomobject]@{ Form = $p; Bar = $bar; Label = $lbl; Button = $btn }
}

function Format-Remaining {
    <# Restzeit menschenlesbar - Sekunden bis knapp eine Minute, darüber Minuten. #>
    param([double]$Seconds)
    if ($Seconds -lt 1)  { return $script:T.RemainSoon }
    if ($Seconds -lt 90) { return ($script:T.RemainSec -f [math]::Ceiling($Seconds)) }
    return ($script:T.RemainMin -f [math]::Ceiling($Seconds / 60))
}

function Invoke-Filter {
    # Riegel gegen Mehrfachauslösung: ohne ihn stapeln sich Tastendrücke, die während eines
    # laufenden Filters in die Warteschlange fallen, und werden anschließend alle abgearbeitet.
    if ($script:Busy) { return }
    $text = $filterBox.Text
    if (-not $text) { Invoke-ClearFilter; return }

    $script:Busy = $true
    $script:CancelRequested = $false
    $total = $s.VirtualRows.Count
    $cols = $grid.Columns.Count
    $dlg = $null
    try {
        if ($total -le $script:ProgressThreshold) {
            $form.Cursor = [System.Windows.Forms.Cursors]::AppStarting
            [void][LogCore]::Filter($s.VirtualRows, $s.FilteredRows, $text, $cols)
        } else {
            $s.FilteredRows.Clear()
            $dlg = New-ProgressDialog -Caption $script:T.FilterProgress
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $pos = 0
            while ($pos -lt $total) {
                $pos = [LogCore]::FilterRange($s.VirtualRows, $s.FilteredRows, $text, $cols, $pos, $script:ChunkRows)
                $frac = [double]$pos / $total
                $dlg.Bar.Value = [int]([math]::Min(1000, $frac * 1000))
                $rest = if ($frac -gt 0.01) { ($sw.Elapsed.TotalSeconds / $frac) - $sw.Elapsed.TotalSeconds } else { 0 }
                $dlg.Label.Text = ('{0}   -   {1}' -f ($script:T.ProgressRows -f $pos, $total), (Format-Remaining $rest))
                [System.Windows.Forms.Application]::DoEvents()
                if ($script:CancelRequested) { break }
            }
            if ($script:CancelRequested) {
                # Abbruch lässt die Ansicht unverändert - ein halber Filter wäre irreführend.
                $s.FilteredRows.Clear()
                return
            }
        }
        $s.FilterActive = $true
        $s.SearchFrom = 0
        Set-CurrentRows
        Set-GridRowCount $s.FilteredRows.Count
        Update-Status
    } finally {
        if ($dlg) { $dlg.Form.Close(); $dlg.Form.Dispose() }
        $form.Cursor = [System.Windows.Forms.Cursors]::Default
        $script:Busy = $false
    }
}

function Invoke-ClearFilter {
    $s.FilterActive = $false
    $s.FilteredRows.Clear()
    $filterBox.Text = ''
    $s.SearchFrom = 0
    Set-CurrentRows
    Set-GridRowCount $s.VirtualRows.Count
    Update-Status
}

function Invoke-Search {
    if ($script:Busy) { return }
    $text = $searchBox.Text
    if (-not $text) { return }
    $rows = $script:CurrentRows
    if ($rows.Count -eq 0) { return }

    $script:Busy = $true
    $script:CancelRequested = $false
    $dlg = $null
    try {
        if ($rows.Count -le $script:ProgressThreshold) {
            $idx = [LogCore]::Find($rows, $text, $s.SearchFrom, $grid.Columns.Count)
        } else {
            $dlg = New-ProgressDialog -Caption $script:T.SearchProgress
            $sw = [System.Diagnostics.Stopwatch]::StartNew()
            $idx = -1; $done = 0; $total = $rows.Count
            while ($done -lt $total) {
                $take = [math]::Min($script:ChunkRows, $total - $done)
                $idx = [LogCore]::FindRange($rows, $text, ($s.SearchFrom + $done), $take, $grid.Columns.Count)
                if ($idx -ge 0) { break }
                $done += $take
                $frac = [double]$done / $total
                $dlg.Bar.Value = [int]([math]::Min(1000, $frac * 1000))
                $rest = if ($frac -gt 0.01) { ($sw.Elapsed.TotalSeconds / $frac) - $sw.Elapsed.TotalSeconds } else { 0 }
                $dlg.Label.Text = ('{0}   -   {1}' -f ($script:T.ProgressRows -f $done, $total), (Format-Remaining $rest))
                [System.Windows.Forms.Application]::DoEvents()
                if ($script:CancelRequested) { return }
            }
        }
    } finally {
        if ($dlg) { $dlg.Form.Close(); $dlg.Form.Dispose() }
        $script:Busy = $false
    }

    if ($idx -lt 0) {
        [System.Windows.Forms.MessageBox]::Show(($script:T.NotFound -f $text), $script:T.NotFoundTitle, 'OK', 'Information') | Out-Null
        $s.SearchFrom = 0
        return
    }
    $grid.ClearSelection()
    try { $grid.Rows[$idx].Selected = $true } catch {}
    $grid.FirstDisplayedScrollingRowIndex = $idx
    $s.SearchFrom = ($idx + 1) % $rows.Count
}

# ── Detail / Status / Scroll ─────────────────────────────────────────────────
function Update-Detail {
    if ($grid.SelectedRows.Count -eq 0) { $detailBox.Text = ''; return }
    $idx = $grid.SelectedRows[0].Index
    foreach ($r in $grid.SelectedRows) { if ($r.Index -lt $idx) { $idx = $r.Index } }
    $rows = $script:CurrentRows
    if ($idx -lt 0 -or $idx -ge $rows.Count) { return }
    $row = $rows[$idx]
    $colCount = [Math]::Min($row.Length, $grid.Columns.Count)
    $sb = [System.Text.StringBuilder]::new()
    for ($c = 0; $c -lt $colCount; $c++) {
        if ($c -gt 0) { [void]$sb.Append('   |   ') }
        [void]$sb.Append($grid.Columns[$c].HeaderText).Append(': ').Append($row[$c])
    }
    $detailBox.Text = $sb.ToString()
}

function Invoke-AutoScroll {
    if ($autoScrollCheck.Checked -and $grid.RowCount -gt 0) {
        try { $grid.FirstDisplayedScrollingRowIndex = $grid.RowCount - 1 } catch {}
    }
}

function Update-Status {
    if (-not $s.FilePath) { $statusLabel.Text = $script:T.NoFile; return }
    $name  = [System.IO.Path]::GetFileName($s.FilePath)
    $extra = switch ($s.Mode) {
        'CSV' { '  |  ' + ($script:T.StatusDelim -f $s.Delimiter) }
        'W3C' { '  |  ' + ($script:T.StatusDelim -f $s.W3cDelimiter) + '  |  ' + ($script:T.StatusColumns -f $s.W3cHeaders.Count) }
        default { '' }
    }
    $rowInfo = if ($s.FilterActive) {
        $script:T.RowsFiltered -f $s.FilteredRows.Count, $s.VirtualRows.Count
    } else {
        $script:T.Rows -f $s.VirtualRows.Count
    }
    $statusLabel.Text = "$name  |  $rowInfo  |  $($script:T.StatusMode -f $s.Mode)$extra  |  $(Get-Date -Format 'HH:mm:ss')"
}

# ── Modus ─────────────────────────────────────────────────────────────────────
function Set-ModeButtons([string]$active) {
    $btnCsv.Checked=$active-eq'CSV'; $btnCmTrace.Checked=$active-eq'CMTrace'
    $btnDateTime.Checked=$active-eq'DateTime'; $btnW3c.Checked=$active-eq'W3C'
    $btnText.Checked=$active-eq'Text'
}
function Switch-To([string]$m) {
    $s.Mode=$m; $s.ManualMode=$true; Set-ModeButtons $m; if ($s.FilePath) { Invoke-FullLoad }
}
function Open-File([string]$fp, [string]$StartMode) {
    if (-not (Test-Path -LiteralPath $fp)) { return }
    # Ein von Hand gewählter Modus gehört zur Datei: Dieselbe Datei behält ihn, eine andere wird neu erkannt.
    if ($StartMode) { $s.Mode=$StartMode; $s.ManualMode=$true; Set-ModeButtons $StartMode }
    elseif ($fp -ne $s.FilePath) { $s.ManualMode=$false }
    $s.FilePath=$fp; $form.Text="$($script:T.WindowTitle)  –  $([System.IO.Path]::GetFileName($fp))  -  $script:BlogUrl"
    if (-not $s.ManualMode) { $s.Mode=Get-AutoMode $fp; Set-ModeButtons $s.Mode }
    $s.LastWriteTime=[datetime]::MinValue; $s.LastLength=-1L
    Invoke-FullLoad; $timer.Start()
}

# ── SMTP-Protokolle aus Exchange ──────────────────────────────────────────────
# Exchange wird erst beim Klick geladen: Der Betrachter soll überall starten, auch ohne Exchange.
function Get-SmtpLogFolder {
    <#
      Fragt Exchange nach den Ordnern der SMTP-Protokolle, für alle Server der Organisation.
      Gefragt wird Exchange selbst und nicht die Registry, damit auch verschobene Ordner stimmen.
      Ordner anderer Server kommen als Freigabepfad der jeweiligen Laufwerksfreigabe (\\Server\C$\..., \\Server\D$\... je nach Laufwerk). Dieser Rechner steht vorn.
    #>
    if (-not (Get-Command Get-TransportService -ErrorAction SilentlyContinue)) {
        $snapin = 'Microsoft.Exchange.Management.PowerShell.SnapIn'
        if ($PSVersionTable.PSEdition -eq 'Core' -or
            -not (Get-PSSnapin -Registered -Name $snapin -ErrorAction SilentlyContinue)) { throw $script:T.SmtpNoShell }
        Add-PSSnapin $snapin -ErrorAction Stop
    }
    $ordner = foreach ($dienst in @(@{ Name = 'Frontend Transport'; Cmdlet = 'Get-FrontendTransportService' },
                                    @{ Name = 'Transport';          Cmdlet = 'Get-TransportService' })) {
        if (-not (Get-Command $dienst.Cmdlet -ErrorAction SilentlyContinue)) { throw ($script:T.SmtpNoRight -f $dienst.Cmdlet) }
        foreach ($server in @(& $dienst.Cmdlet -WarningAction SilentlyContinue -ErrorAction Stop)) {
            foreach ($richtung in 'Receive', 'Send') {
                $pfad = "$($server."${richtung}ProtocolLogPath")"
                if (-not $pfad) { continue }   # leerer Pfad = Protokollierung für den Dienst abgeschaltet
                $lokal = "$($server.Name)" -ieq $env:COMPUTERNAME
                if (-not $lokal -and $pfad -match '^([A-Za-z]):\\(.*)$') { $pfad = '\\{0}\{1}$\{2}' -f $server.Name, $Matches[1], $Matches[2] }
                [pscustomobject]@{ Server = "$($server.Name)"; Lokal = $lokal; Dienst = $dienst.Name; Richtung = $richtung; Pfad = $pfad }
            }
        }
    }
    if (-not $ordner) { throw $script:T.SmtpNoFolder }
    @($ordner | Sort-Object @{ Expression = 'Lokal'; Descending = $true }, Server, Dienst, Richtung)
}

function Get-NewestLogFile {
    # Neuestes Protokoll eines Ordners oder $null. Maßgeblich ist der Name (RECV2026122223-2.LOG:
    # Stunde, laufende Nummer) - die Zeit im Verzeichnis hinkt bei offenen Dateien hinterher.
    param([string]$Pfad)
    $datei = Get-ChildItem -LiteralPath $Pfad -Filter '*.log' -File -ErrorAction Stop |
        Sort-Object @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { $Matches[1].PadRight(10, '0') } else { '' } }; Descending = $true },
                    @{ Expression = { if ($_.Name -match '(\d{8,10})-(\d+)\.log$') { [int]$Matches[2] } else { 0 } }; Descending = $true },
                    @{ Expression = 'LastWriteTime'; Descending = $true } |
        Select-Object -First 1
    if ($datei) { $datei.FullName }
}

function New-SmtpLogDialog {
    # Auswahl des Ordners; nach dem Schließen steht die gewählte Datei in Tag, sonst $null.
    param([object[]]$Ordner)
    $d = New-Object System.Windows.Forms.Form
    $d.Text = $script:T.SmtpTitle; $d.StartPosition = 'CenterParent'
    $d.ClientSize = New-Object System.Drawing.Size(1010, 300); $d.MinimumSize = New-Object System.Drawing.Size(560, 240)
    $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.ShowInTaskbar = $false

    $liste = New-Object System.Windows.Forms.ListView
    $liste.Name = 'liste'; $liste.View = 'Details'; $liste.FullRowSelect = $true; $liste.MultiSelect = $false; $liste.HideSelection = $false
    $liste.SetBounds(12, 12, 986, 210); $liste.Anchor = 'Top, Bottom, Left, Right'
    foreach ($sp in @(@($script:T.SmtpServer, 100), @($script:T.SmtpService, 130), @($script:T.SmtpDirection, 80), @($script:T.SmtpFolder, 650))) {
        [void]$liste.Columns.Add($sp[0], $sp[1])
    }
    foreach ($o in $Ordner) {
        $zeile = [System.Windows.Forms.ListViewItem]::new([string[]]@($o.Server, $o.Dienst, $script:T."Smtp$($o.Richtung)", $o.Pfad))
        $zeile.Tag = $o.Pfad
        [void]$liste.Items.Add($zeile)
    }
    if ($liste.Items.Count) { $liste.Items[0].Selected = $true }

    $meldung = New-Object System.Windows.Forms.Label
    $meldung.Name = 'meldung'; $meldung.ForeColor = [System.Drawing.Color]::Firebrick
    $meldung.SetBounds(12, 226, 986, 32); $meldung.Anchor = 'Bottom, Left, Right'

    $neueste = New-Object System.Windows.Forms.Button
    $neueste.Name = 'neueste'; $neueste.Text = $script:T.SmtpNewest; $neueste.SetBounds(628, 262, 130, 28)
    $waehlen = New-Object System.Windows.Forms.Button
    $waehlen.Name = 'waehlen'; $waehlen.Text = $script:T.SmtpChoose; $waehlen.SetBounds(764, 262, 124, 28)
    $abbrechen = New-Object System.Windows.Forms.Button
    $abbrechen.Text = $script:T.Cancel; $abbrechen.DialogResult = 'Cancel'; $abbrechen.SetBounds(894, 262, 104, 28)
    foreach ($k in $neueste, $waehlen, $abbrechen) { $k.Anchor = 'Bottom, Right' }

    $neueste.Add_Click({
        $dlg = $this.FindForm(); $l = $dlg.Controls['liste']; $m = $dlg.Controls['meldung']
        if (-not $l.SelectedItems.Count) { return }
        $dlg.Cursor = [System.Windows.Forms.Cursors]::WaitCursor; $m.Text = ''
        try {
            $datei = Get-NewestLogFile $l.SelectedItems[0].Tag
            if ($datei) { $dlg.Tag = $datei; $dlg.Close() } else { $m.Text = $script:T.SmtpEmpty }
        } catch { $m.Text = $script:T.SmtpUnreadable -f $_.Exception.Message }
        finally { $dlg.Cursor = [System.Windows.Forms.Cursors]::Default }
    })
    $waehlen.Add_Click({
        $dlg = $this.FindForm(); $l = $dlg.Controls['liste']
        if (-not $l.SelectedItems.Count) { return }
        $oeffnen = New-Object System.Windows.Forms.OpenFileDialog
        $oeffnen.Filter = $script:T.FileFilter; $oeffnen.InitialDirectory = $l.SelectedItems[0].Tag
        if ($oeffnen.ShowDialog($dlg) -eq 'OK') { $dlg.Tag = $oeffnen.FileName; $dlg.Close() }
    })
    $liste.Add_DoubleClick({ $this.FindForm().Controls['neueste'].PerformClick() })
    $d.Controls.AddRange(@($liste, $meldung, $neueste, $waehlen, $abbrechen))
    $d.AcceptButton = $neueste; $d.CancelButton = $abbrechen
    return $d
}

function Open-SmtpLog {
    $statusLabel.Text = $script:T.SmtpReading
    $form.Cursor = [System.Windows.Forms.Cursors]::WaitCursor
    $form.Refresh()
    $fehler = ''
    try { $ordner = @(Get-SmtpLogFolder) }
    catch {
        $fehler = $_.Exception.Message
        if ($fehler -notin $script:T.SmtpNoShell, $script:T.SmtpNoFolder) { $fehler = $script:T.SmtpFailed -f $fehler }
    }
    finally { $form.Cursor = [System.Windows.Forms.Cursors]::Default; Update-Status }
    if ($fehler) {
        [void][System.Windows.Forms.MessageBox]::Show($form, $fehler, $script:T.SmtpTitle, 'OK', 'Warning')
        return
    }
    $d = New-SmtpLogDialog -Ordner $ordner
    try { [void]$d.ShowDialog($form); $datei = $d.Tag } finally { $d.Dispose() }
    if ($datei) {
        Open-File $datei
    }
}

# ── Einstellungen und eigene Farben ──────────────────────────────────────────
function Get-ViewerSetting([string]$Name) {
    (Get-ItemProperty -Path $script:StateKey -Name $Name -ErrorAction SilentlyContinue).$Name
}
function Set-ViewerSetting([string]$Name, $Value, [string]$Type) {
    # Ohne -Force: New-Item -Force würde einen vorhandenen Schlüssel samt Werten neu anlegen.
    if (-not (Test-Path $script:StateKey)) { [void](New-Item -Path $script:StateKey -ErrorAction Stop) }
    Set-ItemProperty -Path $script:StateKey -Name $Name -Value $Value -Type $Type -ErrorAction Stop
}

function New-ColorRule([string]$Text, [System.Drawing.Color]$Color) {
    # Auf dunklen Farben ist schwarze Schrift nicht lesbar.
    $hell = (0.299 * $Color.R + 0.587 * $Color.G + 0.114 * $Color.B) -ge 128
    [pscustomobject]@{ Text = $Text; Color = $Color; Fore = $(if ($hell) { [System.Drawing.Color]::Black } else { [System.Drawing.Color]::White }) }
}
function ConvertTo-RuleLine($Rule) { '{0:X2}{1:X2}{2:X2} {3}' -f $Rule.Color.R, $Rule.Color.G, $Rule.Color.B, $Rule.Text }
function ConvertFrom-RuleLine([string]$Line) {
    if ($Line -notmatch '^([0-9A-Fa-f]{6}) (.*\S.*)$') { return }
    $n = [Convert]::ToInt32($Matches[1], 16)
    New-ColorRule $Matches[2] ([System.Drawing.Color]::FromArgb(($n -shr 16) -band 255, ($n -shr 8) -band 255, $n -band 255))
}
$script:ColorRules = @(Get-ViewerSetting 'ColorRules' | Where-Object { $_ } | ForEach-Object { ConvertFrom-RuleLine $_ })
$script:RulePalette = @(@(170,210,255), @(190,235,190), @(225,200,250), @(255,214,165), @(175,235,235)) |
    ForEach-Object { [System.Drawing.Color]::FromArgb($_[0], $_[1], $_[2]) }

function New-RulesDialog {
    <# Fenster für die eigenen Farben. Die Regeln stehen je Zeile in Tag; übernommen wird erst mit OK. #>
    param($Rules)
    $d = New-Object System.Windows.Forms.Form
    $d.Text = $script:T.RulesTitle; $d.StartPosition = 'CenterParent'
    $d.ClientSize = New-Object System.Drawing.Size(560, 372); $d.MinimumSize = New-Object System.Drawing.Size(500, 340)
    $d.MinimizeBox = $false; $d.MaximizeBox = $false; $d.ShowInTaskbar = $false; $d.ShowIcon = $false
    $d.Font = New-Object System.Drawing.Font('Segoe UI', 9)
    $neu = {
        param($Typ, $Name, $Text, $X, $Y, $W, $H, $Anker)
        $c = New-Object "System.Windows.Forms.$Typ"; $c.Name = $Name; $c.Text = $Text
        $c.Location = New-Object System.Drawing.Point($X, $Y); $c.Size = New-Object System.Drawing.Size($W, $H); $c.Anchor = $Anker
        $d.Controls.Add($c); $c
    }
    $null = & $neu Label 'intro' $script:T.RulesIntro 12 10 536 50 'Top, Left, Right'
    $null = & $neu Label 'lbl' $script:T.RulesText 12 71 40 20 'Top, Left'
    $feld = & $neu TextBox 'text' '' 56 68 268 24 'Top, Left, Right'
    $farbe = & $neu Button 'color' $script:T.RulesColor 332 66 90 27 'Top, Right'
    $dazu = & $neu Button 'add' $script:T.RulesAdd 430 66 118 27 'Top, Right'
    $liste = & $neu ListView 'list' '' 12 104 410 216 'Top, Bottom, Left, Right'
    $weg = & $neu Button 'remove' $script:T.RulesRemove 430 104 118 27 'Top, Right'
    $hoch = & $neu Button 'up' $script:T.RulesUp 430 137 118 27 'Top, Right'
    $runter = & $neu Button 'down' $script:T.RulesDown 430 170 118 27 'Top, Right'
    $ok = & $neu Button 'ok' 'OK' 340 332 100 28 'Bottom, Right'
    $ab = & $neu Button 'cancel' $script:T.Cancel 448 332 100 28 'Bottom, Right'
    $ab.DialogResult = 'Cancel'; $d.CancelButton = $ab; $d.AcceptButton = $dazu
    $liste.View = 'Details'; $liste.HeaderStyle = 'None'; $liste.FullRowSelect = $true; $liste.MultiSelect = $false; $liste.HideSelection = $false
    [void]$liste.Columns.Add('', 385)
    $farbe.FlatStyle = 'Flat'

    # Die Ereignisse laufen, während das Fenster offen ist; alles Nötige hängt am Fenster selbst.
    $script:RulesUi = @{ Form = $d; Text = $feld; Color = $farbe; Add = $dazu; List = $liste; Remove = $weg; Up = $hoch; Down = $runter }
    foreach ($r in $Rules) { Add-RuleItem $r }
    Set-NextRuleColor
    $liste.Add_SelectedIndexChanged({ Update-RuleButtons })
    $feld.Add_TextChanged({ Update-RuleButtons })
    $farbe.Add_Click({
        $u = $script:RulesUi
        $cd = New-Object System.Windows.Forms.ColorDialog; $cd.FullOpen = $true; $cd.Color = $u.Color.BackColor
        if ($cd.ShowDialog($u.Form) -eq 'OK') { Set-RuleColor $cd.Color }
        $cd.Dispose()
    })
    $dazu.Add_Click({ Add-RuleFromInput })
    $weg.Add_Click({ $l = $script:RulesUi.List; if ($l.SelectedItems.Count) { $l.Items.Remove($l.SelectedItems[0]) }; Update-RuleButtons })
    $hoch.Add_Click({ Move-RuleItem -1 })
    $runter.Add_Click({ Move-RuleItem 1 })
    # Ein eingetippter, aber noch nicht hinzugefügter Text soll nicht verloren gehen.
    $ok.Add_Click({ Add-RuleFromInput; $script:RulesUi.Form.DialogResult = 'OK' })
    Update-RuleButtons
    return $d
}
function Add-RuleItem($Rule) {
    $i = New-Object System.Windows.Forms.ListViewItem $Rule.Text
    $i.BackColor = $Rule.Color; $i.ForeColor = $Rule.Fore; $i.Tag = $Rule
    [void]$script:RulesUi.List.Items.Add($i)
}
function Set-RuleColor([System.Drawing.Color]$Color) {
    $b = $script:RulesUi.Color; $b.BackColor = $Color; $b.ForeColor = (New-ColorRule '' $Color).Fore
}
function Set-NextRuleColor {
    # Die erste Farbe der Palette, die noch keine Regel hat.
    $benutzt = @($script:RulesUi.List.Items | ForEach-Object { $_.BackColor.ToArgb() })
    $frei = @($script:RulePalette | Where-Object { $benutzt -notcontains $_.ToArgb() })
    Set-RuleColor $(if ($frei.Count) { $frei[0] } else { $script:RulePalette[0] })
}
function Add-RuleFromInput {
    $u = $script:RulesUi; $text = $u.Text.Text.Trim()
    if (-not $text) { return }
    $regel = New-ColorRule $text $u.Color.BackColor
    $da = @($u.List.Items | Where-Object { $_.Text -eq $text })
    if ($da.Count) { $da[0].BackColor = $regel.Color; $da[0].ForeColor = $regel.Fore; $da[0].Tag = $regel } else { Add-RuleItem $regel }
    $u.Text.Clear(); Set-NextRuleColor; [void]$u.Text.Focus(); Update-RuleButtons
}
function Move-RuleItem([int]$Um) {
    $l = $script:RulesUi.List
    if (-not $l.SelectedItems.Count) { return }
    $i = $l.SelectedItems[0]; $nach = $i.Index + $Um
    if ($nach -lt 0 -or $nach -ge $l.Items.Count) { return }
    $l.Items.Remove($i); [void]$l.Items.Insert($nach, $i); $i.Selected = $true; Update-RuleButtons
}
function Update-RuleButtons {
    $u = $script:RulesUi; $n = if ($u.List.SelectedItems.Count) { $u.List.SelectedItems[0].Index } else { -1 }
    $u.Add.Enabled = [bool]$u.Text.Text.Trim(); $u.Remove.Enabled = $n -ge 0
    $u.Up.Enabled = $n -gt 0; $u.Down.Enabled = $n -ge 0 -and $n -lt $u.List.Items.Count - 1
}
function Set-ColorRules($Rules) {
    $script:ColorRules = @($Rules)
    $script:LevelCache.Clear(); $grid.Invalidate()
    try { Set-ViewerSetting 'ColorRules' ([string[]]@($script:ColorRules | ForEach-Object { ConvertTo-RuleLine $_ })) 'MultiString' }
    catch { [void][System.Windows.Forms.MessageBox]::Show(($script:T.RulesSaveError -f $_.Exception.Message), $script:T.WindowTitle, 'OK', 'Warning') }
}
function Show-RulesDialog {
    $d = New-RulesDialog $script:ColorRules
    if ($d.ShowDialog($form) -eq 'OK') { Set-ColorRules @($script:RulesUi.List.Items | ForEach-Object { $_.Tag }) }
    $d.Dispose()
}

# ── UI ───────────────────────────────────────────────────────────────────────
$form = New-Object System.Windows.Forms.Form
$form.Text="$($script:T.WindowTitle)  -  $script:BlogUrl"; $form.Size=New-Object System.Drawing.Size(1200,740)
$form.StartPosition='CenterScreen'; $form.MinimumSize=New-Object System.Drawing.Size(800,500)
# Fenstersymbol: aus der eigenen EXE, beim Skriptstart aus LogViewer.ico daneben.
# NICHT über ExtractAssociatedIcon: das liefert ausschliesslich die 32er-Variante, auch
# wenn die Ressource 16 bis 256 Pixel enthaelt. Windows rechnet sie dann fuer die
# Titelleiste auf 16 herunter, und das Symbol wirkt dort matschig. ExtractIconEx gibt
# die grosse UND die kleine Fassung getrennt zurueck.
# Native.WinIcon wird oben im gemeinsamen Add-Type-Block mitkompiliert; die Pruefungen
# weiter unten bleiben, damit das Fenster auch dann erscheint, wenn der Typ fehlt.
$script:SmallIconHandle = [IntPtr]::Zero
try {
    $selfPath = [Diagnostics.Process]::GetCurrentProcess().MainModule.FileName
    if (([IO.Path]::GetFileNameWithoutExtension($selfPath)) -notin @('powershell', 'pwsh', 'powershell_ise')) {
        $big = [IntPtr]::Zero; $small = [IntPtr]::Zero
        if (('Native.WinIcon' -as [type]) -and
            ([Native.WinIcon]::ExtractIconEx($selfPath, 0, [ref]$big, [ref]$small, 1) -gt 0) -and
            $big -ne [IntPtr]::Zero) {
            $form.Icon = [System.Drawing.Icon]::FromHandle($big)
            $script:SmallIconHandle = $small
        }
        else { $form.Icon = [System.Drawing.Icon]::ExtractAssociatedIcon($selfPath) }
    } else {
        # Als Skript: die Datei daneben bringt alle Groessen von selbst mit.
        $icoPath = Join-Path (Split-Path $PSCommandPath -Parent) 'LogViewer.ico'
        if (Test-Path $icoPath) { $form.Icon = New-Object System.Drawing.Icon($icoPath) }
    }
} catch { }

$tools = New-Object System.Windows.Forms.ToolStrip
$tools.GripStyle='Hidden'; $tools.Padding=New-Object System.Windows.Forms.Padding(4,2,4,2)

$btnOpen=New-Object System.Windows.Forms.ToolStripButton; $btnOpen.Text=$script:T.Open; $btnOpen.DisplayStyle='Text'
$btnSmtp=New-Object System.Windows.Forms.ToolStripButton; $btnSmtp.Text=$script:T.Smtp; $btnSmtp.DisplayStyle='Text'; $btnSmtp.ToolTipText=$script:T.SmtpTip
[void]$tools.Items.Add($btnOpen); [void]$tools.Items.Add($btnSmtp); [void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripLabel $script:T.ModeLabel))

foreach ($def in @(@{Var='btnCsv';L='CSV'},@{Var='btnCmTrace';L='CMTrace'},
                   @{Var='btnDateTime';L=$script:T.ModeDateTime},@{Var='btnW3c';L='W3C'},
                   @{Var='btnText';L='Text'})) {
    $b=New-Object System.Windows.Forms.ToolStripButton; $b.Text=$def.L; $b.DisplayStyle='Text'; $b.CheckOnClick=$false
    [void]$tools.Items.Add($b); Set-Variable -Name $def.Var -Value $b
}
$btnCsv.Checked=$true
[void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$autoScrollCheck=New-Object System.Windows.Forms.CheckBox; $autoScrollCheck.Text=$script:T.AutoScroll
$autoScrollCheck.Checked=$true; $autoScrollCheck.AutoSize=$true
[void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripControlHost $autoScrollCheck))
$markCheck=New-Object System.Windows.Forms.CheckBox; $markCheck.Text=$script:T.MarkLevels
$markCheck.Checked=(Get-ViewerSetting 'MarkLevels') -ne 0; $markCheck.AutoSize=$true
$markToolTip=New-Object System.Windows.Forms.ToolTip
$markToolTip.SetToolTip($markCheck, $script:T.MarkLevelsTip)
[void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripControlHost $markCheck))
$btnRules=New-Object System.Windows.Forms.ToolStripButton; $btnRules.Text=$script:T.Rules; $btnRules.DisplayStyle='Text'; $btnRules.ToolTipText=$script:T.RulesTip
[void]$tools.Items.Add($btnRules)
[void]$tools.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
$btnAbout=New-Object System.Windows.Forms.ToolStripButton
$btnAbout.Text=$script:T.About; $btnAbout.DisplayStyle='Text'
[void]$tools.Items.Add($btnAbout)

$tools2 = New-Object System.Windows.Forms.ToolStrip
$tools2.GripStyle='Hidden'; $tools2.Padding=New-Object System.Windows.Forms.Padding(4,1,4,1)

[void]$tools2.Items.Add((New-Object System.Windows.Forms.ToolStripLabel $script:T.SearchLabel))
$searchBox=New-Object System.Windows.Forms.ToolStripTextBox; $searchBox.Width=200
[void]$tools2.Items.Add($searchBox)
$btnSearch=New-Object System.Windows.Forms.ToolStripButton; $btnSearch.Text=$script:T.SearchNext; $btnSearch.DisplayStyle='Text'
[void]$tools2.Items.Add($btnSearch)
[void]$tools2.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
[void]$tools2.Items.Add((New-Object System.Windows.Forms.ToolStripLabel $script:T.FilterLabel))
$filterBox=New-Object System.Windows.Forms.ToolStripTextBox; $filterBox.Width=200
[void]$tools2.Items.Add($filterBox)
$btnFilter=New-Object System.Windows.Forms.ToolStripButton; $btnFilter.Text=$script:T.FilterApply; $btnFilter.DisplayStyle='Text'
[void]$tools2.Items.Add($btnFilter)
$btnClearFilter=New-Object System.Windows.Forms.ToolStripButton; $btnClearFilter.Text='✕'; $btnClearFilter.DisplayStyle='Text'; $btnClearFilter.ToolTipText=$script:T.FilterClearTip
[void]$tools2.Items.Add($btnClearFilter)

$grid=New-Object System.Windows.Forms.DataGridView
$grid.Dock='Fill'; $grid.VirtualMode=$true; $grid.ReadOnly=$true
$grid.AllowUserToAddRows=$false; $grid.AllowUserToDeleteRows=$false; $grid.RowHeadersVisible=$false
$grid.AllowUserToResizeRows=$false
$grid.SelectionMode='FullRowSelect'; $grid.MultiSelect=$true
$grid.BackgroundColor=[System.Drawing.SystemColors]::Window; $grid.BorderStyle='None'
$grid.ColumnHeadersHeightSizeMode='AutoSize'; $grid.AutoSizeColumnsMode='None'
$grid.ClipboardCopyMode='EnableWithoutHeaderText'
# Doppeltes Puffern spart beim Scrollen langer Listen sichtbar Zeichenzeit.
try {
    $dbProp = [System.Windows.Forms.DataGridView].GetProperty('DoubleBuffered',
              [System.Reflection.BindingFlags]::Instance -bor [System.Reflection.BindingFlags]::NonPublic)
    $dbProp.SetValue($grid, $true, $null)
} catch {}

$detailPanel=New-Object System.Windows.Forms.Panel; $detailPanel.Dock='Bottom'; $detailPanel.Height=72
$detailPanel.BackColor=[System.Drawing.SystemColors]::ControlLight
$detailPanel.MinimumSize=New-Object System.Drawing.Size(0,30)
$detailBox=New-Object System.Windows.Forms.TextBox
$detailBox.Dock='Fill'; $detailBox.ReadOnly=$true; $detailBox.Multiline=$true
$detailBox.WordWrap=$true; $detailBox.ScrollBars='Vertical'; $detailBox.BorderStyle='None'
$detailBox.BackColor=[System.Drawing.SystemColors]::ControlLight
$detailBox.Font=New-Object System.Drawing.Font('Consolas',9)
$detailBox.Margin=New-Object System.Windows.Forms.Padding(4)
$sep=New-Object System.Windows.Forms.Panel; $sep.Dock='Top'; $sep.Height=1
$sep.BackColor=[System.Drawing.Color]::FromArgb(180,180,180)
$detailPanel.Controls.Add($detailBox); $detailPanel.Controls.Add($sep)

$detailSplitter=New-Object System.Windows.Forms.Splitter
$detailSplitter.Dock='Bottom'; $detailSplitter.Height=4
$detailSplitter.BackColor=[System.Drawing.Color]::FromArgb(160,160,160)
$detailSplitter.Cursor=[System.Windows.Forms.Cursors]::HSplit
$detailSplitter.MinSize=30; $detailSplitter.MinExtra=60

$status=New-Object System.Windows.Forms.StatusStrip
$statusLabel=New-Object System.Windows.Forms.ToolStripStatusLabel
$statusLabel.Text=$script:T.NoFile
$statusLabel.TextAlign='MiddleLeft'; $statusLabel.Spring=$true
[void]$status.Items.Add($statusLabel)
$progressBar=New-Object System.Windows.Forms.Panel
$progressBar.Dock='Bottom'; $progressBar.Height=0
$progressBar.BackColor=[System.Drawing.SystemColors]::ControlLight

$pbChunk=New-Object System.Windows.Forms.Panel
$pbChunk.Size=New-Object System.Drawing.Size(0,0)
$pbChunk.BackColor=[System.Drawing.Color]::SteelBlue
$pbChunk.Top=0; $pbChunk.Left=0
$progressBar.Controls.Add($pbChunk)

$ctx=New-Object System.Windows.Forms.ContextMenuStrip
$ctxCopy=New-Object System.Windows.Forms.ToolStripMenuItem $script:T.CopyRows
$ctxCopy.ShortcutKeys=[System.Windows.Forms.Keys]::Control -bor [System.Windows.Forms.Keys]::C
[void]$ctx.Items.Add($ctxCopy)
$grid.ContextMenuStrip=$ctx

# Layout: zuletzt hinzugefügt = zuerst an der Kante verankert
$form.Controls.Add($grid)
$form.Controls.Add($detailSplitter)
$form.Controls.Add($detailPanel)
$form.Controls.Add($progressBar)
$form.Controls.Add($status)
$form.Controls.Add($tools2)
$form.Controls.Add($tools)

# ── Events ───────────────────────────────────────────────────────────────────
# Läuft pro sichtbarer Zelle - hier zählt jeder eingesparte Zugriff.
$grid.Add_CellValueNeeded({
    $rows = $script:CurrentRows
    $r = $_.RowIndex
    if ($r -ge 0 -and $r -lt $rows.Count) {
        $row = $rows[$r]
        $c = $_.ColumnIndex
        if ($c -ge 0 -and $c -lt $row.Length) { $_.Value = $row[$c] }
    }
})

# Dieselben Farben wie die CMTrace-Typspalte - eine gelbe und eine rote Zeile sollen in
# jedem Format gleich aussehen.
$script:ColWarn  = [System.Drawing.Color]::FromArgb(255,248,200)
$script:ColError = [System.Drawing.Color]::FromArgb(255,180,180)

# Formate ohne Typspalte tragen die Schwere im Text: "[ERROR]", "*ERROR*", "WARN".
# Wortgrenzen, damit "Terrorliste" oder "Warner" nicht einfärben; \*ERROR\* extra, weil
# der HCW seine Fehler so markiert und dort keine Wortgrenze steht.
$script:RxError = [regex]::new('\*ERROR\*|\b(ERROR|FEHLER|FATAL|CRITICAL|SEVERE)\b',
                               [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, Compiled')
$script:RxWarn  = [regex]::new('\b(WARN|WARNING|WARNUNG)\b',
                               [System.Text.RegularExpressions.RegexOptions]'IgnoreCase, Compiled')
# CellFormatting feuert je ZELLE. Ohne diesen Puffer würde die Zeile für jede Spalte neu
# zusammengesetzt und durchsucht - bei breiten CSV-Dateien merkt man das beim Scrollen.
$script:LevelCache = @{}

function Get-RowStyle([string[]]$Row) {
    <# Farbe einer Zeile oder $null. Eigene Farben gehen vor Gelb und Rot, die oberste passende gilt. #>
    # Im CMTrace-Format steht hinter den sichtbaren Spalten noch die Typnummer; sie zählt nicht als Text.
    $cm = $s.Mode -eq 'CMTrace' -and $Row.Length -ge 7
    if (-not $cm -or $script:ColorRules.Count) {
        $text = if ($cm) { [string]::Join(' ', $Row, 0, 6) } else { [string]::Join(' ', $Row) }
    }
    foreach ($regel in $script:ColorRules) {
        if ($text.IndexOf($regel.Text, [StringComparison]::OrdinalIgnoreCase) -ge 0) { return $regel }
    }
    $stufe = if ($cm) { $Row[6] }
             elseif ($s.Mode -eq 'CMTrace' -or -not $markCheck.Checked) { 0 }
             elseif ($script:RxError.IsMatch($text)) { 3 }
             elseif ($script:RxWarn.IsMatch($text)) { 2 }
    if ("$stufe" -eq '3') { return $script:StyleError }
    if ("$stufe" -eq '2') { return $script:StyleWarn }
}
$script:StyleWarn  = New-ColorRule '' $script:ColWarn
$script:StyleError = New-ColorRule '' $script:ColError

$grid.Add_CellFormatting({
    $r = $_.RowIndex
    $rows = $script:CurrentRows
    if ($r -lt 0 -or $r -ge $rows.Count) { return }
    if ($script:LevelCache.ContainsKey($r)) { $stil = $script:LevelCache[$r] }
    else { $stil = Get-RowStyle $rows[$r]; $script:LevelCache[$r] = $stil }
    if ($stil) { $_.CellStyle.BackColor = $stil.Color; $_.CellStyle.ForeColor = $stil.Fore }
})

$markCheck.Add_CheckedChanged({
    # Der Puffer gilt nur für den gerade angezeigten Satz Zeilen.
    $script:LevelCache.Clear()
    $grid.Invalidate()
    try { Set-ViewerSetting 'MarkLevels' ([int]$markCheck.Checked) 'DWord' } catch { }   # gilt dann nur für dieses Fenster
})
$btnRules.Add_Click({ Show-RulesDialog })

$grid.Add_SelectionChanged({ Update-Detail })

$ctxCopy.Add_Click({
    $rows = $script:CurrentRows
    $colCount = $grid.Columns.Count
    $sb = [System.Text.StringBuilder]::new()
    $indices = New-Object System.Collections.Generic.List[int]
    foreach ($r in $grid.SelectedRows) { $indices.Add($r.Index) }
    $indices.Sort()
    foreach ($i in $indices) {
        if ($i -lt 0 -or $i -ge $rows.Count) { continue }
        $data = $rows[$i]
        $take = [Math]::Min($colCount, $data.Length)
        [void]$sb.AppendLine(($data[0..($take-1)] -join "`t"))
    }
    $text = $sb.ToString().TrimEnd()
    if ($text) { [System.Windows.Forms.Clipboard]::SetText($text) }
})

$form.AllowDrop=$true
$form.Add_DragEnter({ if ($_.Data.GetDataPresent('FileDrop')) { $_.Effect='Copy' } })
$form.Add_DragDrop({
    $files=$_.Data.GetData('FileDrop')
    if ($files -and $files.Count -gt 0) { Open-File $files[0] }
})

# Länge und Zeitstempel prüfen: manche Schreiber aktualisieren LastWriteTime verzögert.
$timer=New-Object System.Windows.Forms.Timer; $timer.Interval=500
$timer.Add_Tick({
    if (-not $s.FilePath -or $s.Loading) { return }
    $item=Get-Item -LiteralPath $s.FilePath -ErrorAction SilentlyContinue
    if (-not $item) { return }
    if ($item.Length -lt $s.ByteOffset) {
        # Datei wurde abgeschnitten oder rotiert - komplett neu laden.
        $s.LastWriteTime=$item.LastWriteTime; $s.LastLength=$item.Length
        Invoke-FullLoad
        return
    }
    if ($item.LastWriteTime -ne $s.LastWriteTime -or $item.Length -ne $s.LastLength) {
        $s.LastWriteTime=$item.LastWriteTime; $s.LastLength=$item.Length
        Invoke-Append
    }
})

$btnOpen.Add_Click({
    $dlg=New-Object System.Windows.Forms.OpenFileDialog
    $dlg.Filter=$script:T.FileFilter
    if ($dlg.ShowDialog() -eq 'OK') { Open-File $dlg.FileName }
})

$btnSmtp.Add_Click({ Open-SmtpLog })

$btnCsv.Add_Click({      Switch-To 'CSV'      })
$btnCmTrace.Add_Click({  Switch-To 'CMTrace'  })
$btnDateTime.Add_Click({ Switch-To 'DateTime' })
$btnW3c.Add_Click({      Switch-To 'W3C'      })
$btnText.Add_Click({     Switch-To 'Text'     })

$btnSearch.Add_Click({ Invoke-Search })
$searchBox.Add_KeyDown({ if ($_.KeyCode -eq 'Return') { Invoke-Search; $_.SuppressKeyPress=$true } })

$btnFilter.Add_Click({ Invoke-Filter })
$filterBox.Add_KeyDown({ if ($_.KeyCode -eq 'Return') { Invoke-Filter; $_.SuppressKeyPress=$true } })
$btnClearFilter.Add_Click({ Invoke-ClearFilter })
$btnAbout.Add_Click({ Show-About })

$form.Add_FormClosed({ $timer.Stop() })

# ── Start ─────────────────────────────────────────────────────────────────────
function Show-About {
    <# Kleines Fenster mit Version und anklickbarer Blog-Adresse. #>
    $a = New-Object System.Windows.Forms.Form
    $a.Text = $script:T.AboutTitle
    $a.FormBorderStyle = 'FixedDialog'
    $a.MaximizeBox = $false; $a.MinimizeBox = $false
    $a.StartPosition = 'CenterParent'
    $a.ClientSize = New-Object System.Drawing.Size(420, 190)
    $a.Font = New-Object System.Drawing.Font('Segoe UI', 9)

    $lblName = New-Object System.Windows.Forms.Label
    $lblName.Text = $script:T.WindowTitle
    $lblName.Font = New-Object System.Drawing.Font('Segoe UI', 14, [System.Drawing.FontStyle]::Bold)
    $lblName.Location = New-Object System.Drawing.Point(20, 18)
    $lblName.Size = New-Object System.Drawing.Size(380, 30)

    $lblVer = New-Object System.Windows.Forms.Label
    $lblVer.Text = $script:T.AboutVersion -f $script:Version
    $lblVer.Location = New-Object System.Drawing.Point(22, 50)
    $lblVer.Size = New-Object System.Drawing.Size(380, 20)
    $lblVer.ForeColor = [System.Drawing.Color]::DimGray

    $lblText = New-Object System.Windows.Forms.Label
    $lblText.Text = $script:T.AboutText -f [Environment]::NewLine
    $lblText.Location = New-Object System.Drawing.Point(22, 78)
    $lblText.Size = New-Object System.Drawing.Size(380, 40)

    $lblBlog = New-Object System.Windows.Forms.Label
    $lblBlog.Text = $script:T.AboutBlog
    $lblBlog.Location = New-Object System.Drawing.Point(22, 126)
    $lblBlog.Size = New-Object System.Drawing.Size(40, 20)

    $link = New-Object System.Windows.Forms.LinkLabel
    $link.Text = $script:BlogUrl
    $link.Location = New-Object System.Drawing.Point(62, 126)
    $link.Size = New-Object System.Drawing.Size(340, 20)
    $link.LinkBehavior = 'HoverUnderline'
    $link.Add_LinkClicked({
        try { Start-Process $script:BlogUrl } catch {
            [System.Windows.Forms.MessageBox]::Show($script:BlogUrl, $script:T.AboutTitle, 'OK', 'Information') | Out-Null
        }
    })

    $btnClose = New-Object System.Windows.Forms.Button
    $btnClose.Text = $script:T.AboutClose
    $btnClose.Size = New-Object System.Drawing.Size(100, 28)
    $btnClose.Location = New-Object System.Drawing.Point(302, 152)
    $btnClose.DialogResult = [System.Windows.Forms.DialogResult]::OK

    $a.Controls.AddRange(@($lblName, $lblVer, $lblText, $lblBlog, $link, $btnClose))
    $a.AcceptButton = $btnClose
    $a.CancelButton = $btnClose
    [void]$a.ShowDialog($form)
    $a.Dispose()
}

function Invoke-FirstRunAssocPrompt {
    <#
      Einmalige Rückfrage beim ersten Start, ob LogViewer für Protokolldateien angeboten werden
      soll. Danach wird nicht mehr gefragt - auch nicht nach einem "Nein", sonst wäre es lästig.
      Nachholen lässt sich das jederzeit mit -Register.
    #>
    try {
        [void](Update-OutdatedRegistration -Ext $Extensions)
        if (Test-Path $script:StateKey) {
            $asked = (Get-ItemProperty -Path $script:StateKey -Name 'AssocPrompt' -ErrorAction SilentlyContinue).AssocPrompt
            if ($asked) { return }
        }
        if (Test-FileTypesRegistered -Ext $Extensions) {
            Set-ViewerSetting 'AssocPrompt' 'already' 'String'
            return
        }
        $answer = [System.Windows.Forms.MessageBox]::Show(
            ($script:T.AssocQuestion -f ($Extensions -join ', ')),
            $script:T.AssocTitle,
            [System.Windows.Forms.MessageBoxButtons]::YesNo,
            [System.Windows.Forms.MessageBoxIcon]::Question)

        if ($answer -eq [System.Windows.Forms.DialogResult]::Yes) {
            try {
                Register-FileTypes -Ext $Extensions
                Set-ViewerSetting 'AssocPrompt' 'yes' 'String'
                [System.Windows.Forms.MessageBox]::Show(
                    ($script:T.AssocDone -f ($Extensions -join ', ')),
                    $script:T.WindowTitle, 'OK', 'Information') | Out-Null
            } catch {
                [System.Windows.Forms.MessageBox]::Show(
                    ($script:T.AssocFailed -f "`n", $_.Exception.Message),
                    $script:T.WindowTitle, 'OK', 'Warning') | Out-Null
            }
        } else {
            Set-ViewerSetting 'AssocPrompt' 'no' 'String'
        }
    } catch { }   # Die Rückfrage darf den Start des Betrachters niemals verhindern.
}

$resolved = $null
if ($Path -and (Test-Path -LiteralPath $Path -PathType Leaf)) { $resolved = (Resolve-Path -LiteralPath $Path).Path }
$form.Add_Shown({
    # Das kleine Symbol erst jetzt nachreichen: WM_SETICON braucht ein Fensterhandle.
    # $form.Icon allein setzt beide Groessen aus derselben Vorlage - die Titelleiste
    # bekaeme dann die heruntergerechnete 32er statt der echten 16er Fassung.
    if ($script:SmallIconHandle -ne [IntPtr]::Zero -and ('Native.WinIcon' -as [type])) {
        try { [void][Native.WinIcon]::SendMessage($form.Handle, 0x80, [IntPtr]0, $script:SmallIconHandle) } catch { }
    }
    if ($resolved) {
        Open-File $resolved $(if ($Mode -ne 'Auto') { $Mode })
    } elseif ($Path) {
        [void][System.Windows.Forms.MessageBox]::Show($form, ($script:T.PathNotFound -f $Path), $script:T.WindowTitle, 'OK', 'Warning')
    }
    # Erst nach dem Laden fragen - der Betrachter soll zuerst zu sehen sein.
    Invoke-FirstRunAssocPrompt
})

if (-not $script:HeadlessOnly) { [System.Windows.Forms.Application]::Run($form) }
