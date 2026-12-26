#Requires -Version 4.0

<#
.SYNOPSIS
    Evaluates Exchange log files (SMTP protocol, message tracking, IIS) in a window.

.DESCRIPTION
    Tab "Statistics": pick a query, check the folders and press Start.
    Tab "Message search": find mails in the message tracking logs by sender, recipient, subject,
    Message-ID or client IP and see the path of each mail across all servers.
    Reads .log files only; nothing on the server is changed. The Exchange Management Shell is not needed.

.EXAMPLE
    & '.\Exchange Log Analyzer.ps1'
#>

# Einzige Stelle fuer die Versionsnummer; Build und Release-Tag lesen sie hier aus.
$script:Version = '1.3.0'

# Sprache automatisch nach der Windows-Anzeigesprache (de sonst en)
$script:ToolLanguage = $(if ([System.Globalization.CultureInfo]::CurrentUICulture.TwoLetterISOLanguageName -eq 'de') { 'de' } else { 'en' })
function Get-ToolText([string]$De, [string]$En) { if ($script:ToolLanguage -eq 'en') { $En } else { $De } }
$script:BlogUrl = 'https://blog.zarenko.net'

Add-Type -AssemblyName System.Windows.Forms, System.Drawing, System.Data
[System.Windows.Forms.Application]::EnableVisualStyles()
# Wirft, wenn in dieser PowerShell-Sitzung schon ein Fenster offen war (Skript zum zweiten Mal
# gestartet). Dann gilt die Einstellung ohnehin schon - kein Grund fuer eine rote Meldung.
try { [System.Windows.Forms.Application]::SetCompatibleTextRenderingDefault($false) } catch { }

# ══════════════════════════════════════════════════════════════════════════════
#  PARSING CORE  (C#)
#
#  Reading and aggregating happens in .NET, not in PowerShell runspaces: on 366 MB
#  of message-tracking logs that is 16x faster (11.8 s -> 0.7 s, 32 cores).
#
#  Each parser fills EVERY view of its family in ONE pass, because the expensive
#  part is reading and splitting the line, not counting:
#    message tracking -> Server, Day, Recipient, Sender
#    IIS              -> by IP, by user
#  Switching between those queries afterwards costs nothing (see the cache below).
#
#  Progress: each run has its own ParseRun (counters + cancellation); the UI polls it while
#  the parse task runs, so the window stays responsive. Closing the window or starting a new
#  run cancels the previous one.
# ══════════════════════════════════════════════════════════════════════════════
Add-Type -TypeDefinition @'
using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Net;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using System.Threading.Tasks;

public class SmtpViews  { public Dictionary<string,long[]> Hits = new Dictionary<string,long[]>(1024); }   // [0]=EHLO [1]=HELO
public class TrackViews {
    public Dictionary<string,long[]> Server    = new Dictionary<string,long[]>(64);     // [0]=Send [1]=Recv [2]=SendBytes [3]=RecvBytes
    public Dictionary<string,long[]> Day       = new Dictionary<string,long[]>(64);     // dito
    public Dictionary<string,long[]> Recipient = new Dictionary<string,long[]>(4096);   // [0]=Count
    public Dictionary<string,long[]> Sender    = new Dictionary<string,long[]>(4096);   // [0]=Count
}
public class IisViews {
    public Dictionary<string,long[]> Ip   = new Dictionary<string,long[]>(1024);        // [0]=Hits [1]=2xx [2]=3xx [3]=4xx [4]=5xx
    public Dictionary<string,long[]> User = new Dictionary<string,long[]>(1024);        // dito

    // Je Protokoll (Index: 0=MAPI/HTTP, 1=EAS, 2=OWA), nur Frontend, ohne Monitoring:
    //   ProtoDay      Datum -> [0]=Treffer mit Konto [1]=anonym [2]=2xx [3]=3xx [4]=4xx [5]=5xx (Status der Treffer mit Konto)
    //   ProtoDayUsers Datum -> Konten an diesem Tag
    //   ProtoUser     Konto -> [0]=Treffer [1]=2xx [2]=3xx [3]=4xx [4]=5xx
    //   ProtoUserDays Konto -> Tage mit Treffern (Anzahl und letzter Tag)
    public Dictionary<string,long[]>[]           ProtoDay      = NewDicts<long[]>();
    public Dictionary<string,HashSet<string>>[]  ProtoDayUsers = NewDicts<HashSet<string>>();
    public Dictionary<string,long[]>[]           ProtoUser     = NewDicts<long[]>();
    public Dictionary<string,HashSet<string>>[]  ProtoUserDays = NewDicts<HashSet<string>>();

    public const int ProtoCount = 3;
    static Dictionary<string,T>[] NewDicts<T>()
    {
        var a = new Dictionary<string,T>[ProtoCount];
        for (int i = 0; i < ProtoCount; i++) a[i] = new Dictionary<string,T>(256, StringComparer.OrdinalIgnoreCase);
        return a;
    }
}

// Fortschritt und Abbruch EINES Laufs. Jeder Lauf hat sein eigenes Objekt: Ein Task aus einem
// frueheren Lauf (abgebrochen, Fenster geschlossen) zaehlt nur in sein eigenes und kann die
// Anzeige des neuen Laufs nicht verfaelschen. Cancel() beendet ihn beim naechsten Zeilenblock.
public sealed class ParseRun
{
    public int Done;            // fertige Dateien - fuer die Textzeile
    public readonly int Total;
    public long DoneBytes;      // gelesene Bytes  - fuer den Balken
    public readonly long TotalBytes;
    public readonly List<string> FailedFiles = new List<string>();   // nicht lesbar, fehlen im Ergebnis
    readonly CancellationTokenSource cts = new CancellationTokenSource();

    public ParseRun(string[] paths)
    {
        Total = paths.Length;
        long t = 0;
        foreach (var p in paths) { try { t += new FileInfo(p).Length; } catch { } }
        TotalBytes = t > 0 ? t : 1;
    }
    public CancellationToken Token { get { return cts.Token; } }
    public bool IsCancelled { get { return cts.IsCancellationRequested; } }
    public void Cancel() { try { cts.Cancel(); } catch (ObjectDisposedException) { } }
}

// ---- Nachrichtensuche ----------------------------------------------------------------
// Suchkriterien. Leere Felder zaehlen nicht. Zeitgrenzen in der Schreibweise des Protokolls (UTC).
public sealed class MailQuery
{
    public string Sender = "", Recipient = "", Subject = "", MessageId = "", Ip = "";
    public string FromUtc = "", ToUtc = "";

    // Eine vollstaendige Adresse gilt genau, alles andere als Teil: "anna@contoso.com" soll
    // "joanna@contoso.com" nicht finden, "@contoso.com" dagegen beide.
    public static bool AddressMatches(string value, string term)
    {
        int at = term.IndexOf('@');
        if (at > 0 && term.IndexOf('.', at) > at + 1 && !term.EndsWith("."))
            return string.Equals(value, term, StringComparison.OrdinalIgnoreCase);
        return Contains(value, term);
    }
    public static bool IdMatches(string value, string term)
    {
        if (term.Length > 2 && term[0] == '<' && term[term.Length - 1] == '>')
            return string.Equals(value, term, StringComparison.OrdinalIgnoreCase);
        return Contains(value, term);
    }
    // Ganze Adresse; mit Punkt oder Doppelpunkt am Ende als Anfang eines Netzes.
    public static bool IpMatches(string value, string term)
    {
        if (term.EndsWith(".") || term.EndsWith(":")) return value.StartsWith(term, StringComparison.OrdinalIgnoreCase);
        return string.Equals(value, term, StringComparison.OrdinalIgnoreCase);
    }
    public static bool Contains(string value, string term)
    { return value.IndexOf(term, StringComparison.OrdinalIgnoreCase) >= 0; }
}

// Feldnamen einer Protokolldatei. Die Reihenfolge haengt von der Exchange-Version ab.
public sealed class TrackLayout
{
    public readonly string[] Names;
    public readonly int Subject;
    readonly Dictionary<string,int> index = new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
    public TrackLayout(string fields)
    {
        Names = fields.Split(',');
        for (int i = 0; i < Names.Length; i++) { Names[i] = Names[i].Trim(); index[Names[i]] = i; }
        Subject = IndexOf("message-subject");
    }
    public int IndexOf(string name) { int i; return index.TryGetValue(name, out i) ? i : -1; }

    public static readonly TrackLayout Default = new TrackLayout(
        "date-time,client-ip,client-hostname,server-ip,server-hostname,source-context,connector-id,source,event-id," +
        "internal-message-id,message-id,network-message-id,recipient-address,recipient-status,total-bytes,recipient-count," +
        "related-recipient-address,reference,message-subject,sender-address,return-path,message-info,directionality," +
        "tenant-id,original-client-ip,original-server-ip,custom-data,transport-traffic-type,log-id,schema-version");

    // Bringt eine Zeile auf genau so viele Felder wie die Kopfzeile. Ueberzaehlige stammen aus
    // einem Betreff mit Komma, der ohne Anfuehrungszeichen geschrieben wurde.
    public string[] Split(string line)
    {
        var p = AnalyzerCore.SplitCsv(line);
        if (p.Length == Names.Length) return p;
        var r = new string[Names.Length];
        int off = p.Length - Names.Length;
        for (int i = 0; i < r.Length; i++)
        {
            if (off <= 0 || Subject < 0) r[i] = i < p.Length ? p[i] : "";
            else if (i < Subject) r[i] = p[i];
            else if (i == Subject) r[i] = string.Join(",", p, Subject, off + 1);
            else r[i] = p[i + off];
        }
        return r;
    }
}

public sealed class TrackEvent
{
    public TrackLayout Layout; public string[] Values;
    public DateTime Utc; public int Line; public string File, Dir, Stream, FileKey;
    public int Order; public bool Late; public string Note = "", Recorder = "";
    public string Event, Source;

    public string Get(string name) { int i = Layout.IndexOf(name); return i < 0 ? "" : Values[i].Trim(); }
    public string[] Recipients { get { return List("recipient-address"); } }
    public string[] List(string name)
    {
        var l = new List<string>();
        foreach (var a in Get(name).Split(';')) { var t = a.Trim(); if (t.Length > 0) l.Add(t); }
        return l.ToArray();
    }
    public static string Short(string host)
    {
        IPAddress ip;
        if (host.Length == 0 || IPAddress.TryParse(host.Trim('[', ']'), out ip)) return host;
        int p = host.IndexOf('.');
        return p > 0 ? host.Substring(0, p) : host;
    }
    public bool IsHandover
    { get { return Event == "SEND" || Event == "SENDEXTERNAL" || Event == "SUBMIT"; } }

    // Grund je Empfaenger. Exchange schreibt die Antwort entweder schlicht oder als {LED=...}.
    public string Reason(int i, int count)
    {
        string s = Get("recipient-status");
        if (s.IndexOf("LED=", StringComparison.Ordinal) >= 0)
        {
            var m = Regex.Matches(s, @"\{LED=([^}]*)\}");
            if (m.Count > 0) return m[m.Count == count ? i : 0].Groups[1].Value.Trim();
        }
        else if (s.Length > 0)
        {
            var p = s.Split(';');
            string t = (p.Length == count ? p[i] : s).Trim();
            if (t.Length > 0 && t != "To" && t != "Cc" && t != "Bcc") return t;
        }
        return Get("source-context");
    }
}

public sealed class MailTrace
{
    public string MessageId = "", Sender = "", Subject = "", Recipients = "", Result = "", ClientIp = "", Servers = "";
    public int Level;               // 0 = in Ordnung, 1 = offen oder verzoegert, 2 = gescheitert
    public DateTime FirstUtc; public double Seconds = -1; public long Bytes;
    public string[] Addresses = new string[0];
    public List<TrackEvent> Events;
}

public sealed class MailHits
{
    public int Found;               // Mails, die zu den Kriterien passen
    public HashSet<string> Ids = new HashSet<string>(StringComparer.Ordinal);
}

public class AnalyzerCore
{
    const int BufferSize = 131072;

    static void Bump(Dictionary<string,long[]> d, string key, int slots, int idx, long add)
    {
        long[] a;
        if (!d.TryGetValue(key, out a)) { a = new long[slots]; d[key] = a; }
        a[idx] += add;
    }
    static void MergeInto(Dictionary<string,long[]> dst, Dictionary<string,long[]> src)
    {
        foreach (var kv in src)
        {
            long[] a;
            if (dst.TryGetValue(kv.Key, out a)) { for (int i = 0; i < a.Length; i++) a[i] += kv.Value[i]; }
            else dst[kv.Key] = (long[])kv.Value.Clone();
        }
    }
    // Liest zeilenweise und meldet dabei den Lesefortschritt in Bytes. Nach Bytes statt nach
    // Dateien zu zaehlen ist genauer, sobald die Dateien unterschiedlich gross sind - bei
    // IIS-Protokollen liegen zwischen der kleinsten und der groessten leicht zwei Zehnerpotenzen.
    sealed class ProgressReader : IDisposable
    {
        readonly FileStream fs;
        readonly StreamReader sr;
        readonly ParseRun run;      // null: Einzeldatei ohne Fortschritt (Tests)
        long lastPos;
        int seitMeldung;

        public ProgressReader(string path, ParseRun run)
        {
            this.run = run;
            if (run != null) run.Token.ThrowIfCancellationRequested();
            // FileShare.ReadWrite: die Protokolle werden waehrend der Auswertung weitergeschrieben
            fs = new FileStream(path, FileMode.Open, FileAccess.Read, FileShare.ReadWrite, BufferSize);
            sr = new StreamReader(fs, Encoding.UTF8, true, BufferSize);
        }

        public string ReadLine()
        {
            var line = sr.ReadLine();
            if (++seitMeldung >= 20000 && run != null)
            {
                seitMeldung = 0;
                run.Token.ThrowIfCancellationRequested();
                long p = fs.Position;               // zeigt wegen des Puffers etwas voraus - fuer
                Interlocked.Add(ref run.DoneBytes, p - lastPos);   // einen Balken genau genug
                lastPos = p;
            }
            return line;
        }

        public void Dispose()
        {
            // Rest bis zur tatsaechlichen Dateilaenge nachtragen, damit sich die Summe am Ende
            // genau auf TotalBytes addiert - muss vor dem Schliessen passieren.
            if (run != null) { try { Interlocked.Add(ref run.DoneBytes, fs.Length - lastPos); } catch { } }
            sr.Dispose();
        }
    }

    // Exchange setzt ein Feld in Anfuehrungszeichen, sobald es ein Komma enthaelt, und verdoppelt
    // Anfuehrungszeichen darin. Fehlt das schliessende Zeichen, zaehlt jedes Komma.
    public static string[] SplitCsv(string line)
    {
        if (line.IndexOf('"') < 0) return line.Split(',');
        var felder = new List<string>();
        var sb = new System.Text.StringBuilder();
        bool inQuotes = false, start = true;
        for (int i = 0; i < line.Length; i++)
        {
            char c = line[i];
            if (inQuotes)
            {
                if (c != '"') sb.Append(c);
                else if (i + 1 < line.Length && line[i + 1] == '"') { sb.Append('"'); i++; }
                else inQuotes = false;
            }
            else if (c == ',') { felder.Add(sb.ToString()); sb.Clear(); start = true; continue; }
            else if (c == '"' && start) inQuotes = true;
            else sb.Append(c);
            start = false;
        }
        if (inQuotes) return line.Split(',');
        felder.Add(sb.ToString());
        return felder.ToArray();
    }

    // ------------------------------------------------------------------ SMTP Receive
    public static SmtpViews ParseSmtpFile(string path, string connectorFilter, string dateFrom, string dateTo)
    { return ParseSmtpFile(path, connectorFilter, dateFrom, dateTo, null); }
    public static SmtpViews ParseSmtpFile(string path, string connectorFilter, string dateFrom, string dateTo, ParseRun run)
    {
        var v = new SmtpViews();
        bool useConn = !string.IsNullOrEmpty(connectorFilter);
        bool useFrom = !string.IsNullOrEmpty(dateFrom), useTo = !string.IsNullOrEmpty(dateTo);
        int iConn = 1, iRemote = 5, iData = 7;

        using (var sr = new ProgressReader(path, run))
        {
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                if (line.Length < 10) continue;
                if (line[0] == '#')
                {
                    if (line.Length > 9 && line.Substring(0, 9) == "#Fields: ")
                    {
                        var fl = line.Substring(9).Split(',');
                        for (int i = 0; i < fl.Length; i++)
                        {
                            switch (fl[i].Trim())
                            {
                                case "connector-id":    iConn   = i; break;
                                case "remote-endpoint": iRemote = i; break;
                                case "data":            iData   = i; break;
                            }
                        }
                    }
                    continue;
                }

                if (useFrom || useTo)
                {
                    string d = line.Substring(0, 10);
                    if (useFrom && string.CompareOrdinal(d, dateFrom) < 0) continue;
                    if (useTo   && string.CompareOrdinal(d, dateTo)   > 0) continue;
                }

                // Grobfilter vor dem Zerlegen - HELO ist kein Teilstring von EHLO
                if (line.IndexOf("EHLO", StringComparison.OrdinalIgnoreCase) < 0 &&
                    line.IndexOf("HELO", StringComparison.OrdinalIgnoreCase) < 0) continue;

                var parts = SplitCsv(line);
                int need = Math.Max(iConn, Math.Max(iRemote, iData));
                if (parts.Length <= need) continue;

                string data = parts[iData];
                bool hasEhlo = data.IndexOf("EHLO", StringComparison.OrdinalIgnoreCase) >= 0;
                bool hasHelo = data.IndexOf("HELO", StringComparison.OrdinalIgnoreCase) >= 0;
                if (!hasEhlo && !hasHelo) continue;

                if (useConn && parts[iConn].IndexOf(connectorFilter, StringComparison.OrdinalIgnoreCase) < 0) continue;

                string remote = parts[iRemote], ip;
                if (remote.Length > 0 && remote[0] == '[')
                {
                    int cb = remote.IndexOf(']');
                    ip = cb > 1 ? remote.Substring(1, cb - 1) : remote;
                }
                else
                {
                    int ci = remote.IndexOf(':');
                    ip = ci > 0 ? remote.Substring(0, ci) : remote;
                }
                if (ip.Length == 0) continue;

                Bump(v.Hits, ip, 2, hasEhlo ? 0 : 1, 1);
            }
        }
        return v;
    }

    // Gemeinsamer Ablauf aller Familien: Dateien parallel lesen, Teilergebnisse zusammenfuehren.
    // Fortschritt und Abbruch haengen am ParseRun dieses Laufs. Ein abgebrochener Lauf endet als
    // abgebrochener Task (IsCanceled) und liefert kein Ergebnis.
    static Task<T> ParseAll<T>(string[] paths, int threads, ParseRun run,
                               Func<string, T> parse, Func<T> neu, Action<T, T> merge)
    {
        var tok = run.Token;
        return Task.Run(() =>
        {
            var partials = new T[paths.Length];
            Parallel.For(0, paths.Length, new ParallelOptions { MaxDegreeOfParallelism = threads, CancellationToken = tok }, i =>
            {
                try { partials[i] = parse(paths[i]); }
                catch (OperationCanceledException) { throw; }
                catch { partials[i] = neu(); lock (run.FailedFiles) run.FailedFiles.Add(paths[i]); }
                Interlocked.Increment(ref run.Done);
            });
            tok.ThrowIfCancellationRequested();
            var all = neu();
            foreach (var p in partials) merge(all, p);
            return all;
        }, tok);
    }

    public static Task<SmtpViews> ParseSmtpAsync(string[] paths, string connectorFilter,
                                                 string dateFrom, string dateTo, int threads, ParseRun run)
    {
        return ParseAll(paths, threads, run, p => ParseSmtpFile(p, connectorFilter, dateFrom, dateTo, run),
                        () => new SmtpViews(), (all, p) => MergeInto(all.Hits, p.Hits));
    }

    // ------------------------------------------------------------------ Message Tracking
    //  SplitCsv haelt Kommas innerhalb eines Feldes zusammen. off faengt nur noch Zeilen ab,
    //  in denen ein Betreff mit Komma ohne Anfuehrungszeichen steht: off = parts.Length - totalF.
    public static TrackViews ParseTrackFile(string path, string dateFrom, string dateTo)
    { return ParseTrackFile(path, dateFrom, dateTo, null); }
    public static TrackViews ParseTrackFile(string path, string dateFrom, string dateTo, ParseRun run)
    {
        var v = new TrackViews();
        bool useFrom = !string.IsNullOrEmpty(dateFrom), useTo = !string.IsNullOrEmpty(dateTo);
        int iDt = 0, iSrv = 4, iEv = 8, iRcpt = 12, iBytes = 14, iSubj = 18, iSndr = 19, totalF = 30;

        using (var sr = new ProgressReader(path, run))
        {
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                if (line.Length < 5) continue;
                if (line[0] == '#')
                {
                    if (line.Length > 9 && line.Substring(0, 9) == "#Fields: ")
                    {
                        var fl = line.Substring(9).Split(',');
                        totalF = fl.Length;
                        for (int i = 0; i < fl.Length; i++)
                        {
                            switch (fl[i].Trim())
                            {
                                case "date-time":         iDt    = i; break;
                                case "server-hostname":   iSrv   = i; break;
                                case "event-id":          iEv    = i; break;
                                case "recipient-address": iRcpt  = i; break;
                                case "total-bytes":       iBytes = i; break;
                                case "message-subject":   iSubj  = i; break;
                                case "sender-address":    iSndr  = i; break;
                            }
                        }
                    }
                    continue;
                }

                var parts = SplitCsv(line);
                if (parts.Length <= iEv) continue;
                int off = Math.Max(0, parts.Length - totalF);

                string date = parts[iDt].Length >= 10 ? parts[iDt].Substring(0, 10) : "";
                if (useFrom && string.CompareOrdinal(date, dateFrom) < 0) continue;
                if (useTo   && string.CompareOrdinal(date, dateTo)   > 0) continue;

                string ev = parts[iEv].Trim();
                bool isRecv = ev == "RECEIVE", isSend = ev == "SEND", isDel = ev == "DELIVER";

                long bytes = 0;
                if (parts.Length > iBytes) long.TryParse(parts[iBytes].Trim(), out bytes);

                if (isRecv || isSend)
                {
                    int si = iSrv >= iSubj ? iSrv + off : iSrv;
                    if (parts.Length > si)
                    {
                        string key = parts[si].Trim();
                        if (key.Length > 0)
                        {
                            Bump(v.Server, key, 4, isSend ? 0 : 1, 1);
                            Bump(v.Server, key, 4, isSend ? 2 : 3, bytes);
                        }
                    }
                    if (date.Length > 0)
                    {
                        Bump(v.Day, date, 4, isSend ? 0 : 1, 1);
                        Bump(v.Day, date, 4, isSend ? 2 : 3, bytes);
                    }
                }

                if (isRecv || isDel)
                {
                    int ri = iRcpt >= iSubj ? iRcpt + off : iRcpt;
                    if (parts.Length > ri)
                    {
                        string raw = parts[ri];
                        foreach (var a in raw.Split(';'))
                        {
                            string addr = a.Trim();
                            if (addr.Length > 0) Bump(v.Recipient, addr, 1, 0, 1);
                        }
                    }
                }

                if (isRecv)
                {
                    int si = iSndr >= iSubj ? iSndr + off : iSndr;
                    if (parts.Length > si)
                    {
                        string addr = parts[si].Trim();
                        if (addr.Length > 0) Bump(v.Sender, addr, 1, 0, 1);
                    }
                }
            }
        }
        return v;
    }

    public static Task<TrackViews> ParseTrackAsync(string[] paths, string dateFrom, string dateTo, int threads, ParseRun run)
    {
        return ParseAll(paths, threads, run, p => ParseTrackFile(p, dateFrom, dateTo, run), () => new TrackViews(),
            (all, p) =>
            {
                MergeInto(all.Server, p.Server);       MergeInto(all.Day, p.Day);
                MergeInto(all.Recipient, p.Recipient); MergeInto(all.Sender, p.Sender);
            });
    }

    // ------------------------------------------------------------------ IIS (W3C)
    //  W3C-Werte sind durch genau ein Leerzeichen getrennt und enthalten selbst keines
    //  (URIs sind prozentkodiert, User-Agent nutzt '+') - ein einfaches Split traegt.
    public static IisViews ParseIisFile(string path, string dateFrom, string dateTo)
    { return ParseIisFile(path, dateFrom, dateTo, null); }
    public static IisViews ParseIisFile(string path, string dateFrom, string dateTo, ParseRun run)
    {
        var v = new IisViews();
        bool useFrom = !string.IsNullOrEmpty(dateFrom), useTo = !string.IsNullOrEmpty(dateTo);
        int iDate = 0, iUser = 7, iIp = 8, iStatus = 11, iStem = 4, iPort = 6, iUa = 9;

        using (var sr = new ProgressReader(path, run))
        {
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                if (line.Length < 5) continue;
                if (line[0] == '#')
                {
                    if (line.Length > 9 && line.Substring(0, 9) == "#Fields: ")
                    {
                        var fl = line.Substring(9).Split(' ');
                        for (int i = 0; i < fl.Length; i++)
                        {
                            switch (fl[i].Trim())
                            {
                                case "date":        iDate   = i; break;
                                case "cs-username": iUser   = i; break;
                                case "c-ip":        iIp     = i; break;
                                case "sc-status":   iStatus = i; break;
                                case "cs-uri-stem": iStem   = i; break;
                                case "s-port":      iPort   = i; break;
                                case "cs(User-Agent)": iUa  = i; break;
                            }
                        }
                    }
                    continue;
                }

                var parts = line.Split(' ');

                if (useFrom || useTo)
                {
                    string d = parts.Length > iDate ? parts[iDate] : "";
                    if (d.Length >= 10) d = d.Substring(0, 10);
                    if (useFrom && string.CompareOrdinal(d, dateFrom) < 0) continue;
                    if (useTo   && string.CompareOrdinal(d, dateTo)   > 0) continue;
                }

                int bucket = 0;
                if (parts.Length > iStatus && parts[iStatus].Length >= 1)
                {
                    switch (parts[iStatus][0])
                    {
                        case '2': bucket = 1; break;
                        case '3': bucket = 2; break;
                        case '4': bucket = 3; break;
                        case '5': bucket = 4; break;
                    }
                }

                if (parts.Length > iIp && parts[iIp].Length > 0)
                {
                    Bump(v.Ip, parts[iIp], 5, 0, 1);
                    if (bucket > 0) Bump(v.Ip, parts[iIp], 5, bucket, 1);
                }
                if (parts.Length > iUser && parts[iUser].Length > 0)
                {
                    Bump(v.User, parts[iUser], 5, 0, 1);
                    if (bucket > 0) Bump(v.User, parts[iUser], 5, bucket, 1);
                }

                // ---- Protokollsichten (MAPI/HTTP, EAS, OWA)
                int proto = parts.Length > iStem ? ProtoOf(parts[iStem]) : -1;
                if (proto < 0) continue;
                // Port 444 = Website "Exchange Back End": dieselbe Anfrage steht schon im
                // Frontend-Protokoll (443) und wuerde sonst doppelt zaehlen.
                if (parts.Length > iPort && parts[iPort] == "444") continue;
                string user = parts.Length > iUser ? parts[iUser] : "-";
                bool anon = user.Length == 0 || user == "-";
                // Verfuegbarkeitstests von Exchange selbst: Konten HealthMailbox*, Agent AMProbe/...
                if (!anon && user.IndexOf("HealthMailbox", StringComparison.OrdinalIgnoreCase) >= 0) continue;
                if (parts.Length > iUa && parts[iUa].StartsWith("AMProbe", StringComparison.OrdinalIgnoreCase)) continue;

                string day = parts.Length > iDate ? parts[iDate] : "";
                if (day.Length > 10) day = day.Substring(0, 10);
                if (day.Length == 0) continue;

                if (anon) { Bump(v.ProtoDay[proto], day, 6, 1, 1); continue; }

                Bump(v.ProtoDay[proto], day, 6, 0, 1);
                if (bucket > 0) Bump(v.ProtoDay[proto], day, 6, bucket + 1, 1);
                AddToSet(v.ProtoDayUsers[proto], day, user);

                Bump(v.ProtoUser[proto], user, 5, 0, 1);
                if (bucket > 0) Bump(v.ProtoUser[proto], user, 5, bucket, 1);
                AddToSet(v.ProtoUserDays[proto], user, day);
            }
        }
        return v;
    }

    // 0 = MAPI/HTTP, 1 = EAS, 2 = OWA, -1 = sonst. Nur ganze Pfadsegmente: "/owa" und
    // "/owa/...", nicht "/owaxyz".
    public static int ProtoOf(string stem)
    {
        if (SegmentStart(stem, "/mapi")) return 0;
        if (SegmentStart(stem, "/Microsoft-Server-ActiveSync")) return 1;
        if (SegmentStart(stem, "/owa")) return 2;
        return -1;
    }
    static bool SegmentStart(string s, string prefix)
    {
        if (!s.StartsWith(prefix, StringComparison.OrdinalIgnoreCase)) return false;
        return s.Length == prefix.Length || s[prefix.Length] == '/';
    }
    static void AddToSet(Dictionary<string,HashSet<string>> d, string key, string val)
    {
        HashSet<string> h;
        if (!d.TryGetValue(key, out h)) { h = new HashSet<string>(StringComparer.OrdinalIgnoreCase); d[key] = h; }
        h.Add(val);
    }
    static void MergeSets(Dictionary<string,HashSet<string>> dst, Dictionary<string,HashSet<string>> src)
    {
        foreach (var kv in src)
        {
            HashSet<string> h;
            if (dst.TryGetValue(kv.Key, out h)) h.UnionWith(kv.Value);
            else dst[kv.Key] = new HashSet<string>(kv.Value, StringComparer.OrdinalIgnoreCase);
        }
    }

    public static Task<IisViews> ParseIisAsync(string[] paths, string dateFrom, string dateTo, int threads, ParseRun run)
    {
        return ParseAll(paths, threads, run, p => ParseIisFile(p, dateFrom, dateTo, run), () => new IisViews(),
            (all, p) =>
            {
                MergeInto(all.Ip, p.Ip); MergeInto(all.User, p.User);
                for (int k = 0; k < IisViews.ProtoCount; k++)
                {
                    MergeInto(all.ProtoDay[k],  p.ProtoDay[k]);  MergeSets(all.ProtoDayUsers[k], p.ProtoDayUsers[k]);
                    MergeInto(all.ProtoUser[k], p.ProtoUser[k]); MergeSets(all.ProtoUserDays[k], p.ProtoUserDays[k]);
                }
            });
    }

    // ------------------------------------------------------------------ Nachrichtensuche
    //  Zwei Durchgaenge: Der erste findet die Message-IDs, auf die die Kriterien passen, der zweite
    //  holt alle Eintraege dieser Mails. Nur so sieht man auch die anderen Empfaenger und das Ende
    //  einer Mail, die erst nach dem gewaehlten Zeitraum zugestellt wurde.
    public static Dictionary<string,DateTime> FindMailFile(string path, MailQuery q, ParseRun run)
    {
        var hits = new Dictionary<string,DateTime>(StringComparer.Ordinal);
        var lay = TrackLayout.Default;
        // Grobfilter vor dem Zerlegen: jeder Suchtext muss in der Zeile stehen. Anfuehrungszeichen
        // stehen dort verdoppelt, solche Suchtexte pruefen erst die Felder.
        var terms = new List<string>();
        foreach (var t in new[] { q.Sender, q.Recipient, q.Subject, q.MessageId, q.Ip })
            if (t.Length > 0 && t.IndexOf('"') < 0) terms.Add(t);

        using (var sr = new ProgressReader(path, run))
        {
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                if (line.Length < 24) continue;
                if (line[0] == '#')
                {
                    if (line.StartsWith("#Fields: ", StringComparison.Ordinal)) lay = new TrackLayout(line.Substring(9));
                    continue;
                }
                if (q.FromUtc.Length > 0 && string.CompareOrdinal(line, 0, q.FromUtc, 0, 23) < 0) continue;
                if (q.ToUtc.Length > 0   && string.CompareOrdinal(line, 0, q.ToUtc, 0, 23) > 0) continue;
                bool skip = false;
                foreach (var t in terms) if (line.IndexOf(t, StringComparison.OrdinalIgnoreCase) < 0) { skip = true; break; }
                if (skip) continue;

                var e = NewEvent(lay, line);
                if (e == null) continue;
                string id = e.Get("message-id");
                if (q.MessageId.Length > 0 && !MailQuery.IdMatches(id, q.MessageId)) continue;
                if (q.Sender.Length > 0 && !MailQuery.AddressMatches(e.Get("sender-address"), q.Sender)) continue;
                if (q.Subject.Length > 0 && !MailQuery.Contains(e.Get("message-subject"), q.Subject)) continue;
                if (q.Ip.Length > 0 && !MailQuery.IpMatches(e.Get("client-ip"), q.Ip) &&
                    !MailQuery.IpMatches(e.Get("original-client-ip"), q.Ip)) continue;
                if (q.Recipient.Length > 0)
                {
                    bool any = false;
                    foreach (var a in e.Recipients) if (MailQuery.AddressMatches(a, q.Recipient)) { any = true; break; }
                    if (!any) foreach (var a in e.List("related-recipient-address")) if (MailQuery.AddressMatches(a, q.Recipient)) { any = true; break; }
                    if (!any) continue;
                }
                DateTime old;
                if (!hits.TryGetValue(id, out old) || e.Utc < old) hits[id] = e.Utc;
            }
        }
        return hits;
    }

    static TrackEvent NewEvent(TrackLayout lay, string line)
    {
        var v = lay.Split(line);
        var e = new TrackEvent { Layout = lay, Values = v };
        if (e.Get("message-id").Length == 0) return null;
        if (!DateTime.TryParse(e.Get("date-time"), CultureInfo.InvariantCulture,
            DateTimeStyles.AdjustToUniversal | DateTimeStyles.AssumeUniversal, out e.Utc)) return null;
        e.Event = e.Get("event-id").ToUpperInvariant(); e.Source = e.Get("source").ToUpperInvariant();
        return e.Event.Length == 0 ? null : e;
    }

    public static Task<MailHits> FindMailsAsync(string[] paths, MailQuery q, int max, int threads, ParseRun run)
    {
        var t = ParseAll(paths, threads, run, p => FindMailFile(p, q, run),
            () => new Dictionary<string,DateTime>(StringComparer.Ordinal),
            (all, p) => { foreach (var kv in p) { DateTime o; if (!all.TryGetValue(kv.Key, out o) || kv.Value < o) all[kv.Key] = kv.Value; } });
        return t.ContinueWith(d =>
        {
            var l = new List<KeyValuePair<string,DateTime>>(d.GetAwaiter().GetResult());
            l.Sort((a, b) => { int c = b.Value.CompareTo(a.Value); return c != 0 ? c : string.CompareOrdinal(a.Key, b.Key); });
            var h = new MailHits { Found = l.Count };
            for (int i = 0; i < l.Count && i < max; i++) h.Ids.Add(l[i].Key);
            return h;
        }, TaskContinuationOptions.ExecuteSynchronously);
    }

    static List<TrackEvent> CollectMailFile(string path, HashSet<string> ids, ParseRun run)
    {
        var list = new List<TrackEvent>();
        var lay = TrackLayout.Default;
        string only = null;
        if (ids.Count == 1) foreach (var i in ids) if (i.IndexOf('"') < 0) only = i;
        string name = Path.GetFileNameWithoutExtension(path), dir = Path.GetDirectoryName(path);
        // MSGTRKMD2026122310-2: Dienst, Datum, laufende Nummer. Die Nummer als Zahl, sonst kaeme 10 vor 2.
        var m = Regex.Match(name, @"^(\D*)(\d+)(?:-(\d+))?");
        string stream = dir.ToUpperInvariant() + "|" + (m.Success ? m.Groups[1].Value.ToUpperInvariant() : name);
        string key = m.Success ? m.Groups[2].Value.PadRight(12, '0') + m.Groups[3].Value.PadLeft(8, '0') : name;
        int no = 0;
        using (var sr = new ProgressReader(path, run))
        {
            string line;
            while ((line = sr.ReadLine()) != null)
            {
                no++;
                if (line.Length < 24) continue;
                if (line[0] == '#')
                {
                    if (line.StartsWith("#Fields: ", StringComparison.Ordinal)) lay = new TrackLayout(line.Substring(9));
                    continue;
                }
                if (only != null && line.IndexOf(only, StringComparison.Ordinal) < 0) continue;
                var e = NewEvent(lay, line);
                if (e == null || !ids.Contains(e.Get("message-id"))) continue;
                e.Line = no; e.File = path; e.Dir = dir; e.Stream = stream; e.FileKey = key;
                list.Add(e);
            }
        }
        return list;
    }

    public static Task<List<MailTrace>> CollectMailsAsync(string[] paths, MailHits hits, int threads, ParseRun run)
    {
        return ParseAll(paths, threads, run, p => CollectMailFile(p, hits.Ids, run), () => new List<TrackEvent>(),
                        (all, p) => all.AddRange(p))
            .ContinueWith(d => BuildTraces(d.GetAwaiter().GetResult()), TaskContinuationOptions.ExecuteSynchronously);
    }

    public static List<MailTrace> BuildTraces(List<TrackEvent> all)
    {
        // Derselbe Ordner kann zweimal in der Liste stehen (lokal und als Freigabe).
        var seen = new HashSet<string>(StringComparer.Ordinal);
        var groups = new Dictionary<string,List<TrackEvent>>(StringComparer.Ordinal);
        var names = new Dictionary<string,string>(StringComparer.OrdinalIgnoreCase);
        foreach (var e in all)
        {
            if (!seen.Add(Path.GetFileName(e.File).ToUpperInvariant() + "|" + e.Line + "|" + string.Join("\u0001", e.Values))) continue;
            string id = e.Get("message-id");
            List<TrackEvent> g;
            if (!groups.TryGetValue(id, out g)) { g = new List<TrackEvent>(); groups[id] = g; }
            g.Add(e);
            string r = OwnHost(e);
            if (r.Length > 0) names[e.Dir] = r;
        }
        var mails = new List<MailTrace>();
        foreach (var g in groups)
        {
            foreach (var e in g.Value)
            {
                string r = OwnHost(e);
                if (r.Length == 0 && !names.TryGetValue(e.Dir, out r)) r = TrackEvent.Short(e.Get("server-hostname"));
                e.Recorder = r;
            }
            mails.Add(Summarize(g.Key, OrderEvents(g.Value)));
        }
        mails.Sort((a, b) => { int c = b.FirstUtc.CompareTo(a.FirstUtc); return c != 0 ? c : string.CompareOrdinal(a.MessageId, b.MessageId); });
        return mails;
    }

    // Name des Servers, der den Eintrag geschrieben hat. Wer das ist, steht je Ereignis in einem
    // anderen Feld; nur bei diesen Ereignissen ist es eindeutig.
    static string OwnHost(TrackEvent e)
    {
        switch (e.Event)
        {
            case "RECEIVE": case "DELIVER":
                return TrackEvent.Short(e.Get("server-hostname"));
            case "SEND": case "SENDEXTERNAL": case "SUBMIT": case "AGENTINFO":
                return TrackEvent.Short(e.Get("client-hostname"));
        }
        return "";
    }

    static bool Same(string a, string b) { return string.Equals(a, b, StringComparison.OrdinalIgnoreCase); }
    static bool Overlap(TrackEvent a, TrackEvent b)
    {
        var s = new HashSet<string>(a.Recipients, StringComparer.OrdinalIgnoreCase);
        return s.Count == 0 || b.Recipients.Length == 0 || s.Overlaps(b.Recipients);
    }

    // Bringt die Eintraege EINER Mail in die Reihenfolge des Geschehens.
    //  Innerhalb eines Servers gilt die Uhrzeit, bei gleicher Millisekunde die Zeile. Zwischen
    //  Servern gilt: Uebergabe vor Empfang. Exchange schreibt SEND und SUBMIT erst, wenn die
    //  Gegenseite bestaetigt hat, ihr RECEIVE oder DELIVER traegt deshalb die fruehere Zeit. Auch
    //  Server mit abweichender Uhr landen so an der richtigen Stelle.
    public static List<TrackEvent> OrderEvents(List<TrackEvent> src)
    {
        var ev = new List<TrackEvent>(src);
        ev.Sort((a, b) =>
        {
            int c = a.Utc.CompareTo(b.Utc);
            if (c == 0) c = string.CompareOrdinal(a.Stream, b.Stream);
            if (c == 0) c = string.CompareOrdinal(a.FileKey, b.FileKey);
            return c != 0 ? c : a.Line.CompareTo(b.Line);
        });
        int n = ev.Count;
        var next = new List<int>[n]; var wait = new int[n]; var eff = new DateTime[n]; var prev = new int[n]; var before = new int[n];
        var last = new Dictionary<string,int>(StringComparer.OrdinalIgnoreCase);
        for (int i = 0; i < n; i++)
        {
            next[i] = new List<int>(); eff[i] = ev[i].Utc; before[i] = i; ev[i].Late = false; ev[i].Note = "";
            string clock = ev[i].Recorder.Length > 0 ? ev[i].Recorder : ev[i].Dir;
            if (!last.TryGetValue(clock, out prev[i])) prev[i] = -1;
            last[clock] = i;
        }

        var taken = new bool[n];
        for (int s = 0; s < n; s++)
        {
            var e = ev[s];
            if (!e.IsHandover) continue;
            string target = TrackEvent.Short(e.Get("server-hostname"));
            if (target.Length == 0) continue;
            int arrival = s - 1;        // Ankunft auf dem uebergebenden Server
            while (arrival >= 0 && !(ev[arrival].Event == "RECEIVE" && ev[arrival].Stream == e.Stream)) arrival--;
            for (int a = 0; a < n; a++)
            {
                var r = ev[a];
                if (taken[a] || r.Stream == e.Stream || Math.Abs((r.Utc - e.Utc).TotalMinutes) > 60) continue;
                bool receive = r.Event == "RECEIVE" && r.Source == "SMTP" && Same(TrackEvent.Short(r.Get("client-hostname")), e.Recorder);
                bool deliver = r.Event == "DELIVER" && e.Event != "SUBMIT";
                if (!(receive || deliver) || !Same(r.Recorder, target) || !Overlap(e, r)) continue;
                taken[a] = true;
                // Eine Uebergabe kommt entweder einmal per SMTP an oder wird direkt zugestellt, je Empfaenger ein Eintrag.
                int first = a;
                while (receive && prev[first] >= 0 && ev[prev[first]].Event.StartsWith("HAREDIRECT", StringComparison.Ordinal)) first = prev[first];
                next[s].Add(first); wait[first]++;
                // Weitergegeben vor der eigenen Ankunft: Das ist keine spaete Buchung, sondern eine andere Uhr.
                bool skew = !Same(r.Recorder, e.Recorder) && arrival >= 0 && ev[first].Utc < ev[arrival].Utc;
                if (!skew && ev[first].Utc <= e.Utc)
                {
                    e.Late = true;
                    if (first < before[s]) { before[s] = first; eff[s] = ev[first].Utc; }
                }
                if (receive) break;
            }
        }
        // Eine nachgetragene Uebergabe haelt den naechsten Eintrag ihres Servers nicht auf und wartet
        // selbst nur auf das, was vor der Annahme durch die Gegenseite geschah.
        for (int i = 0; i < n; i++)
        {
            int p = prev[i];
            while (p >= 0 && (ev[p].Late || p >= before[i])) p = prev[p];
            if (p >= 0) { next[p].Add(i); wait[i]++; }
        }

        var done = new bool[n]; var result = new List<TrackEvent>(n);
        while (result.Count < n)
        {
            int best = -1;
            for (int pass = 0; pass < 2 && best < 0; pass++)       // zweiter Durchgang nur bei einem Kreis
                for (int i = 0; i < n; i++)
                {
                    if (done[i] || (pass == 0 && wait[i] > 0)) continue;
                    if (best < 0 || eff[i] < eff[best] || (eff[i] == eff[best] && ev[i].Late && !ev[best].Late)) best = i;
                }
            done[best] = true; result.Add(ev[best]);
            foreach (int j in next[best]) wait[j]--;
        }

        DateTime max = DateTime.MinValue;
        for (int i = 0; i < n; i++)
        {
            var e = result[i];
            e.Order = i + 1;
            if (e.Late) { e.Note = "logged after the receiver confirmed"; continue; }
            if (e.Utc < max) e.Note = "clock differs by at least " + (max - e.Utc).TotalSeconds.ToString("0.000", CultureInfo.InvariantCulture) + " s";
            else if (!e.IsHandover) max = e.Utc;     // deren Zeit ist die der Buchung, nicht der Uebergabe
        }
        return result;
    }

    sealed class RcptState { public string Address, State = "open", Info = ""; }

    static MailTrace Summarize(string id, List<TrackEvent> ev)
    {
        var m = new MailTrace { MessageId = id, Events = ev, FirstUtc = ev[0].Utc };
        var order = new List<RcptState>();
        var map = new Dictionary<string,RcptState>(StringComparer.OrdinalIgnoreCase);
        Func<string,RcptState> of = a =>
        {
            RcptState s;
            if (!map.TryGetValue(a, out s)) { s = new RcptState { Address = a }; map[a] = s; order.Add(s); }
            return s;
        };
        var groups = new List<string>(); var servers = new List<string>();
        DateTime end = DateTime.MinValue;

        foreach (var e in ev)
        {
            if (m.Sender.Length == 0) m.Sender = e.Get("sender-address");
            if (m.Subject.Length == 0) m.Subject = e.Get("message-subject");
            if (m.Bytes == 0) long.TryParse(e.Get("total-bytes"), out m.Bytes);
            if (m.ClientIp.Length == 0) m.ClientIp = e.Get("original-client-ip");
            if (e.Recorder.Length > 0 && !servers.Exists(x => Same(x, e.Recorder))) servers.Add(e.Recorder);

            var rc = e.Recipients;
            if (e.Event == "EXPAND" || e.Event == "REDIRECT" || e.Event == "RESOLVE")
            {
                foreach (var old in e.List("related-recipient-address"))
                {
                    if (Array.Exists(rc, x => Same(x, old))) continue;
                    var s = of(old);
                    if (s.State == "open") s.State = "replaced";
                    if (e.Event == "EXPAND" && !groups.Exists(x => Same(x, old))) groups.Add(old);
                }
                foreach (var a in rc) of(a);
                continue;
            }
            string state = null, info = "";
            switch (e.Event)
            {
                case "RECEIVE": case "TRANSFER": state = "open"; break;
                case "DELIVER": case "DUPLICATEDELIVER": state = "delivered"; break;
                case "SENDEXTERNAL": state = "sent"; info = e.Get("server-hostname"); break;
                case "SEND": state = IsInternalSend(e, ev) ? "handed" : "sent"; info = e.Get("server-hostname"); break;
                case "DEFER": case "SUBMITDEFER": case "SUBMITFAIL": state = "delayed"; break;
                case "FAIL": case "BADMAIL": case "MODERATORSALLNDR": state = "failed"; break;
                case "MODERATORREJECT": state = "failed"; info = "rejected by the moderator"; break;
                case "MODERATIONEXPIRE": state = "failed"; info = "approval request expired"; break;
                case "POISONMESSAGE": state = "failed"; info = "poison message queue"; break;
                case "INITMESSAGECREATED": state = "delayed"; info = "waiting for approval"; break;
                case "DROP": state = "dropped"; info = "no report to the sender"; break;
                case "SUPPRESSED": state = "dropped"; info = "suppressed"; break;
            }
            if (state == null) continue;
            var targets = new List<RcptState>();
            foreach (var a in rc) targets.Add(of(a));
            if (targets.Count == 0 && state != "open") targets.AddRange(order);
            for (int i = 0; i < targets.Count; i++)
            {
                var s = targets[i];
                // Zugestellt bleibt zugestellt. Ein RECEIVE oder eine interne Uebergabe hebt ein Ergebnis nicht auf.
                if (s.State == "delivered" || (s.State == "replaced" && state != "delivered")) continue;
                if (state == "open") continue;
                if (state == "handed" && (s.State == "sent" || s.State == "failed" || s.State == "dropped")) continue;
                s.State = state;
                s.Info = info.Length > 0 ? info : state == "delivered" ? "" : e.Reason(i, targets.Count);
                if (state != "delayed" && state != "handed" && e.Utc > end) end = e.Utc;
            }
        }
        if (m.ClientIp.Length == 0)
            foreach (var e in ev) if (e.Event == "RECEIVE" && e.Get("client-ip").Length > 0) { m.ClientIp = e.Get("client-ip"); break; }
        if (end >= m.FirstUtc) m.Seconds = (end - m.FirstUtc).TotalSeconds;

        var final = order.FindAll(s => s.State != "replaced");
        var adr = final.ConvertAll(s => s.Address);
        m.Recipients = (groups.Count > 0 ? string.Join("; ", groups.ToArray()) + " (group): " : "") + string.Join("; ", adr.ToArray());
        adr.AddRange(groups);
        m.Addresses = adr.ToArray();
        m.Servers = string.Join(", ", servers.ToArray());
        m.Result = ResultText(final, out m.Level);
        return m;
    }

    // SEND gibt es in aelteren Versionen auch fuer den Versand nach draussen. Intern ist es, wenn der
    // eingebaute Connector benutzt wurde oder der Zielserver selbst im Protokoll steht.
    static bool IsInternalSend(TrackEvent e, List<TrackEvent> ev)
    {
        string c = e.Get("connector-id");
        if (c.Length == 0 || c.IndexOf("Intra-Organization", StringComparison.OrdinalIgnoreCase) >= 0) return true;
        string t = TrackEvent.Short(e.Get("server-hostname"));
        return ev.Exists(x => Same(x.Recorder, t));
    }

    static string Names(List<RcptState> l)
    {
        var h = new List<string>();
        foreach (var s in l) if (s.Info.Length > 0 && !h.Exists(x => Same(x, s.Info))) h.Add(s.Info);
        return h.Count == 0 ? "" : h.Count == 1 ? h[0] : h[0] + " and " + (h.Count - 1) + " more";
    }

    static string ResultText(List<RcptState> all, out int level)
    {
        level = 1;
        int n = all.Count;
        if (n == 0) return "No result in these logs";
        string[] keys = { "delivered", "sent", "failed", "dropped", "delayed", "handed", "open" };
        var by = new Dictionary<string,List<RcptState>>();
        foreach (var k in keys) by[k] = all.FindAll(s => s.State == k);
        level = by["failed"].Count > 0 || by["dropped"].Count > 0 ? 2
              : by["delayed"].Count + by["handed"].Count + by["open"].Count > 0 ? 1 : 0;

        foreach (var k in keys)
        {
            if (by[k].Count != n) continue;
            string i = Names(by[k]), cnt = n > 1 ? " (" + n + ")" : "";
            switch (k)
            {
                case "delivered": return "Delivered" + cnt;
                case "sent":      return "Sent to " + i + cnt;
                case "failed":    return "Failed" + cnt + ": " + i;
                case "dropped":   return "Dropped" + cnt + ": " + i;
                case "delayed":   return "Delayed" + cnt + ": " + i;
                case "handed":    return "Handed to " + i + ", no delivery in these logs";
                default:          return "No result in these logs";
            }
        }
        var parts = new List<string>();
        foreach (var k in keys)
        {
            int c = by[k].Count;
            if (c == 0) continue;
            string word = k == "handed" || k == "open" ? "without result" : k;
            parts.Add(parts.Count == 0 ? char.ToUpperInvariant(word[0]) + word.Substring(1) + " " + c + " of " + n : c + " " + word);
        }
        return string.Join(", ", parts.ToArray());
    }

    // Klartext je Ereignis, nach der Ereignisliste in der Microsoft-Dokumentation. Unbekannte
    // Ereignisse erscheinen mit ihrem Rohnamen statt mit einer Vermutung.
    public static string Describe(TrackEvent e, List<TrackEvent> ev)
    {
        string to = e.Get("server-hostname"), from = e.Get("client-hostname");
        if (from.Length == 0) from = e.Get("client-ip");
        switch (e.Event)
        {
            case "RECEIVE":
                switch (e.Source)
                {
                    case "SMTP":        return from.Length > 0 ? "Received from " + from : "Received by SMTP";
                    case "STOREDRIVER": return "Submitted from the sender's mailbox";
                    case "DSN":         return "Delivery report created";
                    case "MAILBOXRULE": return "Created by an inbox rule";
                    case "AGENT":       return "Created by a transport agent";
                    case "APPROVAL":    return "Created by the approval process";
                    case "PICKUP":      return "Picked up from the Pickup or Replay directory";
                    default:            return "Received (" + e.Source + ")";
                }
            case "SUBMIT":            return "Handed to the transport service on " + TrackEvent.Short(to);
            case "SEND":              return IsInternalSend(e, ev) ? "Handed to " + TrackEvent.Short(to) : "Sent to " + to;
            case "SENDEXTERNAL":      return "Sent to " + to;
            case "DELIVER":           return "Delivered to the mailbox";
            case "DUPLICATEDELIVER":  return "Duplicate, already in the mailbox";
            case "DELIVERFAIL":       return "Target folder in the mailbox does not exist";
            case "FAIL":              return "Delivery failed";
            case "DEFER":             return "Delivery delayed";
            case "DROP":              return "Dropped without a report to the sender";
            case "DSN":               return "Delivery report generated";
            case "EXPAND":            return "Group expanded";
            case "DUPLICATEEXPAND":   return "Duplicate recipient found while expanding a group";
            case "REDIRECT":          return "Redirected to another recipient";
            case "DUPLICATEREDIRECT": return "Alternate recipient already is a recipient";
            case "RESOLVE":           return "Recipient address resolved to another one";
            case "TRANSFER":          return "Copy split off for some recipients";
            case "AGENTINFO":         return "Transport agent information";
            case "NOTIFYMAPI":        return "Message found in the Outbox";
            case "CLIENTSUBMISSION":  return "Submitted from the Outbox";
            case "SUBMITDEFER":       return "Handover to the transport service delayed";
            case "SUBMITFAIL":        return "Handover to the transport service failed";
            case "HAREDIRECT":        return "Shadow copy created";
            case "HAREDIRECTFAIL":    return "No shadow copy created";
            case "HARECEIVE":         return "Shadow copy received";
            case "HADISCARD":         return "Shadow copy discarded";
            case "RESUBMIT":          return "Resubmitted from Safety Net";
            case "RESUBMITDEFER":     return "Resubmission from Safety Net delayed";
            case "RESUBMITFAIL":      return "Resubmission from Safety Net failed";
            case "INITMESSAGECREATED": return "Sent for approval";
            case "MODERATORAPPROVE":  return "Approved by the moderator";
            case "MODERATORREJECT":   return "Rejected by the moderator";
            case "MODERATIONEXPIRE":  return "Approval request expired";
            case "MODERATORSALLNDR":  return "No moderator could be reached";
            case "POISONMESSAGE":     return "Poison message queue";
            case "BADMAIL":           return "Cannot be delivered or returned";
            case "THROTTLE":          return "Throttled";
            case "SUPPRESSED":        return "Transmission suppressed";
            case "PROCESSMEETINGMESSAGE": return "Meeting message processed";
            case "PROCESS":           return "Processed";
            case "LOAD":              return "Loaded at service start";
            default:                  return e.Event;
        }
    }

    public static string Details(TrackEvent e)
    {
        string c = e.Get("connector-id");
        switch (e.Event)
        {
            case "RECEIVE": return c;
            case "SEND": case "SENDEXTERNAL":
                string r = e.Reason(0, Math.Max(1, e.Recipients.Length));
                return c.Length > 0 && r.Length > 0 ? c + " | " + r : c + r;
            case "EXPAND": case "REDIRECT": case "RESOLVE":
                return "was: " + string.Join("; ", e.List("related-recipient-address"));
            case "FAIL": case "DEFER": case "SUBMITDEFER": case "SUBMITFAIL": case "RESUBMITDEFER": case "RESUBMITFAIL":
                return e.Reason(0, Math.Max(1, e.Recipients.Length));
            case "DSN": case "THROTTLE": case "TRANSFER":
                string f = e.Get("reference");
                return f.Length > 0 ? f : e.Get("source-context");
        }
        return e.Get("source-context");
    }

    // Prueft Ordner gleichzeitig und wartet hoechstens ms: Eine Freigabe auf einem ausgeschalteten
    // Server haelt sonst das Fenster fuer lange Sekunden an.
    public static bool[] DirectoriesExist(string[] dirs, int ms)
    {
        var t = new Task<bool>[dirs.Length];
        for (int i = 0; i < dirs.Length; i++) { string d = dirs[i]; t[i] = Task.Factory.StartNew(() => Directory.Exists(d), TaskCreationOptions.LongRunning); }
        if (t.Length > 0) Task.WaitAll(t, ms);
        return Array.ConvertAll(t, x => x.IsCompleted && x.Result);
    }

    // Zeilen fuer die Tabellen. Zeit in Ortszeit, Zahlen als Zahlen, damit die Sortierung stimmt.
    public static object[] HitRow(MailTrace m, int index)
    {
        return new object[] { index, m.Level, m.FirstUtc.ToLocalTime(), m.Sender, m.Recipients, m.Subject, m.Result,
            m.Seconds >= 0 ? (object)Math.Round(m.Seconds, 3) : DBNull.Value,
            m.Bytes > 0 ? (object)Math.Round(m.Bytes / 1024.0, 1) : DBNull.Value,
            m.ClientIp, m.Servers, m.Events.Count, m.MessageId };
    }
    public static object[] EventRow(TrackEvent e, List<TrackEvent> ev)
    {
        return new object[] { e.Order, e.Utc.ToLocalTime(), Describe(e, ev), e.Recorder, string.Join("; ", e.Recipients),
            Details(e), e.Note, (e.Source + " " + e.Event).Trim(), e.Get("client-hostname"), e.Get("client-ip"),
            e.Get("server-hostname"), e.Get("server-ip"), e.Get("sender-address"), e.File + ":" + e.Line };
    }
}
'@ -Language CSharp

# ══════════════════════════════════════════════════════════════════════════════
#  DNS-SCRIPTBLOCK  — runs in runspace threads
# ══════════════════════════════════════════════════════════════════════════════
$script:DnsBlock = {
    param([string]$IP)
    try {
        return [PSCustomObject]@{ IP = $IP; Name = [System.Net.Dns]::GetHostEntry($IP).HostName }
    } catch {
        return [PSCustomObject]@{ IP = $IP; Name = '-' }
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  CACHE
#
#  Aufbereitet wird je Familie (SMTP / Tracking / IIS) genau einmal. Ein Wechsel der
#  Abfrage im selben Zeitraum nimmt die vorhandenen Zaehlwerke und zeigt sie sofort an.
#
#  Der Schluessel enthaelt jede Datei mit Groesse und Aenderungszeit sowie die Filter,
#  die schon beim Lesen wirken (Zeitraum, Connector). Waechst eine Datei oder kommt
#  eine dazu, faellt der Schluessel damit von selbst um - es gibt nichts zu leeren.
#  Aufgeloeste Namen bleiben ueber Laeufe hinweg stehen; nur neue Adressen kosten Zeit.
# ══════════════════════════════════════════════════════════════════════════════
#  Je Familie werden die letzten paar Staende gehalten, damit auch ein Hin und Her zwischen
#  zwei Zeitraeumen ohne neues Lesen auskommt. Mehr als das lohnt nicht: die Zaehlwerke einer
#  grossen Auswertung koennen einige Dutzend MB wiegen.
$script:CacheDepth = 3
$script:ViewCache  = @{}    # Familie -> Liste von @{ Key = <hash>; Views = <objekt> }, zuletzt benutzt zuerst
$script:DnsCache   = @{}    # IP -> Name

function Get-CacheKey {
    param([string[]]$Files, [string]$Extra)
    $sb = New-Object System.Text.StringBuilder
    foreach ($f in ($Files | Sort-Object)) {
        $fi = New-Object System.IO.FileInfo($f)
        [void]$sb.Append($f).Append('|').Append($fi.Length).Append('|').Append($fi.LastWriteTimeUtc.Ticks).Append(';')
    }
    [void]$sb.Append('#').Append($Extra)
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try {
        $h = $sha.ComputeHash([System.Text.Encoding]::UTF8.GetBytes($sb.ToString()))
        return [BitConverter]::ToString($h).Replace('-', '')
    } finally { $sha.Dispose() }
}

function Get-CachedViews {
    <#
      Liefert die Zaehlwerke einer Familie - aus dem Zwischenspeicher, sonst frisch geparst.
      $Starter bekommt die Dateiliste und den ParseRun dieses Laufs und gibt den laufenden Task
      zurueck; waehrenddessen wird der Fortschritt aus genau diesem ParseRun gemeldet und die
      Oberflaeche bleibt bedienbar. Ein noch laufender frueherer Lauf wird vorher abgebrochen.
      Wird der Lauf abgebrochen (Fenster geschlossen), wirft die Funktion
      OperationCanceledException und legt nichts im Zwischenspeicher ab.
    #>
    param(
        [string]$Family, [string[]]$Files, [string]$Extra, $UI,
        [scriptblock]$Starter, [int]$EndPct = 99
    )
    $key    = Get-CacheKey -Files $Files -Extra $Extra
    $script:LastFromCache = $false

    $liste = @($script:ViewCache[$Family])
    $hit   = $liste | Where-Object { $_ -and $_.Key -eq $key } | Select-Object -First 1
    if ($hit) {
        # nach vorn holen, damit der aelteste zuerst verdraengt wird
        $script:ViewCache[$Family] = @($hit) + @($liste | Where-Object { $_ -and $_.Key -ne $key })
        $script:LastFromCache = $true
        Set-Progress $UI $EndPct (Get-ToolText 'Ergebnisse aus dem Zwischenspeicher...' 'Using cached results...')
        return $hit.Views
    }

    Stop-ParseRun
    $run   = New-Object ParseRun (, [string[]]$Files)
    $script:CurrentRun = $run
    $task  = & $Starter $Files $run
    $total = [Math]::Max(1, $Files.Count)
    try {
        while (-not $task.IsCompleted) {
            # Der Balken folgt den gelesenen Bytes, die Textzeile den fertigen Dateien: bei sehr
            # unterschiedlich grossen Dateien sagt der Zaehler "3 / 40" und der Balken trotzdem
            # schon die Wahrheit.
            $doneB = $run.DoneBytes
            $totB  = $run.TotalBytes
            $pct   = Get-ReadPercent $doneB $totB $EndPct
            if (-not $run.IsCancelled) {
                Set-Progress $UI $pct (Get-ToolText "$($run.Done) / $total Dateien, $([int]($doneB/1MB)) von $([int]($totB/1MB)) MB gelesen..." "$($run.Done) / $total files, $([int]($doneB/1MB)) of $([int]($totB/1MB)) MB read...")
            }
            Start-Sleep -Milliseconds 60
        }
    } catch {
        $run.Cancel()   # scheitert die Anzeige, soll der Task nicht verwaist weiterlesen
        throw
    }
    if ($task.IsCanceled -or $run.IsCancelled) { throw (New-Object System.OperationCanceledException 'Run cancelled') }
    $views = $task.Result          # wirft weiter, falls der Task gescheitert ist
    Set-Progress $UI $EndPct (Get-ToolText "$total / $total Dateien verarbeitet..." "$total / $total files processed...")

    $neu = @(@{ Key = $key; Views = $views }) + @($liste | Where-Object { $_ })
    $script:ViewCache[$Family] = @($neu | Select-Object -First $script:CacheDepth)
    return $views
}

# Bricht den laufenden Lesevorgang ab (neuer Lauf, Fenster geschlossen). Der Task endet beim
# naechsten Zeilenblock; sein Ergebnis wird verworfen.
$script:CurrentRun = $null
function Stop-ParseRun {
    if ($script:CurrentRun) { $script:CurrentRun.Cancel(); $script:CurrentRun = $null }
}

# Anteil gelesener Bytes als Balkenwert. long durchgehend: mit einer int-1 waehlt
# [Math]::Max die Int32-Fassung und scheitert ab 2 GB Protokollen.
function Get-ReadPercent {
    param([long]$Done, [long]$Total, [int]$EndPct)
    $t = [Math]::Max([long]1, $Total)
    [int]([Math]::Min(1.0, $Done / $t) * $EndPct)
}

# ══════════════════════════════════════════════════════════════════════════════
#  SMTP-QUERY-ENGINE
# ══════════════════════════════════════════════════════════════════════════════
function Invoke-SmtpReceiveHits {
    param(
        [string[]]$Files,
        $UI,
        [string]$ConnectorFilter,
        [string]$DateFrom,
        [string]$DateTo,
        [bool]$ResolveDns
    )

    $cpuN        = [Environment]::ProcessorCount
    $parseEndPct = if ($ResolveDns) { 83 } else { 99 }

    $views = Get-CachedViews -Family 'Smtp' -Files $Files -UI $UI -EndPct $parseEndPct `
        -Extra "$ConnectorFilter|$DateFrom|$DateTo" `
        -Starter { param($f, $r) [AnalyzerCore]::ParseSmtpAsync($f, $ConnectorFilter, $DateFrom, $DateTo, $cpuN, $r) }

    $merged = $views.Hits
    if ($merged.Count -eq 0) { return @() }

    $ips = @($merged.Keys)

    if ($ResolveDns) {
        # Nur was noch nicht aufgeloest ist - beim zweiten Lauf bleibt meist nichts uebrig.
        $todo = @($ips | Where-Object { -not $script:DnsCache.ContainsKey($_) })
        if ($todo.Count -gt 0) {
            Set-Progress $UI ($parseEndPct + 1) (Get-ToolText "Reverse-DNS fuer $($todo.Count) IPs..." "Reverse DNS for $($todo.Count) IPs...")

            $dnsPool = [System.Management.Automation.Runspaces.RunspaceFactory]::CreateRunspacePool(
                1, [Math]::Min($cpuN * 8, 64))
            $dnsPool.Open()

            $dnsJobs = New-Object 'System.Collections.Generic.List[object]'
            foreach ($ip in $todo) {
                $ps = [System.Management.Automation.PowerShell]::Create()
                $ps.RunspacePool = $dnsPool
                [void]$ps.AddScript($script:DnsBlock).AddArgument($ip)
                $dnsJobs.Add([PSCustomObject]@{ PS = $ps; H = $ps.BeginInvoke() })
            }

            $dnsWait  = [System.Collections.Generic.List[object]]($dnsJobs)
            $dnsRange = 99 - $parseEndPct - 1

            while ($dnsWait.Count -gt 0) {
                $done = @($dnsWait | Where-Object { $_.H.IsCompleted })
                foreach ($j in $done) {
                    try {
                        $r = ($j.PS.EndInvoke($j.H))[0]
                        if ($r) { $script:DnsCache[$r.IP] = $r.Name }
                    } catch { }
                    $j.PS.Dispose()
                    [void]$dnsWait.Remove($j)
                }
                $doneN = $todo.Count - $dnsWait.Count
                Set-Progress $UI ($parseEndPct + 1 + [int]($doneN / $todo.Count * $dnsRange)) (Get-ToolText "rDNS: $doneN / $($todo.Count) aufgeloest..." "rDNS: $doneN / $($todo.Count) resolved...")
                if ($dnsWait.Count -gt 0) { Start-Sleep -Milliseconds 80 }
            }
            $dnsPool.Close(); $dnsPool.Dispose()
        }
    }

    $out = foreach ($ip in $ips) {
        $e = $merged[$ip][0]; $h = $merged[$ip][1]
        [PSCustomObject]@{
            IP   = $ip
            Name = if ($ResolveDns -and $script:DnsCache.ContainsKey($ip)) { $script:DnsCache[$ip] } else { '-' }
            Hits = $e + $h
            EHLO = $e
            HELO = $h
        }
    }
    return $out | Sort-Object @{ Expression = { [long]$_.Hits }; Descending = $true }, IP
}

# ══════════════════════════════════════════════════════════════════════════════
#  MSGTRACK-QUERY-ENGINE
# ══════════════════════════════════════════════════════════════════════════════
function Invoke-MessageTrackingQuery {
    param([string[]]$Files, $UI, [string]$Mode, [string]$DateFrom, [string]$DateTo)

    $cpuN = [Environment]::ProcessorCount

    $views = Get-CachedViews -Family 'Track' -Files $Files -UI $UI -Extra "$DateFrom|$DateTo" `
        -Starter { param($f, $r) [AnalyzerCore]::ParseTrackAsync($f, $DateFrom, $DateTo, $cpuN, $r) }

    $merged = switch ($Mode) {
        'Server'    { $views.Server }
        'Day'       { $views.Day }
        'Recipient' { $views.Recipient }
        'Sender'    { $views.Sender }
    }
    if ($null -eq $merged -or $merged.Count -eq 0) { return @() }

    switch ($Mode) {
        'Server' {
            $out = foreach ($kv in $merged.GetEnumerator()) {
                [PSCustomObject]@{
                    Servername = $kv.Key
                    Overall    = $kv.Value[0] + $kv.Value[1]
                    VolumeMB   = [Math]::Round(($kv.Value[2] + $kv.Value[3]) / 1MB, 2)
                    SendCount  = $kv.Value[0]
                    RecvCount  = $kv.Value[1]
                    SendVolMB  = [Math]::Round($kv.Value[2] / 1MB, 2)
                    RecvVolMB  = [Math]::Round($kv.Value[3] / 1MB, 2)
                }
            }
            return @($out | Sort-Object @{ Expression = { [long]$_.Overall }; Descending = $true }, Servername)
        }
        'Day' {
            $out = foreach ($kv in $merged.GetEnumerator()) {
                [PSCustomObject]@{
                    Date      = $kv.Key   # stays ISO for sorting; display formatting happens in grid population
                    DateSort  = $kv.Key
                    SendCount = $kv.Value[0]
                    RecvCount = $kv.Value[1]
                    SendVolMB = [Math]::Round($kv.Value[2] / 1MB, 2)
                    RecvVolMB = [Math]::Round($kv.Value[3] / 1MB, 2)
                }
            }
            return @($out | Sort-Object DateSort -Descending)
        }
        'Recipient' {
            # Bei gleichem Zaehlwert entscheidet der Name, sonst haengt die Auswahl der
            # ersten 20 von der zufaelligen Reihenfolge im Dictionary ab.
            $sorted = @($merged.GetEnumerator() |
                Sort-Object @{ Expression = { $_.Value[0] }; Descending = $true }, @{ Expression = { $_.Key } } |
                Select-Object -First 20)
            return @(foreach ($kv in $sorted) { [PSCustomObject]@{ Recipient = $kv.Key; Count = $kv.Value[0] } })
        }
        'Sender' {
            $sorted = @($merged.GetEnumerator() |
                Sort-Object @{ Expression = { $_.Value[0] }; Descending = $true }, @{ Expression = { $_.Key } } |
                Select-Object -First 20)
            return @(foreach ($kv in $sorted) { [PSCustomObject]@{ Sender = $kv.Key; Count = $kv.Value[0] } })
        }
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  IIS-QUERY-ENGINE
# ══════════════════════════════════════════════════════════════════════════════
function Invoke-IisLogQuery {
    param([string[]]$Files, $UI, [string]$Mode, [string]$DateFrom, [string]$DateTo)

    $cpuN = [Environment]::ProcessorCount

    $views = Get-CachedViews -Family 'Iis' -Files $Files -UI $UI -Extra "$DateFrom|$DateTo" `
        -Starter { param($f, $r) [AnalyzerCore]::ParseIisAsync($f, $DateFrom, $DateTo, $cpuN, $r) }

    $q = Get-QueryDef -Mode $Mode
    if ($null -ne $q.Proto) {
        $p = $q.Proto
        if ($q.View -eq 'Day') {
            $out = foreach ($kv in $views.ProtoDay[$p].GetEnumerator()) {
                $users = $views.ProtoDayUsers[$p][$kv.Key]
                [PSCustomObject]@{
                    Date  = $kv.Key
                    Hits  = $kv.Value[0]
                    Users = if ($users) { $users.Count } else { 0 }
                    Anon  = $kv.Value[1]
                    S2xx  = $kv.Value[2]; S3xx = $kv.Value[3]; S4xx = $kv.Value[4]; S5xx = $kv.Value[5]
                }
            }
            return @($out | Sort-Object Date -Descending)
        }
        $out = foreach ($kv in $views.ProtoUser[$p].GetEnumerator()) {
            $days = @($views.ProtoUserDays[$p][$kv.Key] | Sort-Object)
            [PSCustomObject]@{
                User     = Resolve-LogUser $kv.Key
                Hits     = $kv.Value[0]
                Days     = $days.Count
                LastSeen = if ($days.Count) { $days[-1] } else { '' }
                S2xx     = $kv.Value[1]; S3xx = $kv.Value[2]; S4xx = $kv.Value[3]; S5xx = $kv.Value[4]
            }
        }
        return @($out | Sort-Object @{ Expression = { [long]$_.Hits }; Descending = $true }, User)
    }

    $merged = if ($Mode -eq 'IisUser') { $views.User } else { $views.Ip }
    if ($null -eq $merged -or $merged.Count -eq 0) { return @() }

    $keyName = if ($Mode -eq 'IisUser') { 'User' } else { 'IP' }
    $out = foreach ($kv in $merged.GetEnumerator()) {
        [PSCustomObject]@{
            $keyName = $kv.Key
            Hits     = $kv.Value[0]
            S2xx     = $kv.Value[1]
            S3xx     = $kv.Value[2]
            S4xx     = $kv.Value[3]
            S5xx     = $kv.Value[4]
        }
    }
    return @($out | Sort-Object @{ Expression = { [long]$_.Hits }; Descending = $true }, $keyName)
}

# ══════════════════════════════════════════════════════════════════════════════
#  ABFRAGEN  — einzige Liste: Reihenfolge = Eintraege im Auswahlfeld
#  Family entscheidet ueber Parser, Verzeichnisvorgabe und Dateinamenfilter.
# ══════════════════════════════════════════════════════════════════════════════
# Name/Mode/Family sind feste Schluessel (die Zuordnung laeuft ueber den Index im Auswahlfeld,
# nicht ueber den Text). De ist nur der Anzeigename im Auswahlfeld.
$script:Queries = @(
    @{ Name = 'SMTP-Receive Hits';      De = 'SMTP-Receive-Treffer';      Mode = 'SmtpReceive'; Family = 'Smtp'  }
    @{ Name = 'Server Statistics';      De = 'Server-Statistik';          Mode = 'Server';      Family = 'Track' }
    @{ Name = 'Mails per Day';          De = 'Mails pro Tag';             Mode = 'Day';         Family = 'Track' }
    @{ Name = 'Top 20 Recipients';      De = 'Top-20-Empfaenger';         Mode = 'Recipient';   Family = 'Track' }
    @{ Name = 'Top 20 Senders';         De = 'Top-20-Absender';           Mode = 'Sender';      Family = 'Track' }
    @{ Name = 'IIS Hits by IP';         De = 'IIS-Treffer nach IP';       Mode = 'IisIp';       Family = 'Iis'   }
    @{ Name = 'IIS Hits by User';       De = 'IIS-Treffer nach Konto';    Mode = 'IisUser';     Family = 'Iis'   }
    @{ Name = 'MAPI/HTTP Hits per Day'; De = 'MAPI/HTTP-Treffer pro Tag'; Mode = 'MapiDay';     Family = 'Iis'; Proto = 0; View = 'Day'  }
    @{ Name = 'EAS Hits per Day';       De = 'EAS-Treffer pro Tag';       Mode = 'EasDay';      Family = 'Iis'; Proto = 1; View = 'Day'  }
    @{ Name = 'OWA Hits per Day';       De = 'OWA-Treffer pro Tag';       Mode = 'OwaDay';      Family = 'Iis'; Proto = 2; View = 'Day'  }
    @{ Name = 'MAPI/HTTP Hits by User'; De = 'MAPI/HTTP-Treffer nach Konto'; Mode = 'MapiUser'; Family = 'Iis'; Proto = 0; View = 'User' }
    @{ Name = 'EAS Hits by User';       De = 'EAS-Treffer nach Konto';    Mode = 'EasUser';     Family = 'Iis'; Proto = 1; View = 'User' }
    @{ Name = 'OWA Hits by User';       De = 'OWA-Treffer nach Konto';    Mode = 'OwaUser';     Family = 'Iis'; Proto = 2; View = 'User' }
)
# Outlook Mobile ueber die Cloud (User-Agent OutlookServiceMrsAgent) steht im IIS-Protokoll mit
# der SID statt mit dem Namen. Wo die SID aufloesbar ist, wird sie
# als "Name (SID)" angezeigt, sonst bleibt sie stehen.
$script:SidCache = @{}
function Resolve-LogUser {
    param([string]$User)
    if ($User -notmatch '^S-1-5-[\d-]+$') { return $User }
    if (-not $script:SidCache.ContainsKey($User)) {
        $name = $null
        try { $name = ([Security.Principal.SecurityIdentifier]$User).Translate([Security.Principal.NTAccount]).Value } catch { }
        $script:SidCache[$User] = if ($name) { "$name ($User)" } else { $User }
    }
    return $script:SidCache[$User]
}

function Get-QueryDef {
    param([string]$Mode, [int]$Index = -1)
    if ($Index -ge 0) { return $script:Queries[$Index] }
    return $script:Queries | Where-Object { $_.Mode -eq $Mode } | Select-Object -First 1
}

function Set-Progress {
    param($UI, [int]$Pct, [string]$Msg)
    $UI.Progress.Value = [Math]::Max(0, [Math]::Min(100, $Pct))
    $UI.Status.Text    = $Msg
    [System.Windows.Forms.Application]::DoEvents()
}

# ══════════════════════════════════════════════════════════════════════════════
#  GRID COLUMNS  — rebuilt dynamically per query type
# ══════════════════════════════════════════════════════════════════════════════
function Set-GridColumns {
    param($Dgv, [string]$Mode)

    [void]$Dgv.Columns.Clear()

    $fntB = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)

    $q = Get-QueryDef -Mode $Mode
    $view = if ($null -ne $q.Proto) { "Proto$($q.View)" } else { $Mode }

    $cols = switch ($view) {
        'ProtoDay' { @(
            @{ N='Date';       H=(Get-ToolText 'Datum' 'Date');              W=16; R=$false }
            @{ N='Hits';       H=(Get-ToolText 'Treffer (angem.)' 'Hits (auth.)'); W=14; R=$true  }
            @{ N='Users';      H=(Get-ToolText 'Konten' 'Users');            W=11; R=$true  }
            @{ N='Anon';       H=(Get-ToolText 'Anonym' 'Anonymous');        W=13; R=$true  }
            @{ N='S2xx';       H='2xx';                W=11; R=$true  }
            @{ N='S3xx';       H='3xx';                W=11; R=$true  }
            @{ N='S4xx';       H='4xx';                W=11; R=$true  }
            @{ N='S5xx';       H='5xx';                W=11; R=$true  }
        )}
        'ProtoUser' { @(
            @{ N='User';       H=(Get-ToolText 'Konto' 'User');              W=30; R=$false }
            @{ N='Hits';       H=(Get-ToolText 'Treffer' 'Hits');            W=12; R=$true  }
            @{ N='Days';       H=(Get-ToolText 'Tage' 'Days');               W=9;  R=$true  }
            @{ N='LastSeen';   H=(Get-ToolText 'Zuletzt' 'Last Seen');       W=14; R=$false }
            @{ N='S2xx';       H='2xx';                W=9;  R=$true  }
            @{ N='S3xx';       H='3xx';                W=9;  R=$true  }
            @{ N='S4xx';       H='4xx';                W=9;  R=$true  }
            @{ N='S5xx';       H='5xx';                W=9;  R=$true  }
        )}
        'SmtpReceive' { @(
            @{ N='IP';         H=(Get-ToolText 'IP-Adresse' 'IP Address');   W=18; R=$false }
            @{ N='Name';       H='Hostname (rDNS)';   W=48; R=$false }
            @{ N='Hits';       H=(Get-ToolText 'Treffer' 'Hits');            W=12; R=$true  }
            @{ N='EHLO';       H='EHLO';              W=11; R=$true  }
            @{ N='HELO';       H='HELO';              W=11; R=$true  }
        )}
        'Server' { @(
            @{ N='Servername'; H=(Get-ToolText 'Servername' 'Server Name');  W=20; R=$false }
            @{ N='Overall';    H=(Get-ToolText 'Gesamt' 'Total');            W=11; R=$true  }
            @{ N='VolumeMB';   H=(Get-ToolText 'Volumen (MB)' 'Volume (MB)'); W=14; R=$true  }
            @{ N='SendCount';  H=(Get-ToolText 'Gesendet' 'Sent');           W=11; R=$true  }
            @{ N='RecvCount';  H=(Get-ToolText 'Empfangen' 'Received');      W=11; R=$true  }
            @{ N='SendVolMB';  H=(Get-ToolText 'Vol. Senden (MB)' 'Vol. Send (MB)'); W=14; R=$true  }
            @{ N='RecvVolMB';  H=(Get-ToolText 'Vol. Empf. (MB)' 'Vol. Recv (MB)');  W=14; R=$true  }
        )}
        'Day' { @(
            @{ N='Date';       H=(Get-ToolText 'Datum' 'Date');              W=16; R=$false }
            @{ N='SendCount';  H=(Get-ToolText 'Gesendet' 'Sent');           W=18; R=$true  }
            @{ N='RecvCount';  H=(Get-ToolText 'Empfangen' 'Received');      W=18; R=$true  }
            @{ N='SendVolMB';  H=(Get-ToolText 'Vol. Senden (MB)' 'Vol. Send (MB)'); W=24; R=$true  }
            @{ N='RecvVolMB';  H=(Get-ToolText 'Vol. Empf. (MB)' 'Vol. Recv (MB)');  W=24; R=$true  }
        )}
        'Recipient' { @(
            @{ N='Recipient';  H=(Get-ToolText 'Empfaenger' 'Recipient');    W=78; R=$false }
            @{ N='Count';      H=(Get-ToolText 'Anzahl' 'Count');            W=22; R=$true  }
        )}
        'Sender' { @(
            @{ N='Sender';     H=(Get-ToolText 'Absender' 'Sender');         W=78; R=$false }
            @{ N='Count';      H=(Get-ToolText 'Anzahl' 'Count');            W=22; R=$true  }
        )}
        'IisIp' { @(
            @{ N='IP';         H=(Get-ToolText 'IP-Adresse' 'IP Address');   W=26; R=$false }
            @{ N='Hits';       H=(Get-ToolText 'Treffer' 'Hits');            W=15; R=$true  }
            @{ N='S2xx';       H='2xx';                W=13; R=$true  }
            @{ N='S3xx';       H='3xx';                W=13; R=$true  }
            @{ N='S4xx';       H='4xx';                W=13; R=$true  }
            @{ N='S5xx';       H='5xx';                W=13; R=$true  }
        )}
        'IisUser' { @(
            @{ N='User';       H=(Get-ToolText 'Konto' 'User');              W=26; R=$false }
            @{ N='Hits';       H=(Get-ToolText 'Treffer' 'Hits');            W=15; R=$true  }
            @{ N='S2xx';       H='2xx';                W=13; R=$true  }
            @{ N='S3xx';       H='3xx';                W=13; R=$true  }
            @{ N='S4xx';       H='4xx';                W=13; R=$true  }
            @{ N='S5xx';       H='5xx';                W=13; R=$true  }
        )}
    }

    foreach ($c in $cols) {
        $col            = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.Name       = $c.N
        $col.HeaderText = $c.H
        $col.FillWeight = $c.W
        if ($c.R) {
            $col.DefaultCellStyle.Alignment = 'MiddleRight'
            $col.HeaderCell.Style.Alignment = 'MiddleRight'
        }
        [void]$Dgv.Columns.Add($col)
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  AUTO-DISCOVERY
# ══════════════════════════════════════════════════════════════════════════════
function Find-ExchangeSmtpReceiveDirs {
    $logSubs = @(
        'TransportRoles\Logs\FrontEnd\ProtocolLog\SmtpReceive',
        'TransportRoles\Logs\Hub\ProtocolLog\SmtpReceive',
        'TransportRoles\Logs\Edge\ProtocolLog\SmtpReceive'
    )
    $found = New-Object 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($ver in @('v15', 'v14')) {
        $key = "HKLM:\SOFTWARE\Microsoft\ExchangeServer\$ver\Setup"
        if (Test-Path $key) {
            $installPath = (Get-ItemProperty $key -ErrorAction SilentlyContinue).MsiInstallPath
            if ($installPath) {
                $base = $installPath.TrimEnd('\')
                foreach ($sub in $logSubs) {
                    $dir = Join-Path $base $sub
                    if (Test-Path $dir) { [void]$found.Add($dir) }
                }
            }
        }
    }

    $bases = @(
        'Program Files\Microsoft\Exchange Server\V15',
        'Program Files\Microsoft\Exchange Server\V14',
        'Program Files (x86)\Microsoft\Exchange Server\V15',
        'Program Files (x86)\Microsoft\Exchange Server\V14',
        'Exchange Server\V15', 'Exchange Server\V14',
        'Exchange\V15',        'Exchange\V14'
    )
    foreach ($drive in ([System.IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady })) {
        foreach ($base in $bases) {
            foreach ($sub in $logSubs) {
                $dir = Join-Path (Join-Path $drive.RootDirectory.FullName $base) $sub
                if (Test-Path $dir) { [void]$found.Add($dir) }
            }
        }
    }
    return [string[]]$found
}

function Find-ExchangeMessageTrackingDirs {
    $logSub = 'TransportRoles\Logs\MessageTracking'
    $found  = New-Object 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)

    foreach ($ver in @('v15', 'v14')) {
        $key = "HKLM:\SOFTWARE\Microsoft\ExchangeServer\$ver\Setup"
        if (Test-Path $key) {
            $installPath = (Get-ItemProperty $key -ErrorAction SilentlyContinue).MsiInstallPath
            if ($installPath) {
                $dir = Join-Path $installPath.TrimEnd('\') $logSub
                if (Test-Path $dir) { [void]$found.Add($dir) }
            }
        }
    }

    $bases = @(
        'Program Files\Microsoft\Exchange Server\V15',
        'Program Files\Microsoft\Exchange Server\V14',
        'Program Files (x86)\Microsoft\Exchange Server\V15',
        'Program Files (x86)\Microsoft\Exchange Server\V14',
        'Exchange Server\V15', 'Exchange Server\V14',
        'Exchange\V15',        'Exchange\V14'
    )
    foreach ($drive in ([System.IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady })) {
        foreach ($base in $bases) {
            $dir = Join-Path (Join-Path $drive.RootDirectory.FullName $base) $logSub
            if (Test-Path $dir) { [void]$found.Add($dir) }
        }
    }
    return [string[]]$found
}

function Find-IisLogDirs {
    $found = New-Object 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)

    # Default IIS log location (inetpub\logs\LogFiles) on each fixed drive.
    # Recursion (enabled by default) descends into the per-site W3SVC* subfolders.
    foreach ($drive in ([System.IO.DriveInfo]::GetDrives() | Where-Object { $_.DriveType -eq 'Fixed' -and $_.IsReady })) {
        $dir = Join-Path $drive.RootDirectory.FullName 'inetpub\logs\LogFiles'
        if (Test-Path $dir) { [void]$found.Add($dir) }
    }
    return [string[]]$found
}

function Set-DefaultDirs {
    param($UI, [string]$Mode)
    $UI.DirList.Items.Clear()
    $dirs = switch ((Get-QueryDef -Mode $Mode).Family) {
        'Smtp'  { Find-ExchangeSmtpReceiveDirs }
        'Iis'   { Find-IisLogDirs }
        default { Find-ExchangeMessageTrackingDirs }
    }
    foreach ($d in $dirs) { [void]$UI.DirList.Items.Add($d) }
}

# Verzeichnisliste je Familie (Smtp, Track, Iis). Ergänzte Pfade bleiben beim Abfragewechsel erhalten.
$script:DirFamily   = 'Smtp'
$script:DirsByFamily = @{}
function Switch-DirFamily {
    param($UI, [string]$Mode)
    $family = (Get-QueryDef -Mode $Mode).Family
    if ($family -eq $script:DirFamily) { return }
    $script:DirsByFamily[$script:DirFamily] = @($UI.DirList.Items)
    $script:DirFamily = $family
    if ($script:DirsByFamily[$family]) {
        $UI.DirList.Items.Clear()
        foreach ($d in $script:DirsByFamily[$family]) { [void]$UI.DirList.Items.Add($d) }
    } else { Set-DefaultDirs $UI $Mode }
}

function Get-LogFiles {
    # Liefert die .log-Dateien und dazu, was sich nicht lesen ließ, mit Grund.
    param([string[]]$Directory, [bool]$Recurse)
    $files = @(); $unreadable = @()
    foreach ($dir in $Directory) {
        $problems = $null
        # Ein fehlender letzter Ordner gilt bei -Path mit -Recurse als Suchmuster und bliebe ohne Meldung.
        $where = if ($dir -match '[*?]') { @{ Path = $dir } } else { @{ LiteralPath = $dir } }
        $files += @(Get-ChildItem @where -Filter '*.log' -Recurse:$Recurse -ErrorAction SilentlyContinue -ErrorVariable problems |
                    Select-Object -ExpandProperty FullName)
        foreach ($p in $problems) {
            # Bei einem fehlenden Pfad nennt der Fehler nur den obersten Teil, deshalb der eingetragene.
            $path = if ($p.TargetObject -and $p.CategoryInfo.Category -ne 'ObjectNotFound') { "$($p.TargetObject)" } else { $dir }
            $denied = $p.CategoryInfo.Category -eq 'PermissionDenied'
            $unreadable += [PSCustomObject]@{ Path = $path; Denied = $denied; Reason = $p.Exception.Message }
        }
    }
    return [PSCustomObject]@{ Files = @($files); Unreadable = @($unreadable) }
}

function Get-NoFilesText {
    # Statuszeile, wenn keine Datei gefunden wurde: gesperrt, nicht vorhanden oder wirklich leer.
    param($Unreadable, [string]$Family)
    $denied = @($Unreadable | Where-Object { $_.Denied })
    if ($denied.Count) { return Get-ToolText "Ordner nicht lesbar: $($denied[0].Path). Als Administrator ausfuehren." "Folder not readable: $($denied[0].Path). Run as administrator." }
    if (@($Unreadable).Count) { return Get-ToolText "Ordner nicht erreichbar: $(@($Unreadable)[0].Path) - $(@($Unreadable)[0].Reason)" "Folder not accessible: $(@($Unreadable)[0].Path) - $(@($Unreadable)[0].Reason)" }
    if ($Family -eq 'Smtp') { return Get-ToolText 'Keine .log-Dateien gefunden. Ist die Protokollierung am Connector aktiviert?' 'No .log files found. Is protocol logging enabled on the connector?' }
    return Get-ToolText 'Keine .log-Dateien gefunden.' 'No .log files found.'
}

# Datumsspanne der Logdateien - fuer die dauerhaft sichtbare Zeile "Logs auf der Platte".
# Datum JE DATEI: zuerst aus dem Dateinamen (Track/Smtp vierstelliges Jahr, IIS u_ex zweistellig
# -> 2000+YY), sonst die Datei-Schreibzeit. Unabhaengig vom Zeitfilter und von der Mail-Obergrenze.
# Eigene, per Dot-Sourcing testbare Funktion. Gibt @{ Min=<datum>; Max=<datum> } oder $null zurueck.
function Get-LogDateRange {
    param([string[]]$Files)
    $min = $null; $max = $null
    foreach ($f in $Files) {
        if (-not $f) { continue }
        $name = [System.IO.Path]::GetFileName($f)
        $d = $null
        if ($name -match '(?i)u_ex(\d\d)(\d\d)(\d\d)') {
            try { $d = New-Object System.DateTime((2000 + [int]$matches[1]), [int]$matches[2], [int]$matches[3]) } catch { $d = $null }
        } elseif ($name -match '(20\d\d)(\d\d)(\d\d)') {
            try { $d = New-Object System.DateTime([int]$matches[1], [int]$matches[2], [int]$matches[3]) } catch { $d = $null }
        }
        if ($null -eq $d) {
            try { $d = (New-Object System.IO.FileInfo($f)).LastWriteTime.Date } catch { $d = $null }
        }
        if ($null -ne $d) {
            if ($null -eq $min -or $d -lt $min) { $min = $d }
            if ($null -eq $max -or $d -gt $max) { $max = $d }
        }
    }
    if ($null -eq $min) { return $null }
    return @{ Min = $min; Max = $max }
}

# Setzt die dauerhaft sichtbare Zeile mit der Datumsspanne der *.log-Dateien in den aktuell
# gewaehlten Ordnern (aktive Familie). Wird bei Start, Ordneraenderung und Abfragewechsel gerufen,
# NICHT an den Zeitfilter gekoppelt.
function Update-LogRangeLabel {
    param($UI)
    if (-not $UI.RangeLabel) { return }
    $leer = Get-ToolText 'Keine Logdateien in den gewaehlten Ordnern.' 'No log files in the selected folders.'
    try {
        $dirs = @($UI.DirList.Items)
        if ($dirs.Count -eq 0) { $UI.RangeLabel.Text = $leer; return }
        $found = Get-LogFiles -Directory $dirs -Recurse $UI.ChkSub.Checked
        $range = Get-LogDateRange $found.Files
        if ($null -eq $range) { $UI.RangeLabel.Text = $leer; return }
        $inv = [System.Globalization.CultureInfo]::InvariantCulture
        $von = $range.Min.ToString('dd.MM.yyyy', $inv); $bis = $range.Max.ToString('dd.MM.yyyy', $inv)
        $UI.RangeLabel.Text = Get-ToolText "Logs auf der Platte: $von bis $bis" "Logs on disk: $von to $bis"
    } catch { $UI.RangeLabel.Text = '' }
}

# ══════════════════════════════════════════════════════════════════════════════
#  MESSAGE SEARCH
# ══════════════════════════════════════════════════════════════════════════════
$script:MaxMails      = 5000      # so viele Mails zeigt eine Suche höchstens, die neuesten zuerst
$script:HistoryDepth  = 20        # so viele Suchen halten Back und Forward im Speicher
$script:SearchRun     = $null
$script:Searching     = $false
$script:Mails         = $null     # Ergebnis der angezeigten Suche
$script:Trace         = $null     # markierte Mail
$script:History       = New-Object 'System.Collections.Generic.List[object]'
$script:HistoryPos    = -1
$script:PeriodGuard   = $false
$script:LastPeriod    = $null

$script:Periods = @(
    @{ Name = 'Last hour';     Hours = 1 }
    @{ Name = 'Last 24 hours'; Hours = 24 }
    @{ Name = 'Last 7 days';   Hours = 168 }
    @{ Name = 'Last 30 days';  Hours = 720 }
    @{ Name = 'Custom' }
    @{ Name = 'Any time' }
)

# N = Name, H = Überschrift, W = Breite, T = Typ, F = Format, R = rechtsbündig,
# Off = anfangs ausgeblendet, S = Suchfeld für den Doppelklick
$script:HitColumns = @(
    @{ N='Time';       H=(Get-ToolText 'Zeit' 'Time');            W=158; T=[datetime]; F='yyyy-MM-dd HH:mm:ss.fff' }
    @{ N='Sender';     H=(Get-ToolText 'Absender' 'Sender');      W=180; T=[string]; S='Sender' }
    @{ N='Recipients'; H=(Get-ToolText 'Empfaenger' 'Recipients'); W=220; T=[string]; S='Recipient' }
    @{ N='Subject';    H=(Get-ToolText 'Betreff' 'Subject');      W=230; T=[string]; S='Subject' }
    @{ N='Result';     H=(Get-ToolText 'Ergebnis' 'Result');      W=210; T=[string] }
    @{ N='Duration';   H=(Get-ToolText 'Dauer (s)' 'Duration (s)'); W=88;  T=[double]; F='N3'; R=$true }
    @{ N='SizeKB';     H=(Get-ToolText 'Groesse (KB)' 'Size (KB)'); W=78;  T=[double]; F='N1'; R=$true }
    @{ N='ClientIp';   H=(Get-ToolText 'Client-IP' 'Client IP');  W=105; T=[string]; S='Ip' }
    @{ N='Servers';    H=(Get-ToolText 'Server' 'Servers');       W=130; T=[string]; Off=$true }
    @{ N='Events';     H=(Get-ToolText 'Ereignisse' 'Events');    W=60;  T=[int]; R=$true; Off=$true }
    @{ N='MessageId';  H='Message-ID';   W=330; T=[string]; S='MessageId' }
)
$script:TraceColumns = @(
    @{ N='Order';      H='#';            W=38;  T=[int]; R=$true }
    @{ N='Time';       H=(Get-ToolText 'Zeit' 'Time');            W=158; T=[datetime]; F='yyyy-MM-dd HH:mm:ss.fff' }
    @{ N='Event';      H=(Get-ToolText 'Was geschah' 'What happened'); W=245; T=[string] }
    @{ N='Server';     H=(Get-ToolText 'Erfasst von' 'Logged by'); W=90;  T=[string] }
    @{ N='Recipients'; H=(Get-ToolText 'Empfaenger' 'Recipients'); W=200; T=[string]; S='Recipient' }
    @{ N='Details';    H=(Get-ToolText 'Einzelheiten' 'Details'); W=285; T=[string] }
    @{ N='Note';       H=(Get-ToolText 'Hinweis' 'Note');         W=220; T=[string] }
    @{ N='Raw';        H=(Get-ToolText 'Rohereignis' 'Raw event'); W=150; T=[string] }
    @{ N='From';       H=(Get-ToolText 'Client-Host' 'Client host'); W=140; T=[string]; Off=$true }
    @{ N='ClientIp';   H=(Get-ToolText 'Client-IP' 'Client IP');  W=105; T=[string]; S='Ip'; Off=$true }
    @{ N='To';         H=(Get-ToolText 'Server-Host' 'Server host'); W=140; T=[string]; Off=$true }
    @{ N='ServerIp';   H=(Get-ToolText 'Server-IP' 'Server IP');  W=105; T=[string]; Off=$true }
    @{ N='Sender';     H=(Get-ToolText 'Absender' 'Sender');      W=180; T=[string]; S='Sender'; Off=$true }
    @{ N='File';       H=(Get-ToolText 'Protokolldatei' 'Log file'); W=300; T=[string]; Off=$true }
)
$script:FieldColumns = @(
    @{ N='Field'; H=(Get-ToolText 'Feld' 'Field'); W=150; T=[string] }
    @{ N='Value'; H=(Get-ToolText 'Wert' 'Value'); W=270; T=[string] }
)

function New-ResultTable {
    param($Columns, [string[]]$Hidden)
    $t = New-Object System.Data.DataTable
    $t.Locale = [System.Globalization.CultureInfo]::InvariantCulture
    foreach ($h in $Hidden) { [void]$t.Columns.Add($h, [int]) }
    foreach ($c in $Columns) { [void]$t.Columns.Add($c.N, $c.T) }
    return , $t
}

function Get-ExchangeServerEntries {
    # Alle Exchange-Server aus dem Konfigurationsbereich des AD. Nur lesend.
    $root = New-Object System.DirectoryServices.DirectoryEntry('LDAP://RootDSE')
    $base = "LDAP://CN=Microsoft Exchange,CN=Services,$($root.Properties['configurationNamingContext'].Value)"
    $find = New-Object System.DirectoryServices.DirectorySearcher((New-Object System.DirectoryServices.DirectoryEntry($base)))
    # objectCategory trennt die Server von ihren Unterobjekten Mailbox und Frontend.
    $find.Filter   = '(&(objectClass=msExchExchangeServer)(objectCategory=msExchExchangeServer))'
    $find.PageSize = 200
    [void]$find.PropertiesToLoad.AddRange([string[]]@('name', 'msExchInstallPath', 'msExchTransportMessageTrackingPath'))
    $list = $find.FindAll()
    try {
        foreach ($r in $list) {
            [PSCustomObject]@{
                Name        = "$($r.Properties['name'])"
                InstallPath = "$($r.Properties['msexchinstallpath'])"
                LogPath     = "$($r.Properties['msexchtransportmessagetrackingpath'])"
            }
        }
    } finally { $list.Dispose() }
}

function Get-TrackingShare {
    # Tracking-Ordner eines Servers: am eigenen Rechner der lokale Pfad, sonst über die Verwaltungsfreigabe.
    param($Server)
    $path = if ($Server.LogPath) { $Server.LogPath }
            elseif ($Server.InstallPath) { $Server.InstallPath.TrimEnd('\') + '\TransportRoles\Logs\MessageTracking' }
            else { return $null }
    if ($Server.Name -eq $env:COMPUTERNAME -or $path -notmatch '^([A-Za-z]):\\(.+)$') { return $path }
    return "\\$($Server.Name)\$($matches[1])`$\$($matches[2])"
}

function Add-AllServerDirs {
    param($UI)
    Set-SearchStatus $UI (Get-ToolText 'Lese die Exchange-Server aus dem Active Directory...' 'Reading the Exchange servers from Active Directory...')
    try { $servers = @(Get-ExchangeServerEntries | Sort-Object Name) }
    catch { Set-SearchStatus $UI (Get-ToolText "Active Directory nicht lesbar: $($_.Exception.GetBaseException().Message)" "Active Directory not readable: $($_.Exception.GetBaseException().Message)"); return }
    if ($servers.Count -eq 0) { Set-SearchStatus $UI (Get-ToolText 'Keine Exchange-Server im Active Directory gefunden.' 'No Exchange servers found in Active Directory.'); return }

    $missing = @($servers | Where-Object { -not (Get-TrackingShare $_) } | ForEach-Object { $_.Name })
    $known   = @($servers | Where-Object { Get-TrackingShare $_ })
    $dirs    = [string[]]@($known | ForEach-Object { Get-TrackingShare $_ })
    Set-SearchStatus $UI (Get-ToolText "Pruefe $($dirs.Count) Server..." "Checking $($dirs.Count) servers...")
    $there = [AnalyzerCore]::DirectoriesExist($dirs, 8000)
    $n = 0
    for ($i = 0; $i -lt $dirs.Count; $i++) {
        if (-not $there[$i]) { $missing += $known[$i].Name; continue }
        $n++
        if ($UI.DirList.Items -notcontains $dirs[$i]) { [void]$UI.DirList.Items.Add($dirs[$i]) }
    }
    $text = Get-ToolText "$n von $($servers.Count) Exchange-Servern verfuegbar." "$n of $($servers.Count) Exchange servers available."
    if ($missing.Count) { $text += Get-ToolText " Nicht erreichbar oder kein Zugriff: $($missing -join ', ')." " Not reachable or no access: $($missing -join ', ')." }
    Set-SearchStatus $UI $text
}

function Set-SearchStatus {
    param($UI, [string]$Text, [int]$Pct = -1)
    $UI.Status.Text = $Text
    $UI.Tip.SetToolTip($UI.Status, $Text)
    if ($Pct -ge 0) { $UI.Progress.Value = [Math]::Min(100, $Pct) }
    $UI.Status.Refresh()
}

function Select-TrackFiles {
    # Vorauswahl über das Datum im Dateinamen (UTC, Beginn der Datei). Ein Tag Vorlauf, weil eine
    # Datei über Mitternacht weiterlaufen kann; $DaysAfter für den Verlauf nach dem Zeitfenster.
    param([string[]]$Files, $FromUtc, $ToUtc, [int]$DaysAfter)
    $lo = if ($FromUtc) { $FromUtc.AddDays(-1).ToString('yyyyMMdd') } else { '' }
    $hi = if ($ToUtc) { $ToUtc.AddDays($DaysAfter).ToString('yyyyMMdd') } else { '' }
    foreach ($f in $Files) {
        if ([System.IO.Path]::GetFileName($f) -match '^\D*(20\d{6})') {
            if ($lo -and [string]::CompareOrdinal($matches[1], $lo) -lt 0) { continue }
            if ($hi -and [string]::CompareOrdinal($matches[1], $hi) -gt 0) { continue }
        }
        $f
    }
}

function Wait-SearchTask {
    # Wartet auf einen Durchgang und hält das Fenster dabei bedienbar.
    param($UI, $Task, $Run, [string]$Text, [int]$PctFrom, [int]$PctTo)
    while (-not $Task.IsCompleted) {
        $pct = $PctFrom + (Get-ReadPercent $Run.DoneBytes $Run.TotalBytes ($PctTo - $PctFrom))
        Set-SearchStatus $UI (Get-ToolText "$Text $($Run.Done) / $($Run.Total) Dateien, $([int]($Run.DoneBytes/1MB)) von $([int]($Run.TotalBytes/1MB)) MB" "$Text $($Run.Done) / $($Run.Total) files, $([int]($Run.DoneBytes/1MB)) of $([int]($Run.TotalBytes/1MB)) MB") $pct
        [System.Windows.Forms.Application]::DoEvents()
        Start-Sleep -Milliseconds 40
    }
    if ($Run.IsCancelled) { throw (New-Object System.OperationCanceledException 'Search cancelled') }
    return , $Task.GetAwaiter().GetResult()
}

function Stop-SearchRun { if ($script:SearchRun) { $script:SearchRun.Cancel() } }

function Get-SearchCriteria {
    param($UI)
    $c = @{
        Sender = $UI.TxtSender.Text.Trim(); Recipient = $UI.TxtRecipient.Text.Trim(); Subject = $UI.TxtSubject.Text.Trim()
        MessageId = $UI.TxtMessageId.Text.Trim(); Ip = $UI.TxtIp.Text.Trim()
        Period = "$($UI.Period.SelectedItem)"; From = $UI.DtpFrom.Value; To = $UI.DtpTo.Value
    }
    return $c
}

function Set-SearchCriteria {
    param($UI, $Criteria)
    $script:PeriodGuard = $true
    try {
        $UI.TxtSender.Text = $Criteria.Sender; $UI.TxtRecipient.Text = $Criteria.Recipient; $UI.TxtSubject.Text = $Criteria.Subject
        $UI.TxtMessageId.Text = $Criteria.MessageId; $UI.TxtIp.Text = $Criteria.Ip
        $UI.DtpFrom.Value = $Criteria.From; $UI.DtpTo.Value = $Criteria.To
        $UI.Period.SelectedItem = $Criteria.Period
    } finally { $script:PeriodGuard = $false }
    Update-PeriodState $UI
}

function Update-PeriodState {
    # Zeigt zu einer Vorgabe die Grenzen an, die sie gerade bedeutet.
    param($UI)
    $p = $script:Periods[[Math]::Max(0, $UI.Period.SelectedIndex)]
    $UI.DtpFrom.Enabled = $UI.DtpTo.Enabled = $p.Name -ne 'Any time'
    if ($p.Hours) {
        $script:PeriodGuard = $true
        try { $UI.DtpTo.Value = Get-Date; $UI.DtpFrom.Value = (Get-Date).AddHours(-$p.Hours) } finally { $script:PeriodGuard = $false }
    }
}

function Get-SearchWindow {
    # Zeitfenster in UTC. Eine Vorgabe reicht bis jetzt und bleibt nach oben offen.
    param($Criteria)
    $p = $script:Periods | Where-Object { $_.Name -eq $Criteria.Period } | Select-Object -First 1
    if ($p.Name -eq 'Any time') { return @{ From = $null; To = $null } }
    if ($p.Hours) { return @{ From = (Get-Date).ToUniversalTime().AddHours(-$p.Hours); To = $null } }
    # Die Eingabe hat Minuten; die letzte Minute zählt ganz mit.
    $from = $Criteria.From; $to = $Criteria.To
    @{ From = $from.Date.AddHours($from.Hour).AddMinutes($from.Minute).ToUniversalTime()
       To   = $to.Date.AddHours($to.Hour).AddMinutes($to.Minute + 1).AddMilliseconds(-1).ToUniversalTime() }
}

function Set-SearchBusy {
    param($UI, [bool]$Busy)
    $script:Searching = $Busy
    $UI.BtnSearch.Text = if ($Busy) { Get-ToolText 'Abbrechen' 'Cancel' } else { Get-ToolText 'Suchen' 'Search' }
    foreach ($c in $UI.DirList, $UI.BtnAdd, $UI.BtnRemove, $UI.BtnServers, $UI.BtnClear) { $c.Enabled = -not $Busy }
    $UI.BtnExport.Enabled  = -not $Busy -and $script:Mails -and $script:Mails.Count -gt 0
    $UI.BtnBack.Enabled    = -not $Busy -and $script:HistoryPos -gt 0
    $UI.BtnForward.Enabled = -not $Busy -and $script:HistoryPos -lt $script:History.Count - 1
}

function Start-MailSearch {
    param($UI)
    if ($script:Searching) { return }
    if ($UI.DirList.Items.Count -eq 0) { Set-SearchStatus $UI (Get-ToolText 'Zuerst mindestens einen Protokollordner hinzufuegen.' 'Add at least one log folder first.') 0; return }
    $crit   = Get-SearchCriteria $UI
    $window = Get-SearchWindow $crit
    if ($window.From -and $window.To -and $window.From -gt $window.To) { Set-SearchStatus $UI (Get-ToolText '"Von" liegt nach "Bis".' '"From" is later than "To".') 0; return }

    Save-SearchPosition $UI
    Set-SearchBusy $UI $true
    $text = ''; $pct = 0
    try {
        Set-SearchStatus $UI (Get-ToolText 'Sammle Protokolldateien...' 'Collecting log files...') 0
        [System.Windows.Forms.Application]::DoEvents()
        $dirs  = [string[]]@($UI.DirList.Items)
        $there = [AnalyzerCore]::DirectoriesExist($dirs, 8000)
        $away  = @(for ($i = 0; $i -lt $dirs.Count; $i++) { if (-not $there[$i]) { $dirs[$i] } })
        $found = Get-LogFiles -Directory @($dirs | Where-Object { $away -notcontains $_ }) -Recurse $true
        $away += @($found.Unreadable | ForEach-Object { $_.Path })
        # HashSet statt Select-Object -Unique: Mehrere Server bringen schnell zehntausend Stundendateien.
        $set   = New-Object 'System.Collections.Generic.HashSet[string]' -ArgumentList ([System.StringComparer]::OrdinalIgnoreCase)
        $all   = [string[]]@(foreach ($f in $found.Files) { if ($set.Add($f)) { $f } })
        if ($all.Count -eq 0) {
            $text = if ($away.Count) { Get-ToolText "Ordner nicht lesbar: $($away -join ', '). Pfad pruefen oder als Administrator ausfuehren." "Folder not readable: $($away -join ', '). Check the path, or run as administrator." } else { Get-ToolText 'Keine .log-Dateien gefunden.' 'No .log files found.' }
            return
        }

        $q = New-Object MailQuery
        foreach ($n in 'Sender', 'Recipient', 'Subject', 'MessageId', 'Ip') { $q.$n = $crit[$n] }
        $iso = 'yyyy-MM-ddTHH:mm:ss.fff'; $inv = [System.Globalization.CultureInfo]::InvariantCulture
        if ($window.From) { $q.FromUtc = $window.From.ToString($iso, $inv) }
        if ($window.To)   { $q.ToUtc   = $window.To.ToString($iso, $inv) }
        $cpu = [Environment]::ProcessorCount

        # 1. Durchgang: Welche Mails passen?
        $files = [string[]]@(Select-TrackFiles $all $window.From $window.To 1)
        $run   = New-Object ParseRun (, $files)
        $script:SearchRun = $run
        $hits  = Wait-SearchTask $UI ([AnalyzerCore]::FindMailsAsync($files, $q, $script:MaxMails, $cpu, $run)) $run (Get-ToolText 'Suche:' 'Searching:') 0 50
        $failed = @($run.FailedFiles)

        # 2. Durchgang: alle Einträge dieser Mails, auch die außerhalb des Zeitfensters
        $mails = New-Object 'System.Collections.Generic.List[MailTrace]'
        if ($hits.Ids.Count -gt 0) {
            if (-not $crit.MessageId) { $files = [string[]]@(Select-TrackFiles $all $window.From $window.To 3) } else { $files = $all }
            $run = New-Object ParseRun (, $files)
            $script:SearchRun = $run
            $mails = Wait-SearchTask $UI ([AnalyzerCore]::CollectMailsAsync($files, $hits, $cpu, $run)) $run (Get-ToolText "Lese den Weg von $($hits.Ids.Count) Mails:" "Reading the path of $($hits.Ids.Count) mails:") 50 95
            $failed = @(@($failed) + @($run.FailedFiles) | Select-Object -Unique)
        }

        $entries = 0; foreach ($m in $mails) { $entries += $m.Events.Count }
        $text = if ($hits.Found -gt $mails.Count) { Get-ToolText "Zeige die neuesten $($mails.Count) von $($hits.Found) Mails - Suche einschraenken, um den Rest zu sehen." "Showing the newest $($mails.Count) of $($hits.Found) mails - narrow the search to see the rest." }
                elseif ($mails.Count -eq 0) { Get-ToolText 'Keine Mail passt.' 'No mail matches.' }
                elseif ($mails.Count -eq 1) { Get-ToolText "1 Mail, $entries Protokolleintraege." "1 mail, $entries log entries." }
                else { Get-ToolText "$($mails.Count) Mails, $entries Protokolleintraege." "$($mails.Count) mails, $entries log entries." }
        $text += Get-ToolText " $($files.Count) von $($all.Count) Dateien gelesen." " $($files.Count) of $($all.Count) files read."
        if ($mails.Count -eq 0) {
            $first = $all | ForEach-Object { if ([System.IO.Path]::GetFileName($_) -match '^\D*(20\d\d)(\d\d)(\d\d)') { "$($matches[1])-$($matches[2])-$($matches[3])" } } |
                     Sort-Object | Select-Object -First 1
            if ($first) { $text += Get-ToolText " Die Protokolle beginnen am $first." " The logs start on $first." }
        }
        if ($failed.Count) { $text += Get-ToolText " Unvollstaendig: $($failed.Count) Datei(en) nicht lesbar ($([System.IO.Path]::GetFileName($failed[0]))$(if ($failed.Count -gt 1) { ', ...' }))." " Incomplete: $($failed.Count) file(s) not readable ($([System.IO.Path]::GetFileName($failed[0]))$(if ($failed.Count -gt 1) { ', ...' }))." }
        if ($away.Count)   { $text += Get-ToolText " Unvollstaendig, Ordner nicht lesbar: $($away -join ', ')." " Incomplete, folder not readable: $($away -join ', ')." }

        if ($script:HistoryPos -lt $script:History.Count - 1) {
            $script:History.RemoveRange($script:HistoryPos + 1, $script:History.Count - $script:HistoryPos - 1)
        }
        $script:History.Add(@{ Criteria = $crit; Mails = $mails; Status = $text; Selected = '' })
        if ($script:History.Count -gt $script:HistoryDepth) { $script:History.RemoveAt(0) }
        $script:HistoryPos = $script:History.Count - 1
        Show-SearchResult $UI $mails ''
        $pct = 100
    } catch [System.OperationCanceledException] { $text = Get-ToolText 'Suche abgebrochen.' 'Search cancelled.' }
    catch { $text = Get-ToolText "Suche fehlgeschlagen: $($_.Exception.GetBaseException().Message)" "Search failed: $($_.Exception.GetBaseException().Message)" }
    finally {
        $script:SearchRun = $null
        if (-not $UI.Status.IsDisposed) { Set-SearchBusy $UI $false; Set-SearchStatus $UI $text $pct }
    }
}

function Save-SearchPosition {
    param($UI)
    if ($script:HistoryPos -ge 0 -and $script:Trace) { $script:History[$script:HistoryPos].Selected = $script:Trace.MessageId }
}

function Move-SearchHistory {
    param($UI, [int]$Step)
    $to = $script:HistoryPos + $Step
    if ($script:Searching -or $to -lt 0 -or $to -ge $script:History.Count) { return }
    Save-SearchPosition $UI
    $script:HistoryPos = $to
    $h = $script:History[$to]
    Set-SearchCriteria $UI $h.Criteria
    Show-SearchResult $UI $h.Mails $h.Selected
    Set-SearchBusy $UI $false
    Set-SearchStatus $UI $h.Status 100
}

function Show-SearchResult {
    param($UI, $Mails, [string]$Selected)
    $script:Mails = $Mails
    $t = New-ResultTable $script:HitColumns @('_i', '_level')
    $t.BeginLoadData()
    for ($i = 0; $i -lt $Mails.Count; $i++) { [void]$t.Rows.Add([AnalyzerCore]::HitRow($Mails[$i], $i)) }
    $t.EndLoadData()
    $UI.Hits.DataSource = $t.DefaultView
    if ($Selected) {
        foreach ($r in $UI.Hits.Rows) {
            if ($r.Cells['MessageId'].Value -ceq $Selected) { $UI.Hits.CurrentCell = $r.Cells['Time']; break }
        }
    }
    Show-MailTrace $UI
}

function Get-BoundRow { param($Grid) if ($Grid.CurrentRow) { $Grid.CurrentRow.DataBoundItem } }

function Show-MailTrace {
    param($UI)
    $row  = Get-BoundRow $UI.Hits
    $mail = if ($row) { $script:Mails[[int]$row['_i']] } else { $null }
    if ($mail -and $UI.Trace.DataSource -and [object]::ReferenceEquals($mail, $script:Trace)) { return }
    $script:Trace = $mail
    $t = New-ResultTable $script:TraceColumns @()
    if ($mail) { foreach ($e in $mail.Events) { [void]$t.Rows.Add([AnalyzerCore]::EventRow($e, $mail.Events)) } }
    $UI.Trace.DataSource = $t.DefaultView
    $UI.TraceTitle.Text = if ($mail) { Get-ToolText "Weg der markierten Mail: $($mail.Events.Count) Eintraege, $($mail.Result)" "Path of the selected mail: $($mail.Events.Count) entries, $($mail.Result)" } else { Get-ToolText 'Weg der markierten Mail' 'Path of the selected mail' }
    Show-EntryFields $UI
}

function Show-EntryFields {
    param($UI)
    if (-not $UI.ChkFields.Checked) { return }
    $t   = New-ResultTable $script:FieldColumns @()
    $row = Get-BoundRow $UI.Trace
    if ($row -and $script:Trace) {
        $e = $script:Trace.Events[[int]$row['Order'] - 1]
        for ($i = 0; $i -lt $e.Layout.Names.Count; $i++) { [void]$t.Rows.Add($e.Layout.Names[$i], $e.Values[$i]) }
        [void]$t.Rows.Add((Get-ToolText '(Protokolldatei)' '(log file)'), (Get-ToolText "$($e.File), Zeile $($e.Line)" "$($e.File), line $($e.Line)"))
    }
    $UI.Fields.DataSource = $t.DefaultView
}

# ── Zellen: suchen, kopieren, ausgeben ───────────────────────────────────────────
function Get-CellText {
    param($Cell)
    if ($null -eq $Cell -or $null -eq $Cell.Value -or $Cell.Value -is [DBNull]) { return '' }
    if ($Cell.Value -is [datetime]) { return $Cell.Value.ToString('yyyy-MM-dd HH:mm:ss.fff', [System.Globalization.CultureInfo]::InvariantCulture) }
    return [string]::Format([System.Globalization.CultureInfo]::InvariantCulture, '{0}', $Cell.Value)
}

function Get-FollowTargets {
    # Wonach sich von dieser Zelle aus suchen lässt: Feld und ein oder mehrere Werte.
    param($Grid, $Cell)
    if ($null -eq $Cell -or $Cell.RowIndex -lt 0) { return $null }
    $field = $Grid.Columns[$Cell.ColumnIndex].Tag.S
    $text  = Get-CellText $Cell
    if (-not $field -or -not $text) { return $null }
    $values = @($text)
    if ($field -eq 'Recipient') {
        $row = $Grid.Rows[$Cell.RowIndex].DataBoundItem
        $values = if ($row.DataView.Table.Columns.Contains('_i')) { @($script:Mails[[int]$row['_i']].Addresses) }
                  else { @($text -split ';\s*' | Where-Object { $_ }) }
    }
    return @{ Field = $field; Values = $values }
}

function Start-FollowSearch {
    # Folgesuche: nur dieses eine Merkmal. Eine Message-ID gilt ohne Zeitfenster, alles andere
    # im zuletzt gewählten Zeitraum.
    param($UI, [string]$Field, [string]$Value)
    if ($script:Searching) { return }
    $c = Get-SearchCriteria $UI
    if ($c.Period -ne 'Any time') { $script:LastPeriod = @{ Period = $c.Period; From = $c.From; To = $c.To } }
    foreach ($n in 'Sender', 'Recipient', 'Subject', 'MessageId', 'Ip') { $c[$n] = '' }
    $c[$Field] = $Value
    if ($Field -eq 'MessageId') { $c.Period = 'Any time' }
    elseif ($c.Period -eq 'Any time' -and $script:LastPeriod) { foreach ($n in 'Period', 'From', 'To') { $c[$n] = $script:LastPeriod[$n] } }
    Set-SearchCriteria $UI $c
    Start-MailSearch $UI
}

function Invoke-CellFollow {
    param($UI, $Grid, $Cell)
    $t = Get-FollowTargets $Grid $Cell
    if (-not $t) { return }
    if ($t.Values.Count -eq 1) { Start-FollowSearch $UI $t.Field $t.Values[0]; return }
    # Mehrere Empfänger: auswählen lassen
    Add-FollowItems $UI.PickMenu.Items $t $true
    $UI.PickMenu.Show([System.Windows.Forms.Cursor]::Position)
}

function Add-FollowItems {
    param($Items, $Targets, [bool]$Clear)
    if ($Clear) { $Items.Clear() }
    $what = if ($script:ToolLanguage -eq 'en') { @{ Sender = 'sender'; Recipient = 'recipient'; Subject = 'subject'; MessageId = 'Message-ID'; Ip = 'client IP' }[$Targets.Field] }
            else { @{ Sender = 'Absender'; Recipient = 'Empfaenger'; Subject = 'Betreff'; MessageId = 'Message-ID'; Ip = 'Client-IP' }[$Targets.Field] }
    foreach ($v in @($Targets.Values | Select-Object -First 25)) {
        $short = if ($v.Length -gt 70) { $v.Substring(0, 67) + '...' } else { $v }
        $it = New-Object System.Windows.Forms.ToolStripMenuItem((Get-ToolText "Suche nach $what $($short.Replace('&', '&&'))" "Search for $what $($short.Replace('&', '&&'))"))
        $it.Tag = @{ Field = $Targets.Field; Value = $v }
        $it.Add_Click({ param($s) Start-FollowSearch $su $s.Tag.Field $s.Tag.Value })
        [void]$Items.Add($it)
    }
}

function Copy-Text {
    param($UI, [string]$Text)
    if (-not $Text) { return }
    try {
        # Mit Wiederholung: Die Zwischenablage ist oft kurz von einem anderen Programm belegt.
        [System.Windows.Forms.Clipboard]::SetDataObject($Text, $true, 5, 80)
        $first = ($Text -split "`r?`n")[0].Replace("`t", ' | ')
        Set-SearchStatus $UI (Get-ToolText "Kopiert: $(if ($first.Length -gt 120) { $first.Substring(0, 117) + '...' } else { $first })" "Copied: $(if ($first.Length -gt 120) { $first.Substring(0, 117) + '...' } else { $first })")
    } catch { Set-SearchStatus $UI (Get-ToolText 'Kopieren fehlgeschlagen: die Zwischenablage ist von einem anderen Programm belegt.' 'Copy failed: the clipboard is in use by another program.') }
}

function Get-VisibleColumns { param($Grid) @($Grid.Columns | Where-Object { $_.Visible } | Sort-Object DisplayIndex) }

function Get-RowText {
    param($Grid, $Row)
    $cells = foreach ($c in (Get-VisibleColumns $Grid)) { (Get-CellText $Row.Cells[$c.Index]) -replace '[\t\r\n]+', ' ' }
    return (@($cells) -join "`t")
}

function Export-GridCsv {
    # Schreibt die Tabelle, wie sie dasteht: sichtbare Spalten, angezeigte Reihenfolge.
    param($Grid, [string]$Path)
    $cols  = Get-VisibleColumns $Grid
    $lines = New-Object 'System.Collections.Generic.List[string]'
    $lines.Add((@($cols | ForEach-Object { '"' + $_.HeaderText + '"' }) -join ','))
    foreach ($r in $Grid.Rows) {
        $lines.Add((@(foreach ($c in $cols) { '"' + (Get-CellText $r.Cells[$c.Index]).Replace('"', '""') + '"' }) -join ','))
    }
    [System.IO.File]::WriteAllLines($Path, $lines, (New-Object System.Text.UTF8Encoding $true))
}

function Show-ExportDialog {
    param($UI, $Grid, [string]$Name)
    $sfd = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Filter   = Get-ToolText 'CSV-Dateien (*.csv)|*.csv|Alle Dateien (*.*)|*.*' 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
    $sfd.FileName = "$Name$(Get-Date -Format 'yyyyMMdd-HHmm').csv"
    if ($sfd.ShowDialog($form) -ne 'OK') { return }
    try { Export-GridCsv $Grid $sfd.FileName; Set-SearchStatus $UI (Get-ToolText "$($Grid.Rows.Count) Zeilen exportiert nach $($sfd.FileName)" "Exported $($Grid.Rows.Count) rows to $($sfd.FileName)") }
    catch { Set-SearchStatus $UI (Get-ToolText "Export fehlgeschlagen: $($_.Exception.GetBaseException().Message)" "Export failed: $($_.Exception.GetBaseException().Message)") }
}

# ══════════════════════════════════════════════════════════════════════════════
#  UI
# ══════════════════════════════════════════════════════════════════════════════
function New-MainForm {
    $fnt     = New-Object System.Drawing.Font('Segoe UI', 9)
    $fntB    = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $fntSm   = New-Object System.Drawing.Font('Segoe UI', 8)
    $blue    = [System.Drawing.Color]::FromArgb(0, 120, 212)
    $hdrBg   = [System.Drawing.Color]::FromArgb(228, 234, 246)
    $altBg   = [System.Drawing.Color]::FromArgb(245, 247, 252)
    $sepClr  = [System.Drawing.Color]::FromArgb(200, 205, 215)
    $grayClr = [System.Drawing.Color]::FromArgb(130, 130, 130)

    # ── Main window ───────────────────────────────────────────────────────────
    $form = New-Object System.Windows.Forms.Form
    $form.Text          = (Get-ToolText 'Exchange-Log-Analyse' 'Exchange Log Analyzer') + "  -  $script:BlogUrl"
    # Breit genug für die Spalten der Nachrichtensuche, aber nie größer als der Bildschirm.
    $area = [System.Windows.Forms.Screen]::PrimaryScreen.WorkingArea
    $form.Size          = New-Object System.Drawing.Size([Math]::Min(1480, $area.Width), [Math]::Min(860, $area.Height))
    $form.MinimumSize   = New-Object System.Drawing.Size(1080, 620)
    $form.StartPosition = 'CenterScreen'
    $form.Font          = $fnt

    # ── Panel: Log directories ────────────────────────────────────────────────
    $pDir        = New-Object System.Windows.Forms.Panel
    $pDir.Dock   = 'Top'
    $pDir.Height = 158

    $lblDir          = New-Object System.Windows.Forms.Label
    $lblDir.Text     = Get-ToolText 'Protokollordner:' 'Log Directories:'
    $lblDir.Location = New-Object System.Drawing.Point(12, 8)
    $lblDir.AutoSize = $true
    $lblDir.Font     = $fntB

    $lstDir               = New-Object System.Windows.Forms.ListBox
    $lstDir.Location      = New-Object System.Drawing.Point(12, 28)
    $lstDir.Size          = New-Object System.Drawing.Size(916, 88)
    $lstDir.Anchor        = 'Top,Left,Right'
    $lstDir.SelectionMode = 'MultiExtended'

    $btnAdd          = New-Object System.Windows.Forms.Button
    $btnAdd.Text     = Get-ToolText '+ Ordner hinzufuegen' '+ Add Directory'
    $btnAdd.Location = New-Object System.Drawing.Point(12, 122)
    $btnAdd.Size     = New-Object System.Drawing.Size(115, 28)

    $btnRem          = New-Object System.Windows.Forms.Button
    $btnRem.Text     = Get-ToolText "$([char]0x2212) Entfernen" "$([char]0x2212) Remove"
    $btnRem.Location = New-Object System.Drawing.Point(134, 122)
    $btnRem.Size     = New-Object System.Drawing.Size(88, 28)

    # Dauerhaft sichtbare Zeile: Datumsspanne der vorhandenen Logdateien (Dateien-Verfuegbarkeit).
    $lblRange          = New-Object System.Windows.Forms.Label
    $lblRange.Location = New-Object System.Drawing.Point(238, 128)
    $lblRange.AutoSize = $true
    $lblRange.Anchor   = 'Top,Left'
    $lblRange.ForeColor = $grayClr
    $lblRange.Text     = ''

    $pDir.Controls.AddRange(@($lblDir, $lstDir, $btnAdd, $btnRem, $lblRange))
    $pDir.Add_SizeChanged({ $lstDir.Width = $pDir.ClientSize.Width - 24 }.GetNewClosure())

    # ── Panel: Query + filters ────────────────────────────────────────────────
    $pFilter        = New-Object System.Windows.Forms.Panel
    $pFilter.Dock   = 'Top'
    $pFilter.Height = 130

    $sepTop           = New-Object System.Windows.Forms.Label
    $sepTop.Dock      = 'Top'
    $sepTop.Height    = 1
    $sepTop.BackColor = $sepClr

    # Row 1 — query type (y=7)
    $lblQ          = New-Object System.Windows.Forms.Label
    $lblQ.Text     = Get-ToolText 'Abfrage:' 'Query:'
    $lblQ.Location = New-Object System.Drawing.Point(12, 9)
    $lblQ.AutoSize = $true
    $lblQ.Font     = $fntB

    $cmbQuery               = New-Object System.Windows.Forms.ComboBox
    $cmbQuery.Location      = New-Object System.Drawing.Point(68, 6)
    $cmbQuery.Size          = New-Object System.Drawing.Size(220, 23)
    $cmbQuery.DropDownStyle = 'DropDownList'
    $cmbQuery.MaxDropDownItems = $script:Queries.Count
    # Anzeige-Namen zweisprachig; die Zuordnung laeuft ueber den Index, nicht ueber den Text.
    [void]$cmbQuery.Items.AddRange([string[]]@($script:Queries | ForEach-Object { Get-ToolText $_.De $_.Name }))
    $cmbQuery.SelectedIndex = 0

    # Row 2 — options (y=32)
    $chkSub          = New-Object System.Windows.Forms.CheckBox
    $chkSub.Text     = Get-ToolText 'Unterordner einbeziehen' 'Include Subdirectories'
    $chkSub.Location = New-Object System.Drawing.Point(68, 32)
    $chkSub.AutoSize = $true
    $chkSub.Checked  = $true

    $chkDns          = New-Object System.Windows.Forms.CheckBox
    $chkDns.Text     = Get-ToolText 'Reverse-DNS' 'Reverse DNS'
    $chkDns.Location = New-Object System.Drawing.Point(216, 32)
    $chkDns.AutoSize = $true
    $chkDns.Checked  = $true

    # Separator (y=57)
    $sepInner           = New-Object System.Windows.Forms.Label
    $sepInner.Location  = New-Object System.Drawing.Point(12, 57)
    $sepInner.Size      = New-Object System.Drawing.Size(916, 1)
    $sepInner.Anchor    = 'Top,Left,Right'
    $sepInner.BackColor = $sepClr

    # Row 3 — connector filter (y=65)
    $chkConn          = New-Object System.Windows.Forms.CheckBox
    $chkConn.Text     = Get-ToolText 'Connector-Filter:' 'Connector Filter:'
    $chkConn.Location = New-Object System.Drawing.Point(12, 65)
    $chkConn.AutoSize = $true

    $txtConn          = New-Object System.Windows.Forms.TextBox
    $txtConn.Text     = 'Relay'
    $txtConn.Location = New-Object System.Drawing.Point(132, 64)
    $txtConn.Size     = New-Object System.Drawing.Size(170, 23)
    $txtConn.Enabled  = $false

    $lblConnHint           = New-Object System.Windows.Forms.Label
    $lblConnHint.Text      = Get-ToolText '(Teilzeichenfolge, Gross-/Kleinschreibung egal)' '(substring, case-insensitive)'
    $lblConnHint.Location  = New-Object System.Drawing.Point(310, 68)
    $lblConnHint.AutoSize  = $true
    $lblConnHint.ForeColor = $grayClr
    $lblConnHint.Font      = $fntSm

    # Row 4 — date filter (y=96)
    $chkDate          = New-Object System.Windows.Forms.CheckBox
    $chkDate.Text     = Get-ToolText 'Datumsfilter:' 'Date Filter:'
    $chkDate.Location = New-Object System.Drawing.Point(12, 98)
    $chkDate.AutoSize = $true

    $lblVon           = New-Object System.Windows.Forms.Label
    $lblVon.Text      = Get-ToolText 'Von' 'From'
    $lblVon.Location  = New-Object System.Drawing.Point(104, 101)
    $lblVon.AutoSize  = $true
    $lblVon.ForeColor = $grayClr

    $dtpFrom          = New-Object System.Windows.Forms.DateTimePicker
    $dtpFrom.Location = New-Object System.Drawing.Point(144, 97)
    $dtpFrom.Size     = New-Object System.Drawing.Size(125, 23)
    $dtpFrom.Format   = 'Short'
    $dtpFrom.Value    = (Get-Date).AddDays(-30)
    $dtpFrom.Enabled  = $false

    $lblBis           = New-Object System.Windows.Forms.Label
    $lblBis.Text      = Get-ToolText 'Bis' 'To'
    $lblBis.Location  = New-Object System.Drawing.Point(277, 101)
    $lblBis.AutoSize  = $true
    $lblBis.ForeColor = $grayClr

    $dtpTo            = New-Object System.Windows.Forms.DateTimePicker
    $dtpTo.Location   = New-Object System.Drawing.Point(296, 97)
    $dtpTo.Size       = New-Object System.Drawing.Size(125, 23)
    $dtpTo.Format     = 'Short'
    $dtpTo.Value      = Get-Date
    $dtpTo.Enabled    = $false

    $pFilter.Controls.AddRange(@(
        $sepTop, $lblQ, $cmbQuery,
        $chkSub, $chkDns, $sepInner,
        $chkConn, $txtConn, $lblConnHint,
        $chkDate, $lblVon, $dtpFrom, $lblBis, $dtpTo
    ))
    $pFilter.Add_SizeChanged({ $sepInner.Width = $pFilter.ClientSize.Width - 24 }.GetNewClosure())

    # ── Panel: Actions + progress ─────────────────────────────────────────────
    $pAct        = New-Object System.Windows.Forms.Panel
    $pAct.Dock   = 'Top'
    $pAct.Height = 62

    $sepAct           = New-Object System.Windows.Forms.Label
    $sepAct.Dock      = 'Top'
    $sepAct.Height    = 1
    $sepAct.BackColor = $sepClr

    $btnStart                           = New-Object System.Windows.Forms.Button
    $btnStart.Text                      = Get-ToolText "$([char]0x25B6)  Start" "$([char]0x25B6)  Start"
    $btnStart.Location                  = New-Object System.Drawing.Point(12, 12)
    $btnStart.Size                      = New-Object System.Drawing.Size(90, 32)
    $btnStart.BackColor                 = $blue
    $btnStart.ForeColor                 = [System.Drawing.Color]::White
    $btnStart.FlatStyle                 = 'Flat'
    $btnStart.Font                      = $fntB
    $btnStart.FlatAppearance.BorderSize = 0

    $btnExp          = New-Object System.Windows.Forms.Button
    $btnExp.Text     = Get-ToolText 'CSV-Export' 'CSV Export'
    $btnExp.Location = New-Object System.Drawing.Point(108, 12)
    $btnExp.Size     = New-Object System.Drawing.Size(88, 32)
    $btnExp.Enabled  = $false

    $lblSt          = New-Object System.Windows.Forms.Label
    $lblSt.Text     = Get-ToolText 'Bereit.' 'Ready.'
    $lblSt.Location = New-Object System.Drawing.Point(206, 20)
    $lblSt.AutoSize = $true

    $pb          = New-Object System.Windows.Forms.ProgressBar
    $pb.Location = New-Object System.Drawing.Point(12, 47)
    $pb.Size     = New-Object System.Drawing.Size(916, 11)
    $pb.Anchor   = 'Top,Left,Right'
    $pb.Style    = 'Continuous'

    $pAct.Controls.AddRange(@($sepAct, $btnStart, $btnExp, $lblSt, $pb))
    $pAct.Add_SizeChanged({ $pb.Width = $pAct.ClientSize.Width - 24 }.GetNewClosure())

    # ── Panel: Results grid ───────────────────────────────────────────────────
    $pGrid         = New-Object System.Windows.Forms.Panel
    $pGrid.Dock    = 'Fill'
    $pGrid.Padding = New-Object System.Windows.Forms.Padding(12, 4, 12, 12)

    $sepGrid           = New-Object System.Windows.Forms.Label
    $sepGrid.Dock      = 'Top'
    $sepGrid.Height    = 1
    $sepGrid.BackColor = $sepClr

    $lblR         = New-Object System.Windows.Forms.Label
    $lblR.Text    = Get-ToolText 'Ergebnisse:' 'Results:'
    $lblR.Dock    = 'Top'
    $lblR.Height  = 22
    $lblR.Font    = $fntB
    $lblR.Padding = New-Object System.Windows.Forms.Padding(0, 4, 0, 0)

    $dgv                                         = New-Object System.Windows.Forms.DataGridView
    $dgv.Dock                                    = 'Fill'
    $dgv.AllowUserToAddRows                      = $false
    $dgv.AllowUserToDeleteRows                   = $false
    $dgv.ReadOnly                                = $true
    $dgv.SelectionMode                           = 'FullRowSelect'
    $dgv.RowHeadersVisible                       = $false
    $dgv.AutoSizeColumnsMode                     = 'Fill'
    $dgv.ClipboardCopyMode                       = 'EnableWithoutHeaderText'
    $dgv.BorderStyle                             = 'FixedSingle'
    $dgv.GridColor                               = [System.Drawing.Color]::FromArgb(210, 215, 225)
    $dgv.EnableHeadersVisualStyles               = $false
    $dgv.ColumnHeadersDefaultCellStyle.BackColor = $hdrBg
    $dgv.ColumnHeadersDefaultCellStyle.ForeColor = [System.Drawing.Color]::FromArgb(30, 30, 30)
    $dgv.ColumnHeadersDefaultCellStyle.Font      = $fntB
    $dgv.RowTemplate.Height                      = 22
    $dgv.DefaultCellStyle.ForeColor              = [System.Drawing.Color]::Black
    $dgv.DefaultCellStyle.BackColor              = [System.Drawing.Color]::White
    $dgv.DefaultCellStyle.SelectionForeColor     = [System.Drawing.Color]::White
    $dgv.DefaultCellStyle.SelectionBackColor     = $blue
    $dgv.AlternatingRowsDefaultCellStyle.BackColor = $altBg
    $dgv.AlternatingRowsDefaultCellStyle.ForeColor = [System.Drawing.Color]::Black

    $pGrid.Controls.AddRange(@($dgv, $lblR, $sepGrid))

    $tabs         = New-Object System.Windows.Forms.TabControl
    $tabs.Dock    = 'Fill'
    $tabs.Padding = New-Object System.Drawing.Point(14, 5)
    $pageStat     = New-Object System.Windows.Forms.TabPage (Get-ToolText 'Statistik' 'Statistics')
    $pageSearch   = New-Object System.Windows.Forms.TabPage (Get-ToolText 'Nachrichtensuche' 'Message search')
    $pageStat.Controls.AddRange(@($pGrid, $pAct, $pFilter, $pDir))
    $tabs.TabPages.AddRange([System.Windows.Forms.TabPage[]]@($pageStat, $pageSearch))
    $form.Controls.Add($tabs)

    return [PSCustomObject]@{
        Form      = $form;     Tabs = $tabs; SearchPage = $pageSearch
        DirList   = $lstDir;   BtnAdd = $btnAdd; BtnRemove = $btnRem
        QueryBox  = $cmbQuery
        ChkSub    = $chkSub;   ChkDns = $chkDns
        ChkConn   = $chkConn;  TxtConn = $txtConn
        ChkDate   = $chkDate;  DtpFrom = $dtpFrom; DtpTo = $dtpTo
        BtnStart  = $btnStart; BtnExport = $btnExp
        Status    = $lblSt;    Progress = $pb; Grid = $dgv
        RangeLabel = $lblRange
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  UI: MESSAGE SEARCH TAB
# ══════════════════════════════════════════════════════════════════════════════
function New-SearchGrid {
    param($Columns)
    $g = New-Object System.Windows.Forms.DataGridView
    $g.Dock = 'Fill'; $g.ReadOnly = $true; $g.MultiSelect = $false
    $g.AllowUserToAddRows = $false; $g.AllowUserToDeleteRows = $false; $g.AllowUserToResizeRows = $false
    $g.AllowUserToOrderColumns = $true
    $g.AutoGenerateColumns = $false
    $g.SelectionMode = 'FullRowSelect'; $g.RowHeadersVisible = $false
    $g.BorderStyle = 'FixedSingle'; $g.BackgroundColor = [System.Drawing.Color]::White
    $g.GridColor = [System.Drawing.Color]::FromArgb(210, 215, 225)
    $g.EnableHeadersVisualStyles = $false
    $g.ColumnHeadersHeightSizeMode = 'DisableResizing'; $g.ColumnHeadersHeight = 25
    $head = $g.ColumnHeadersDefaultCellStyle
    $head.BackColor = $head.SelectionBackColor = [System.Drawing.Color]::FromArgb(228, 234, 246)
    $head.ForeColor = $head.SelectionForeColor = [System.Drawing.Color]::FromArgb(30, 30, 30)
    $head.Font = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $head.WrapMode = 'False'
    $g.RowTemplate.Height = 22
    $g.DefaultCellStyle.SelectionBackColor = [System.Drawing.Color]::FromArgb(0, 120, 212)
    $g.DefaultCellStyle.SelectionForeColor = [System.Drawing.Color]::White
    $g.AlternatingRowsDefaultCellStyle.BackColor = [System.Drawing.Color]::FromArgb(245, 247, 252)
    # Ohne Doppelpufferung baut sich die Tabelle beim Blättern sichtbar auf.
    [System.Windows.Forms.DataGridView].GetProperty('DoubleBuffered', [System.Reflection.BindingFlags]'Instance,NonPublic').SetValue($g, $true, $null)

    foreach ($c in $Columns) {
        $col = New-Object System.Windows.Forms.DataGridViewTextBoxColumn
        $col.Name = $col.DataPropertyName = $c.N; $col.HeaderText = $c.H; $col.Width = $c.W
        $col.Visible = -not $c.Off; $col.Tag = $c; $col.SortMode = 'Automatic'
        if ($c.F) { $col.DefaultCellStyle.Format = $c.F; $col.DefaultCellStyle.FormatProvider = [System.Globalization.CultureInfo]::InvariantCulture }
        if ($c.R) { $col.DefaultCellStyle.Alignment = 'MiddleRight' }
        [void]$g.Columns.Add($col)
    }
    return $g
}

function New-SearchTab {
    param($Page)
    $fntB = New-Object System.Drawing.Font('Segoe UI', 9, [System.Drawing.FontStyle]::Bold)
    $blue = [System.Drawing.Color]::FromArgb(0, 120, 212)
    $place = { param($c, $x, $y, $w, $h) $c.SetBounds($x, $y, $w, $h) }
    $label = { param($t, $x, $y) $l = New-Object System.Windows.Forms.Label; $l.Text = $t; $l.AutoSize = $true
               $l.Location = New-Object System.Drawing.Point($x, $y); $l }
    $text  = { param($x, $y, $w) $t = New-Object System.Windows.Forms.TextBox; $t.SetBounds($x, $y, $w, 23); $t }
    $button = { param($t, $x, $y, $w, $h) $b = New-Object System.Windows.Forms.Button; $b.Text = $t; $b.SetBounds($x, $y, $w, $h); $b }

    # ── Oben: links die Kriterien, rechts die Ordner ──
    $top = New-Object System.Windows.Forms.Panel
    $top.Size = New-Object System.Drawing.Size(1380, 178)

    $txtSender    = & $text 90 10 230
    $txtRecipient = & $text 410 10 230
    $txtSubject   = & $text 90 40 230
    $txtIp        = & $text 410 40 230
    $txtMid       = & $text 90 70 550
    $cmbPeriod = New-Object System.Windows.Forms.ComboBox
    & $place $cmbPeriod 90 100 130 23
    $cmbPeriod.DropDownStyle = 'DropDownList'
    [void]$cmbPeriod.Items.AddRange([string[]]@($script:Periods | ForEach-Object { $_.Name }))
    $dtps = foreach ($x in 270, 465) {
        $d = New-Object System.Windows.Forms.DateTimePicker
        $d.Format = 'Custom'; $d.CustomFormat = 'yyyy-MM-dd HH:mm'
        & $place $d $x 100 140 23
        $d
    }

    $btnSearch = & $button (Get-ToolText 'Suchen' 'Search') 90 134 100 30
    $btnSearch.BackColor = $blue; $btnSearch.ForeColor = [System.Drawing.Color]::White
    $btnSearch.FlatStyle = 'Flat'; $btnSearch.FlatAppearance.BorderSize = 0; $btnSearch.Font = $fntB
    $btnBack    = & $button (Get-ToolText "$([char]0x25C4) Zurueck" "$([char]0x25C4) Back") 198 134 76 30
    $btnForward = & $button (Get-ToolText "Vor $([char]0x25BA)" "Forward $([char]0x25BA)") 280 134 84 30
    $btnClear   = & $button (Get-ToolText 'Leeren' 'Clear') 370 134 64 30
    $btnExport  = & $button (Get-ToolText 'CSV-Export' 'CSV Export') 440 134 88 30
    $btnBack.Enabled = $btnForward.Enabled = $btnExport.Enabled = $false
    $chkFields = New-Object System.Windows.Forms.CheckBox
    $chkFields.Text = Get-ToolText 'Alle Felder' 'All fields'; $chkFields.AutoSize = $true
    $chkFields.Location = New-Object System.Drawing.Point(544, 140)

    $lstDir = New-Object System.Windows.Forms.ListBox
    & $place $lstDir 672 30 696 94
    $lstDir.Anchor = 'Top,Left,Right'; $lstDir.SelectionMode = 'MultiExtended'
    $lstDir.IntegralHeight = $false; $lstDir.HorizontalScrollbar = $true
    $lblDir = & $label (Get-ToolText 'Protokollordner (Message Tracking):' 'Log folders (message tracking):') 670 10
    $lblDir.Font = $fntB
    $btnAdd     = & $button (Get-ToolText '+ Ordner hinzufuegen' '+ Add Directory') 672 134 115 30
    $btnRemove  = & $button (Get-ToolText "$([char]0x2212) Entfernen" "$([char]0x2212) Remove") 793 134 88 30
    $btnServers = & $button (Get-ToolText 'Alle Exchange-Server' 'All Exchange servers') 887 134 145 30

    $top.Controls.AddRange(@(
        (& $label (Get-ToolText 'Absender:' 'Sender:') 10 13), $txtSender, (& $label (Get-ToolText 'Empfaenger:' 'Recipient:') 340 13), $txtRecipient,
        (& $label (Get-ToolText 'Betreff:' 'Subject:') 10 43), $txtSubject, (& $label (Get-ToolText 'Client-IP:' 'Client IP:') 340 43), $txtIp,
        (& $label 'Message-ID:' 10 73), $txtMid,
        (& $label (Get-ToolText 'Zeitraum:' 'Period:') 10 103), $cmbPeriod, (& $label (Get-ToolText 'Von' 'From') 232 103), $dtps[0], (& $label (Get-ToolText 'Bis' 'To') 440 103), $dtps[1],
        $btnSearch, $btnBack, $btnForward, $btnClear, $btnExport, $chkFields,
        $lblDir, $lstDir, $btnAdd, $btnRemove, $btnServers))
    $top.Dock = 'Top'

    # ── Statuszeile ──
    $bar = New-Object System.Windows.Forms.Panel
    $bar.Size = New-Object System.Drawing.Size(1380, 34)
    $status = New-Object System.Windows.Forms.Label
    & $place $status 10 0 1360 18
    $status.Anchor = 'Top,Left,Right'; $status.AutoEllipsis = $true
    $status.Text = Get-ToolText 'Mindestens ein Kriterium eingeben, oder einen kurzen Zeitraum ohne Kriterium durchsuchen. Doppelklick auf eine Zelle sucht danach.' 'Enter at least one criterion, or search a short period without any. Double-click a cell to search for it.'
    $progress = New-Object System.Windows.Forms.ProgressBar
    & $place $progress 12 21 1356 8
    $progress.Anchor = 'Top,Left,Right'; $progress.Style = 'Continuous'
    $bar.Controls.AddRange(@($status, $progress))
    $bar.Dock = 'Top'

    # ── Unten: Treffer, darunter der Verlauf, rechts daneben alle Felder ──
    $title = { param($t) $l = New-Object System.Windows.Forms.Label; $l.Text = $t; $l.Font = $fntB; $l.Dock = 'Top'; $l.Height = 22
               $l.Padding = New-Object System.Windows.Forms.Padding(0, 3, 0, 0); $l.AutoEllipsis = $true; $l.UseMnemonic = $false; $l }
    $hits   = New-SearchGrid $script:HitColumns
    $trace  = New-SearchGrid $script:TraceColumns
    $fields = New-SearchGrid $script:FieldColumns
    $fields.Columns['Value'].AutoSizeMode = 'Fill'
    $traceTitle = & $title (Get-ToolText 'Weg der markierten Mail' 'Path of the selected mail')

    $lower = New-Object System.Windows.Forms.SplitContainer
    $lower.Size = New-Object System.Drawing.Size(1356, 280)
    $lower.SplitterDistance = 900
    $lower.Panel1.Controls.AddRange(@($trace, $traceTitle))
    $lower.Panel2.Controls.AddRange(@($fields, (& $title (Get-ToolText 'Alle Felder des markierten Eintrags' 'All fields of the selected entry'))))
    $lower.Panel2Collapsed = $true
    $lower.Dock = 'Fill'

    $split = New-Object System.Windows.Forms.SplitContainer
    $split.Orientation = 'Horizontal'
    $split.Size = New-Object System.Drawing.Size(1356, 560)
    $split.SplitterDistance = 280; $split.SplitterWidth = 6
    $split.Panel1MinSize = 90; $split.Panel2MinSize = 90
    $split.Panel1.Controls.AddRange(@($hits, (& $title (Get-ToolText 'Mails' 'Mails'))))
    $split.Panel2.Controls.Add($lower)
    $split.Dock = 'Fill'
    $body = New-Object System.Windows.Forms.Panel
    $body.Padding = New-Object System.Windows.Forms.Padding(12, 0, 12, 12)
    $body.Controls.Add($split)
    $body.Dock = 'Fill'

    $Page.Controls.AddRange(@($body, $bar, $top))

    return [PSCustomObject]@{
        TxtSender = $txtSender; TxtRecipient = $txtRecipient; TxtSubject = $txtSubject; TxtMessageId = $txtMid; TxtIp = $txtIp
        Period = $cmbPeriod; DtpFrom = $dtps[0]; DtpTo = $dtps[1]
        BtnSearch = $btnSearch; BtnBack = $btnBack; BtnForward = $btnForward; BtnClear = $btnClear; BtnExport = $btnExport
        ChkFields = $chkFields; DirList = $lstDir; BtnAdd = $btnAdd; BtnRemove = $btnRemove; BtnServers = $btnServers
        Status = $status; Progress = $progress; Tip = New-Object System.Windows.Forms.ToolTip
        Hits = $hits; Trace = $trace; Fields = $fields; TraceTitle = $traceTitle; Lower = $lower
        CellMenu = New-Object System.Windows.Forms.ContextMenuStrip
        HeadMenu = New-Object System.Windows.Forms.ContextMenuStrip
        PickMenu = New-Object System.Windows.Forms.ContextMenuStrip
    }
}

# ══════════════════════════════════════════════════════════════════════════════
#  PATH INPUT DIALOG  — supports local paths and UNC paths
# ══════════════════════════════════════════════════════════════════════════════
function Show-PathInputDialog {
    param([System.Windows.Forms.Form]$Owner)

    $fnt = New-Object System.Drawing.Font('Segoe UI', 9)

    $dlg                  = New-Object System.Windows.Forms.Form
    $dlg.Text             = Get-ToolText 'Protokollordner hinzufuegen' 'Add Log Directory'
    $dlg.Size             = New-Object System.Drawing.Size(580, 115)
    $dlg.StartPosition    = 'CenterParent'
    $dlg.FormBorderStyle  = 'FixedDialog'
    $dlg.MaximizeBox      = $false
    $dlg.MinimizeBox      = $false
    $dlg.Font             = $fnt

    $txt          = New-Object System.Windows.Forms.TextBox
    $txt.Location = New-Object System.Drawing.Point(12, 12)
    $txt.Size     = New-Object System.Drawing.Size(432, 23)
    $txt.Anchor   = 'Top,Left,Right'

    # Pre-fill with clipboard if it looks like a path
    $clip = [System.Windows.Forms.Clipboard]::GetText().Trim()
    if ($clip -match '^([A-Za-z]:\\|\\\\)') { $txt.Text = $clip }

    $btnBrowse          = New-Object System.Windows.Forms.Button
    $btnBrowse.Text     = Get-ToolText 'Durchsuchen...' 'Browse...'
    $btnBrowse.Location = New-Object System.Drawing.Point(452, 11)
    $btnBrowse.Size     = New-Object System.Drawing.Size(100, 25)
    $btnBrowse.Anchor   = 'Top,Right'

    $btnOk                 = New-Object System.Windows.Forms.Button
    $btnOk.Text            = 'OK'
    $btnOk.DialogResult    = 'OK'
    $btnOk.Location        = New-Object System.Drawing.Point(390, 46)
    $btnOk.Size            = New-Object System.Drawing.Size(78, 27)

    $btnCancel              = New-Object System.Windows.Forms.Button
    $btnCancel.Text         = Get-ToolText 'Abbrechen' 'Cancel'
    $btnCancel.DialogResult = 'Cancel'
    $btnCancel.Location     = New-Object System.Drawing.Point(474, 46)
    $btnCancel.Size         = New-Object System.Drawing.Size(78, 27)

    $dlg.AcceptButton = $btnOk
    $dlg.CancelButton = $btnCancel

    $btnBrowse.Add_Click({
        $fbd                     = New-Object System.Windows.Forms.FolderBrowserDialog
        $fbd.Description         = Get-ToolText 'Protokollordner auswaehlen' 'Select log directory'
        $fbd.ShowNewFolderButton = $false
        if ($txt.Text.Trim().Length -gt 0) {
            try { $fbd.SelectedPath = $txt.Text.Trim() } catch { }
        }
        if ($fbd.ShowDialog($dlg) -eq 'OK') { $txt.Text = $fbd.SelectedPath }
    })

    $dlg.Controls.AddRange(@($txt, $btnBrowse, $btnOk, $btnCancel))

    if ($dlg.ShowDialog($Owner) -eq 'OK') {
        $p = $txt.Text.Trim()
        if ($p.Length -gt 0) { return $p }
    }
    return $null
}

# ══════════════════════════════════════════════════════════════════════════════
#  MAIN
# ══════════════════════════════════════════════════════════════════════════════
$ui   = New-MainForm
$form = $ui.Form
# Schliessen bricht einen laufenden Lesevorgang ab - sonst liest sein Task in der Konsole weiter
$form.Add_FormClosing({ Stop-ParseRun; Stop-SearchRun })

Set-GridColumns $ui.Grid 'SmtpReceive'
Set-DefaultDirs $ui 'SmtpReceive'
Update-LogRangeLabel $ui

# Query-type switch: auto-update directories, columns, and available options
$onQueryChange = {
    $mode = (Get-QueryDef -Index ([Math]::Max(0, $ui.QueryBox.SelectedIndex))).Mode

    $isSmtp = $mode -eq 'SmtpReceive'
    $ui.ChkDns.Enabled  = $isSmtp
    $ui.ChkConn.Enabled = $isSmtp
    $ui.TxtConn.Enabled = $isSmtp -and $ui.ChkConn.Checked

    Switch-DirFamily $ui $mode
    Set-GridColumns $ui.Grid $mode
    $ui.Grid.Rows.Clear()
    $ui.BtnExport.Enabled = $false
    Set-Progress $ui 0 (Get-ToolText 'Bereit.' 'Ready.')
    Update-LogRangeLabel $ui   # Ordner haengen an der Familie - mit dem Wechsel neu bestimmen
}

$ui.QueryBox.Add_SelectedIndexChanged($onQueryChange)

$ui.BtnAdd.Add_Click({
    $path = Show-PathInputDialog $form
    if ($path -and $ui.DirList.Items -notcontains $path) {
        [void]$ui.DirList.Items.Add($path)
        Update-LogRangeLabel $ui
    }
})

$ui.BtnRemove.Add_Click({
    @($ui.DirList.SelectedItems) | ForEach-Object { $ui.DirList.Items.Remove($_) }
    Update-LogRangeLabel $ui
})

# Ctrl+V: paste one or more paths from clipboard; Delete: remove selected
$onDirKey = {
    param($s, $e)
    if ($e.Control -and $e.KeyCode -eq 'V') {
        $clip = [System.Windows.Forms.Clipboard]::GetText()
        foreach ($line in ($clip -split '\r?\n')) {
            $p = $line.Trim()
            if ($p.Length -gt 0 -and $s.Items -notcontains $p) { [void]$s.Items.Add($p) }
        }
        $e.Handled = $true
        $e.SuppressKeyPress = $true
    } elseif ($e.KeyCode -eq 'Delete') {
        @($s.SelectedItems) | ForEach-Object { $s.Items.Remove($_) }
        $e.Handled = $true
    }
    # Nur die Ordnerliste des Statistik-Reiters hat die dauerhafte Datumszeile.
    if ($s -eq $ui.DirList) { Update-LogRangeLabel $ui }
}
$ui.DirList.Add_KeyDown($onDirKey)

$ui.ChkConn.Add_CheckedChanged({
    $ui.TxtConn.Enabled = $ui.ChkConn.Checked
})

# Unterordner beeinflussen, welche Dateien (v. a. IIS) gefunden werden - Datumszeile neu bestimmen.
$ui.ChkSub.Add_CheckedChanged({ Update-LogRangeLabel $ui })

$ui.ChkDate.Add_CheckedChanged({
    $en = $ui.ChkDate.Checked
    $ui.DtpFrom.Enabled = $en
    $ui.DtpTo.Enabled   = $en
})

$ui.BtnStart.Add_Click({
    if ($ui.DirList.Items.Count -eq 0) {
        [System.Windows.Forms.MessageBox]::Show(
            (Get-ToolText 'Bitte mindestens einen Ordner hinzufuegen.' 'Please add at least one directory.'),
            (Get-ToolText 'Kein Ordner' 'No Directory'), 'OK', 'Warning') | Out-Null
        return
    }

    $qdef = Get-QueryDef -Index ([Math]::Max(0, $ui.QueryBox.SelectedIndex))
    $mode = $qdef.Mode

    $ui.BtnStart.Enabled  = $false
    $ui.BtnExport.Enabled = $false
    $ui.Grid.Rows.Clear()
    Set-GridColumns $ui.Grid $mode
    Set-Progress $ui 0 (Get-ToolText 'Sammle Protokolldateien...' 'Collecting log files...')

    $recurse = $ui.ChkSub.Checked
    $found   = Get-LogFiles -Directory @($ui.DirList.Items) -Recurse $recurse
    $files   = $found.Files

    if ($files.Count -eq 0) {
        Set-Progress $ui 0 (Get-NoFilesText $found.Unreadable $qdef.Family)
        $ui.BtnStart.Enabled = $true
        return
    }

    $dateFrom = if ($ui.ChkDate.Checked) { $ui.DtpFrom.Value.ToString('yyyy-MM-dd') } else { '' }
    $dateTo   = if ($ui.ChkDate.Checked) { $ui.DtpTo.Value.ToString('yyyy-MM-dd')   } else { '' }

    # Pre-filter by date embedded in filename — files outside the range are skipped entirely (no I/O).
    #   Exchange: yyyyMMdd (8 digits), e.g. MSGTRK20260514-001.LOG
    #   IIS:      YYMMDD  (2-digit year), e.g. u_ex260514.log — daily only; other namings fall through
    #             to the per-line date filter. (Never apply the 8-digit rule to IIS: an hourly name like
    #             u_ex26090900 would be misread as year 2609.)
    if ($dateFrom.Length -gt 0 -or $dateTo.Length -gt 0) {
        $isIis = $qdef.Family -eq 'Iis'
        $files = @($files | Where-Object {
            $stem  = [System.IO.Path]::GetFileNameWithoutExtension($_)
            $fdIso = $null
            if ($isIis) {
                if ($stem -match '^(?:u_)?ex(\d{6})$') {
                    $fd    = $matches[1]
                    $fdIso = "20$($fd.Substring(0,2))-$($fd.Substring(2,2))-$($fd.Substring(4,2))"
                }
            } elseif ($stem -match '(\d{8})') {
                $fd    = $matches[1]
                $fdIso = "$($fd.Substring(0,4))-$($fd.Substring(4,2))-$($fd.Substring(6,2))"
            }
            if ($fdIso) {
                if ($dateFrom.Length -gt 0 -and [string]::CompareOrdinal($fdIso, $dateFrom) -lt 0) { return $false }
                if ($dateTo.Length   -gt 0 -and [string]::CompareOrdinal($fdIso, $dateTo)   -gt 0) { return $false }
            }
            return $true
        })
        if ($files.Count -eq 0) {
            Set-Progress $ui 0 (Get-ToolText 'Keine Dateien im gewaehlten Zeitraum.' 'No files match the selected date range.')
            $ui.BtnStart.Enabled = $true
            return
        }
    }

    Set-Progress $ui 1 (Get-ToolText "$($files.Count) Dateien - Auswertung beginnt..." "$($files.Count) files — starting analysis...")

    try {
        if ($mode -eq 'SmtpReceive') {
            $connFilter = if ($ui.ChkConn.Checked) { $ui.TxtConn.Text.Trim() } else { '' }
            $result = @(Invoke-SmtpReceiveHits -Files $files -UI $ui `
                -ConnectorFilter $connFilter -DateFrom $dateFrom -DateTo $dateTo -ResolveDns $ui.ChkDns.Checked)
        } elseif ($qdef.Family -eq 'Iis') {
            $result = @(Invoke-IisLogQuery -Files $files -UI $ui -Mode $mode -DateFrom $dateFrom -DateTo $dateTo)
        } else {
            $result = @(Invoke-MessageTrackingQuery -Files $files -UI $ui -Mode $mode -DateFrom $dateFrom -DateTo $dateTo)
        }
    } catch [System.OperationCanceledException] {
        # Fenster geschlossen waehrend des Lesens: nichts mehr anzeigen
        if (-not $form.IsDisposed -and $form.Visible) { Set-Progress $ui 0 (Get-ToolText 'Abgebrochen.' 'Cancelled.'); $ui.BtnStart.Enabled = $true }
        return
    } catch {
        Set-Progress $ui 0 (Get-ToolText "Auswertung fehlgeschlagen: $($_.Exception.GetBaseException().Message)" "Analysis failed: $($_.Exception.GetBaseException().Message)")
        $ui.BtnStart.Enabled = $true
        return
    }

    $colNames = @($ui.Grid.Columns | ForEach-Object { $_.Name })
    try {
        foreach ($r in $result) {
            $idx = $ui.Grid.Rows.Add()
            foreach ($col in $colNames) {
                # Zahlen bleiben Zahlen, sonst sortiert die Tabelle 9 vor 100.
                $value = $r.$col
                $ui.Grid.Rows[$idx].Cells[$col].Value = if ($value -is [ValueType]) { $value } else { [string]$value }
            }
        }
    } catch {
        Set-Progress $ui 100 (Get-ToolText "Anzeigefehler: $($_.Exception.Message)" "Display error: $($_.Exception.Message)")
        $ui.BtnStart.Enabled = $true
        return
    }
    $ui.Grid.Refresh()

    $note = if ($mode -eq 'SmtpReceive' -and -not $ui.ChkDns.Checked) { Get-ToolText ' (ohne rDNS)' ' (no rDNS)' } else { '' }
    if ($found.Unreadable.Count) { $note += Get-ToolText " - unvollstaendig, $($found.Unreadable.Count) Ordner nicht lesbar" " - incomplete, $($found.Unreadable.Count) folder(s) not readable" }
    Set-Progress $ui 100 (Get-ToolText "Fertig - $($result.Count) Eintraege aus $($files.Count) Dateien$note" "Done — $($result.Count) entries from $($files.Count) files$note")
    $ui.BtnStart.Enabled  = $true
    $ui.BtnExport.Enabled = ($ui.Grid.Rows.Count -gt 0)
})

$ui.BtnExport.Add_Click({
    $sfd          = New-Object System.Windows.Forms.SaveFileDialog
    $sfd.Filter   = Get-ToolText 'CSV-Dateien (*.csv)|*.csv|Alle Dateien (*.*)|*.*' 'CSV files (*.csv)|*.csv|All files (*.*)|*.*'
    $dayStr        = if ($ui.ChkDate.Checked) {
        "$([int](($ui.DtpTo.Value - $ui.DtpFrom.Value).TotalDays + 1))d"
    } else { 'all' }
    $safeQueryName = $ui.QueryBox.Text -replace '[\\/:*?"<>|]', ''
    $sfd.FileName  = "Statistics_${safeQueryName}_${dayStr}.csv"
    if ($sfd.ShowDialog($form) -ne 'OK') { return }

    $colNames = @($ui.Grid.Columns | ForEach-Object { $_.Name })
    $lines    = New-Object 'System.Collections.Generic.List[string]'
    $lines.Add(($colNames -join ','))
    foreach ($row in $ui.Grid.Rows) {
        $vals = foreach ($col in $colNames) { '"' + ([string]$row.Cells[$col].Value).Replace('"','""') + '"' }
        $lines.Add($vals -join ',')
    }
    [System.IO.File]::WriteAllLines($sfd.FileName, $lines, [System.Text.Encoding]::UTF8)
    [System.Windows.Forms.MessageBox]::Show(
        (Get-ToolText "Exportiert nach:`n$($sfd.FileName)" "Exported to:`n$($sfd.FileName)"), (Get-ToolText 'Export erfolgreich' 'Export Successful'), 'OK', 'Information') | Out-Null
})

# ── Reiter "Message search" ───────────────────────────────────────────────────
$su = New-SearchTab $ui.SearchPage
$su.Period.SelectedItem = 'Last 7 days'
Update-PeriodState $su
foreach ($trackDir in Find-ExchangeMessageTrackingDirs) { [void]$su.DirList.Items.Add($trackDir) }

$ui.Tabs.Add_SelectedIndexChanged({
    $onSearch = $ui.Tabs.SelectedTab -eq $ui.SearchPage
    $form.AcceptButton = if ($onSearch) { $su.BtnSearch } else { $null }
    if ($onSearch) { [void]$su.TxtSender.Focus() }
})
$su.Period.Add_SelectedIndexChanged({ if (-not $script:PeriodGuard) { Update-PeriodState $su } })
$onDate = { if (-not $script:PeriodGuard) { $su.Period.SelectedItem = 'Custom' } }
$su.DtpFrom.Add_ValueChanged($onDate)
$su.DtpTo.Add_ValueChanged($onDate)

$su.BtnSearch.Add_Click({ if ($script:Searching) { Stop-SearchRun } else { Start-MailSearch $su } })
$su.BtnBack.Add_Click({ Move-SearchHistory $su -1 })
$su.BtnForward.Add_Click({ Move-SearchHistory $su 1 })
$su.BtnClear.Add_Click({
    foreach ($t in $su.TxtSender, $su.TxtRecipient, $su.TxtSubject, $su.TxtMessageId, $su.TxtIp) { $t.Clear() }
    $su.Period.SelectedItem = 'Last 7 days'
    Update-PeriodState $su
    [void]$su.TxtSender.Focus()
})
$su.BtnExport.Add_Click({ Show-ExportDialog $su $su.Hits 'Mails_' })
$su.ChkFields.Add_CheckedChanged({
    $su.Lower.Panel2Collapsed = -not $su.ChkFields.Checked
    Show-EntryFields $su
})
$su.BtnAdd.Add_Click({
    $path = Show-PathInputDialog $form
    if ($path -and $su.DirList.Items -notcontains $path) { [void]$su.DirList.Items.Add($path) }
})
$su.BtnRemove.Add_Click({ @($su.DirList.SelectedItems) | ForEach-Object { $su.DirList.Items.Remove($_) } })
$su.DirList.Add_KeyDown($onDirKey)
$su.BtnServers.Add_Click({ Add-AllServerDirs $su })

# CurrentCellChanged statt SelectionChanged: Letzteres kommt, bevor CurrentRow umgestellt ist.
$su.Hits.Add_CurrentCellChanged({ if ($su.Hits.CurrentRow) { Show-MailTrace $su } })
$su.Trace.Add_CurrentCellChanged({ Show-EntryFields $su })
$su.Hits.Add_CellFormatting({
    param($s, $e)
    if ($e.RowIndex -lt 0 -or $s.Columns[$e.ColumnIndex].Name -ne 'Result') { return }
    $level = [int]$s.Rows[$e.RowIndex].DataBoundItem['_level']
    if ($level -eq 2)     { $e.CellStyle.ForeColor = [System.Drawing.Color]::FromArgb(180, 20, 20) }
    elseif ($level -eq 1) { $e.CellStyle.ForeColor = [System.Drawing.Color]::FromArgb(150, 90, 0) }
})
# Eine Zeile, die nicht an der Stelle ihrer Uhrzeit steht, ist gelb hinterlegt.
$su.Trace.Add_CellFormatting({
    param($s, $e)
    if ($e.RowIndex -ge 0 -and "$($s.Rows[$e.RowIndex].DataBoundItem['Note'])") { $e.CellStyle.BackColor = [System.Drawing.Color]::FromArgb(255, 246, 214) }
})

$onCellKey = {
    param($s, $e)
    if ($e.Control -and $e.KeyCode -eq 'C') { Copy-Text $su (Get-CellText $s.CurrentCell); $e.Handled = $true }
}
$onCellDouble = { param($s, $e) if ($e.RowIndex -ge 0) { Invoke-CellFollow $su $s $s.Rows[$e.RowIndex].Cells[$e.ColumnIndex] } }
# Die Zelle, die Strg+C kopiert, ist in der markierten Zeile dunkler.
$onCurrentCell = {
    param($s)
    if ($s.Tag) { $s.Tag.Style.SelectionBackColor = [System.Drawing.Color]::Empty; $s.Tag = $null }
    if ($s.CurrentCell) { $s.CurrentCell.Style.SelectionBackColor = [System.Drawing.Color]::FromArgb(0, 78, 140); $s.Tag = $s.CurrentCell }
}
$onCellMouse = {
    param($s, $e)
    if ($e.Button -ne 'Right') { return }
    if ($e.RowIndex -ge 0) {
        $s.CurrentCell = $s.Rows[$e.RowIndex].Cells[$e.ColumnIndex]
        Set-CellMenu $su $s
        $su.CellMenu.Show([System.Windows.Forms.Cursor]::Position)
    } else {
        Set-HeadMenu $su $s
        $su.HeadMenu.Show([System.Windows.Forms.Cursor]::Position)
    }
}
function Set-CellMenu {
    param($UI, $Grid)
    $m = $UI.CellMenu; $m.Items.Clear(); $m.Tag = $Grid
    $add = { param($t, $h) $i = New-Object System.Windows.Forms.ToolStripMenuItem($t); $i.Add_Click($h); [void]$m.Items.Add($i) }
    & $add (Get-ToolText 'Zelle kopieren' 'Copy cell') { Copy-Text $su (Get-CellText $su.CellMenu.Tag.CurrentCell) }
    & $add (Get-ToolText 'Zeile kopieren' 'Copy row')  { Copy-Text $su (Get-RowText $su.CellMenu.Tag $su.CellMenu.Tag.CurrentRow) }
    $t = Get-FollowTargets $Grid $Grid.CurrentCell
    if ($t) { [void]$m.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator)); Add-FollowItems $m.Items $t $false }
    [void]$m.Items.Add((New-Object System.Windows.Forms.ToolStripSeparator))
    & $add (Get-ToolText 'Diese Tabelle als CSV exportieren...' 'Export this table to CSV...') { Show-ExportDialog $su $su.CellMenu.Tag 'Table_' }
}
function Set-HeadMenu {
    param($UI, $Grid)
    $UI.HeadMenu.Items.Clear()
    foreach ($c in $Grid.Columns) {
        $i = New-Object System.Windows.Forms.ToolStripMenuItem($c.HeaderText)
        $i.Checked = $c.Visible; $i.Tag = $c
        $i.Add_Click({
            param($s)
            # Die letzte sichtbare Spalte bleibt, sonst gäbe es keine Kopfzeile mehr zum Zurückholen.
            if ($s.Tag.Visible -and @(Get-VisibleColumns $s.Tag.DataGridView).Count -le 1) { return }
            $s.Tag.Visible = -not $s.Tag.Visible
        })
        [void]$UI.HeadMenu.Items.Add($i)
    }
}
foreach ($g in $su.Hits, $su.Trace, $su.Fields) {
    $g.Add_KeyDown($onCellKey)
    $g.Add_CellMouseClick($onCellMouse)
    $g.Add_CurrentCellChanged($onCurrentCell)
}
foreach ($g in $su.Hits, $su.Trace) { $g.Add_CellDoubleClick($onCellDouble) }

[void]$form.ShowDialog()
Stop-SearchRun
Stop-ParseRun   # auch bei Ende ohne FormClosing (z. B. Fehler im Handler)
