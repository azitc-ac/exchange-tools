# Bauen, Releases und Prüfungen

Für alle, die an den Werkzeugen arbeiten. Wer sie nur benutzen will, findet alles in der [README](../README.md).

## Gemeinsame Startblöcke

Die Werkzeuge bleiben einzeln lauffähig, es gibt keine gemeinsame Laufzeit. Was mehrere brauchen, steht einmal in `build`
und wird in die Skripte kopiert:

| Quelle | Inhalt |
|---|---|
| `Prolog.Start.ps1` | Rückfragen für fehlende Angaben, Nachinstallieren von Modulen, Fenster offen halten |
| `Prolog.Exo.ps1` | Modulversion, TLS 1.2, Anmeldung an Exchange Online, vorhandene Cmdlets |
| `Prolog.OnPrem.ps1` | Exchange-Verwaltungsshell, vorhandene Cmdlets |

`build\Sync-Prolog.ps1` schreibt die Kopien, `build\Test-Prolog.ps1` meldet jede Abweichung und jedes Werkzeug, das Exchange
ungeprüft aufruft. Welches Skript welchen Block trägt, steht in `build\prolog-map.psd1`. Bei Werkzeugen mit Fenster
erscheinen Fehler als Dialog, weil eine mit `-noConsole` gebaute EXE sonst wortlos nicht startet.

## Selbst bauen

Die EXE-Dateien stehen in `.gitignore` und kommen deshalb **nie per `git pull` mit** – nach
einem Klon oder einem Pull liegen nur die Skripte da. Wer das Repo ohnehin geklont hat, baut
alle Werkzeuge in einem Aufruf, statt jedes Release einzeln herunterzuladen:

```powershell
.\build\Build-ToolExe.ps1                        # alle Werkzeuge mit EXE
.\build\Build-ToolExe.ps1 -Tool LogViewer        # nur eines
.\build\Build-ToolExe.ps1 -Tool LogViewer,ExchangeTester
```

Jede EXE landet neben ihrem Hauptskript im Werkzeugordner. Einmalig nötig:
`Install-Module ps2exe -Scope CurrentUser`. Ein fehlgeschlagenes Werkzeug bricht den Lauf
nicht ab – am Ende steht eine Bilanz, welche gebaut wurden und welche nicht.

Die Versionsnummer kommt immer aus `$script:Version` im Hauptskript, nicht aus einem zweiten
Ort. Was ein Werkzeug vom anderen unterscheidet (Dateiname, Titel, Symbol, Administratorrechte),
steht in seiner `release.psd1`.

## Releases

Wer nicht bauen will, findet alles unter [Releases](../../../releases). Ein Release je Werkzeug,
ausgelöst durch einen Tag der Form `<Werkzeug>/v<Version>`. Jedes Release enthält
`<Werkzeug>-<Version>.zip` mit genau diesem Werkzeug, bei EXE-Werkzeugen zusätzlich die EXE.
Die Archive „Source code (zip/tar.gz)“ hängt GitHub selbst an jedes Release; sie enthalten das
ganze Sammelrepo.

**Neue Versionsnummer = neues Release.** Nach jeder grünen CI auf `main` sucht
`.github/workflows/auto-release.yml` mit `build/Get-ReleaseDrift.ps1` nach Werkzeugen, deren
`$script:Version` noch keinen Tag hat, legt den Tag an und startet den Release-Workflow für
genau diesen Stand. Was neu ist, steht als `Changes` mit `ChangesVersion` in der
`release.psd1` und erscheint in den Release-Notizen; passt die Version nicht, bricht der Release ab. Wer eine Version erst still testen will, zählt sie noch nicht hoch.
Den Stand zeigt jederzeit:

```
.\build\Get-ReleaseDrift.ps1               # alle Werkzeuge
.\build\Get-ReleaseDrift.ps1 -MissingOnly  # nur die ohne Release
```

Von Hand geht es weiterhin:

```
git tag MailContactEditor/v1.0.0
git push origin MailContactEditor/v1.0.0
```

**Tags einzeln pushen.** Wer mehr als drei Tags in einem `git push --tags` schickt,
bekommt von GitHub für die überzähligen *keine* Push-Events – die Releases bleiben
dann stillschweigend aus. Nachholen lässt sich das über *Actions → Release → Run
workflow* mit dem Tag als Eingabe, oder per `gh workflow run Release -f tag=<Tag>`.

`.github/workflows/release.yml` baut daraufhin die EXE mit ps2exe, packt den Werkzeugordner mit
`build/New-ReleaseBundle.ps1` als ZIP (ohne `release.psd1` und ohne die einzeln angehängten
Artefakte) und hängt beides an. Welche
Dateien ins Release gehören, steht in der `release.psd1` des Werkzeugs; ein Werkzeug ohne
diese Datei bekommt kein Release. Die Versionsnummer steht an genau einer Stelle – als
`$script:Version` im Hauptskript – und der Workflow bricht ab, wenn der Tag etwas anderes
behauptet.

## Prüfungen

```powershell
.\build\Invoke-AllTests.ps1            # alles
.\build\Invoke-AllTests.ps1 -SkipBuild # ohne EXE-Bau, falls ps2exe fehlt
```

Hinter einem Einstiegspunkt: **Syntax** (jede `.ps1` wird geparst), **Encoding**
(Umlaute nur mit UTF-8-BOM, sonst zeigt PowerShell 5.1 Mojibake), **Prolog** (die
eingebetteten Prüfblöcke stimmen mit ihrer Quelle überein, die Mindestversion wird
erzwungen), **README** (keine README nennt eine `.ps1`, die es nicht gibt – und wer das
Bauen beschreibt, sagt auch, woher die EXE sonst kommt), **Release-Logik** (die Schritte
aus `release.yml`, inklusive echtem EXE-Bau), **Release-ZIP** (jedes Werkzeug hat ein eigenes
ZIP, die EXE liegt nicht doppelt darin, die Release-Notizen nennen das ZIP) und **EXE-Start**
(jede gebaute EXE wird gestartet und muss ein Fenster zeigen – ein grüner Build beweist das
nicht).

Dazu laufen die Tests der einzelnen Werkzeuge mit: Was unter
`<Werkzeug>\tests\Test-*.ps1` liegt, wird von selbst gefunden und ausgeführt.

`.github/workflows/ci.yml` ruft bei jedem Push und jedem Pull Request genau dieses
Skript auf – „lokal grün" und „CI grün" bedeuten damit dasselbe.

Die EXE-Dateien sind **nicht signiert**: Windows SmartScreen meldet sich beim ersten Start,
und manche Virenscanner stufen mit ps2exe erzeugte Dateien als verdächtig ein. Wer das
vermeiden will, startet das PowerShell-Skript aus `<Werkzeug>-<Version>.zip` statt der EXE.
