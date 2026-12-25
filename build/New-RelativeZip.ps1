<#
.SYNOPSIS
    Packt Dateien eines Quellordners in ein ZIP - fuer das Release-Bundle und das
    EXE-Paket derselbe Weg, damit die Eintragsnamen nicht auseinanderlaufen.

.DESCRIPTION
    Die Eintragsnamen sind relativ zum Quellordner, mit '/' als Trenner (ZIP-konform).
    Sie entstehen ueber Get-ChildItem -Name (schon relativ zum Quellordner), NICHT per
    Substring auf einem Resolve-Path-Pfad: Resolve-Path kann 8.3-Kurznamen anders darstellen
    als FullName (auf GitHub-Runnern ist TEMP ein Kurzname wie RUNNER~1), dann schneidet
    Substring an der falschen Stelle und die Namen tragen ein Pfad-Fragment.
#>

function Get-RelativeZipEntry {
    # Liefert je Datei ein Objekt { Voll = voller Pfad; Eintrag = relativer Name mit '/' }.
    # Ohne -Include alle Dateien unter $Source, sonst nur die genannten Dateien/Ordner (ein
    # Ordner mit seinem ganzen Inhalt). Eine genannte, aber fehlende Datei bricht ab (throw) -
    # sonst faellt sie erst beim Anwender auf.
    param(
        [Parameter(Mandatory)][string]$Source,
        [string[]]$Include
    )
    if ($Include) {
        foreach ($f in $Include) {
            $voll = Join-Path $Source $f
            if (-not (Test-Path -LiteralPath $voll)) { throw "Fuer das Paket fehlt: $voll" }
            if (Test-Path -LiteralPath $voll -PathType Container) {
                foreach ($rel in @(Get-ChildItem -LiteralPath $voll -Recurse -File -Force -Name)) {
                    [pscustomobject]@{ Voll = (Join-Path $voll $rel); Eintrag = ("$f/$rel").Replace('\', '/') }
                }
            }
            else {
                [pscustomobject]@{ Voll = $voll; Eintrag = $f.Replace('\', '/') }
            }
        }
    }
    else {
        foreach ($rel in @(Get-ChildItem -LiteralPath $Source -Recurse -File -Force -Name)) {
            [pscustomobject]@{ Voll = (Join-Path $Source $rel); Eintrag = $rel.Replace('\', '/') }
        }
    }
}

function New-RelativeZip {
    # Baut aus den Dateien unter $Source ein ZIP in $Path (ein bestehendes wird ersetzt).
    # Gibt den vollen Pfad des ZIP zurueck.
    param(
        [Parameter(Mandatory)][string]$Source,
        [Parameter(Mandatory)][string]$Path,
        [string[]]$Include
    )
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $eintraege = @(Get-RelativeZipEntry -Source $Source -Include $Include | Sort-Object Eintrag)
    if (Test-Path -LiteralPath $Path) { Remove-Item -LiteralPath $Path -Force }
    $zip = [IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($e in $eintraege) {
            $null = [IO.Compression.ZipFileExtensions]::CreateEntryFromFile($zip, $e.Voll, $e.Eintrag, 'Optimal')
        }
    }
    finally { $zip.Dispose() }
    $Path
}
