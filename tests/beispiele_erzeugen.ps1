<#
  Creates a folder with fictitious example files to try out the tool by hand.

    0_Vorlage\              empty, unprotected template (copy of Testdaten)
    1_Ordner_OK\            5 advisers, all correct and protected  -> step 1: OK
    2_Ordner_mit_Fehlern\   6 advisers with typical problems        -> step 1: FEHLER
    ANLEITUNG.txt           step-by-step guide (from tests\beispiele_ANLEITUNG.txt)

  The files are built from Testdaten\Vorlage_Kundenliste.xlsx in a separate,
  hidden Excel instance (an open Excel window is not touched). Data is
  deterministic (fixed random seed). Sheet protection password: demo.

  Usage:
    .\tests\beispiele_erzeugen.ps1
    .\tests\beispiele_erzeugen.ps1 -Dest D:\Ausprobieren -Force   # replace existing folder
#>
param(
    [string]$Repo = (Split-Path -Parent $PSScriptRoot),
    [string]$Dest = (Join-Path ([Environment]::GetFolderPath('MyDocuments')) 'Konsolidierung_Ausprobieren'),
    [string]$Pw = 'demo',
    [switch]$Force
)
$ErrorActionPreference = 'Stop'
if (Test-Path $Dest) {
    if (-not $Force) { throw "Target folder already exists: $Dest  (use -Force to replace it)" }
    Remove-Item -Recurse -Force $Dest
}
$vorlageSrc = Join-Path $Repo 'Testdaten\Vorlage_Kundenliste.xlsx'
$dV = Join-Path $Dest '0_Vorlage'; $dOk = Join-Path $Dest '1_Ordner_OK'; $dErr = Join-Path $Dest '2_Ordner_mit_Fehlern'
New-Item -ItemType Directory $dV, $dOk, $dErr | Out-Null
Copy-Item $vorlageSrc (Join-Path $dV 'Vorlage_Kundenliste.xlsx')
Copy-Item (Join-Path $PSScriptRoot 'beispiele_ANLEITUNG.txt') (Join-Path $Dest 'ANLEITUNG.txt')

$rnd = New-Object System.Random 42
$pre = 'Alpen', 'Seeblick', 'Rhein', 'Nord', 'Sonnen', 'Berg', 'Linden', 'Muehle', 'Stern', 'Falken', 'Ahorn', 'Kristall', 'Tal', 'Brunnen', 'Eichen'
$mid = 'Holz', 'Treuhand', 'Bau', 'Logistik', 'Garten', 'Technik', 'Immobilien', 'Druck', 'Consulting', 'Metall', 'Elektro', 'Handel'
$suf = 'AG', 'GmbH', 'AG', 'GmbH', '& Co.', 'Genossenschaft'
$priv = 'Familie Keller', 'Familie Frei', 'Herr Weber', 'Frau Graf', 'Familie Huber', 'Herr Steiner', 'Frau Roth', 'Familie Kunz', 'Herr Baumann', 'Frau Zimmermann'
$seg = 'Privatkunden', 'Firmenkunden', 'KMU'
$bed = 'Finanzierung', 'Vorsorge', 'Anlage', 'Hypothek', 'Nachfolge', 'Zahlungsverkehr', 'Versicherung'
$script:kn = 10000

function New-Row($berater) {
    $s = $seg[$rnd.Next($seg.Count)]
    if ($s -eq 'Privatkunden') { $name = $priv[$rnd.Next($priv.Count)] }
    else { $name = "$($pre[$rnd.Next($pre.Count)]) $($mid[$rnd.Next($mid.Count)]) $($suf[$rnd.Next($suf.Count)])" }
    $script:kn += $rnd.Next(3, 400)
    $d = (Get-Date '2026-06-01').AddDays($rnd.Next(0, 180)).ToOADate()
    , @($name, ('{0:D6}' -f $script:kn), $s, $berater, $d, $bed[$rnd.Next($bed.Count)])
}

$xl = New-Object -ComObject Excel.Application
$xl.Visible = $false; $xl.DisplayAlerts = $false

function Make-File($dir, $berater, $nRows, [scriptblock]$tweak, [bool]$protect = $true) {
    $file = Join-Path $dir ('Berater_' + ($berater -replace ' ', '_') + '.xlsx')
    Copy-Item $vorlageSrc $file
    $wb = $xl.Workbooks.Open($file)
    $ws = $wb.Worksheets.Item(1)
    if ($nRows -gt 0) {
        $arr = New-Object 'object[,]' $nRows, 6
        for ($i = 0; $i -lt $nRows; $i++) {
            $r = New-Row $berater
            for ($c = 0; $c -lt 6; $c++) { $arr[$i, $c] = $r[$c] }
        }
        $ws.Range($ws.Cells.Item(2, 1), $ws.Cells.Item($nRows + 1, 6)).Value2 = $arr
    }
    if ($tweak) { & $tweak $ws }
    if ($protect) {
        $ws.Cells.Locked = $true
        $ws.Range('A2:I20001').Locked = $false
        $ws.Protect($Pw, $true, $true, $true, $false, $false, $true, $true, $false, $false, $false, $false, $false, $true, $true, $false)
        $wb.Protect($Pw, $true)
    }
    $wb.Save(); $wb.Close($false)
    '{0,-24} {1,-40} {2,2} Zeilen  Schutz={3}' -f (Split-Path $dir -Leaf), (Split-Path $file -Leaf), $nRows, $protect
}

try {
    # 1_Ordner_OK: alles korrekt und geschuetzt -> Schritt 1 ergibt OK
    Make-File $dOk 'Anna Beispiel' 8
    Make-File $dOk 'Ben Muster' 12
    Make-File $dOk 'Clara Test' 5
    Make-File $dOk 'David Probe' 10
    Make-File $dOk 'Eva Demo' 7

    # 2_Ordner_mit_Fehlern
    Make-File $dErr 'Felix Beispiel' 6                                                        # OK
    Make-File $dErr 'Greta Muster' 6 { param($ws) $ws.Range('E4').Value2 = 'naechste Woche'; $ws.Range('E6').Value2 = 'offen' }  # WARNUNG: Text in Datumsspalte
    Make-File $dErr 'Hannes Test' 4 $null $false                                              # WARNUNG: Blattschutz fehlt
    Make-File $dErr 'Ines Probe' 5 { param($ws) $ws.Range('C1').Value2 = 'Kundensegment' }  # FEHLER: Spalte umbenannt
    Make-File $dErr 'Jonas Demo' 5 { param($ws) $ws.Range('J1').Value2 = 'Notiz'; $ws.Range('J2').Value2 = 'dringend' }  # FEHLER: zusaetzliche Spalte
    Make-File $dErr 'Karin Beispiel' 0                                                        # WARNUNG: leer
}
finally {
    $xl.Quit(); [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl); $xl = $null
    [GC]::Collect(); [GC]::WaitForPendingFinalizers()
}
''
"Fertig: $Dest"
