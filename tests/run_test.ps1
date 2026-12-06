<#
  End-to-end test of modKonsolidierung.bas in a real (hidden) Excel instance.

  - Copies Testdaten/ to a work folder; the repo itself is not modified.
  - Imports a patched copy of the module: MsgBox -> TMsg (logs the text and
    answers automatically), PickFile/PickFolder -> path set by the test.
  - Runs Tool_Einrichten, Schema_Aus_Datei, Vorlage_Schuetzen,
    Schritt 1-3 and prints messages, the Inventar sheet and the output files.
  - Needs "Trust access to the VBA project object model" (AccessVBOM);
    it is switched on for the run and restored afterwards.

  Usage (Excel must be closed):
    .\tests\run_test.ps1
    .\tests\run_test.ps1 -Work C:\Temp\konsolidierung_test
#>
param(
    [string]$Repo = (Split-Path -Parent $PSScriptRoot),
    [string]$Work = (Join-Path $env:TEMP 'konsolidierung_test')
)
$ErrorActionPreference = 'Stop'
$enc = [Text.Encoding]::GetEncoding(1252)

if (Get-Process EXCEL -ErrorAction SilentlyContinue) {
    throw 'Excel is running. Please close all Excel windows first (the test restores the AccessVBOM setting only after Excel has exited).'
}

# --- fresh working copy of test data (repo stays untouched)
if (Test-Path $Work) { Remove-Item -Recurse -Force $Work }
New-Item -ItemType Directory $Work | Out-Null
Copy-Item -Recurse (Join-Path $Repo 'Testdaten') (Join-Path $Work 'Testdaten')
$TD = Join-Path $Work 'Testdaten'

# --- patched copy of the module: MsgBox -> TMsg, file/folder pickers -> gPick
$src = $enc.GetString([IO.File]::ReadAllBytes((Join-Path $Repo 'modKonsolidierung.bas')))
$p = [regex]::Replace($src, '\bMsgBox\b', 'TMsg')
$sigF = "Private Function PickFolder(ByVal title As String, ByVal startPath As String) As String`r`n"
$sigP = "Private Function PickFile(ByVal title As String, ByVal startFolder As String) As String`r`n"
if (-not $p.Contains($sigF) -or -not $p.Contains($sigP)) { throw 'Picker signatures not found' }
$p = $p.Replace($sigF, $sigF + "    PickFolder = gPick: Exit Function`r`n")
$p = $p.Replace($sigP, $sigP + "    PickFile = gPick: Exit Function`r`n")
$modPath = Join-Path $Work 'modKonsolidierung_test.bas'
[IO.File]::WriteAllBytes($modPath, $enc.GetBytes($p))

$testMod = @'
Attribute VB_Name = "modTest"
Option Explicit
Public gPick As String
Public gLog As String
Public gAnswers As String

Public Function TMsg(ByVal Prompt As String, Optional ByVal Buttons As Long = 0, Optional ByVal Title As String = "") As VbMsgBoxResult
    Dim a As String, p As Long, kind As Long, res As VbMsgBoxResult
    kind = Buttons And 7
    If kind = 0 Then
        res = vbOK: a = "OK"
    Else
        If Len(gAnswers) > 0 Then
            p = InStr(gAnswers, ",")
            If p = 0 Then
                a = gAnswers: gAnswers = ""
            Else
                a = Left$(gAnswers, p - 1): gAnswers = Mid$(gAnswers, p + 1)
            End If
        Else
            a = "Y"
        End If
        Select Case UCase$(a)
            Case "N": res = vbNo
            Case "C": res = vbCancel
            Case Else: res = vbYes
        End Select
    End If
    gLog = gLog & "[" & Title & "] " & Replace(Prompt, vbLf, " / ") & "  -> " & a & "||"
    TMsg = res
End Function

Public Sub TSetPick(ByVal s As String): gPick = s: End Sub
Public Sub TSetAnswers(ByVal s As String): gAnswers = s: End Sub
Public Sub TClearLog(): gLog = "": End Sub
Public Function TGetLog() As String: TGetLog = gLog: End Function
'@
$testPath = Join-Path $Work 'modTest.bas'
[IO.File]::WriteAllBytes($testPath, $enc.GetBytes(($testMod -replace "`r?`n", "`r`n")))

# --- temporarily allow programmatic VBA project access (restored at the end)
$reg = 'HKCU:\Software\Microsoft\Office\16.0\Excel\Security'
if (-not (Test-Path $reg)) { New-Item -Path $reg | Out-Null }
$old = (Get-ItemProperty $reg -Name AccessVBOM -ErrorAction SilentlyContinue).AccessVBOM
Set-ItemProperty $reg -Name AccessVBOM -Value 1 -Type DWord

function Dump-Sheet($ws, $fromRow) {
    $ur = $ws.UsedRange
    $lastR = $ur.Row + $ur.Rows.Count - 1; $lastC = $ur.Column + $ur.Columns.Count - 1
    for ($r = $fromRow; $r -le $lastR; $r++) {
        $vals = for ($c = 1; $c -le $lastC; $c++) { [string]$ws.Cells.Item($r, $c).Value2 }
        if (($vals -join '').Trim()) { '    ' + ($vals -join ' | ') }
    }
}

$xl = $null; $wb = $null
try {
    $xl = New-Object -ComObject Excel.Application
    $xl.Visible = $false
    $xl.DisplayAlerts = $false
    "Excel version: $($xl.Version) build $($xl.Build)"
    $wb = $xl.Workbooks.Add()
    [void]$wb.VBProject.VBComponents.Import($testPath)
    [void]$wb.VBProject.VBComponents.Import($modPath)
    'Module importiert (Kompilierung erfolgt beim ersten Aufruf).'

    $q = "'" + $wb.Name + "'!"
    function Step($name, $macro, $pick, $answers) {
        $xl.Run($q + 'TSetPick', [string]$pick)
        $xl.Run($q + 'TSetAnswers', [string]$answers)
        $xl.Run($q + 'TClearLog')
        ''
        "=== $name ==="
        try { [void]$xl.Run($q + $macro) } catch { "  !! LAUFZEITFEHLER in ${macro}: $($_.Exception.Message)" }
        "  (Zustand: AutomationSecurity=$($xl.AutomationSecurity), offene Mappen=$($xl.Workbooks.Count), aktiv=$(try{$xl.ActiveWorkbook.Name}catch{'-'}))"
        try { foreach ($m in ($xl.Run($q + 'TGetLog') -split '\|\|')) { if ($m) { "  MSG $m" } } }
        catch { "  !! TGetLog fehlgeschlagen: $($_.Exception.Message)" }
    }

    Step 'Tool_Einrichten' 'Tool_Einrichten' '' ''
    '  Blaetter: ' + (($wb.Worksheets | ForEach-Object { $_.Name }) -join ', ')

    $vorlage = Join-Path $TD 'Vorlage_Kundenliste.xlsx'
    Step 'Schema_Aus_Datei' 'Schema_Aus_Datei' $vorlage ''
    Dump-Sheet $wb.Worksheets.Item('Schema') 1

    $wb.Names.Item('cfgPasswort').RefersToRange.Value2 = 'test123'
    Step 'Vorlage_Schuetzen' 'Vorlage_Schuetzen' $vorlage ''
    $v = $xl.Workbooks.Open($vorlage, 0, $true)
    "  Kontrolle: Blattschutz=$($v.Worksheets.Item(1).ProtectContents) Mappenschutz=$($v.ProtectStructure) A1 gesperrt=$($v.Worksheets.Item(1).Range('A1').Locked) A2 gesperrt=$($v.Worksheets.Item(1).Range('A2').Locked)"
    $v.Close($false)

    $fehler = Join-Path $TD 'Ordner_mit_Fehlern'
    Step 'Schritt 1: Ordner_mit_Fehlern' 'Ordner_Pruefen' $fehler ''
    Dump-Sheet $wb.Worksheets.Item('Inventar') 5
    Step 'Schritt 2 auf Fehler-Ordner (muss blockieren)' 'Ordner_Konsolidieren' '' 'Y'
    "  Dateien im Fehler-Ordner: " + ((Get-ChildItem $fehler -Name) -join ', ')

    $okDir = Join-Path $TD 'Ordner_OK'
    Step 'Schritt 1: Ordner_OK' 'Ordner_Pruefen' $okDir ''
    Dump-Sheet $wb.Worksheets.Item('Inventar') 5
    Step 'Schritt 2: Konsolidieren' 'Ordner_Konsolidieren' '' 'Y'
    $kons = Get-ChildItem $okDir -Filter '_KONSOLIDIERT_*.xlsx' | Select-Object -First 1
    if (-not $kons) { '  !! Keine konsolidierte Datei gefunden'; return }
    "  Konsolidierte Datei: $($kons.Name)"

    # Zuteilung ausfuellen (letzte Zeile bleibt leer -> _NICHT_ZUGETEILT)
    $k = $xl.Workbooks.Open($kons.FullName)
    $ks = $k.Worksheets.Item(1)
    $hr = 5; $zc = 0
    for ($c = 1; $c -le 40; $c++) { if ([string]$ks.Cells.Item($hr, $c).Value2 -eq 'Zuteilung Junior Talent') { $zc = $c } }
    $last = $ks.Cells.Item($ks.Rows.Count, 1).End(-4162).Row
    "  Kopfzeile 5: " + ((1..12 | ForEach-Object { [string]$ks.Cells.Item($hr, $_).Value2 } | Where-Object { $_ }) -join ' | ')
    "  Datenzeilen: $($last - $hr), Zuteilungsspalte: $zc, Label/Stand: $([string]$ks.Range('A2').Value2)"
    $names = @('Anna Muster', 'ben  TESTER', 'Anna muster', 'Ben Tester')
    for ($r = $hr + 1; $r -lt $last; $r++) { $ks.Cells.Item($r, $zc).Value2 = $names[($r - $hr - 1) % $names.Count] }
    $k.Save(); $k.Close($false)

    Step 'Schritt 3: Nach Junior aufteilen' 'Nach_Junior_Aufteilen' '' 'Y,Y,N'
    $out = Get-ChildItem $okDir -Directory -Filter 'Aufteilung_Junior_Talents_*' | Select-Object -First 1
    if ($out) {
        "  Ausgabeordner: $($out.Name)"
        foreach ($f in Get-ChildItem $out.FullName -File) {
            $o = $xl.Workbooks.Open($f.FullName, 0, $true); $os = $o.Worksheets.Item(1)
            $l = $os.Cells.Item($os.Rows.Count, 1).End(-4162).Row
            "    $($f.Name): $($l - 5) Zeile(n)"
            $o.Close($false)
        }
    } else { '  !! Kein Ausgabeordner gefunden' }
}
finally {
    if ($wb) { try { $wb.Close($false) } catch {} }
    if ($xl) {
        try { foreach ($b in @($xl.Workbooks)) { $b.Close($false) } } catch {}
        try { $xl.Quit() } catch {}
        [void][Runtime.InteropServices.Marshal]::ReleaseComObject($xl)
        $xl = $null; $wb = $null; $v = $null; $k = $null; $ks = $null; $o = $null; $os = $null; $b = $null
        [GC]::Collect(); [GC]::WaitForPendingFinalizers(); [GC]::Collect(); [GC]::WaitForPendingFinalizers()
        # Excel writes Trust Center settings on exit: wait for it before restoring
        for ($i = 0; $i -lt 30 -and (Get-Process EXCEL -ErrorAction SilentlyContinue); $i++) { Start-Sleep -Milliseconds 500 }
    }
    if ($null -eq $old) { Remove-ItemProperty $reg -Name AccessVBOM -ErrorAction SilentlyContinue }
    else { Set-ItemProperty $reg -Name AccessVBOM -Value $old -Type DWord }
    ''
    'AccessVBOM wiederhergestellt.'
}
