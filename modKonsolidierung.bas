Attribute VB_Name = "modKonsolidierung"
Option Explicit

'==============================================================================
'  Kundenberater-Dateien: Pruefen, Konsolidieren, nach Junior Talent aufteilen
'  Version 1.0
'
'  Einrichtung (einmalig):
'    1. Neue, leere Excel-Arbeitsmappe oeffnen
'    2. Alt+F11 -> Datei -> Datei importieren -> diese .bas-Datei waehlen
'    3. Makro "Tool_Einrichten" ausfuehren (Cursor hinein, F5)
'    4. Mappe als "Excel-Arbeitsmappe mit Makros (*.xlsm)" speichern
'
'  Oeffentliche Makros (Buttons auf dem Blatt "Steuerung"):
'    Schema_Aus_Datei       - Spaltennamen aus der Vorlage ins Blatt "Schema"
'    Vorlage_Schuetzen      - Blattschutz fuer die Vorlage (Kopfzeile/Layout fix)
'    Ordner_Pruefen         - Schritt 1: Inventar + Schema-Pruefung aller Dateien
'    Ordner_Konsolidieren   - Schritt 2: alle Dateien in eine Datei zusammenfuehren
'    Nach_Junior_Aufteilen  - Schritt 3: pro Junior Talent eine eigene Datei
'
'  Alle Daten bleiben lokal in Excel - es wird nichts ins Internet gesendet.
'==============================================================================

Private Const SH_CTRL As String = "Steuerung"
Private Const SH_SCHEMA As String = "Schema"
Private Const SH_INV As String = "Inventar"
Private Const SH_PROF As String = "Spaltenprofil"
Private Const COL_QUELLE As String = "Quelldatei"
Private Const NICHT_ZUGETEILT As String = "_NICHT_ZUGETEILT"
Private Const DEFAULT_PREFIX As String = "_KONSOLIDIERT_"
Private Const STY_FONT As String = "Arial"
Private Const OUT_HDR_ROW As Long = 5       'Kopfzeile in erzeugten Dateien sowie Inventar/Spaltenprofil

Private mCalc As Long
Private mAutoSec As Long

'==============================================================================
'  EINRICHTUNG
'==============================================================================

Public Sub Tool_Einrichten()
    Dim ws As Worksheet, wsS As Worksheet, wsX As Worksheet
    Dim i As Long, topPos As Double

    Set ws = EnsureSheet(SH_CTRL)
    If Application.WorksheetFunction.CountA(ws.Cells) > 0 Then
        If MsgBox("Das Blatt 'Steuerung' ist bereits eingerichtet." & vbLf & _
                  "Neu aufbauen? Die Einstellungen werden auf Standardwerte zur" & ChrW(252) & "ckgesetzt." & vbLf & _
                  "(Schema, Inventar und Spaltenprofil bleiben erhalten.)", _
                  vbYesNo + vbQuestion) = vbNo Then Exit Sub
    End If

    '--- Hilfsblaetter (Inventar/Spaltenprofil nur formatieren, wenn dort noch keine Pruefung steht)
    Set wsS = EnsureSheet(SH_SCHEMA)
    StyleEmptyInventory EnsureSheet(SH_INV)
    StyleEmptyProfile EnsureSheet(SH_PROF)

    '--- Schema-Blatt
    StyleBase wsS
    wsS.Columns("B").NumberFormat = "@"
    wsS.Range("A1:D1").Value = Array("Nr", "Spaltenname", "Datentyp", "Pflichtfeld")
    StyleHeaderRow wsS.Range("A1:D1")
    wsS.Range("A1:B1").HorizontalAlignment = xlLeft
    wsS.Rows("2:200").RowHeight = 21.75
    wsS.Range("C2:D200").Interior.Color = RGB(245, 245, 220)
    wsS.Columns("A").ColumnWidth = 6
    wsS.Columns("B").ColumnWidth = 40
    wsS.Columns("C").ColumnWidth = 14
    wsS.Columns("D").ColumnWidth = 12
    wsS.Columns("E").ColumnWidth = 3
    wsS.Range("H1").Value = "Liste Datentypen"
    wsS.Range("H2:H5").Value = Application.WorksheetFunction.Transpose(Array("Beliebig", "Text", "Zahl", "Datum"))
    wsS.Range("I1").Value = "Liste Ja/Nein"
    wsS.Range("I2:I3").Value = Application.WorksheetFunction.Transpose(Array("Ja", "Nein"))
    wsS.Range("H1:I5").Font.Size = 8.5
    wsS.Range("H1:I5").Font.Color = RGB(153, 153, 153)
    wsS.Columns("H:I").ColumnWidth = 16
    With wsS.Range("C2:C500").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=$H$2:$H$5"
    End With
    With wsS.Range("D2:D500").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=$I$2:$I$3"
    End With
    wsS.Range("F1").Value = "Datentyp: Beliebig/Text = alles erlaubt, Zahl = nur Zahlen, Datum = nur Datumswerte. " & _
                            "Fehlerwerte (#NV, #WERT! ...) werden immer gemeldet."
    With wsS.Range("F1")
        .Font.Size = 8
        .Font.Italic = True
        .Font.Color = RGB(153, 153, 153)
    End With

    '--- Steuerung
    ws.Cells.Clear
    Do While ws.Shapes.Count > 0
        ws.Shapes(1).Delete
    Loop
    ws.Rows.RowHeight = ws.StandardHeight
    StyleBase ws
    ws.Columns("A").ColumnWidth = 38
    ws.Columns("B").ColumnWidth = 48
    ws.Columns("C").ColumnWidth = 62
    ws.Columns("D").ColumnWidth = 3
    ws.Columns("A").NumberFormat = "@"
    ws.Columns("C").NumberFormat = "@"
    ws.Range("B4,B7:B10,B12,B14,B16:B18").NumberFormat = "@"
    ws.Range("B15").NumberFormat = "dd.mm.yyyy hh:mm:ss"

    'Titel + schwarze Akzentlinie
    ws.Rows(1).RowHeight = 49.5
    ws.Range("A1").Value = "Konsolidierung"
    ws.Range("A1").Font.Size = 22
    ws.Range("A1").Font.Color = RGB(0, 0, 0)
    ws.Rows(2).RowHeight = 1.5
    ws.Range("A2:C2").Interior.Color = RGB(0, 0, 0)

    ws.Range("A3").Value = "Einstellungen"
    SetRow ws, 4, "Blattname in den Dateien", "", "Leer = jeweils das erste Tabellenblatt der Datei"
    SetRow ws, 5, "Kopfzeile (Zeilennummer)", 1, "Zeile mit den Spalten" & ChrW(252) & "berschriften"
    SetRow ws, 6, "Freigegebene Datenzeilen (Vorlage)", 20000, "So viele Zeilen unter der Kopfzeile bleiben beim Blattschutz bearbeitbar"
    SetRow ws, 7, "Passwort Blattschutz", "", "F" & ChrW(252) & "r Vorlage und (optional) die Junior-Dateien. Achtung: steht hier im Klartext"
    SetRow ws, 8, "Gesperrte Spalten in der Vorlage", "", "Spaltennamen mit ; getrennt, die Kundenberater NICHT ausf" & ChrW(252) & "llen d" & ChrW(252) & "rfen (z.B. Zuteilung Junior Talent)"
    SetRow ws, 9, "Spalte f" & ChrW(252) & "r die Zuteilung", "Zuteilung Junior Talent", "Nach dieser Spalte wird in Schritt 3 aufgeteilt"
    SetRow ws, 10, "Pr" & ChrW(228) & "fix konsolidierte Datei", DEFAULT_PREFIX, "Beginnt mit _, damit die Datei im Explorer oben steht. Dateien mit diesem Pr" & ChrW(228) & "fix werden nie mitkonsolidiert"
    SetRow ws, 11, "Junior-Dateien sch" & ChrW(252) & "tzen (Ja/Nein)", "Nein", "Schritt 3: Kopfzeile der erzeugten Dateien sperren (gleiches Passwort)"
    SetRow ws, 12, "Rangfolge Vertraulichkeit (niedrig bis hoch)", "Public;Internal;Confidential;Strictly Confidential", _
           "Neue Dateien bekommen automatisch das h" & ChrW(246) & "chste Label der Quelldateien. Namen mit ; getrennt (Teil des Label-Namens gen" & ChrW(252) & "gt)"
    With ws.Range("B4:B12")
        .Interior.Color = RGB(245, 245, 220)
        .HorizontalAlignment = xlLeft
        .IndentLevel = 1
    End With
    With ws.Range("B11").Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="='" & SH_SCHEMA & "'!$I$2:$I$3"
    End With

    ws.Range("A13").Value = "Status (wird von den Makros geschrieben - nicht " & ChrW(228) & "ndern)"
    SetRow ws, 14, "Zuletzt gepr" & ChrW(252) & "fter Ordner", "", ""
    SetRow ws, 15, "Pr" & ChrW(252) & "fzeitpunkt", "", ""
    SetRow ws, 16, "Pr" & ChrW(252) & "fergebnis", "", "OK / WARNUNG / FEHLER"
    SetRow ws, 17, "Schema bei Pr" & ChrW(252) & "fung", "", "Interne Kontrolle, ob das Schema seit der Pr" & ChrW(252) & "fung ge" & ChrW(228) & "ndert wurde"
    SetRow ws, 18, "Letzte konsolidierte Datei", "", ""
    ws.Range("B14:B18").Font.Color = RGB(102, 102, 102)
    ws.Range("B14:B18").HorizontalAlignment = xlLeft
    ws.Range("B14:B18").IndentLevel = 1

    ws.Range("A20").Value = "So geht's"
    ws.Range("A21").Value = "Einmalig: 'Schema aus Vorlage einlesen', dann im Blatt 'Schema' Datentypen und Pflichtfelder pr" & ChrW(252) & "fen."
    ws.Range("A22").Value = "Einmalig: Passwort eintragen, 'Vorlage sch" & ChrW(252) & "tzen', dann die Vorlage an die Kundenberater verteilen."
    ws.Range("A23").Value = "Schritt 1: 'Ordner pr" & ChrW(252) & "fen' - Ergebnis pro Datei im Blatt 'Inventar', pro Spalte im Blatt 'Spaltenprofil'."
    ws.Range("A24").Value = "Schritt 2: 'Ordner konsolidieren' - erzeugt " & DEFAULT_PREFIX & "....xlsx im gepr" & ChrW(252) & "ften Ordner."
    ws.Range("A25").Value = "Danach in der konsolidierten Datei die Zuteilungsspalte ausf" & ChrW(252) & "llen und speichern."
    ws.Range("A26").Value = "Schritt 3: 'Nach Junior Talent aufteilen' - eine Datei pro Junior Talent in einem neuen Unterordner."
    ws.Range("B12,C4:C18").WrapText = True
    ws.Range("C4:C18").Font.Size = 9
    ws.Range("C4:C18").Font.Color = RGB(153, 153, 153)
    For i = 4 To 26
        ws.Rows(i).AutoFit
        If ws.Rows(i).RowHeight < 21.75 Then ws.Rows(i).RowHeight = 21.75
    Next i
    ws.Rows(19).RowHeight = 14.4
    StyleSection ws.Range("A3:C3")
    StyleSection ws.Range("A13:C13")
    StyleSection ws.Range("A20:C20")

    '--- Namen fuer Einstellungen / Status
    AddName "cfgBlatt", "$B$4"
    AddName "cfgKopfzeile", "$B$5"
    AddName "cfgZeilen", "$B$6"
    AddName "cfgPasswort", "$B$7"
    AddName "cfgGesperrt", "$B$8"
    AddName "cfgZuteilung", "$B$9"
    AddName "cfgPraefix", "$B$10"
    AddName "cfgSchutzAusgabe", "$B$11"
    AddName "cfgLabelRang", "$B$12"
    AddName "stOrdner", "$B$14"
    AddName "stZeit", "$B$15"
    AddName "stErgebnis", "$B$16"
    AddName "stSchema", "$B$17"
    AddName "stKonsDatei", "$B$18"

    '--- Buttons
    topPos = ws.Range("A3").Top
    AddButton ws, topPos, "Schema aus Vorlage einlesen", "Schema_Aus_Datei"
    AddButton ws, topPos + 38, "Vorlage sch" & ChrW(252) & "tzen (Blattschutz)", "Vorlage_Schuetzen"
    AddButton ws, topPos + 96, "Schritt 1:  Ordner pr" & ChrW(252) & "fen", "Ordner_Pruefen"
    AddButton ws, topPos + 134, "Schritt 2:  Ordner konsolidieren", "Ordner_Konsolidieren"
    AddButton ws, topPos + 172, "Schritt 3:  Nach Junior Talent aufteilen", "Nach_Junior_Aufteilen"

    '--- leere Standardblaetter (z.B. "Tabelle1") entfernen, Steuerung nach vorne
    Application.DisplayAlerts = False
    For i = ThisWorkbook.Worksheets.Count To 1 Step -1
        Set wsX = ThisWorkbook.Worksheets(i)
        Select Case wsX.Name
            Case SH_CTRL, SH_SCHEMA, SH_INV, SH_PROF
            Case Else
                If Application.WorksheetFunction.CountA(wsX.Cells) = 0 And wsX.Shapes.Count = 0 Then wsX.Delete
        End Select
    Next i
    Application.DisplayAlerts = True
    If ws.Index <> 1 Then ws.Move Before:=ThisWorkbook.Worksheets(1)
    ws.Activate

    MsgBox "Tool eingerichtet." & vbLf & vbLf & _
           "Bitte jetzt die Mappe als 'Excel-Arbeitsmappe mit Makros (*.xlsm)' speichern." & vbLf & _
           "Danach: 'Schema aus Vorlage einlesen'.", vbInformation
End Sub

'==============================================================================
'  SCHEMA
'==============================================================================

Public Sub Schema_Aus_Datei()
    Dim path As String
    If Not IsSetup() Then Exit Sub
    path = PickFile("Vorlage (oder eine korrekte Beispieldatei) w" & ChrW(228) & "hlen", CStr(Cfg("stOrdner")))
    If Len(path) = 0 Then Exit Sub
    If SchemaFromFile(path, True) Then
        ThisWorkbook.Worksheets(SH_SCHEMA).Activate
        MsgBox "Schema " & ChrW(252) & "bernommen." & vbLf & vbLf & _
               "Bitte im Blatt 'Schema' die Spalten 'Datentyp' und 'Pflichtfeld' pr" & ChrW(252) & "fen und anpassen.", vbInformation
    End If
End Sub

Private Function SchemaFromFile(ByVal path As String, ByVal askOverwrite As Boolean) As Boolean
    Dim wb As Workbook, ws As Worksheet, wsS As Worksheet, wasOpen As Boolean
    Dim hr As Long, lastCol As Long, c As Long, nf As String, typ As String, msg As String

    Set wsS = ThisWorkbook.Worksheets(SH_SCHEMA)
    If askOverwrite And wsS.Cells(wsS.Rows.Count, 2).End(xlUp).Row > 1 Then
        If MsgBox("Im Blatt 'Schema' sind schon Spalten hinterlegt. " & ChrW(220) & "berschreiben?", _
                  vbYesNo + vbQuestion) = vbNo Then Exit Function
    End If

    AppFast
    On Error GoTo Fehler
    Set wb = OpenSource(path, wasOpen)
    Set ws = GetDataSheet(wb)
    If ws Is Nothing Then Err.Raise vbObjectError + 1, , "Tabellenblatt '" & CStr(Cfg("cfgBlatt")) & "' nicht gefunden."
    hr = HeaderRow()
    lastCol = LastHeaderCol(ws, hr)
    If lastCol = 0 Then Err.Raise vbObjectError + 2, , "In Zeile " & hr & " stehen keine Spalten" & ChrW(252) & "berschriften."

    wsS.Range("A2:D" & wsS.Rows.Count).ClearContents
    For c = 1 To lastCol
        nf = LCase$(CStr(ws.Cells(hr + 1, c).NumberFormat))
        If InStr(nf, "yy") > 0 Or InStr(nf, "dd") > 0 Or InStr(nf, "mmm") > 0 Then
            typ = "Datum"
        Else
            typ = "Beliebig"
        End If
        wsS.Cells(c + 1, 1).Value = c
        wsS.Cells(c + 1, 2).Value = NormHeader(ws.Cells(hr, c).Value)
        wsS.Cells(c + 1, 3).Value = typ
        wsS.Cells(c + 1, 4).Value = "Nein"
    Next c

    CloseSource wb, wasOpen
    AppRestore
    SchemaFromFile = True
    Exit Function

Fehler:
    msg = Err.Description
    CloseSource wb, wasOpen
    AppRestore
    MsgBox "Schema konnte nicht gelesen werden:" & vbLf & msg, vbCritical
End Function

Private Function LoadSchema(ByRef sNames() As String, ByRef sTypes() As String, ByRef sReq() As Boolean) As Long
    Dim ws As Worksheet, r As Long, n As Long, lastR As Long
    Set ws = ThisWorkbook.Worksheets(SH_SCHEMA)
    lastR = ws.Cells(ws.Rows.Count, 2).End(xlUp).Row
    If lastR < 2 Then Exit Function
    ReDim sNames(1 To lastR - 1)
    ReDim sTypes(1 To lastR - 1)
    ReDim sReq(1 To lastR - 1)
    For r = 2 To lastR
        n = n + 1
        sNames(n) = NormHeader(ws.Cells(r, 2).Value)
        sTypes(n) = LCase$(Trim$(CStr(ws.Cells(r, 3).Value)))
        If Len(sTypes(n)) = 0 Then sTypes(n) = "beliebig"
        sReq(n) = (LCase$(Trim$(CStr(ws.Cells(r, 4).Value))) = "ja")
    Next r
    LoadSchema = n
End Function

Private Function SchemaSignature(sNames() As String, sTypes() As String, sReq() As Boolean, ByVal n As Long) As String
    Dim c As Long, s As String
    For c = 1 To n
        s = s & sNames(c) & "~" & sTypes(c) & "~" & IIf(sReq(c), "J", "N") & "|"
    Next c
    SchemaSignature = s
End Function

'==============================================================================
'  VORLAGE SCHUeTZEN
'==============================================================================

Public Sub Vorlage_Schuetzen()
    Dim path As String, wb As Workbook, ws As Worksheet, wasOpen As Boolean
    Dim pw As String, hr As Long, lastCol As Long, nRows As Long, c As Long, msg As String
    Dim sNames() As String, sTypes() As String, sReq() As Boolean, nCols As Long
    Dim nm As Variant, nVal As Long, report As String, nLocked As Long

    If Not IsSetup() Then Exit Sub
    pw = CStr(Cfg("cfgPasswort"))
    If Len(pw) = 0 Then
        If MsgBox("Im Blatt 'Steuerung' ist kein Passwort hinterlegt." & vbLf & _
                  "Ohne Passwort kann jeder den Blattschutz mit einem Klick aufheben." & vbLf & vbLf & _
                  "Trotzdem ohne Passwort sch" & ChrW(252) & "tzen?", vbYesNo + vbExclamation) = vbNo Then Exit Sub
    End If
    path = PickFile("Vorlage w" & ChrW(228) & "hlen, die gesch" & ChrW(252) & "tzt werden soll (die Datei wird ver" & ChrW(228) & "ndert und gespeichert!)", _
                    CStr(Cfg("stOrdner")))
    If Len(path) = 0 Then Exit Sub
    nRows = NzLong(Cfg("cfgZeilen"), 20000)
    If nRows < 1 Then nRows = 20000

    AppFast
    On Error GoTo Fehler
    Set wb = FindOpenWorkbook(path)
    wasOpen = Not (wb Is Nothing)
    If wb Is Nothing Then
        Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=False, AddToMru:=False)
    End If
    If wb.ReadOnly Then Err.Raise vbObjectError + 30, , "Die Datei ist schreibgesch" & ChrW(252) & "tzt oder gerade von jemand anderem ge" & ChrW(246) & "ffnet."
    Set ws = GetDataSheet(wb)
    If ws Is Nothing Then Err.Raise vbObjectError + 31, , "Tabellenblatt '" & CStr(Cfg("cfgBlatt")) & "' nicht gefunden."

    'vorhandenen Schutz aufheben (gleiches Passwort)
    If wb.ProtectStructure Then wb.Unprotect Password:=pw
    If ws.ProtectContents Then ws.Unprotect Password:=pw

    hr = HeaderRow()
    lastCol = LastHeaderCol(ws, hr)
    If lastCol = 0 Then Err.Raise vbObjectError + 32, , "In Zeile " & hr & " stehen keine Spalten" & ChrW(252) & "berschriften."
    If hr + nRows > ws.Rows.Count Then nRows = ws.Rows.Count - hr

    '1) alles sperren, Datenbereich freigeben
    ws.Cells.Locked = True
    ws.Range(ws.Cells(hr + 1, 1), ws.Cells(hr + nRows, lastCol)).Locked = False

    '2) Spalten, die Berater nicht ausfuellen sollen, wieder sperren
    For Each nm In Split(CStr(Cfg("cfgGesperrt")), ";")
        If Len(CleanText(CStr(nm))) > 0 Then
            c = FindHeaderCol(ws, hr, lastCol, CStr(nm))
            If c = 0 Then
                report = report & vbLf & "Spalte zum Sperren nicht gefunden: " & CleanText(CStr(nm))
            Else
                ws.Range(ws.Cells(hr + 1, c), ws.Cells(hr + nRows, c)).Locked = True
                nLocked = nLocked + 1
            End If
        End If
    Next nm

    '3) Datenueberpruefung fuer Datum-/Zahl-Spalten laut Schema (nur wo noch keine existiert)
    nCols = LoadSchema(sNames, sTypes, sReq)
    For c = 1 To MinL(nCols, lastCol)
        If StrComp(NormHeader(ws.Cells(hr, c).Value), sNames(c), vbTextCompare) = 0 Then
            If sTypes(c) = "datum" Or sTypes(c) = "zahl" Then
                If Not HasValidation(ws.Cells(hr + 1, c)) Then
                    AddTypeValidation ws.Range(ws.Cells(hr + 1, c), ws.Cells(hr + nRows, c)), sTypes(c)
                    nVal = nVal + 1
                End If
            End If
        End If
    Next c

    '4) Blatt und Mappenstruktur schuetzen
    ws.Protect Password:=pw, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               AllowFormattingCells:=False, AllowFormattingColumns:=True, AllowFormattingRows:=True, _
               AllowInsertingColumns:=False, AllowInsertingRows:=False, AllowInsertingHyperlinks:=False, _
               AllowDeletingColumns:=False, AllowDeletingRows:=False, _
               AllowSorting:=True, AllowFiltering:=True, AllowUsingPivotTables:=False
    wb.Protect Password:=pw, Structure:=True
    wb.Save
    If Not wasOpen Then wb.Close SaveChanges:=False
    AppRestore

    MsgBox "Vorlage gesch" & ChrW(252) & "tzt und gespeichert:" & vbLf & path & vbLf & vbLf & _
           "- Kopfzeile und alles au" & ChrW(223) & "erhalb von " & ColLetter(1) & (hr + 1) & ":" & ColLetter(lastCol) & (hr + nRows) & " gesperrt" & vbLf & _
           "- Spalten einf" & ChrW(252) & "gen/l" & ChrW(246) & "schen, Zeilen einf" & ChrW(252) & "gen/l" & ChrW(246) & "schen, Bl" & ChrW(228) & "tter " & ChrW(228) & "ndern: nicht m" & ChrW(246) & "glich" & vbLf & _
           "- Zus" & ChrW(228) & "tzlich gesperrte Spalten: " & nLocked & vbLf & _
           "- Neue Daten" & ChrW(252) & "berpr" & ChrW(252) & "fungen (Datum/Zahl): " & nVal & report, vbInformation
    Exit Sub

Fehler:
    msg = Err.Description
    If Not wasOpen Then CloseSource wb, False
    AppRestore
    MsgBox "Vorlage konnte nicht gesch" & ChrW(252) & "tzt werden:" & vbLf & msg & vbLf & vbLf & _
           "(Falls die Datei schon gesch" & ChrW(252) & "tzt war: stimmt das Passwort im Blatt 'Steuerung'?)", vbCritical
End Sub

Private Function HasValidation(ByVal cell As Range) As Boolean
    Dim t As Long
    On Error Resume Next
    t = cell.Validation.Type
    HasValidation = (Err.Number = 0)
    Err.Clear
End Function

Private Sub AddTypeValidation(ByVal rng As Range, ByVal typ As String)
    rng.Validation.Delete
    If typ = "datum" Then
        rng.Validation.Add Type:=xlValidateDate, AlertStyle:=xlValidAlertStop, _
                           Operator:=xlGreaterEqual, Formula1:="1"
        rng.Validation.ErrorMessage = "Bitte ein g" & ChrW(252) & "ltiges Datum eingeben (z.B. 31.12.2026)."
    Else
        rng.Validation.Add Type:=xlValidateDecimal, AlertStyle:=xlValidAlertStop, _
                           Operator:=xlBetween, Formula1:="-1000000000000", Formula2:="1000000000000"
        rng.Validation.ErrorMessage = "Bitte eine Zahl eingeben."
    End If
    rng.Validation.ErrorTitle = "Ung" & ChrW(252) & "ltige Eingabe"
    rng.Validation.IgnoreBlank = True
End Sub

'==============================================================================
'  SCHRITT 1: ORDNER PRUeFEN / INVENTARISIEREN
'==============================================================================

Public Sub Ordner_Pruefen()
    Dim folder As String
    If Not IsSetup() Then Exit Sub
    folder = PickFolder("Schritt 1: Ordner mit den Kundenberater-Dateien w" & ChrW(228) & "hlen", CStr(Cfg("stOrdner")))
    If Len(folder) = 0 Then Exit Sub
    RunCheck folder
End Sub

Private Function RunCheck(ByVal folder As String) As String
    Dim files() As String, nFiles As Long, i As Long
    Dim sNames() As String, sTypes() As String, sReq() As Boolean, nCols As Long
    Dim wsInv As Worksheet, wsProf As Worksheet, profSub As String
    Dim wb As Workbook, ws As Worksheet, wasOpen As Boolean
    Dim status As String, details As String, nData As Long, nHdr As Long, errMsg As String
    Dim worst As String, cntOk As Long, cntWarn As Long, cntErr As Long, totalRows As Long
    Dim fso As Object, fName As String, shName As String, msg As String
    Dim lblId As String, lblSite As String, lblName As String, lblBits As Long, lblTxt As String
    Dim lblCount As Object, lk As Variant
    Dim matRows As Collection, detRows As Collection, mTxt() As String, mSt() As String
    Dim notes As String, notesSt As String

    nFiles = ListSourceFiles(folder, files)
    If nFiles = 0 Then
        MsgBox "Im Ordner wurden keine Excel-Dateien (.xlsx/.xlsm) gefunden:" & vbLf & folder, vbExclamation
        Exit Function
    End If

    nCols = LoadSchema(sNames, sTypes, sReq)
    If nCols = 0 Then
        If MsgBox("Im Blatt 'Schema' ist noch kein Soll-Schema hinterlegt." & vbLf & vbLf & _
                  "Spalten aus der ersten Datei " & ChrW(252) & "bernehmen?" & vbLf & files(1) & vbLf & vbLf & _
                  "(Besser: 'Nein' und vorher 'Schema aus Vorlage einlesen' mit der Original-Vorlage.)", _
                  vbYesNo + vbQuestion) = vbNo Then Exit Function
        If Not SchemaFromFile(files(1), False) Then Exit Function
        nCols = LoadSchema(sNames, sTypes, sReq)
        If nCols = 0 Then Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set wsInv = ThisWorkbook.Worksheets(SH_INV)
    Set wsProf = ThisWorkbook.Worksheets(SH_PROF)
    PrepareSheet wsInv, "Inventar", "Ordner: " & folder & "  " & ChrW(183) & "  gepr" & ChrW(252) & "ft am " & Format$(Now, "dd\.mm\.yyyy hh:nn"), Array("Nr", "Datei", "Ge" & ChrW(228) & "ndert am", "Tabellenblatt", "Vertraulichkeit", "Spalten", "Datenzeilen", "Status", "Details"), _
                 Array("B", "D", "E", "H", "I")
    profSub = "Ordner: " & folder & "  " & ChrW(183) & "  gepr" & ChrW(252) & "ft am " & Format$(Now, "dd\.mm\.yyyy hh:nn")
    wsInv.Columns("C").NumberFormat = "dd.mm.yyyy hh:mm:ss"
    Set matRows = New Collection
    Set detRows = New Collection
    worst = "OK"
    Set lblCount = CreateObject("Scripting.Dictionary")

    'Status ungueltig machen, bis die Pruefung durch ist
    SetCfg "stErgebnis", ""
    SetCfg "stOrdner", folder

    AppFast
    On Error GoTo Fehler
    For i = 1 To nFiles
        fName = fso.GetFileName(files(i))
        Application.StatusBar = "Schritt 1 - pr" & ChrW(252) & "fe Datei " & i & " von " & nFiles & ": " & fName
        status = "OK": details = "": nData = 0: nHdr = 0: shName = "": lblTxt = "?"
        notes = "": notesSt = ""
        ReDim mTxt(1 To nCols)
        ReDim mSt(1 To nCols)
        Set wb = Nothing: Set ws = Nothing

        On Error Resume Next
        Set wb = OpenSource(files(i), wasOpen)
        errMsg = Err.Description
        Err.Clear
        On Error GoTo Fehler

        If wb Is Nothing Then
            Escalate status, "FEHLER"
            AddDetail details, "Datei l" & ChrW(228) & "sst sich nicht " & ChrW(246) & "ffnen (evtl. verschl" & ChrW(252) & "sseltes Label ohne Berechtigung): " & errMsg
            AddNote notes, notesSt, "FEHLER", "Datei l" & ChrW(228) & "sst sich nicht " & ChrW(246) & "ffnen"
        Else
            ReadLabel wb, lblId, lblSite, lblName, lblBits
            lblTxt = LabelText(lblId, lblName, lblBits)
            Set ws = GetDataSheet(wb)
            If ws Is Nothing Then
                Escalate status, "FEHLER"
                AddDetail details, "Tabellenblatt '" & CStr(Cfg("cfgBlatt")) & "' fehlt"
                AddNote notes, notesSt, "FEHLER", "Tabellenblatt '" & CStr(Cfg("cfgBlatt")) & "' fehlt"
            Else
                shName = ws.Name
                CheckSheet ws, sNames, sTypes, sReq, nCols, status, details, nData, nHdr, fName, _
                           mTxt, mSt, notes, notesSt, detRows
            End If
            CloseSource wb, wasOpen
            Set wb = Nothing
        End If

        If status <> "FEHLER" And nData = 0 Then
            Escalate status, "WARNUNG"
            AddDetail details, "Keine Datenzeilen ausgef" & ChrW(252) & "llt"
            AddNote notes, notesSt, "WARNUNG", "Keine Datenzeilen ausgef" & ChrW(252) & "llt"
        End If
        matRows.Add Array(fName, status, mTxt, mSt, notes, notesSt)

        wsInv.Cells(OUT_HDR_ROW + i, 1).Resize(1, 9).Value = Array(i, fName, FileDateTime(files(i)), shName, lblTxt, nHdr, nData, status, details)
        wsInv.Cells(OUT_HDR_ROW + i, 8).Interior.Color = StatusColor(status)
        lblCount(lblTxt) = lblCount(lblTxt) + 1
        totalRows = totalRows + nData
        Select Case status
            Case "OK": cntOk = cntOk + 1
            Case "WARNUNG": cntWarn = cntWarn + 1
            Case Else: cntErr = cntErr + 1
        End Select
        Escalate worst, status
    Next i

    Application.StatusBar = "Schritt 1 - schreibe Spaltenprofil ..."
    BuildProfileSheet wsProf, profSub, sNames, nCols, matRows, detRows
    FinishSheet wsInv, OUT_HDR_ROW + nFiles, 9
    wsInv.Columns("I").ColumnWidth = 100
    wsInv.Range(wsInv.Cells(OUT_HDR_ROW + 1, 9), wsInv.Cells(OUT_HDR_ROW + nFiles, 9)).WrapText = True
    For i = OUT_HDR_ROW + 1 To OUT_HDR_ROW + nFiles
        wsInv.Rows(i).AutoFit
        If wsInv.Rows(i).RowHeight < 21.75 Then wsInv.Rows(i).RowHeight = 21.75
    Next i
    AppRestore

    SetCfg "stOrdner", folder
    SetCfg "stZeit", Now
    SetCfg "stSchema", SchemaSignature(sNames, sTypes, sReq, nCols)
    SetCfg "stErgebnis", worst
    wsInv.Activate

    msg = "Gepr" & ChrW(252) & "ft: " & nFiles & " Dateien mit insgesamt " & totalRows & " Datenzeilen." & vbLf & vbLf & _
          "OK: " & cntOk & vbLf & "Warnungen: " & cntWarn & vbLf & "Fehler: " & cntErr & vbLf & vbLf & _
          "Vertraulichkeit:" & vbLf
    For Each lk In lblCount.Keys
        msg = msg & "   " & lk & ": " & lblCount(lk) & " Datei(en)" & vbLf
    Next lk
    msg = msg & vbLf
    Select Case worst
        Case "OK"
            msg = msg & "Alle Dateien haben dasselbe Schema. Schritt 2 (Konsolidieren) ist freigegeben."
        Case "WARNUNG"
            msg = msg & "Die Spaltenstruktur ist " & ChrW(252) & "berall gleich, es gibt aber Hinweise " & _
                        "(Datentypen, Pflichtfelder, leere Dateien) - siehe Bl" & ChrW(228) & "tter 'Inventar' und 'Spaltenprofil'." & vbLf & _
                        "Konsolidieren ist nach R" & ChrW(252) & "ckfrage m" & ChrW(246) & "glich."
        Case Else
            msg = msg & "Mindestens eine Datei weicht vom Schema ab - siehe Bl" & ChrW(228) & "tter 'Inventar' und 'Spaltenprofil'." & vbLf & _
                        "Konsolidieren ist gesperrt, bis alle Fehler behoben sind."
    End Select
    MsgBox msg, IIf(worst = "FEHLER", vbExclamation, vbInformation), "Schritt 1: Pr" & ChrW(252) & "fung"
    RunCheck = worst
    Exit Function

Fehler:
    errMsg = Err.Description
    CloseSource wb, wasOpen
    AppRestore
    MsgBox "Unerwarteter Fehler bei der Pr" & ChrW(252) & "fung (Datei " & fName & "):" & vbLf & errMsg, vbCritical
    RunCheck = "FEHLER"
End Function

Private Sub CheckSheet(ByVal ws As Worksheet, sNames() As String, sTypes() As String, sReq() As Boolean, _
                       ByVal nCols As Long, ByRef status As String, ByRef details As String, _
                       ByRef nData As Long, ByRef nHdr As Long, ByVal fName As String, _
                       mTxt() As String, mSt() As String, ByRef notes As String, ByRef notesSt As String, _
                       ByVal detRows As Collection)
    'mTxt/mSt: Kurztext und Status pro Soll-Spalte (Matrix im Spaltenprofil)
    'notes/notesSt: Befunde, die keiner Soll-Spalte zugeordnet sind
    'detRows: eine Detailzeile pro Spalte (Soll-Spalten und zusaetzliche Spalten)
    Dim hr As Long, c As Long, r As Long, maxC As Long, h As String, k As Long
    Dim lastRow As Long, lastCol As Long, arr As Variant, maxRows As Long, beyond As Long
    Dim cnt() As Long, viol() As Long, missReq() As Long, ex() As String, exReq() As String
    Dim hdrFound() As String, dTxt() As String, d() As Variant, txt As String

    hr = HeaderRow()
    nHdr = LastHeaderCol(ws, hr)
    maxC = MaxL(nHdr, nCols)
    ReDim hdrFound(1 To maxC)
    ReDim dTxt(1 To nCols)

    '--- 1. Struktur: Anzahl, Namen und Reihenfolge der Spalten
    If nHdr <> nCols Then
        Escalate status, "FEHLER"
        AddDetail details, "Spaltenanzahl " & nHdr & " statt " & nCols
        AddNote notes, notesSt, "FEHLER", "Spaltenanzahl " & nHdr & " statt " & nCols
    End If
    For c = 1 To maxC
        h = NormHeader(ws.Cells(hr, c).Value)
        hdrFound(c) = h
        If c > nCols Then
            Escalate status, "FEHLER"
            txt = "Zus" & ChrW(228) & "tzliche Spalte " & ColLetter(c) & ": """ & h & """"
            AddDetail details, txt
            AddNote notes, notesSt, "FEHLER", txt
        ElseIf StrComp(h, sNames(c), vbTextCompare) <> 0 Then
            Escalate status, "FEHLER"
            If Len(h) = 0 Then
                AddDetail details, "Spalte " & ColLetter(c) & " fehlt/leer, erwartet: """ & sNames(c) & """"
                AddColFinding mTxt, mSt, dTxt, c, "FEHLER", "Spalte fehlt", _
                              "Spalte " & ColLetter(c) & " fehlt oder hat keine " & ChrW(220) & "berschrift"
            Else
                AddDetail details, "Spalte " & ColLetter(c) & ": """ & h & """ statt """ & sNames(c) & """"
                AddColFinding mTxt, mSt, dTxt, c, "FEHLER", "hei" & ChrW(223) & "t """ & h & """", _
                              "Spalte " & ColLetter(c) & " hei" & ChrW(223) & "t """ & h & """ statt """ & sNames(c) & """"
            End If
        End If
    Next c

    '--- 2. Daten: Typen, Pflichtfelder, Daten ausserhalb des Bereichs
    ReDim cnt(1 To nCols, 1 To 6)
    ReDim viol(1 To nCols)
    ReDim missReq(1 To nCols)
    ReDim ex(1 To nCols)
    ReDim exReq(1 To nCols)

    lastRow = LastUsedRow(ws)
    If lastRow > hr Then
        lastCol = LastUsedCol(ws)
        If lastCol > nCols Then
            If Application.WorksheetFunction.CountA(ws.Range(ws.Cells(hr + 1, nCols + 1), ws.Cells(lastRow, lastCol))) > 0 Then
                Escalate status, "FEHLER"
                txt = "Daten rechts neben der letzten Spalte (bis Spalte " & ColLetter(lastCol) & ")"
                AddDetail details, txt
                AddNote notes, notesSt, "FEHLER", txt
            End If
        End If

        maxRows = NzLong(Cfg("cfgZeilen"), 0)
        arr = ReadBlock(ws.Range(ws.Cells(hr + 1, 1), ws.Cells(lastRow, nCols)))
        For r = 1 To UBound(arr, 1)
            If Not RowIsEmpty(arr, r, nCols) Then
                nData = nData + 1
                If maxRows > 0 And r > maxRows Then beyond = beyond + 1
                For c = 1 To nCols
                    k = KindIndex(ValueKind(arr(r, c)))
                    cnt(c, k) = cnt(c, k) + 1
                    If k = 6 Then           'leer
                        If sReq(c) Then
                            missReq(c) = missReq(c) + 1
                            If missReq(c) <= 3 Then exReq(c) = AppendEx(exReq(c), ColLetter(c) & (hr + r))
                        End If
                    ElseIf Not TypeOk(k, sTypes(c)) Then
                        viol(c) = viol(c) + 1
                        If viol(c) <= 3 Then ex(c) = AppendEx(ex(c), ColLetter(c) & (hr + r))
                    End If
                Next c
            End If
        Next r

        For c = 1 To nCols
            If viol(c) > 0 Then
                Escalate status, "WARNUNG"
                AddDetail details, """" & sNames(c) & """: " & viol(c) & " Wert(e) mit falschem Typ oder Fehlerwert " & _
                                   "(Soll: " & StrConv(sTypes(c), vbProperCase) & "), z.B. " & ex(c)
                AddColFinding mTxt, mSt, dTxt, c, "WARNUNG", _
                              viol(c) & "x falscher Typ: " & ex(c) & IIf(viol(c) > 3, ", ...", ""), _
                              viol(c) & " Wert(e) mit falschem Typ oder Fehlerwert (Soll: " & _
                              StrConv(sTypes(c), vbProperCase) & "), z.B. " & ex(c)
            End If
            If missReq(c) > 0 Then
                Escalate status, "WARNUNG"
                AddDetail details, """" & sNames(c) & """: Pflichtfeld in " & missReq(c) & " Zeile(n) leer, z.B. " & exReq(c)
                AddColFinding mTxt, mSt, dTxt, c, "WARNUNG", _
                              missReq(c) & "x leer (Pflicht): " & exReq(c) & IIf(missReq(c) > 3, ", ...", ""), _
                              "Pflichtfeld in " & missReq(c) & " Zeile(n) leer, z.B. " & exReq(c)
            End If
        Next c
        If beyond > 0 Then
            Escalate status, "WARNUNG"
            txt = beyond & " Datenzeile(n) unterhalb der freigegebenen " & maxRows & " Zeilen"
            AddDetail details, txt
            AddNote notes, notesSt, "WARNUNG", txt
        End If
    End If

    '--- 3. Blattschutz noch aktiv? (zuletzt, damit inhaltliche Befunde vorne stehen)
    If Len(CStr(Cfg("cfgPasswort"))) > 0 And Not ws.ProtectContents Then
        Escalate status, "WARNUNG"
        AddDetail details, "Blattschutz ist nicht (mehr) aktiv"
        AddNote notes, notesSt, "WARNUNG", "Blattschutz ist nicht (mehr) aktiv"
    End If

    '--- 4. Detailzeilen fuers Spaltenprofil
    For c = 1 To maxC
        ReDim d(1 To 14)
        d(1) = fName
        d(2) = c
        d(4) = hdrFound(c)
        If c <= nCols Then
            d(3) = sNames(c)
            If Len(mSt(c)) = 0 Then d(5) = "OK" Else d(5) = mSt(c)
            d(6) = dTxt(c)
            d(7) = StrConv(sTypes(c), vbProperCase)
            d(8) = DominantKind(cnt, c)
            For k = 1 To 6
                d(8 + k) = cnt(c, k)
            Next k
        Else
            d(3) = "(keine)"
            d(5) = "FEHLER"
            d(6) = "Zus" & ChrW(228) & "tzliche Spalte " & ColLetter(c) & ", nicht in der Vorlage"
        End If
        detRows.Add d
    Next c
End Sub

Private Sub AddColFinding(mTxt() As String, mSt() As String, dTxt() As String, ByVal c As Long, _
                          ByVal sev As String, ByVal shortTxt As String, ByVal longTxt As String)
    If Len(mTxt(c)) > 0 Then mTxt(c) = mTxt(c) & vbLf
    mTxt(c) = mTxt(c) & shortTxt
    AddDetail dTxt(c), longTxt
    Escalate mSt(c), sev
End Sub

Private Sub AddNote(ByRef notes As String, ByRef notesSt As String, ByVal sev As String, ByVal txt As String)
    If Len(notes) > 0 Then notes = notes & vbLf
    notes = notes & txt
    Escalate notesSt, sev
End Sub

'Blatt "Spaltenprofil": oben Matrix Datei x Spalte (nur Probleme, farbig), darunter Details pro Spalte
Private Sub BuildProfileSheet(ByVal ws As Worksheet, ByVal subtitle As String, sNames() As String, _
                              ByVal nCols As Long, ByVal matRows As Collection, ByVal detRows As Collection)
    Const DET_COLS As Long = 14
    Dim mC As Long, nC As Long, nM As Long, nD As Long, i As Long, c As Long, h As Long
    Dim dSec As Long, dHdr As Long, arr() As Variant, it As Variant, txts As Variant, sts As Variant
    Dim rng As Range

    h = OUT_HDR_ROW
    mC = nCols + 3                  'Datei | Status | Soll-Spalten ... | Weitere Befunde
    nC = MaxL(mC, DET_COLS)
    nM = matRows.Count
    nD = detRows.Count

    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    ws.Rows.RowHeight = ws.StandardHeight
    StyleBase ws
    WriteTitleBlock ws, "Spaltenprofil", subtitle, nC
    With ws.Range("A4")
        .Value = ChrW(220) & "bersicht: eine Zeile pro Datei, eine Spalte pro Spalte der Vorlage. Leere Zelle = in Ordnung. Details pro Spalte weiter unten."
        .Font.Size = 8.5
        .Font.Color = RGB(102, 102, 102)
        .WrapText = False
    End With

    '--- Matrix
    ReDim arr(1 To 1, 1 To mC)
    arr(1, 1) = "Datei": arr(1, 2) = "Status": arr(1, mC) = "Weitere Befunde"
    For c = 1 To nCols
        arr(1, c + 2) = sNames(c)
    Next c
    ws.Range(ws.Cells(h, 1), ws.Cells(h + MaxL(nM, 1), mC)).NumberFormat = "@"
    ws.Cells(h, 1).Resize(1, mC).Value = arr
    StyleHeaderRow ws.Range(ws.Cells(h, 1), ws.Cells(h, mC))

    If nM > 0 Then
        ReDim arr(1 To nM, 1 To mC)
        For i = 1 To nM
            it = matRows(i)
            txts = it(2)
            arr(i, 1) = it(0)
            arr(i, 2) = it(1)
            For c = 1 To nCols
                arr(i, c + 2) = txts(c)
            Next c
            arr(i, mC) = it(4)
        Next i
        Set rng = ws.Range(ws.Cells(h + 1, 1), ws.Cells(h + nM, mC))
        rng.Value = arr
        StyleBodyRows rng
        rng.HorizontalAlignment = xlLeft
        rng.IndentLevel = 1
        ws.Range(ws.Cells(h + 1, 3), ws.Cells(h + nM, mC)).WrapText = True
        For i = 1 To nM
            it = matRows(i)
            sts = it(3)
            ws.Cells(h + i, 2).Interior.Color = StatusColor(CStr(it(1)))
            For c = 1 To nCols
                If Len(sts(c)) > 0 Then ws.Cells(h + i, c + 2).Interior.Color = StatusColor(sts(c))
            Next c
            If Len(it(5)) > 0 Then ws.Cells(h + i, mC).Interior.Color = StatusColor(CStr(it(5)))
        Next i
    End If

    '--- Details pro Spalte
    dSec = h + MaxL(nM, 1) + 2
    dHdr = dSec + 1
    ws.Cells(dSec, 1).Value = "Details pro Spalte"
    StyleSection ws.Range(ws.Cells(dSec, 1), ws.Cells(dSec, DET_COLS))
    ws.Cells(dHdr, 1).Resize(1, DET_COLS).Value = Array("Datei", "Nr", "Spalte (Soll)", "Spalte (Datei)", "Status", "Befund", _
                                                        "Soll-Typ", "Erkannter Typ", "Text", "Zahl", "Datum", "Ja/Nein", "Fehlerwerte", "Leer")
    StyleHeaderRow ws.Range(ws.Cells(dHdr, 1), ws.Cells(dHdr, DET_COLS))
    If nD > 0 Then
        ReDim arr(1 To nD, 1 To DET_COLS)
        For i = 1 To nD
            it = detRows(i)
            For c = 1 To DET_COLS
                arr(i, c) = it(c)
            Next c
        Next i
        ws.Range(ws.Cells(dHdr + 1, 1), ws.Cells(dHdr + nD, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(dHdr + 1, 2), ws.Cells(dHdr + nD, 2)).NumberFormat = "0"
        Set rng = ws.Range(ws.Cells(dHdr + 1, 1), ws.Cells(dHdr + nD, DET_COLS))
        rng.Value = arr
        StyleBodyRows rng
        AlignColumns rng
        ws.Range(ws.Cells(dHdr + 1, 6), ws.Cells(dHdr + nD, 6)).WrapText = True
        For i = 1 To nD
            If arr(i, 5) <> "OK" Then ws.Cells(dHdr + i, 5).Interior.Color = StatusColor(CStr(arr(i, 5)))
        Next i
    End If
    ws.Range(ws.Cells(dHdr, 1), ws.Cells(dHdr + MaxL(nD, 1), DET_COLS)).AutoFilter

    '--- Spaltenbreiten und Zeilenhoehen
    ws.Range(ws.Cells(h, 1), ws.Cells(dHdr + MaxL(nD, 1), nC)).Columns.AutoFit
    For c = 1 To nC
        If c = 1 Then
            If ws.Columns(c).ColumnWidth > 45 Then ws.Columns(c).ColumnWidth = 45
        ElseIf ws.Columns(c).ColumnWidth > 28 Then
            ws.Columns(c).ColumnWidth = 28
        End If
        If ws.Columns(c).ColumnWidth < 10 Then ws.Columns(c).ColumnWidth = 10
    Next c
    If nM > 0 Then AutoFitRowsMin ws, h + 1, h + nM
    If nD > 0 Then AutoFitRowsMin ws, dHdr + 1, dHdr + nD
    FreezeBelow ws, 0, 1            'Spalte "Datei" bleibt beim Blaettern nach rechts stehen
End Sub

Private Function NeedsPlaceholder(ByVal ws As Worksheet, ByVal title As String, ByVal keyCol As Long) As Boolean
    'Platzhalter, solange keine Pruefergebnisse drinstehen (leer, alter Aufbau oder nur Platzhalter);
    'echte Pruefergebnisse bleiben stehen
    NeedsPlaceholder = (CStr(ws.Range("A1").Value) <> title) Or _
                       (Len(CStr(ws.Cells(OUT_HDR_ROW + 1, keyCol).Value)) = 0)
End Function

Private Sub StyleEmptyInventory(ByVal ws As Worksheet)
    Dim w As Variant, c As Long
    If Not NeedsPlaceholder(ws, "Inventar", 2) Then Exit Sub
    PrepareSheet ws, "Inventar", "Noch keine Pr" & ChrW(252) & "fung  " & ChrW(183) & "  'Schritt 1: Ordner pr" & ChrW(252) & "fen' auf dem Blatt 'Steuerung' starten", _
                 Array("Nr", "Datei", "Ge" & ChrW(228) & "ndert am", "Tabellenblatt", "Vertraulichkeit", "Spalten", "Datenzeilen", "Status", "Details"), _
                 Array("B", "D", "E", "H", "I")
    StyleHeaderRow ws.Range(ws.Cells(OUT_HDR_ROW, 1), ws.Cells(OUT_HDR_ROW, 9))
    w = Array(6, 34, 18, 18, 22, 9, 11, 12, 100)
    For c = 1 To 9
        ws.Columns(c).ColumnWidth = w(c - 1)
    Next c
    FreezeBelow ws, OUT_HDR_ROW
End Sub

Private Sub StyleEmptyProfile(ByVal ws As Worksheet)
    Dim c As Long
    If Not NeedsPlaceholder(ws, "Spaltenprofil", 1) Then Exit Sub
    PrepareSheet ws, "Spaltenprofil", "Noch keine Pr" & ChrW(252) & "fung  " & ChrW(183) & "  'Schritt 1: Ordner pr" & ChrW(252) & "fen' auf dem Blatt 'Steuerung' starten", _
                 Array("Datei", "Status", "Spalten der Vorlage", "Weitere Befunde"), Array("A", "B", "C", "D")
    With ws.Range("A4")
        .Value = ChrW(220) & "bersicht: eine Zeile pro Datei, eine Spalte pro Spalte der Vorlage. Leere Zelle = in Ordnung. Details pro Spalte weiter unten."
        .Font.Size = 8.5
        .Font.Color = RGB(102, 102, 102)
        .WrapText = False
    End With
    StyleHeaderRow ws.Range(ws.Cells(OUT_HDR_ROW, 1), ws.Cells(OUT_HDR_ROW, 4))
    For c = 1 To 4
        ws.Columns(c).ColumnWidth = 28
    Next c
    FreezeBelow ws, 0, 1
End Sub

Private Sub AutoFitRowsMin(ByVal ws As Worksheet, ByVal r1 As Long, ByVal r2 As Long)
    Dim r As Long
    ws.Range(ws.Rows(r1), ws.Rows(r2)).AutoFit
    For r = r1 To r2
        If ws.Rows(r).RowHeight < 21.75 Then ws.Rows(r).RowHeight = 21.75
    Next r
End Sub

'==============================================================================
'  SCHRITT 2: KONSOLIDIEREN
'==============================================================================

Public Sub Ordner_Konsolidieren()
    Dim folder As String, st As String, msg As String, prompt As String
    Dim files() As String, nFiles As Long, i As Long, r As Long, c As Long
    Dim sNames() As String, sTypes() As String, sReq() As Boolean, nCols As Long
    Dim wb As Workbook, ws As Worksheet, wasOpen As Boolean, hr As Long, lastRow As Long
    Dim blocks As Collection, arr As Variant, fileRows() As Long, total As Long, outRow As Long
    Dim outArr() As Variant, textCol() As Boolean, fso As Object
    Dim outWb As Workbook, outWs As Worksheet, wsQ As Worksheet, outPath As String, shName As String
    Dim hdrOut() As String, fmtOut() As String, widthOut() As Double, zCol As Long, zName As String
    Dim lblId As String, lblSite As String, lblName As String, lblBits As Long, lblTexts() As String
    Dim bestRank As Long, bestId As String, bestSite As String, bestName As String, bestBits As Long, lblOk As Boolean
    Dim lblOut As String, hQ As Long

    If Not IsSetup() Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")
    folder = CStr(Cfg("stOrdner"))
    st = CStr(Cfg("stErgebnis"))

    If Len(folder) = 0 Or Len(st) = 0 Then
        MsgBox "Bitte zuerst Schritt 1 (Ordner pr" & ChrW(252) & "fen) ausf" & ChrW(252) & "hren.", vbExclamation
        Exit Sub
    End If
    If Not fso.FolderExists(folder) Then
        MsgBox "Der zuletzt gepr" & ChrW(252) & "fte Ordner existiert nicht mehr:" & vbLf & folder, vbExclamation
        Exit Sub
    End If
    If st = "FEHLER" Then
        MsgBox "Die letzte Pr" & ChrW(252) & "fung des Ordners" & vbLf & folder & vbLf & _
               "hat FEHLER ergeben (siehe Blatt 'Inventar')." & vbLf & vbLf & _
               "Bitte die Dateien korrigieren und Schritt 1 wiederholen.", vbExclamation
        Exit Sub
    End If
    If Not InventoryStillValid(folder, msg) Then
        MsgBox msg & vbLf & vbLf & "Bitte Schritt 1 (Ordner pr" & ChrW(252) & "fen) erneut ausf" & ChrW(252) & "hren.", vbExclamation
        Exit Sub
    End If

    nCols = LoadSchema(sNames, sTypes, sReq)
    nFiles = ListSourceFiles(folder, files)
    prompt = "Ordner:" & vbLf & folder & vbLf & vbLf & nFiles & " Dateien werden zu einer Datei zusammengef" & ChrW(252) & "hrt."
    If st = "WARNUNG" Then
        prompt = prompt & vbLf & vbLf & "Achtung: Die Pr" & ChrW(252) & "fung hat WARNUNGEN ergeben (siehe Blatt 'Inventar')." & _
                 vbLf & "Trotzdem konsolidieren?"
    Else
        prompt = prompt & vbLf & vbLf & "Fortfahren?"
    End If
    If MsgBox(prompt, vbYesNo + vbQuestion, "Schritt 2: Konsolidieren") = vbNo Then Exit Sub

    hr = HeaderRow()
    Set blocks = New Collection
    ReDim fileRows(1 To nFiles)
    ReDim fmtOut(1 To nCols + 1)
    ReDim widthOut(1 To nCols + 1)
    ReDim hdrOut(1 To nCols + 1)
    ReDim lblTexts(1 To nFiles)
    bestRank = -1

    AppFast
    On Error GoTo Fehler

    '--- Daten einlesen
    For i = 1 To nFiles
        Application.StatusBar = "Schritt 2 - lese Datei " & i & " von " & nFiles & ": " & fso.GetFileName(files(i))
        Set wb = OpenSource(files(i), wasOpen)
        If wasOpen And Not wb.Saved Then Err.Raise vbObjectError + 11, , "Ungespeicherte " & ChrW(196) & "nderungen in " & _
            fso.GetFileName(files(i)) & " - bitte speichern und Schritt 1 wiederholen."
        Set ws = GetDataSheet(wb)
        If ws Is Nothing Then Err.Raise vbObjectError + 10, , "Tabellenblatt fehlt in " & fso.GetFileName(files(i))
        If ReadLabel(wb, lblId, lblSite, lblName, lblBits) Then
            If LabelRank(lblName) > bestRank Then
                bestRank = LabelRank(lblName)
                bestId = lblId: bestSite = lblSite: bestName = lblName: bestBits = lblBits
            End If
        End If
        lblTexts(i) = LabelText(lblId, lblName, lblBits)
        If i = 1 Then
            'Formate (Zahl-/Datumsformat, Spaltenbreite) aus der ersten Datei uebernehmen
            For c = 1 To nCols
                fmtOut(c) = CStr(ws.Cells(hr + 1, c).NumberFormat)
                widthOut(c) = ws.Columns(c).ColumnWidth
            Next c
            shName = ws.Name
        End If
        lastRow = LastUsedRow(ws)
        If lastRow > hr Then
            arr = ReadBlock(ws.Range(ws.Cells(hr + 1, 1), ws.Cells(lastRow, nCols)))
            fileRows(i) = CompactRows(arr, nCols)
        Else
            arr = Empty
            fileRows(i) = 0
        End If
        blocks.Add arr
        total = total + fileRows(i)
        CloseSource wb, wasOpen
        Set wb = Nothing
    Next i

    If total = 0 Then
        AppRestore
        MsgBox "In den Dateien sind keine Datenzeilen ausgef" & ChrW(252) & "llt - nichts zu konsolidieren.", vbExclamation
        Exit Sub
    End If

    '--- Ausgabe-Array aufbauen (+ Spalte Quelldatei)
    zName = NormHeader(Cfg("cfgZuteilung"))
    ReDim textCol(1 To nCols)
    For c = 1 To nCols
        hdrOut(c) = sNames(c)
        textCol(c) = (fmtOut(c) = "@")
        If StrComp(sNames(c), zName, vbTextCompare) = 0 Then zCol = c
    Next c
    hdrOut(nCols + 1) = COL_QUELLE
    fmtOut(nCols + 1) = "@"
    widthOut(nCols + 1) = 32

    ReDim outArr(1 To total, 1 To nCols + 1)
    outRow = 0
    For i = 1 To nFiles
        If fileRows(i) > 0 Then
            arr = blocks(i)
            For r = 1 To fileRows(i)
                outRow = outRow + 1
                For c = 1 To nCols
                    outArr(outRow, c) = CellSafe(arr(r, c), textCol(c))
                Next c
                outArr(outRow, nCols + 1) = fso.GetBaseName(files(i))
            Next r
        End If
    Next i
    Set blocks = Nothing

    '--- neue Mappe schreiben
    Application.StatusBar = "Schritt 2 - schreibe konsolidierte Datei ..."
    Set outWb = Workbooks.Add(xlWBATWorksheet)
    Set outWs = outWb.Worksheets(1)
    outWs.Name = shName
    If Len(bestId) > 0 Then lblOk = ApplyLabel(outWb, bestId, bestSite, bestName, bestBits)
    If Len(bestId) = 0 Then
        lblOut = "kein Label"
    ElseIf lblOk Then
        lblOut = LabelText(bestId, bestName, bestBits)
    Else
        lblOut = LabelText(bestId, bestName, bestBits) & " (bitte manuell setzen)"
    End If
    WriteTable outWs, "Konsolidierung " & ChrW(8211) & " " & fso.GetFileName(folder), _
               "Stand " & Format$(Now, "dd\.mm\.yyyy hh:nn") & "  " & ChrW(183) & "  " & total & " Zeilen aus " & nFiles & _
               " Dateien  " & ChrW(183) & "  Vertraulichkeit: " & lblOut, _
               hdrOut, fmtOut, widthOut, outArr, total, nCols + 1, zCol

    'Blatt "Quellen" als Nachweis
    Set wsQ = outWb.Worksheets.Add(After:=outWs)
    If StrComp(shName, "Quellen", vbTextCompare) = 0 Then wsQ.Name = "Quellen (Info)" Else wsQ.Name = "Quellen"
    StyleBase wsQ
    wsQ.Columns("A").NumberFormat = "@"
    wsQ.Columns("D").NumberFormat = "@"
    WriteTitleBlock wsQ, "Quellen", "Konsolidiert am " & Format$(Now, "dd\.mm\.yyyy hh:nn") & "  " & ChrW(183) & "  Ordner: " & folder, 4
    hQ = OUT_HDR_ROW
    wsQ.Range(wsQ.Cells(hQ, 1), wsQ.Cells(hQ, 4)).Value = Array("Datei", "Ge" & ChrW(228) & "ndert am", "Datenzeilen", "Vertraulichkeit")
    For i = 1 To nFiles
        wsQ.Cells(hQ + i, 1).Value = fso.GetFileName(files(i))
        wsQ.Cells(hQ + i, 2).Value = FileDateTime(files(i))
        wsQ.Cells(hQ + i, 3).Value = fileRows(i)
        wsQ.Cells(hQ + i, 4).Value = lblTexts(i)
    Next i
    wsQ.Range(wsQ.Cells(hQ + 1, 2), wsQ.Cells(hQ + nFiles, 2)).NumberFormat = "dd.mm.yyyy hh:mm"
    StyleHeaderRow wsQ.Range(wsQ.Cells(hQ, 1), wsQ.Cells(hQ, 4))
    StyleBodyRows wsQ.Range(wsQ.Cells(hQ + 1, 1), wsQ.Cells(hQ + nFiles, 4))
    AlignColumns wsQ.Range(wsQ.Cells(hQ + 1, 1), wsQ.Cells(hQ + nFiles, 4))
    wsQ.Columns("A").ColumnWidth = 42
    wsQ.Columns("B").ColumnWidth = 18
    wsQ.Columns("C").ColumnWidth = 12
    wsQ.Columns("D").ColumnWidth = 34
    FreezeBelow wsQ, hQ
    outWs.Activate

    outPath = fso.BuildPath(folder, GetPrefix() & SafeFileName(fso.GetFileName(folder)) & "_" & _
                                    Format$(Now, "yyyy-mm-dd_hhnnss") & ".xlsx")
    outWb.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
    AppRestore

    SetCfg "stKonsDatei", outPath
    outWb.Activate

    msg = "Fertig: " & total & " Zeilen aus " & nFiles & " Dateien zusammengef" & ChrW(252) & "hrt." & vbLf & vbLf & _
          "Gespeichert als:" & vbLf & outPath & vbLf & vbLf
    If Len(bestId) = 0 Then
        msg = msg & "Vertraulichkeit: Die Quelldateien haben kein Label - bitte bei Bedarf manuell setzen." & vbLf & vbLf
    ElseIf lblOk Then
        msg = msg & "Vertraulichkeit: " & LabelText(bestId, bestName, bestBits) & " (h" & ChrW(246) & "chstes Label der Quelldateien)" & vbLf & vbLf
    Else
        msg = msg & "ACHTUNG: Das Label """ & LabelText(bestId, bestName, bestBits) & """ konnte nicht automatisch " & _
                    "gesetzt werden. Bitte in der Datei manuell setzen und speichern!" & vbLf & vbLf
    End If
    If zCol > 0 Then
        msg = msg & "N" & ChrW(228) & "chster Schritt: In der (gelb markierten) Spalte """ & hdrOut(zCol) & """ " & _
                    "die Junior Talents eintragen, speichern und dann Schritt 3 ausf" & ChrW(252) & "hren."
    Else
        msg = msg & "Hinweis: Die Zuteilungsspalte """ & zName & """ (Blatt 'Steuerung') kommt im Schema nicht vor. " & _
                    "Schritt 3 braucht diese Spalte."
    End If
    MsgBox msg, vbInformation, "Schritt 2: Konsolidieren"
    Exit Sub

Fehler:
    msg = Err.Description
    CloseSource wb, wasOpen
    CloseNoSave outWb
    AppRestore
    MsgBox "Konsolidierung abgebrochen:" & vbLf & msg, vbCritical
End Sub

Private Function InventoryStillValid(ByVal folder As String, ByRef msg As String) As Boolean
    Dim files() As String, n As Long, i As Long, lastR As Long, nm As String
    Dim wsInv As Worksheet, d As Object, fso As Object
    Dim sNames() As String, sTypes() As String, sReq() As Boolean, nCols As Long

    nCols = LoadSchema(sNames, sTypes, sReq)
    If nCols = 0 Then
        msg = "Im Blatt 'Schema' ist kein Schema hinterlegt."
        Exit Function
    End If
    If CStr(Cfg("stSchema")) <> SchemaSignature(sNames, sTypes, sReq, nCols) Then
        msg = "Das Schema wurde seit der letzten Pr" & ChrW(252) & "fung ge" & ChrW(228) & "ndert."
        Exit Function
    End If

    Set fso = CreateObject("Scripting.FileSystemObject")
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set wsInv = ThisWorkbook.Worksheets(SH_INV)
    lastR = wsInv.Cells(wsInv.Rows.Count, 2).End(xlUp).Row
    For i = OUT_HDR_ROW + 1 To lastR
        d(CStr(wsInv.Cells(i, 2).Value)) = Format$(wsInv.Cells(i, 3).Value, "yyyy-mm-dd hh:nn:ss")
    Next i

    n = ListSourceFiles(folder, files)
    If n <> d.Count Then
        msg = "Die Anzahl der Dateien im Ordner hat sich seit der Pr" & ChrW(252) & "fung ge" & ChrW(228) & "ndert (" & d.Count & " -> " & n & ")."
        Exit Function
    End If
    For i = 1 To n
        nm = fso.GetFileName(files(i))
        If Not d.Exists(nm) Then
            msg = "Neue Datei seit der Pr" & ChrW(252) & "fung: " & nm
            Exit Function
        End If
        If d(nm) <> Format$(FileDateTime(files(i)), "yyyy-mm-dd hh:nn:ss") Then
            msg = "Datei wurde seit der Pr" & ChrW(252) & "fung ver" & ChrW(228) & "ndert: " & nm
            Exit Function
        End If
    Next i
    InventoryStillValid = True
End Function

'==============================================================================
'  SCHRITT 3: NACH JUNIOR TALENT AUFTEILEN
'==============================================================================

Public Sub Nach_Junior_Aufteilen()
    Dim path As String, ans As VbMsgBoxResult, wb As Workbook, ws As Worksheet, wasOpen As Boolean
    Dim lastCol As Long, lastRow As Long, c As Long, r As Long, i As Long, j As Long, n As Long
    Dim hdr() As String, fmts() As String, widths() As Double, textCol() As Boolean, data As Variant
    Dim zCol As Long, zName As String, groups As Object, usedNames As Object, idx As Collection
    Dim key As String, k As Variant, v As Variant, nEmpty As Long, nOut As Long
    Dim fso As Object, outDir As String, outPath As String, baseName As String, msg As String
    Dim outWb As Workbook, outArr() As Variant, protectOut As Boolean, pw As String
    Dim lblId As String, lblSite As String, lblName As String, lblBits As Long, lblFail As Long
    Dim hr As Long, lblNote As String, dispName As String

    If Not IsSetup() Then Exit Sub
    Set fso = CreateObject("Scripting.FileSystemObject")

    '--- Datei bestimmen
    path = CStr(Cfg("stKonsDatei"))
    If Len(path) > 0 Then
        If fso.FileExists(path) Then
            ans = MsgBox("Diese konsolidierte Datei aufteilen?" & vbLf & vbLf & path & vbLf & vbLf & _
                         "Ja = diese Datei" & vbLf & "Nein = andere Datei ausw" & ChrW(228) & "hlen", _
                         vbYesNoCancel + vbQuestion, "Schritt 3: Aufteilen")
            If ans = vbCancel Then Exit Sub
            If ans = vbNo Then path = ""
        Else
            path = ""
        End If
    End If
    If Len(path) = 0 Then
        path = PickFile("Schritt 3: Konsolidierte Datei w" & ChrW(228) & "hlen", CStr(Cfg("stOrdner")))
        If Len(path) = 0 Then Exit Sub
    End If

    'Falls die Datei offen ist: ungespeicherte Aenderungen zuerst speichern
    Set wb = FindOpenWorkbook(path)
    If Not wb Is Nothing Then
        If Not wb.Saved Then
            If MsgBox("Die Datei ist ge" & ChrW(246) & "ffnet und hat ungespeicherte " & ChrW(196) & "nderungen." & vbLf & _
                      "Jetzt speichern und fortfahren?", vbYesNo + vbQuestion) = vbNo Then Exit Sub
            wb.Save
        End If
    End If
    Set wb = Nothing

    zName = NormHeader(Cfg("cfgZuteilung"))
    protectOut = (LCase$(Trim$(CStr(Cfg("cfgSchutzAusgabe")))) = "ja")
    pw = CStr(Cfg("cfgPasswort"))

    AppFast
    On Error GoTo Fehler

    '--- einlesen (Kopfzeile wird gesucht: Zeile 5 bei Titelblock, Zeile 1 bei aelteren Dateien)
    Set wb = OpenSource(path, wasOpen)
    Set ws = wb.Worksheets(1)
    ReadLabel wb, lblId, lblSite, lblName, lblBits
    hr = FindHeaderRowByName(ws, zName)
    If hr = 0 Then Err.Raise vbObjectError + 21, , "Die Spalte """ & zName & """ wurde in den ersten 20 Zeilen nicht gefunden."
    lastCol = LastHeaderCol(ws, hr)
    ReDim hdr(1 To lastCol)
    ReDim fmts(1 To lastCol)
    ReDim widths(1 To lastCol)
    ReDim textCol(1 To lastCol)
    For c = 1 To lastCol
        hdr(c) = NormHeader(ws.Cells(hr, c).Value)
        fmts(c) = CStr(ws.Cells(hr + 1, c).NumberFormat)
        widths(c) = ws.Columns(c).ColumnWidth
        textCol(c) = (fmts(c) = "@")
        If StrComp(hdr(c), zName, vbTextCompare) = 0 Then zCol = c
    Next c
    lastRow = LastUsedRow(ws)
    If lastRow <= hr Then Err.Raise vbObjectError + 22, , "Die Datei enth" & ChrW(228) & "lt keine Datenzeilen."
    data = ReadBlock(ws.Range(ws.Cells(hr + 1, 1), ws.Cells(lastRow, lastCol)))
    CloseSource wb, wasOpen
    Set wb = Nothing

    '--- gruppieren
    Set groups = CreateObject("Scripting.Dictionary")
    groups.CompareMode = vbTextCompare
    For r = 1 To UBound(data, 1)
        If Not RowIsEmpty(data, r, lastCol) Then
            v = data(r, zCol)
            Select Case ValueKind(v)
                Case "leer", "fehler"
                    key = NICHT_ZUGETEILT
                    nEmpty = nEmpty + 1
                Case Else
                    key = CleanText(CStr(v))
            End Select
            If Not groups.Exists(key) Then groups.Add key, New Collection
            groups(key).Add r
        End If
    Next r

    If groups.Count = 0 Or (groups.Count = 1 And nEmpty > 0) Then
        AppRestore
        MsgBox "In der Spalte """ & hdr(zCol) & """ ist noch niemand eingetragen.", vbExclamation
        Exit Sub
    End If
    If nEmpty > 0 Then
        Application.ScreenUpdating = True
        If MsgBox(nEmpty & " Zeile(n) haben keine Zuteilung." & vbLf & _
                  "Sie werden in die Datei '" & NICHT_ZUGETEILT & ".xlsx' geschrieben." & vbLf & vbLf & _
                  "Fortfahren?", vbYesNo + vbQuestion) = vbNo Then
            AppRestore
            Exit Sub
        End If
        Application.ScreenUpdating = False
    End If

    '--- Unterordner anlegen
    outDir = fso.BuildPath(fso.GetParentFolderName(path), "Aufteilung_Junior_Talents_" & Format$(Now, "yyyy-mm-dd_hhnnss"))
    fso.CreateFolder outDir

    '--- pro Junior Talent eine Datei
    Set usedNames = CreateObject("Scripting.Dictionary")
    usedNames.CompareMode = vbTextCompare
    For Each k In groups.Keys
        Set idx = groups(k)
        n = idx.Count
        nOut = nOut + 1
        Application.StatusBar = "Schritt 3 - Datei " & nOut & " von " & groups.Count & ": " & CStr(k)
        ReDim outArr(1 To n, 1 To lastCol)
        For i = 1 To n
            r = idx(i)
            For c = 1 To lastCol
                outArr(i, c) = CellSafe(data(r, c), textCol(c))
            Next c
        Next i

        baseName = SafeFileName(CStr(k))
        If Len(baseName) = 0 Then baseName = "Unbenannt"
        If usedNames.Exists(baseName) Then
            j = 2
            Do While usedNames.Exists(baseName & "_" & j)
                j = j + 1
            Loop
            baseName = baseName & "_" & j
        End If
        usedNames.Add baseName, True
        outPath = fso.BuildPath(outDir, baseName & ".xlsx")

        Set outWb = Workbooks.Add(xlWBATWorksheet)
        outWb.Worksheets(1).Name = "Kunden"
        If Len(lblId) = 0 Then
            lblNote = "kein Label"
        ElseIf ApplyLabel(outWb, lblId, lblSite, lblName, lblBits) Then
            lblNote = LabelText(lblId, lblName, lblBits)
        Else
            lblFail = lblFail + 1
            lblNote = LabelText(lblId, lblName, lblBits) & " (bitte manuell setzen)"
        End If
        If CStr(k) = NICHT_ZUGETEILT Then dispName = "ohne Zuteilung" Else dispName = CStr(k)
        WriteTable outWb.Worksheets(1), "Kundenzuteilung " & ChrW(8211) & " " & dispName, _
                   "Stand " & Format$(Now, "dd\.mm\.yyyy hh:nn") & "  " & ChrW(183) & "  " & n & IIf(n = 1, " Kunde", " Kunden") & _
                   "  " & ChrW(183) & "  Quelle: " & fso.GetFileName(path) & "  " & ChrW(183) & "  Vertraulichkeit: " & lblNote, _
                   hdr, fmts, widths, outArr, n, lastCol, 0
        If protectOut Then ProtectOutput outWb.Worksheets(1), n, lastCol, pw
        outWb.SaveAs Filename:=outPath, FileFormat:=xlOpenXMLWorkbook
        outWb.Close SaveChanges:=False
        Set outWb = Nothing
    Next k
    AppRestore

    msg = nOut & " Dateien erstellt in:" & vbLf & outDir
    If nEmpty > 0 Then msg = msg & vbLf & vbLf & "Davon " & NICHT_ZUGETEILT & ".xlsx mit " & nEmpty & " Zeile(n) ohne Zuteilung."
    If Len(lblId) = 0 Then
        msg = msg & vbLf & vbLf & "Vertraulichkeit: Die konsolidierte Datei hat kein Label - die Junior-Dateien daher auch nicht."
    ElseIf lblFail = 0 Then
        msg = msg & vbLf & vbLf & "Vertraulichkeit aller Dateien: " & LabelText(lblId, lblName, lblBits)
    Else
        msg = msg & vbLf & vbLf & "ACHTUNG: Bei " & lblFail & " Datei(en) konnte das Label """ & _
                    LabelText(lblId, lblName, lblBits) & """ nicht gesetzt werden - bitte manuell nachholen!"
    End If
    If MsgBox(msg & vbLf & vbLf & "Ordner jetzt " & ChrW(246) & "ffnen?", vbYesNo + vbInformation, "Schritt 3: Aufteilen") = vbYes Then
        On Error Resume Next
        Shell "explorer.exe """ & outDir & """", vbNormalFocus
    End If
    Exit Sub

Fehler:
    msg = Err.Description
    CloseSource wb, wasOpen
    CloseNoSave outWb
    AppRestore
    MsgBox "Aufteilen abgebrochen:" & vbLf & msg, vbCritical
End Sub

'==============================================================================
'  AUSGABE-HILFEN
'==============================================================================

Private Sub WriteTable(ByVal ws As Worksheet, ByVal title As String, ByVal subtitle As String, _
                       hdr() As String, fmts() As String, widths() As Double, _
                       data As Variant, ByVal nRows As Long, ByVal nC As Long, ByVal markCol As Long)
    Dim c As Long, h As Long, hdrArr() As Variant, rngData As Range
    h = OUT_HDR_ROW
    StyleBase ws
    WriteTitleBlock ws, title, subtitle, nC
    ReDim hdrArr(1 To 1, 1 To nC)
    For c = 1 To nC
        hdrArr(1, c) = hdr(c)
        If widths(c) >= 6 Then ws.Columns(c).ColumnWidth = widths(c) Else ws.Columns(c).ColumnWidth = 14
        ws.Range(ws.Cells(h + 1, c), ws.Cells(h + nRows, c)).NumberFormat = fmts(c)
    Next c
    ws.Range(ws.Cells(h, 1), ws.Cells(h, nC)).NumberFormat = "@"
    ws.Range(ws.Cells(h, 1), ws.Cells(h, nC)).Value = hdrArr
    Set rngData = ws.Range(ws.Cells(h + 1, 1), ws.Cells(h + nRows, nC))
    rngData.Value = data
    StyleHeaderRow ws.Range(ws.Cells(h, 1), ws.Cells(h, nC))
    StyleBodyRows rngData
    AlignColumns rngData
    If markCol > 0 Then ws.Range(ws.Cells(h + 1, markCol), ws.Cells(h + nRows, markCol)).Interior.Color = RGB(245, 245, 220)
    ws.Range(ws.Cells(h, 1), ws.Cells(h + nRows, nC)).AutoFilter
    FreezeBelow ws, h
End Sub

Private Sub ProtectOutput(ByVal ws As Worksheet, ByVal nRows As Long, ByVal nC As Long, ByVal pw As String)
    ws.Cells.Locked = True
    ws.Range(ws.Cells(OUT_HDR_ROW + 1, 1), ws.Cells(OUT_HDR_ROW + nRows, nC)).Locked = False
    ws.Protect Password:=pw, AllowFormattingColumns:=True, AllowFormattingRows:=True, _
               AllowSorting:=True, AllowFiltering:=True
End Sub

Private Sub PrepareSheet(ByVal ws As Worksheet, ByVal title As String, ByVal subtitle As String, _
                         ByVal hdr As Variant, ByVal textCols As Variant)
    Dim col As Variant, n As Long
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    ws.Cells.Clear
    ws.Rows.RowHeight = ws.StandardHeight
    StyleBase ws
    For Each col In textCols
        ws.Columns(CStr(col)).NumberFormat = "@"
    Next col
    n = UBound(hdr) - LBound(hdr) + 1
    WriteTitleBlock ws, title, subtitle, n
    ws.Cells(OUT_HDR_ROW, 1).Resize(1, n).Value = hdr
End Sub

Private Sub FinishSheet(ByVal ws As Worksheet, ByVal lastRow As Long, ByVal nC As Long)
    Dim c As Long, h As Long
    h = OUT_HDR_ROW
    If lastRow < h + 1 Then lastRow = h + 1
    StyleHeaderRow ws.Range(ws.Cells(h, 1), ws.Cells(h, nC))
    StyleBodyRows ws.Range(ws.Cells(h + 1, 1), ws.Cells(lastRow, nC))
    AlignColumns ws.Range(ws.Cells(h + 1, 1), ws.Cells(lastRow, nC))
    ws.Range(ws.Cells(h, 1), ws.Cells(lastRow, nC)).AutoFilter
    ws.Range(ws.Cells(h, 1), ws.Cells(lastRow, nC)).Columns.AutoFit
    For c = 1 To nC
        If ws.Columns(c).ColumnWidth > 45 Then ws.Columns(c).ColumnWidth = 45
        If ws.Columns(c).ColumnWidth < 8 Then ws.Columns(c).ColumnWidth = 8
    Next c
    FreezeBelow ws, h
End Sub

'==============================================================================
'  STIL: minimalistisch - Arial, Graustufen, keine Gitternetzlinien,
'  Titel 22 pt mit schwarzer Akzentlinie, Koepfe 8,5 pt fett, Daten 9,5 pt #333333,
'  Eingabefelder beige #F5F5DC
'==============================================================================

Private Sub StyleBase(ByVal ws As Worksheet)
    With ws.Cells
        .Font.Name = STY_FONT
        .Font.Size = 9.5
        .Font.Color = RGB(51, 51, 51)
        .VerticalAlignment = xlCenter
    End With
    HideGridlines ws
End Sub

Private Sub HideGridlines(ByVal ws As Worksheet)
    Dim w As Object
    On Error Resume Next
    Set w = ws.Parent.Windows(1)
    w.SheetViews(ws.Name).DisplayGridlines = False
    If Err.Number <> 0 Then
        Err.Clear
        ws.Parent.Activate
        ws.Activate
        ActiveWindow.DisplayGridlines = False
    End If
End Sub

Private Sub WriteTitleBlock(ByVal ws As Worksheet, ByVal title As String, ByVal subtitle As String, ByVal nC As Long)
    If nC < 1 Then nC = 1
    ws.Range("A1:A3").NumberFormat = "@"
    ws.Rows(1).RowHeight = 49.5
    ws.Rows(2).RowHeight = 1.5
    ws.Rows(3).RowHeight = 21.75
    ws.Rows(4).RowHeight = 14.4
    With ws.Range("A1")
        .Value = title
        .Font.Size = 22
        .Font.Bold = False
        .Font.Color = RGB(0, 0, 0)
        .WrapText = False
    End With
    ws.Range(ws.Cells(2, 1), ws.Cells(2, nC)).Interior.Color = RGB(0, 0, 0)
    With ws.Range("A3")
        .Value = subtitle
        .Font.Size = 9
        .Font.Color = RGB(102, 102, 102)
        .WrapText = False
    End With
End Sub

Private Sub StyleHeaderRow(ByVal rng As Range)
    With rng
        .Font.Name = STY_FONT
        .Font.Size = 8.5
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlCenter
        .VerticalAlignment = xlCenter
        .WrapText = True
        .Interior.Pattern = xlNone
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    End With
    rng.EntireRow.RowHeight = 25.5
End Sub

Private Sub StyleBodyRows(ByVal rng As Range)
    With rng
        .Font.Name = STY_FONT
        .Font.Size = 9.5
        .Font.Bold = False
        .Font.Color = RGB(51, 51, 51)
        .VerticalAlignment = xlCenter
        If .Rows.Count > 1 Then
            With .Borders(xlInsideHorizontal)
                .LineStyle = xlContinuous
                .Weight = xlThin
                .Color = RGB(224, 224, 224)
            End With
        End If
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(224, 224, 224)
        End With
    End With
    rng.EntireRow.RowHeight = 21.75
End Sub

'Text links, Zahlen/Datum rechts - jeweils mit kleinem Innenabstand (erste gefuellte Zelle entscheidet)
Private Sub AlignColumns(ByVal rng As Range)
    Dim v As Variant, c As Long, r As Long, k As String, nSample As Long
    nSample = rng.Rows.Count
    If nSample > 200 Then nSample = 200
    v = ReadBlock(rng.Resize(nSample))
    For c = 1 To UBound(v, 2)
        k = "leer"
        For r = 1 To UBound(v, 1)
            k = ValueKind(v(r, c))
            If k <> "leer" Then Exit For
        Next r
        With rng.Columns(c)
            If k = "zahl" Or k = "datum" Then .HorizontalAlignment = xlRight Else .HorizontalAlignment = xlLeft
            .IndentLevel = 1
        End With
    Next c
End Sub

Private Sub StyleSection(ByVal rng As Range)
    With rng
        .Font.Size = 8.5
        .Font.Bold = True
        .Font.Color = RGB(0, 0, 0)
        .HorizontalAlignment = xlLeft
        .VerticalAlignment = xlBottom
        With .Borders(xlEdgeBottom)
            .LineStyle = xlContinuous
            .Weight = xlThin
            .Color = RGB(0, 0, 0)
        End With
    End With
    rng.EntireRow.RowHeight = 25.5
End Sub

Private Sub FreezeBelow(ByVal ws As Worksheet, ByVal h As Long, Optional ByVal nCol As Long = 0)
    On Error Resume Next
    ws.Parent.Activate
    ws.Activate
    With ActiveWindow
        .FreezePanes = False
        .ScrollRow = 1
        .ScrollColumn = 1
        .SplitColumn = nCol
        .SplitRow = h
        .FreezePanes = True
    End With
End Sub

Private Function StatusColor(ByVal status As String) As Long
    Select Case status
        Case "OK": StatusColor = RGB(226, 239, 218)
        Case "WARNUNG": StatusColor = RGB(255, 242, 204)
        Case Else: StatusColor = RGB(248, 215, 218)
    End Select
End Function

'Text so schreiben, dass Excel ihn nicht umdeutet (fuehrende Nullen, Formeln, Datum ...)
Private Function CellSafe(ByVal v As Variant, ByVal isTextCol As Boolean) As Variant
    Dim s As String
    If VarType(v) = vbString And Not isTextCol Then
        s = v
        If Len(s) > 0 Then
            If InStr(1, "=+-@", Left$(s, 1)) > 0 Or IsNumeric(s) Or IsDate(s) _
               Or LCase$(s) = "wahr" Or LCase$(s) = "falsch" Or LCase$(s) = "true" Or LCase$(s) = "false" Then
                CellSafe = "'" & s
                Exit Function
            End If
        End If
    End If
    CellSafe = v
End Function

'==============================================================================
'  DATEN-HILFEN
'==============================================================================

Private Function ReadBlock(ByVal rng As Range) As Variant
    Dim v As Variant
    If rng.Cells.CountLarge = 1 Then
        ReDim v(1 To 1, 1 To 1)
        v(1, 1) = rng.Value
    Else
        v = rng.Value
    End If
    ReadBlock = v
End Function

Private Function RowIsEmpty(arr As Variant, ByVal r As Long, ByVal nCols As Long) As Boolean
    Dim c As Long
    For c = 1 To nCols
        If ValueKind(arr(r, c)) <> "leer" Then Exit Function
    Next c
    RowIsEmpty = True
End Function

'Leere Zeilen entfernen: gefuellte Zeilen nach oben schieben, Anzahl zurueckgeben
Private Function CompactRows(arr As Variant, ByVal nCols As Long) As Long
    Dim r As Long, w As Long, c As Long
    For r = 1 To UBound(arr, 1)
        If Not RowIsEmpty(arr, r, nCols) Then
            w = w + 1
            If w <> r Then
                For c = 1 To nCols
                    arr(w, c) = arr(r, c)
                Next c
            End If
        End If
    Next r
    CompactRows = w
End Function

Private Function ValueKind(ByVal v As Variant) As String
    If IsError(v) Then
        ValueKind = "fehler"
    ElseIf IsEmpty(v) Then
        ValueKind = "leer"
    Else
        Select Case VarType(v)
            Case vbString
                If Len(CleanText(CStr(v))) = 0 Then ValueKind = "leer" Else ValueKind = "text"
            Case vbDate
                ValueKind = "datum"
            Case vbBoolean
                ValueKind = "bool"
            Case vbDouble, vbSingle, vbCurrency, vbInteger, vbLong, vbDecimal, vbByte
                ValueKind = "zahl"
            Case Else
                ValueKind = "text"
        End Select
    End If
End Function

'1=Text 2=Zahl 3=Datum 4=Ja/Nein 5=Fehler 6=Leer
Private Function KindIndex(ByVal kind As String) As Long
    Select Case kind
        Case "text": KindIndex = 1
        Case "zahl": KindIndex = 2
        Case "datum": KindIndex = 3
        Case "bool": KindIndex = 4
        Case "fehler": KindIndex = 5
        Case Else: KindIndex = 6
    End Select
End Function

Private Function TypeOk(ByVal kindIdx As Long, ByVal soll As String) As Boolean
    If kindIdx = 5 Then Exit Function          'Fehlerwert ist nie ok
    Select Case soll
        Case "zahl": TypeOk = (kindIdx = 2)
        Case "datum": TypeOk = (kindIdx = 3)
        Case Else: TypeOk = True               'Text / Beliebig
    End Select
End Function

Private Function DominantKind(cnt() As Long, ByVal c As Long) As String
    Dim k As Long, nKinds As Long, last As Long
    For k = 1 To 4
        If cnt(c, k) > 0 Then
            nKinds = nKinds + 1
            last = k
        End If
    Next k
    If nKinds = 0 Then
        DominantKind = IIf(cnt(c, 5) > 0, "Fehlerwerte", "leer")
    ElseIf nKinds > 1 Then
        DominantKind = "gemischt"
    Else
        DominantKind = Choose(last, "Text", "Zahl", "Datum", "Ja/Nein")
    End If
End Function

Private Function AppendEx(ByVal s As String, ByVal addr As String) As String
    If Len(s) > 0 Then s = s & ", "
    AppendEx = s & addr
End Function

Private Sub Escalate(ByRef status As String, ByVal newStatus As String)
    If SevRank(newStatus) > SevRank(status) Then status = newStatus
End Sub

Private Function SevRank(ByVal s As String) As Long
    Select Case s
        Case "FEHLER": SevRank = 2
        Case "WARNUNG": SevRank = 1
        Case Else: SevRank = 0
    End Select
End Function

Private Sub AddDetail(ByRef details As String, ByVal txt As String)
    If Len(details) > 0 Then details = details & "; "
    details = details & txt
End Sub

'==============================================================================
'  VERTRAULICHKEITS-LABELS (Microsoft Purview / Sensitivity Labels)
'  Late Binding, damit das Modul auch in Excel-Versionen ohne Label-API kompiliert.
'==============================================================================

Private Function ReadLabel(ByVal wb As Workbook, ByRef lblId As String, ByRef lblSite As String, _
                           ByRef lblName As String, ByRef lblBits As Long) As Boolean
    Dim o As Object, li As Object
    lblId = "": lblSite = "": lblName = "": lblBits = 0
    On Error GoTo KeinLabel
    Set o = wb
    Set li = o.SensitivityLabel.GetLabel()
    If li Is Nothing Then Exit Function
    lblId = CStr(li.LabelId)
    If Len(lblId) = 0 Then Exit Function
    lblSite = CStr(li.SiteId)
    lblName = CStr(li.LabelName)
    lblBits = CLng(li.ContentBits)
    ReadLabel = True
    Exit Function
KeinLabel:
    lblId = "": lblSite = "": lblName = "": lblBits = 0
End Function

Private Function ApplyLabel(ByVal wb As Workbook, ByVal lblId As String, ByVal lblSite As String, _
                            ByVal lblName As String, ByVal lblBits As Long) As Boolean
    Dim o As Object, li As Object
    If Len(lblId) = 0 Then Exit Function
    On Error GoTo Fehlgeschlagen
    Set o = wb
    Set li = o.SensitivityLabel.CreateLabelInfo()
    li.AssignmentMethod = 1                 'PRIVILEGED = wie von Hand gesetzt
    li.ContentBits = lblBits
    li.IsEnabled = True
    li.Justification = "Automatisch " & ChrW(252) & "bernommen aus den Quelldateien"
    li.LabelId = lblId
    li.LabelName = lblName
    li.SetDate = Now
    li.SiteId = lblSite
    o.SensitivityLabel.SetLabel li, li
    ApplyLabel = True
    Exit Function
Fehlgeschlagen:
    ApplyLabel = False
End Function

'0 = kein Label, 1 = unbekanntes Label, ab 2 = Position in der Rangfolge (letzter Treffer zaehlt,
'damit "Strictly Confidential" hoeher ist als "Confidential")
Private Function LabelRank(ByVal lblName As String) As Long
    Dim parts As Variant, i As Long, p As String
    If Len(lblName) = 0 Then Exit Function
    LabelRank = 1
    parts = Split(CStr(Cfg("cfgLabelRang")), ";")
    For i = LBound(parts) To UBound(parts)
        p = LCase$(CleanText(CStr(parts(i))))
        If Len(p) > 0 Then
            If InStr(1, LCase$(lblName), p) > 0 Then LabelRank = i + 2
        End If
    Next i
End Function

Private Function LabelText(ByVal lblId As String, ByVal lblName As String, ByVal lblBits As Long) As String
    Dim s As String
    If Len(lblId) = 0 Then
        LabelText = "(kein Label)"
        Exit Function
    End If
    s = lblName
    If Len(s) = 0 Then s = "(Label " & Left$(lblId, 8) & "...)"
    If (lblBits And 8) <> 0 Then s = s & " [verschl" & ChrW(252) & "sselt]"
    LabelText = s
End Function

'==============================================================================
'  ARBEITSMAPPEN / BLAeTTER
'==============================================================================

Private Function FindOpenWorkbook(ByVal path As String) As Workbook
    Dim wb As Workbook
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 _
           Or (LCase$(Left$(wb.FullName, 4)) = "http" And _
               StrComp(wb.Name, Mid$(path, InStrRev(path, "\") + 1), vbTextCompare) = 0) Then
            Set FindOpenWorkbook = wb
            Exit Function
        End If
    Next wb
End Function

Private Function OpenSource(ByVal path As String, ByRef wasOpen As Boolean) As Workbook
    Dim wb As Workbook
    Set wb = FindOpenWorkbook(path)
    If wb Is Nothing Then
        wasOpen = False
        Set wb = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, _
                                            AddToMru:=False, Notify:=False)
    Else
        wasOpen = True
    End If
    Set OpenSource = wb
End Function

Private Sub CloseSource(ByVal wb As Workbook, ByVal wasOpen As Boolean)
    On Error Resume Next
    If wb Is Nothing Then Exit Sub
    If Not wasOpen Then wb.Close SaveChanges:=False
End Sub

Private Sub CloseNoSave(ByVal wb As Workbook)
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Sub

Private Function GetDataSheet(ByVal wb As Workbook) As Worksheet
    Dim nm As String
    nm = Trim$(CStr(Cfg("cfgBlatt")))
    If Len(nm) = 0 Then
        Set GetDataSheet = wb.Worksheets(1)
    Else
        On Error Resume Next
        Set GetDataSheet = wb.Worksheets(nm)
        On Error GoTo 0
    End If
End Function

Private Function HeaderRow() As Long
    Dim v As Variant
    v = Cfg("cfgKopfzeile")
    HeaderRow = 1
    If IsNumeric(v) Then
        If CLng(v) >= 1 Then HeaderRow = CLng(v)
    End If
End Function

Private Function LastHeaderCol(ByVal ws As Worksheet, ByVal hr As Long) As Long
    Dim c As Long
    c = ws.Cells(hr, ws.Columns.Count).End(xlToLeft).Column
    If c = 1 And Len(NormHeader(ws.Cells(hr, 1).Value)) = 0 Then c = 0
    LastHeaderCol = c
End Function

Private Function FindHeaderRowByName(ByVal ws As Worksheet, ByVal nm As String) As Long
    Dim r As Long, lc As Long
    For r = 1 To 20
        lc = LastHeaderCol(ws, r)
        If lc > 0 Then
            If FindHeaderCol(ws, r, lc, nm) > 0 Then
                FindHeaderRowByName = r
                Exit Function
            End If
        End If
    Next r
End Function

Private Function FindHeaderCol(ByVal ws As Worksheet, ByVal hr As Long, ByVal lastCol As Long, ByVal nm As String) As Long
    Dim c As Long
    nm = CleanText(nm)
    For c = 1 To lastCol
        If StrComp(NormHeader(ws.Cells(hr, c).Value), nm, vbTextCompare) = 0 Then
            FindHeaderCol = c
            Exit Function
        End If
    Next c
End Function

Private Function LastUsedRow(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByRows, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not f Is Nothing Then LastUsedRow = f.Row
End Function

Private Function LastUsedCol(ByVal ws As Worksheet) As Long
    Dim f As Range
    Set f = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                          SearchOrder:=xlByColumns, SearchDirection:=xlPrevious, MatchCase:=False)
    If Not f Is Nothing Then LastUsedCol = f.Column
End Function

Private Function EnsureSheet(ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(nm)
    On Error GoTo 0
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
        ws.Name = nm
    End If
    Set EnsureSheet = ws
End Function

Private Sub SetRow(ByVal ws As Worksheet, ByVal r As Long, ByVal lbl As String, ByVal v As Variant, ByVal hint As String)
    ws.Cells(r, 1).Value = lbl
    ws.Cells(r, 2).Value = v
    ws.Cells(r, 3).Value = hint
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal topPos As Double, ByVal cap As String, ByVal macroName As String)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(msoShapeRectangle, ws.Columns("E").Left, topPos, 290, 30)
    With shp
        .Name = "btn_" & macroName
        .OnAction = macroName
        .Placement = xlFreeFloating
        .Fill.Visible = msoTrue
        .Fill.Solid
        .Fill.ForeColor.RGB = RGB(255, 255, 255)
        .Line.Visible = msoTrue
        .Line.ForeColor.RGB = RGB(0, 0, 0)
        .Line.Weight = 0.75
        .Shadow.Visible = msoFalse
        With .TextFrame2
            .VerticalAnchor = msoAnchorMiddle
            .MarginLeft = 12
            .WordWrap = msoFalse
            With .TextRange
                .Text = cap
                .Font.Name = STY_FONT
                .Font.Size = 9.5
                .Font.Bold = msoFalse
                .Font.Fill.ForeColor.RGB = RGB(51, 51, 51)
                .ParagraphFormat.Alignment = msoAlignLeft
            End With
        End With
    End With
End Sub

Private Sub AddName(ByVal nm As String, ByVal addr As String)
    On Error Resume Next
    ThisWorkbook.Names(nm).Delete
    On Error GoTo 0
    ThisWorkbook.Names.Add Name:=nm, RefersTo:="='" & SH_CTRL & "'!" & addr
End Sub

'==============================================================================
'  EINSTELLUNGEN / ALLGEMEINES
'==============================================================================

Private Function IsSetup() As Boolean
    Dim r1 As Range, r2 As Range
    On Error Resume Next
    Set r1 = ThisWorkbook.Names("cfgKopfzeile").RefersToRange
    Set r2 = ThisWorkbook.Names("cfgLabelRang").RefersToRange
    On Error GoTo 0
    If r1 Is Nothing Or r2 Is Nothing Then
        MsgBox "Das Tool ist noch nicht (vollst" & ChrW(228) & "ndig) eingerichtet." & vbLf & _
               "Bitte das Makro 'Tool_Einrichten' ausf" & ChrW(252) & "hren.", vbExclamation
    Else
        IsSetup = True
    End If
End Function

Private Function Cfg(ByVal nm As String) As Variant
    Cfg = ThisWorkbook.Names(nm).RefersToRange.Value
End Function

Private Sub SetCfg(ByVal nm As String, ByVal v As Variant)
    ThisWorkbook.Names(nm).RefersToRange.Value = v
End Sub

Private Function GetPrefix() As String
    GetPrefix = Trim$(CStr(Cfg("cfgPraefix")))
    If Len(GetPrefix) = 0 Then GetPrefix = DEFAULT_PREFIX
End Function

Private Sub AppFast()
    mCalc = Application.Calculation
    mAutoSec = Application.AutomationSecurity
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.AskToUpdateLinks = False
    Application.Calculation = xlCalculationManual
    Application.AutomationSecurity = msoAutomationSecurityForceDisable
End Sub

Private Sub AppRestore()
    On Error Resume Next
    If mAutoSec <> 0 Then Application.AutomationSecurity = mAutoSec
    If mCalc <> 0 Then Application.Calculation = mCalc
    Application.AskToUpdateLinks = True
    Application.DisplayAlerts = True
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.StatusBar = False
End Sub

Private Function PickFolder(ByVal title As String, ByVal startPath As String) As String
    With Application.FileDialog(msoFileDialogFolderPicker)
        .Title = title
        .AllowMultiSelect = False
        If Len(startPath) > 0 Then
            If FolderExists(startPath) Then .InitialFileName = AddSlash(startPath)
        End If
        If .Show = -1 Then PickFolder = .SelectedItems(1)
    End With
End Function

Private Function PickFile(ByVal title As String, ByVal startFolder As String) As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = title
        .AllowMultiSelect = False
        .Filters.Clear
        .Filters.Add "Excel-Dateien", "*.xlsx;*.xlsm"
        If Len(startFolder) > 0 Then
            If FolderExists(startFolder) Then .InitialFileName = AddSlash(startFolder)
        End If
        If .Show = -1 Then PickFile = .SelectedItems(1)
    End With
End Function

Private Function ListSourceFiles(ByVal folder As String, ByRef files() As String) As Long
    Dim fso As Object, f As Object, n As Long, i As Long, j As Long, tmp As String
    Dim ext As String, pre As String, ok As Boolean
    Set fso = CreateObject("Scripting.FileSystemObject")
    pre = GetPrefix()
    ReDim files(1 To 1)
    For Each f In fso.GetFolder(folder).Files
        ext = LCase$(fso.GetExtensionName(f.Name))
        ok = (ext = "xlsx" Or ext = "xlsm")
        If ok Then ok = (Left$(f.Name, 2) <> "~$")
        If ok Then ok = ((f.Attributes And 2) = 0)                                   'keine versteckten Dateien
        If ok Then ok = (StrComp(Left$(f.Name, Len(pre)), pre, vbTextCompare) <> 0)  'keine konsolidierten Dateien
        If ok Then ok = (StrComp(f.Name, ThisWorkbook.Name, vbTextCompare) <> 0)     'nicht das Tool selbst
        If ok Then
            n = n + 1
            ReDim Preserve files(1 To n)
            files(n) = f.Path
        End If
    Next f
    'alphabetisch sortieren
    For i = 2 To n
        tmp = files(i)
        j = i - 1
        Do While j >= 1
            If StrComp(files(j), tmp, vbTextCompare) <= 0 Then Exit Do
            files(j + 1) = files(j)
            j = j - 1
        Loop
        files(j + 1) = tmp
    Next i
    ListSourceFiles = n
End Function

Private Function FolderExists(ByVal p As String) As Boolean
    FolderExists = CreateObject("Scripting.FileSystemObject").FolderExists(p)
End Function

Private Function AddSlash(ByVal p As String) As String
    If Right$(p, 1) <> "\" Then p = p & "\"
    AddSlash = p
End Function

Private Function CleanText(ByVal s As String) As String
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, Chr$(160), " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    CleanText = Trim$(s)
End Function

Private Function NormHeader(ByVal v As Variant) As String
    If IsError(v) Then
        NormHeader = "#FEHLER"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        NormHeader = ""
    Else
        NormHeader = CleanText(CStr(v))
    End If
End Function

Private Function SafeFileName(ByVal s As String) As String
    Dim ch As Variant
    s = CleanText(s)
    For Each ch In Array("\", "/", ":", "*", "?", """", "<", ">", "|")
        s = Replace(s, CStr(ch), "_")
    Next ch
    s = Trim$(s)
    Do While Len(s) > 0 And Right$(s, 1) = "."
        s = Left$(s, Len(s) - 1)
    Loop
    If Len(s) > 80 Then s = Left$(s, 80)
    Select Case UCase$(s)
        Case "CON", "PRN", "AUX", "NUL", "COM1", "COM2", "COM3", "COM4", "COM5", "COM6", "COM7", "COM8", "COM9", _
             "LPT1", "LPT2", "LPT3", "LPT4", "LPT5", "LPT6", "LPT7", "LPT8", "LPT9"
            s = s & "_"
    End Select
    SafeFileName = s
End Function

Private Function ColLetter(ByVal c As Long) As String
    Dim s As String
    Do While c > 0
        s = Chr$(65 + (c - 1) Mod 26) & s
        c = (c - 1) \ 26
    Loop
    ColLetter = s
End Function

Private Function NzLong(ByVal v As Variant, ByVal dflt As Long) As Long
    If IsNumeric(v) And Not IsEmpty(v) Then NzLong = CLng(v) Else NzLong = dflt
End Function

Private Function MaxL(ByVal a As Long, ByVal b As Long) As Long
    If a > b Then MaxL = a Else MaxL = b
End Function

Private Function MinL(ByVal a As Long, ByVal b As Long) As Long
    If a < b Then MinL = a Else MinL = b
End Function
