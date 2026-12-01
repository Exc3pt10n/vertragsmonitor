Attribute VB_Name = "modTestRunner"
'==============================================================================
' modTestRunner - Minimaler Testrahmen
'
' Start: Alt+F8 -> Test_RunAll. Protokoll: <Repository>\tests\results\test_*.txt
' Testmodule (tests/vba/modTest_*.bas) haben je eine Public Sub RunTests und
' verwenden AssertEqual / AssertTrue / CaseName.
' Temporaere Tabellen liegen auf dem Blatt X_Test und werden danach entfernt.
'==============================================================================
Option Explicit

Public Const TEST_SHEET As String = "X_Test"
Public Const TEST_TABLE As String = "tblXTest"
Private Const HANDTEST_PREFIX As String = "Handtest_Kopie_"

Private mLines As Collection
Private mSuite As String
Private mCase As String
Private mPass As Long
Private mFail As Long
Private mSuitePass As Long
Private mSuiteFail As Long

Public Sub Test_RunAll()
    RunList Array("modTest_Parse", "modTest_Calendar", "modTest_File", "modTest_Table", "modTest_Ids", "modTest_Maint", "modTest_Forms", "modTest_Mitarbeiter", "modTest_Vertrag", "modTest_Import", "modTest_Cats", "modTest_Calc", "modTest_Ampel", "modTest_Listen", "modTest_Freigabe", "modTest_Massnahme", "modTest_Saison", "modTest_Benutzer", "modTest_Jahresziel", "modTest_Uebernahme", "modTest_CatsArchiv")
End Sub

' Massendaten-Test (Kriterium 17.3-4) - dauert laenger, daher nicht in Test_RunAll
Public Sub Test_Performance()
    RunList Array("modTest_Perf")
End Sub

' Automatisierter Handtest (Phase 7b) und Dashboard-Test (Phase 8a): laeuft auf einer KOPIE dieser Arbeitsmappe, die danach ohne Speichern
' geschlossen und geloescht wird - die Daten dieser Mappe bleiben unveraendert. Protokoll: tests\results\handtest_*.txt
Public Sub Test_Handtest()
    Dim path As String, wb As Workbook, ev As Boolean
    On Error GoTo EH
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Then
        MsgBox "Die Arbeitsmappe muss lokal gespeichert sein.", vbExclamation, "Vertragsmonitor Handtest"
        Exit Sub
    End If
    path = ThisWorkbook.Path & "\" & HANDTEST_PREFIX & Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
    ThisWorkbook.SaveCopyAs path
    ev = Application.EnableEvents
    Application.EnableEvents = False     ' ohne Workbook_Open der Kopie
    Set wb = Workbooks.Open(path, 0)
    Application.EnableEvents = ev
    Application.Run "'" & wb.Name & "'!modTestRunner.Handtest_InCopy"
Aufraeumen:
    On Error Resume Next
    Application.EnableEvents = ev
    If Not wb Is Nothing Then wb.Close False
    If Len(path) > 0 Then Kill path
    Exit Sub
EH:
    MsgBox "Handtest abgebrochen: " & Err.Number & " - " & Err.Description, vbExclamation, "Vertragsmonitor Handtest"
    Resume Aufraeumen
End Sub

' Nur in der Kopie aufrufen (Test_Handtest); veraendert Daten der Mappe
Public Sub Handtest_InCopy()
    If Not IsHandtestCopy() Then
        MsgBox "Handtest_InCopy laeuft nur in der Kopie - bitte Test_Handtest starten.", vbExclamation, _
               "Vertragsmonitor Handtest"
        Exit Sub
    End If
    RunList Array("modTest_Hand", "modTest_Dashboard"), "handtest_"
End Sub

Public Function IsHandtestCopy() As Boolean
    IsHandtestCopy = (Left$(ThisWorkbook.Name, Len(HANDTEST_PREFIX)) = HANDTEST_PREFIX)
End Function

Private Sub RunList(ByVal suites As Variant, Optional ByVal prefix As String = "test_")
    Dim t0 As Double, reportPath As String, nm As Variant
    On Error GoTo EH

    Set mLines = New Collection
    mPass = 0
    mFail = 0
    t0 = Timer
    Report "Testlauf " & Format$(Now, "yyyy-mm-dd hh:nn:ss") & ", Version " & APP_VERSION & ", Schema " & SCHEMA_VERSION
    Report "Excel " & Application.Version & " (Build " & Application.Build & ")"
    Application.ScreenUpdating = False

    For Each nm In suites
        RunSuite CStr(nm)
    Next nm
Finish:
    On Error Resume Next
    DropTempTable
    modCalendar.Reset
    Application.ScreenUpdating = True
    Report "Dauer: " & Format$(Timer - t0, "0.0") & " s"
    Report "ERGEBNIS: " & IIf(mFail = 0, "OK", "FEHLER") & " (" & mPass & " bestanden, " & mFail & " fehlgeschlagen)"
    reportPath = WriteReport(prefix)
    On Error GoTo 0
    MsgBox "Tests " & IIf(mFail = 0, "erfolgreich", "mit FEHLERN") & ": " & mPass & " bestanden, " & mFail & _
           " fehlgeschlagen." & vbLf & vbLf & "Protokoll: " & reportPath, _
           IIf(mFail = 0, vbInformation, vbExclamation), "Vertragsmonitor Tests"
    Exit Sub
EH:
    mFail = mFail + 1
    Report "FEHLER  Abbruch des Testlaufs: " & Err.Number & " - " & Err.Description
    Resume Finish
End Sub

' Fuehrt ein Testmodul aus; ein Laufzeitfehler bricht nur dieses Modul ab.
Private Sub RunSuite(ByVal nm As String)
    BeginSuite nm
    On Error GoTo EH
    Select Case nm
        Case "modTest_Parse": modTest_Parse.RunTests
        Case "modTest_Calendar": modTest_Calendar.RunTests
        Case "modTest_File": modTest_File.RunTests
        Case "modTest_Table": modTest_Table.RunTests
        Case "modTest_Ids": modTest_Ids.RunTests
        Case "modTest_Maint": modTest_Maint.RunTests
        Case "modTest_Forms": modTest_Forms.RunTests
        Case "modTest_Mitarbeiter": modTest_Mitarbeiter.RunTests
        Case "modTest_Vertrag": modTest_Vertrag.RunTests
        Case "modTest_Import": modTest_Import.RunTests
        Case "modTest_Cats": modTest_Cats.RunTests
        Case "modTest_Calc": modTest_Calc.RunTests
        Case "modTest_Ampel": modTest_Ampel.RunTests
        Case "modTest_Listen": modTest_Listen.RunTests
        Case "modTest_Freigabe": modTest_Freigabe.RunTests
        Case "modTest_Massnahme": modTest_Massnahme.RunTests
        Case "modTest_Saison": modTest_Saison.RunTests
        Case "modTest_Benutzer": modTest_Benutzer.RunTests
        Case "modTest_Jahresziel": modTest_Jahresziel.RunTests
        Case "modTest_Uebernahme": modTest_Uebernahme.RunTests
        Case "modTest_CatsArchiv": modTest_CatsArchiv.RunTests
        Case "modTest_Perf": modTest_Perf.RunTests
        Case "modTest_Hand": modTest_Hand.RunTests
        Case "modTest_Dashboard": modTest_Dashboard.RunTests
    End Select
    EndSuite
    Exit Sub
EH:
    Fail "Abbruch bei '" & mCase & "': Laufzeitfehler " & Err.Number & " - " & Err.Description
    modApp.EndBulk True
    EndSuite
End Sub

'------------------------------------------------------------------------------
' Assertions
'------------------------------------------------------------------------------

Public Sub CaseName(ByVal nm As String)
    mCase = nm
End Sub

Public Sub AssertTrue(ByVal condition As Boolean, ByVal msg As String)
    If condition Then
        Pass
    Else
        Fail msg & " (Bedingung nicht erfuellt)"
    End If
End Sub

' Zahlen werden mit Toleranz verglichen, Datumswerte exakt, alles andere als Text.
Public Sub AssertEqual(ByVal expected As Variant, ByVal actual As Variant, ByVal msg As String, _
                       Optional ByVal tolerance As Double = 0.000001)
    Dim ok As Boolean
    If IsError(actual) Or IsError(expected) Then
        ok = False
    ElseIf VarType(expected) = vbDate Or VarType(actual) = vbDate Then
        If IsDate(actual) And IsDate(expected) Then ok = (CDate(expected) = CDate(actual))
    ElseIf IsNumericValue(expected) And IsNumericValue(actual) Then
        ok = (Abs(CDbl(expected) - CDbl(actual)) <= tolerance)
    ElseIf VarType(expected) = vbBoolean Or VarType(actual) = vbBoolean Then
        If VarType(expected) = VarType(actual) Then ok = (expected = actual)
    Else
        ok = (VarType(expected) = VarType(actual) Or (IsEmpty(expected) And IsEmpty(actual)))
        If ok Then ok = (CStr(expected) = CStr(actual))
        If Not ok And VarType(expected) = vbString And VarType(actual) = vbString Then ok = (expected = actual)
    End If
    If ok Then
        Pass
    Else
        Fail msg & ": erwartet <" & Show(expected) & ">, erhalten <" & Show(actual) & ">"
    End If
End Sub

Private Function IsNumericValue(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            IsNumericValue = True
    End Select
End Function

Private Function Show(ByVal v As Variant) As String
    If IsError(v) Then
        Show = "#Fehler"
    ElseIf IsEmpty(v) Then
        Show = "(leer)"
    ElseIf IsNull(v) Then
        Show = "(Null)"
    ElseIf VarType(v) = vbDate Then
        Show = Format$(v, "yyyy-mm-dd") & " [Datum]"
    ElseIf VarType(v) = vbString Then
        Show = """" & v & """"
    Else
        Show = CStr(v) & " [" & TypeName(v) & "]"
    End If
End Function

Private Sub Pass()
    mPass = mPass + 1
    mSuitePass = mSuitePass + 1
End Sub

Private Sub Fail(ByVal msg As String)
    mFail = mFail + 1
    mSuiteFail = mSuiteFail + 1
    Report "FEHLER  " & mSuite & " / " & mCase & ": " & msg
End Sub

Public Sub Note(ByVal msg As String)
    Report "INFO    " & mSuite & ": " & msg
End Sub

Private Sub BeginSuite(ByVal nm As String)
    mSuite = nm
    mCase = ""
    mSuitePass = 0
    mSuiteFail = 0
End Sub

Private Sub EndSuite()
    Report IIf(mSuiteFail = 0, "OK      ", "FEHLER  ") & mSuite & ": " & mSuitePass & " bestanden, " & _
           mSuiteFail & " fehlgeschlagen"
End Sub

'------------------------------------------------------------------------------
' Hilfen fuer Testmodule
'------------------------------------------------------------------------------

' Ordner des Repositorys (vom Build gespeichert).
Public Function RepoPath() As String
    Dim s As String
    On Error Resume Next
    s = ThisWorkbook.Names("BUILD_REPO_PATH").RefersTo
    On Error GoTo 0
    If Len(s) > 3 Then RepoPath = Replace(Mid$(s, 3, Len(s) - 3), """""", """")
    If Len(RepoPath) = 0 Then Err.Raise vbObjectError + 950, "modTestRunner", "Repository-Pfad unbekannt - zuerst Build_Run ausfuehren"
End Function

' Legt auf Blatt X_Test eine leere Tabelle mit den angegebenen Spalten an.
' textCols: Spaltennamen mit Textformat (z. B. Array("ID")).
Public Function CreateTempTable(ByVal colNames As Variant, Optional ByVal textCols As Variant) As ListObject
    Dim ws As Worksheet, n As Long, j As Long, hdr() As Variant, tbl As ListObject, c As Variant

    DropTempTable
    Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))
    ws.Name = TEST_SHEET
    n = UBound(colNames) - LBound(colNames) + 1
    ReDim hdr(1 To 1, 1 To n)
    For j = 1 To n
        hdr(1, j) = colNames(LBound(colNames) + j - 1)
    Next j
    ws.Rows(1).NumberFormat = "@"
    ws.Range("A1").Resize(1, n).Value = hdr
    Set tbl = ws.ListObjects.Add(1, ws.Range("A1").Resize(1, n), , 1)
    tbl.Name = TEST_TABLE
    For j = tbl.ListRows.Count To 1 Step -1
        tbl.ListRows(j).Delete
    Next j
    If Not IsMissing(textCols) Then
        For Each c In textCols
            ws.Columns(tbl.ListColumns(CStr(c)).Range.Column).NumberFormat = "@"
        Next c
    End If
    modData.ClearCache
    Set CreateTempTable = tbl
End Function

Public Sub DropTempTable()
    Dim ws As Worksheet, alr As Boolean
    For Each ws In ThisWorkbook.Worksheets
        If ws.Name = TEST_SHEET Then
            alr = Application.DisplayAlerts
            Application.DisplayAlerts = False
            ws.Delete
            Application.DisplayAlerts = alr
            Exit For
        End If
    Next ws
    modData.ClearCache
End Sub

'------------------------------------------------------------------------------
' Protokoll
'------------------------------------------------------------------------------

Private Sub Report(ByVal line As String)
    If mLines Is Nothing Then Set mLines = New Collection
    mLines.Add line
    Debug.Print line
End Sub

Private Function WriteReport(ByVal prefix As String) As String
    Dim folder As String, path As String, f As Integer, l As Variant
    On Error GoTo EH
    folder = RepoPath() & "\tests\results"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    path = folder & "\" & prefix & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    f = FreeFile
    Open path For Output As #f
    For Each l In mLines
        Print #f, l
    Next l
    Close #f
    WriteReport = path
    Exit Function
EH:
    WriteReport = "(nicht geschrieben: " & Err.Description & " - siehe Direktfenster Strg+G)"
End Function
