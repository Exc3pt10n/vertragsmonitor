Attribute VB_Name = "modFile"
'==============================================================================
' modFile - Dateien waehlen und lesen (CSV, XLSX), Pruefsumme
'
' CSV wird bewusst NICHT mit Workbooks.Open gelesen: Excel interpretiert dabei
' Datum und Dezimalzeichen nach Gebietsschema und schneidet fuehrende Nullen ab.
' Stattdessen: ADODB.Stream (Zeichensatz per BOM oder Konfiguration) + eigener
' Parser. Ergebnis aller Lesefunktionen: 2D-Array (1..Zeilen, 1..Spalten) oder Empty.
'==============================================================================
Option Explicit

Private mCrcTable(0 To 255) As Long
Private mCrcReady As Boolean

'------------------------------------------------------------------------------
' Allgemein
'------------------------------------------------------------------------------

Public Function FileExists(ByVal path As String) As Boolean
    On Error Resume Next
    FileExists = ((GetAttr(path) And vbDirectory) = 0)
    If Err.Number <> 0 Then FileExists = False
    Err.Clear
End Function

' Dateiauswahl; liefert "" bei Abbruch.
Public Function PickFile(ByVal title As String, Optional ByVal filterName As String = "Exportdateien", _
                         Optional ByVal filterPattern As String = "*.xlsx;*.xls;*.csv;*.txt") As String
    Dim fd As Object
    Set fd = Application.FileDialog(3)   ' msoFileDialogFilePicker
    fd.Title = title
    fd.AllowMultiSelect = False
    fd.Filters.Clear
    fd.Filters.Add filterName, filterPattern
    If fd.Show = -1 Then PickFile = fd.SelectedItems(1)
End Function

'------------------------------------------------------------------------------
' Text und CSV
'------------------------------------------------------------------------------

' Liest eine Textdatei. Zeichensatz: BOM (UTF-8/UTF-16) hat Vorrang, sonst
' charset bzw. Konfiguration CSV_CHARSET (Standard windows-1252).
Public Function ReadTextFile(ByVal path As String, Optional ByVal charset As String = "") As String
    Dim st As Object, bom As Variant, cs As String, s As String

    If Not FileExists(path) Then modErr.RaiseErr ERR_VALIDATION, "modFile.ReadTextFile", modText.T("ERR_DATEI_FEHLT", path)

    cs = charset
    If Len(cs) = 0 Then cs = modConfig.GetText("CSV_CHARSET", "windows-1252")

    Set st = CreateObject("ADODB.Stream")
    st.Type = 1          ' adTypeBinary
    st.Open
    st.LoadFromFile path
    If st.Size >= 2 Then
        bom = st.Read(3)
        If UBound(bom) >= 2 Then
            If bom(0) = &HEF And bom(1) = &HBB And bom(2) = &HBF Then cs = "utf-8"
        End If
        If bom(0) = &HFF And bom(1) = &HFE Then cs = "unicode"
    End If
    st.Close

    Set st = CreateObject("ADODB.Stream")
    st.Type = 2          ' adTypeText
    st.Charset = cs
    st.Open
    st.LoadFromFile path
    s = st.ReadText(-1)
    st.Close
    If Len(s) > 0 Then
        If AscW(Left$(s, 1)) = &HFEFF Then s = Mid$(s, 2)
    End If
    ReadTextFile = s
End Function

' Zerlegt CSV-Text. Anfuehrungszeichen, verdoppelte Anfuehrungszeichen sowie
' Trennzeichen und Zeilenumbrueche innerhalb von Anfuehrungszeichen werden
' unterstuetzt. Komplett leere Zeilen werden uebersprungen. Alle Werte sind Text.
Public Function ParseCsv(ByVal text As String, Optional ByVal delimiter As String = ";") As Variant
    Dim rows As Collection, cur As Collection, fld As String, inQ As Boolean
    Dim i As Long, n As Long, ch As String, nxt As String, maxCols As Long
    Dim res() As Variant, r As Long, c As Long, rowCol As Collection

    Set rows = New Collection
    Set cur = New Collection
    n = Len(text)
    i = 1
    Do While i <= n
        ch = Mid$(text, i, 1)
        If inQ Then
            If ch = """" Then
                nxt = Mid$(text, i + 1, 1)
                If nxt = """" Then
                    fld = fld & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                fld = fld & ch
            End If
        Else
            Select Case ch
                Case """"
                    inQ = True
                Case delimiter
                    cur.Add fld
                    fld = ""
                Case vbCr, vbLf
                    cur.Add fld
                    fld = ""
                    AddCsvRow rows, cur, maxCols
                    Set cur = New Collection
                    If ch = vbCr And Mid$(text, i + 1, 1) = vbLf Then i = i + 1
                Case Else
                    fld = fld & ch
            End Select
        End If
        i = i + 1
    Loop
    If Len(fld) > 0 Or cur.Count > 0 Then
        cur.Add fld
        AddCsvRow rows, cur, maxCols
    End If

    If rows.Count = 0 Then
        ParseCsv = Empty
        Exit Function
    End If
    ReDim res(1 To rows.Count, 1 To maxCols)
    r = 0
    For Each rowCol In rows
        r = r + 1
        For c = 1 To rowCol.Count
            res(r, c) = rowCol(c)
        Next c
        For c = rowCol.Count + 1 To maxCols
            res(r, c) = ""
        Next c
    Next rowCol
    ParseCsv = res
End Function

Private Sub AddCsvRow(ByVal rows As Collection, ByVal cur As Collection, ByRef maxCols As Long)
    Dim v As Variant, leer As Boolean
    leer = True
    For Each v In cur
        If Len(v) > 0 Then
            leer = False
            Exit For
        End If
    Next v
    If leer Then Exit Sub
    rows.Add cur
    If cur.Count > maxCols Then maxCols = cur.Count
End Sub

' Liest eine CSV-Datei; Trennzeichen/Zeichensatz leer = Konfiguration.
Public Function ReadCsvFile(ByVal path As String, Optional ByVal delimiter As String = "", _
                            Optional ByVal charset As String = "") As Variant
    If Len(delimiter) = 0 Then delimiter = modConfig.GetText("CSV_TRENNZEICHEN", ";")
    ReadCsvFile = ParseCsv(ReadTextFile(path, charset), delimiter)
End Function

'------------------------------------------------------------------------------
' Excel-Dateien
'------------------------------------------------------------------------------

' Liest den benutzten Bereich des ersten Blatts. firstRow liefert die
' Excel-Zeilennummer der ersten Arrayzeile (bei Leerzeilen oberhalb > 1).
Public Function ReadXlsx(ByVal path As String, Optional ByRef firstRow As Long) As Variant
    Dim wb As Workbook, rng As Range, v As Variant, a() As Variant
    Dim evt As Boolean, scr As Boolean, alr As Boolean, nr As Long, ds As String

    If Not FileExists(path) Then modErr.RaiseErr ERR_VALIDATION, "modFile.ReadXlsx", modText.T("ERR_DATEI_FEHLT", path)
    If IsWorkbookOpen(path) Then modErr.RaiseErr ERR_VALIDATION, "modFile.ReadXlsx", modText.T("ERR_DATEI_OFFEN", path)

    evt = Application.EnableEvents
    scr = Application.ScreenUpdating
    alr = Application.DisplayAlerts
    Application.EnableEvents = False
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    On Error GoTo EH

    Set wb = Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False, Notify:=False)
    ' Letzte belegte Zelle statt UsedRange: formatierte Leerspalten koennen UsedRange bis Zeile 1.048.576 aufblaehen
    Set rng = UsedData(wb.Worksheets(1))
    If rng Is Nothing Then Set rng = wb.Worksheets(1).Range("A1")
    firstRow = rng.Row
    v = rng.Value
    wb.Close SaveChanges:=False
    Set wb = Nothing

    Application.EnableEvents = evt
    Application.ScreenUpdating = scr
    Application.DisplayAlerts = alr

    If IsArray(v) Then
        ReadXlsx = v
    ElseIf IsEmpty(v) Then
        ReadXlsx = Empty
    Else
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        ReadXlsx = a
    End If
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.EnableEvents = evt
    Application.ScreenUpdating = scr
    Application.DisplayAlerts = alr
    On Error GoTo 0
    Err.Raise nr, "modFile.ReadXlsx", ds
End Function

Private Function IsWorkbookOpen(ByVal path As String) As Boolean
    Dim wb As Workbook, nm As String
    nm = Mid$(path, InStrRev(path, "\") + 1)
    For Each wb In Application.Workbooks
        If StrComp(wb.Name, nm, vbTextCompare) = 0 Then
            IsWorkbookOpen = True
            Exit Function
        End If
    Next wb
End Function

' Liest CSV oder Excel je nach Dateiendung.
Public Function ReadTable(ByVal path As String, Optional ByRef firstRow As Long) As Variant
    Dim ext As String
    ext = LCase$(Mid$(path, InStrRev(path, ".") + 1))
    Select Case ext
        Case "csv", "txt"
            firstRow = 1
            ReadTable = ReadCsvFile(path)
        Case Else
            ReadTable = ReadXlsx(path, firstRow)
    End Select
End Function

'------------------------------------------------------------------------------
' Pruefsumme (CRC32) - erkennt doppelt importierte Dateien
'------------------------------------------------------------------------------

Public Function FileCrc32(ByVal path As String) As String
    Dim st As Object, b() As Byte, i As Long, crc As Long, idx As Long

    If Not FileExists(path) Then modErr.RaiseErr ERR_VALIDATION, "modFile.FileCrc32", modText.T("ERR_DATEI_FEHLT", path)
    InitCrc
    Set st = CreateObject("ADODB.Stream")
    st.Type = 1
    st.Open
    st.LoadFromFile path
    crc = &HFFFFFFFF
    If st.Size > 0 Then
        b = st.Read(-1)
        For i = LBound(b) To UBound(b)
            idx = (crc Xor b(i)) And &HFF
            crc = (((crc And &HFFFFFF00) \ &H100) And &HFFFFFF) Xor mCrcTable(idx)
        Next i
    End If
    st.Close
    crc = crc Xor &HFFFFFFFF
    FileCrc32 = Right$("00000000" & Hex$(crc), 8)
End Function

' CRC32 eines Textes (UTF-16-Codeeinheiten als Bytes) - fuer Tests und Inhaltsvergleiche.
Public Function TextCrc32(ByVal s As String) As String
    Dim b() As Byte, i As Long, crc As Long, idx As Long
    InitCrc
    crc = &HFFFFFFFF
    If Len(s) > 0 Then
        b = s
        For i = LBound(b) To UBound(b)
            idx = (crc Xor b(i)) And &HFF
            crc = (((crc And &HFFFFFF00) \ &H100) And &HFFFFFF) Xor mCrcTable(idx)
        Next i
    End If
    crc = crc Xor &HFFFFFFFF
    TextCrc32 = Right$("00000000" & Hex$(crc), 8)
End Function

Private Sub InitCrc()
    Dim i As Long, j As Long, c As Long
    If mCrcReady Then Exit Sub
    For i = 0 To 255
        c = i
        For j = 1 To 8
            If (c And 1) <> 0 Then
                c = (((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF) Xor &HEDB88320
            Else
                c = ((c And &HFFFFFFFE) \ 2) And &H7FFFFFFF
            End If
        Next j
        mCrcTable(i) = c
    Next i
    mCrcReady = True
End Sub

'------------------------------------------------------------------------------
' Bereich von der ersten belegten Zeile/Spalte der UsedRange bis zur letzten Zelle mit Inhalt (Nothing = leer)
Private Function UsedData(ByVal ws As Worksheet) As Range
    Dim lastR As Range, lastC As Range, ur As Range
    Set ur = ws.UsedRange
    Set lastR = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                              SearchOrder:=xlByRows, SearchDirection:=xlPrevious)
    If lastR Is Nothing Then Exit Function
    Set lastC = ws.Cells.Find(What:="*", After:=ws.Cells(1, 1), LookIn:=xlFormulas, LookAt:=xlPart, _
                              SearchOrder:=xlByColumns, SearchDirection:=xlPrevious)
    Set UsedData = ws.Range(ur.Cells(1, 1), ws.Cells(lastR.Row, lastC.Column))
End Function

' Sicherungskopie (docs Kap. 12.6)
'------------------------------------------------------------------------------

' Legt eine Kopie der Arbeitsmappe im Unterordner "Sicherung" neben der Datei ab und behaelt die
' letzten keep Kopien. Liefert den Pfad der Kopie, "" wenn nicht moeglich (z. B. Mappe nie gespeichert,
' Ablage im Web) - der Import laeuft dann ohne Sicherung weiter, der Grund steht im Protokoll.
Public Function BackupWorkbook(ByVal reason As String, ByVal keep As Long) As String
    Dim folder As String, base As String, ext As String, target As String, p As Long
    On Error GoTo EH
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Then
        modLog.LogWarn "modFile", "BackupWorkbook", "keine Sicherung: Arbeitsmappe nicht lokal gespeichert"
        Exit Function
    End If
    folder = ThisWorkbook.Path & "\Sicherung"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    p = InStrRev(ThisWorkbook.Name, ".")
    If p > 0 Then
        base = Left$(ThisWorkbook.Name, p - 1)
        ext = Mid$(ThisWorkbook.Name, p)
    Else
        base = ThisWorkbook.Name
    End If
    target = folder & "\" & base & "_" & Format$(Now, "yyyymmdd-hhnnss") & "_" & reason & ext
    ThisWorkbook.SaveCopyAs target
    CleanupBackups folder, base & "_", keep
    BackupWorkbook = target
    Exit Function
EH:
    modLog.LogWarn "modFile", "BackupWorkbook", "keine Sicherung: " & Err.Description
    BackupWorkbook = ""
End Function

' Loescht die aeltesten Sicherungen (Name enthaelt den Zeitstempel, daher genuegt die Sortierung nach Namen)
Private Sub CleanupBackups(ByVal folder As String, ByVal prefix As String, ByVal keep As Long)
    Dim names As Collection, f As String, i As Long, j As Long, a() As String, t As String
    If keep < 1 Then keep = 1
    Set names = New Collection
    f = Dir$(folder & "\" & prefix & "*")
    Do While Len(f) > 0
        ' nur eigene Sicherungen (Praefix + Zeitstempel), nicht die einer gleichnamigen anderen Mappe
        If Mid$(f, Len(prefix) + 1, 15) Like "########-######" Then names.Add f
        f = Dir$()
    Loop
    If names.Count <= keep Then Exit Sub
    ReDim a(1 To names.Count)
    For i = 1 To names.Count
        a(i) = names(i)
    Next i
    For i = 2 To UBound(a)
        t = a(i)
        j = i - 1
        Do While j >= 1
            If StrComp(a(j), t, vbBinaryCompare) <= 0 Then Exit Do
            a(j + 1) = a(j)
            j = j - 1
        Loop
        a(j + 1) = t
    Next i
    For i = 1 To UBound(a) - keep
        Kill folder & "\" & a(i)
    Next i
End Sub
