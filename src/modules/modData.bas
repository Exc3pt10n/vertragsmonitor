Attribute VB_Name = "modData"
'==============================================================================
' modData - Low-Level-Zugriff auf Excel-Tabellen (ListObjects)
'
' Grundlage fuer die Infrastruktur (Log, Konfiguration, Texte) und ab Phase 2
' fuer clsTable. Fachcode greift spaeter ueber clsTable/Repositories zu.
'
' Wichtig: Auf geschuetzten Blaettern kann eine Tabelle auch mit
' UserInterfaceOnly NICHT erweitert werden. Schreibende Funktionen heben den
' Blattschutz deshalb kurz auf und setzen ihn danach wieder.
'==============================================================================
Option Explicit

Private mCache As Object   ' Dictionary: Tabellenname -> ListObject

' Liefert die Tabelle mit dem angegebenen Namen (Fehler, wenn nicht vorhanden).
Public Function Lo(ByVal tableName As String) As ListObject
    Dim ws As Worksheet, l As ListObject

    If mCache Is Nothing Then
        Set mCache = CreateObject("Scripting.Dictionary")
        mCache.CompareMode = vbTextCompare
    End If
    If mCache.Exists(tableName) Then
        Set l = mCache(tableName)
        If IsAlive(l) Then
            Set Lo = l
            Exit Function
        End If
        mCache.Remove tableName
    End If

    For Each ws In ThisWorkbook.Worksheets
        For Each l In ws.ListObjects
            If StrComp(l.Name, tableName, vbTextCompare) = 0 Then
                mCache.Add tableName, l
                Set Lo = l
                Exit Function
            End If
        Next l
    Next ws

    modErr.RaiseErr ERR_TABLE_MISSING, "modData.Lo", modText.T("ERR_TABELLE_FEHLT", tableName)
End Function

Public Function TableExists(ByVal tableName As String) As Boolean
    Dim l As ListObject
    On Error Resume Next
    Set l = Lo(tableName)
    TableExists = (Err.Number = 0 And Not l Is Nothing)
    Err.Clear
End Function

Public Sub ClearCache()
    Set mCache = Nothing
End Sub

' Spaltenindex (1-basiert) ueber den Spaltennamen.
Public Function ColIndex(ByVal tbl As ListObject, ByVal colName As String) As Long
    Dim i As Long
    For i = 1 To tbl.ListColumns.Count
        If StrComp(tbl.ListColumns(i).Name, colName, vbTextCompare) = 0 Then
            ColIndex = i
            Exit Function
        End If
    Next i
    modErr.RaiseErr ERR_COLUMN_MISSING, "modData.ColIndex", modText.T("ERR_SPALTE_FEHLT", tbl.Name, colName)
End Function

Public Function HasColumn(ByVal tbl As ListObject, ByVal colName As String) As Boolean
    Dim i As Long
    For i = 1 To tbl.ListColumns.Count
        If StrComp(tbl.ListColumns(i).Name, colName, vbTextCompare) = 0 Then
            HasColumn = True
            Exit Function
        End If
    Next i
End Function

' Liest den Tabelleninhalt als 2D-Array (1..Zeilen, 1..Spalten); Empty, wenn leer.
Public Function ReadAll(ByVal tbl As ListObject) As Variant
    Dim v As Variant, a() As Variant
    If tbl.ListRows.Count = 0 Then
        ReadAll = Empty
        Exit Function
    End If
    v = tbl.DataBodyRange.Value
    If IsArray(v) Then
        ReadAll = v
    Else
        ReDim a(1 To 1, 1 To 1)
        a(1, 1) = v
        ReadAll = a
    End If
End Function

' Leere Zeile (1..Spaltenzahl) fuer AppendRow.
Public Function NewRow(ByVal tbl As ListObject) As Variant
    Dim a() As Variant
    ReDim a(1 To tbl.ListColumns.Count)
    NewRow = a
End Function

Public Sub SetField(ByRef rowArr As Variant, ByVal tbl As ListObject, ByVal colName As String, ByVal value As Variant)
    rowArr(ColIndex(tbl, colName)) = value
End Sub

' Haengt eine Zeile (1D-Array aus NewRow) an.
Public Sub AppendRow(ByVal tbl As ListObject, ByVal rowArr As Variant)
    Dim a() As Variant, j As Long, n As Long
    n = tbl.ListColumns.Count
    ReDim a(1 To 1, 1 To n)
    For j = 1 To n
        a(1, j) = rowArr(LBound(rowArr) + j - 1)
    Next j
    AppendRows tbl, a
End Sub

' Haengt mehrere Zeilen an (2D-Array 1..n, 1..Spaltenzahl) - ein Schreibvorgang.
Public Sub AppendRows(ByVal tbl As ListObject, ByVal rows2D As Variant)
    Dim ws As Worksheet, wasProt As Boolean, n As Long, total As Long
    Dim firstRow As Long, nr As Long, ds As String

    n = UBound(rows2D, 1) - LBound(rows2D, 1) + 1
    If n <= 0 Then Exit Sub
    Set ws = tbl.Parent
    wasProt = modApp.UnprotectSheet(ws)
    On Error GoTo EH

    total = tbl.ListRows.Count + n
    firstRow = tbl.HeaderRowRange.Row + tbl.ListRows.Count + 1
    ws.Cells(firstRow, tbl.Range.Column).Resize(n, tbl.ListColumns.Count).Value = rows2D
    tbl.Resize tbl.HeaderRowRange.Resize(1 + total)

    If wasProt Then modApp.ProtectSheet ws
    Exit Sub
EH:
    nr = Err.Number
    ds = Err.Description
    If wasProt Then modApp.ProtectSheet ws
    Err.Raise nr, "modData.AppendRows", ds
End Sub

' Schreibt einen einzelnen Wert (Zeile = Index im Datenbereich, 1-basiert).
Public Sub WriteCell(ByVal tbl As ListObject, ByVal rowIndex As Long, ByVal colName As String, ByVal value As Variant)
    Dim ws As Worksheet, wasProt As Boolean, nr As Long, ds As String
    Set ws = tbl.Parent
    wasProt = modApp.UnprotectSheet(ws)
    On Error GoTo EH
    tbl.DataBodyRange.Cells(rowIndex, ColIndex(tbl, colName)).Value = value
    If wasProt Then modApp.ProtectSheet ws
    Exit Sub
EH:
    nr = Err.Number
    ds = Err.Description
    If wasProt Then modApp.ProtectSheet ws
    Err.Raise nr, "modData.WriteCell", ds
End Sub

' Loescht die ersten n Datenzeilen (z. B. Protokollrotation).
Public Sub DeleteFirstRows(ByVal tbl As ListObject, ByVal n As Long)
    Dim ws As Worksheet, wasProt As Boolean, nr As Long, ds As String
    If n <= 0 Or tbl.ListRows.Count = 0 Then Exit Sub
    If n > tbl.ListRows.Count Then n = tbl.ListRows.Count
    Set ws = tbl.Parent
    wasProt = modApp.UnprotectSheet(ws)
    On Error GoTo EH
    tbl.DataBodyRange.Resize(n).Delete Shift:=xlShiftUp
    If wasProt Then modApp.ProtectSheet ws
    Exit Sub
EH:
    nr = Err.Number
    ds = Err.Description
    If wasProt Then modApp.ProtectSheet ws
    Err.Raise nr, "modData.DeleteFirstRows", ds
End Sub

Private Function IsAlive(ByVal l As ListObject) As Boolean
    Dim s As String
    On Error Resume Next
    s = l.Name
    IsAlive = (Err.Number = 0)
    Err.Clear
End Function
