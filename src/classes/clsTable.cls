VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsTable"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsTable - Arraybasierter Zugriff auf eine Excel-Tabelle (ListObject)
'
' Ablauf:  Init -> Load -> lesen/aendern im Speicher -> Flush (ein Schreibvorgang)
'
'   Dim t As New clsTable
'   t.Init T_VERTRAG
'   t.Load
'   t.BuildIndex COL_VERTRAG_ID
'   r = t.FindRow("V000001")
'   If r > 0 Then t.SetValue r, COL_STATUS, "AKTIV"
'   r = t.AddRow: t.SetValue r, COL_VERTRAG_ID, "V000002"
'   t.Flush
'
' Zeilennummern sind 1-basiert und beziehen sich auf den Speicherstand. Geloeschte
' Zeilen behalten ihre Nummer bis zum naechsten Flush/Load (IsDeleted = True).
' Spaltenzugriff nur ueber Namen (Index wird intern zwischengespeichert).
'==============================================================================
Option Explicit

Private Const KEY_SEP As String = vbTab

Private mName As String
Private mData() As Variant      ' (1..Kapazitaet, 1..Spalten)
Private mDeleted() As Boolean   ' (1..Kapazitaet)
Private mRows As Long           ' belegte Zeilen inkl. geloeschter
Private mCap As Long
Private mCols As Long
Private mColMap As Object       ' Spaltenname -> Index
Private mColNames() As String
Private mIndex As Object        ' Schluessel -> Zeile (erste lebende Zeile mit diesem Schluessel)
Private mKeyCount As Object     ' Schluessel -> Anzahl lebender Zeilen
Private mIndexCols() As Long
Private mLoaded As Boolean
Private mDirty As Boolean

'------------------------------------------------------------------------------
' Initialisierung und Laden
'------------------------------------------------------------------------------

Public Sub Init(ByVal tableName As String)
    mName = tableName
    mLoaded = False
    mDirty = False
    Set mIndex = Nothing
End Sub

Public Property Get Name() As String
    Name = mName
End Property

' Liest Kopf und Daten der Tabelle in den Speicher. headerOnly: nur die Spalten (leerer Speicherstand,
' z. B. bevor ReplaceData den ganzen Inhalt ersetzt - spart bei grossen Tabellen eine Kopie).
Public Sub Load(Optional ByVal headerOnly As Boolean = False)
    Dim tbl As ListObject, v As Variant, i As Long, j As Long

    Set tbl = modData.Lo(mName)
    mCols = tbl.ListColumns.Count
    ReDim mColNames(1 To mCols)
    Set mColMap = CreateObject("Scripting.Dictionary")
    mColMap.CompareMode = vbTextCompare
    For j = 1 To mCols
        mColNames(j) = tbl.ListColumns(j).Name
        If Not mColMap.Exists(mColNames(j)) Then mColMap.Add mColNames(j), j
    Next j

    mRows = tbl.ListRows.Count
    If headerOnly Then mRows = 0
    mCap = mRows
    If mCap < 16 Then mCap = 16
    ReDim mData(1 To mCap, 1 To mCols)
    ReDim mDeleted(1 To mCap)
    If mRows > 0 Then
        v = tbl.DataBodyRange.Value
        If IsArray(v) Then
            For i = 1 To mRows
                For j = 1 To mCols
                    mData(i, j) = v(i, j)
                Next j
            Next i
        Else
            mData(1, 1) = v
        End If
    End If

    Set mIndex = Nothing
    mLoaded = True
    mDirty = False
End Sub

'------------------------------------------------------------------------------
' Struktur
'------------------------------------------------------------------------------

' Anzahl der Zeilen inkl. geloeschter (fuer Schleifen: For r = 1 To t.RowCount).
Public Property Get RowCount() As Long
    RowCount = mRows
End Property

' Anzahl nicht geloeschter Zeilen.
Public Property Get LiveCount() As Long
    Dim i As Long, n As Long
    For i = 1 To mRows
        If Not mDeleted(i) Then n = n + 1
    Next i
    LiveCount = n
End Property

Public Property Get ColCount() As Long
    ColCount = mCols
End Property

Public Property Get IsDirty() As Boolean
    IsDirty = mDirty
End Property

Public Function ColIndex(ByVal colName As String) As Long
    EnsureLoaded
    If mColMap.Exists(colName) Then
        ColIndex = mColMap(colName)
    Else
        modErr.RaiseErr ERR_COLUMN_MISSING, "clsTable.ColIndex", modText.T("ERR_SPALTE_FEHLT", mName, colName)
    End If
End Function

Public Function HasColumn(ByVal colName As String) As Boolean
    EnsureLoaded
    HasColumn = mColMap.Exists(colName)
End Function

Public Function ColumnName(ByVal colIdx As Long) As String
    ColumnName = mColNames(colIdx)
End Function

'------------------------------------------------------------------------------
' Werte
'------------------------------------------------------------------------------

Public Function Value(ByVal row As Long, ByVal colName As String) As Variant
    CheckRow row
    Value = mData(row, ColIndex(colName))
End Function

Public Sub SetValue(ByVal row As Long, ByVal colName As String, ByVal v As Variant)
    Dim c As Long
    CheckRow row
    c = ColIndex(colName)
    If IndexColumn(c) Then IndexRemove row
    mData(row, c) = v
    If IndexColumn(c) Then IndexAdd row
    mDirty = True
End Sub

' Schneller Zugriff ueber Spaltenindex (ColIndex einmal vor der Schleife ermitteln).
Public Function ValueAt(ByVal row As Long, ByVal colIdx As Long) As Variant
    ValueAt = mData(row, colIdx)
End Function

Public Sub SetValueAt(ByVal row As Long, ByVal colIdx As Long, ByVal v As Variant)
    If IndexColumn(colIdx) Then IndexRemove row
    mData(row, colIdx) = v
    If IndexColumn(colIdx) Then IndexAdd row
    mDirty = True
End Sub

Public Function IsDeleted(ByVal row As Long) As Boolean
    IsDeleted = mDeleted(row)
End Function

' Neue leere Zeile; liefert ihre Nummer.
Public Function AddRow() As Long
    EnsureLoaded
    If mRows = mCap Then Grow
    mRows = mRows + 1
    mDeleted(mRows) = False
    mDirty = True
    AddRow = mRows
End Function

Public Sub DeleteRow(ByVal row As Long)
    CheckRow row
    IndexRemove row
    mDeleted(row) = True
    mDirty = True
End Sub

' Entfernt alle Zeilen (z. B. vor dem Neuschreiben einer Ergebnistabelle).
Public Sub Clear()
    EnsureLoaded
    mRows = 0
    mCap = 16
    ReDim mData(1 To mCap, 1 To mCols)
    ReDim mDeleted(1 To mCap)
    If Not mIndex Is Nothing Then
        mIndex.RemoveAll
        mKeyCount.RemoveAll
    End If
    mDirty = True
End Sub

' Lebende Zeilen als Array (1..n, 1..Spalten + extraCols); n = LiveCount. Bei 0 Zeilen ein
' Array mit einer leeren Zeile (VBA kennt keine leeren Arrays). Fuer Massenverarbeitung (CATS).
Public Function ToArray(Optional ByVal extraCols As Long = 0) As Variant
    Dim a() As Variant, i As Long, j As Long, k As Long, n As Long
    EnsureLoaded
    n = LiveCount
    If n = 0 Then
        ReDim a(1 To 1, 1 To mCols + extraCols)
    Else
        ReDim a(1 To n, 1 To mCols + extraCols)
    End If
    For i = 1 To mRows
        If Not mDeleted(i) Then
            k = k + 1
            For j = 1 To mCols
                a(k, j) = mData(i, j)
            Next j
        End If
    Next i
    ToArray = a
End Function

' Lebende Zeilen als clsRow (ein gemeinsamer Spaltenindex statt eines Dictionaries je Zeile).
' Fuer Massenverarbeitung (Berechnung, Zuordnung); Zugriff ueber row.Item(COL_...).
Public Function RowObjects() As Collection
    Dim idx As Object, res As Collection, i As Long, j As Long, r As clsRow, vals() As Variant
    EnsureLoaded
    Set idx = CreateObject("Scripting.Dictionary")
    idx.CompareMode = vbTextCompare
    For j = 1 To mCols
        If Not idx.Exists(mColNames(j)) Then idx.Add mColNames(j), j - 1
    Next j
    Set res = New Collection
    For i = 1 To mRows
        If Not mDeleted(i) Then
            ReDim vals(0 To mCols - 1)
            For j = 1 To mCols
                vals(j - 1) = mData(i, j)
            Next j
            Set r = New clsRow
            r.InitValues idx, vals
            res.Add r
        End If
    Next i
    Set RowObjects = res
End Function

' Ersetzt den gesamten Speicherstand durch die ersten n Zeilen von data (Spalten 1..ColCount in
' Tabellenreihenfolge, weitere Spalten werden ignoriert). Geschrieben wird erst mit Flush.
Public Sub ReplaceData(ByRef data As Variant, ByVal n As Long)
    Dim i As Long, j As Long
    EnsureLoaded
    mRows = n
    mCap = n
    If mCap < 16 Then mCap = 16
    ReDim mData(1 To mCap, 1 To mCols)
    ReDim mDeleted(1 To mCap)
    For i = 1 To n
        For j = 1 To mCols
            mData(i, j) = data(i, j)
        Next j
    Next i
    If Not mIndex Is Nothing Then
        mIndex.RemoveAll
        mKeyCount.RemoveAll
        For i = 1 To mRows
            IndexAdd i
        Next i
    End If
    mDirty = True
End Sub

'------------------------------------------------------------------------------
' Index
'------------------------------------------------------------------------------

' Baut einen Index ueber bis zu vier Spalten. Bei doppelten Schluesseln
' liefert FindRow die erste Zeile; DuplicateCount zaehlt die ueberzaehligen Zeilen.
' Bewusst ohne ParamArray: 64-Bit-VBA uebergibt Array-Elemente (z. B. e(0)) an einen
' ParamArray als Speicheradresse statt als Wert (Windows-Test 01.12.2026).
Public Sub BuildIndex(ByVal col1 As String, Optional ByVal col2 As String = "", _
                      Optional ByVal col3 As String = "", Optional ByVal col4 As String = "")
    Dim i As Long, n As Long, names(1 To 4) As String
    EnsureLoaded
    names(1) = col1
    names(2) = col2
    names(3) = col3
    names(4) = col4
    For i = 1 To 4
        If Len(names(i)) > 0 Then n = i Else Exit For
    Next i
    ReDim mIndexCols(1 To n)
    For i = 1 To n
        mIndexCols(i) = ColIndex(names(i))
    Next i
    Set mIndex = CreateObject("Scripting.Dictionary")
    mIndex.CompareMode = vbTextCompare
    Set mKeyCount = CreateObject("Scripting.Dictionary")
    mKeyCount.CompareMode = vbTextCompare
    For i = 1 To mRows
        If Not mDeleted(i) Then IndexAdd i
    Next i
End Sub

' Anzahl Zeilen, deren Schluessel bereits in einer frueheren Zeile vorkommt.
Public Property Get DuplicateCount() As Long
    Dim k As Variant, n As Long
    If mKeyCount Is Nothing Then Exit Property
    For Each k In mKeyCount.Keys
        If mKeyCount(k) > 1 Then n = n + mKeyCount(k) - 1
    Next k
    DuplicateCount = n
End Property

' Zeile zum Schluessel (Werte in Reihenfolge der Indexspalten); 0 = nicht gefunden.
' ByVal-Parameter statt ParamArray: VBA kopiert die Werte beim Aufruf (siehe BuildIndex).
Public Function FindRow(ByVal key1 As Variant, Optional ByVal key2 As Variant, _
                        Optional ByVal key3 As Variant, Optional ByVal key4 As Variant) As Long
    Dim a() As Variant, n As Long
    n = 1
    If Not IsMissing(key2) Then n = 2
    If Not IsMissing(key3) Then n = 3
    If Not IsMissing(key4) Then n = 4
    ReDim a(0 To n - 1)
    a(0) = key1
    If n >= 2 Then a(1) = key2
    If n >= 3 Then a(2) = key3
    If n >= 4 Then a(3) = key4
    FindRow = FindRowArr(a)
End Function

' Wie FindRow, Schluesselwerte als Array (z. B. aus einem Datensatz zusammengestellt).
Public Function FindRowArr(ByVal keyValues As Variant) As Long
    Dim k As String, i As Long
    If mIndex Is Nothing Then
        modErr.RaiseErr ERR_BASE + 20, "clsTable.FindRow", "Kein Index fuer " & mName & " (BuildIndex fehlt)"
    End If
    Dim v As Variant
    For i = LBound(keyValues) To UBound(keyValues)
        v = keyValues(i)
        k = k & KEY_SEP & KeyPart(v)
    Next i
    If mIndex.Exists(k) Then FindRowArr = mIndex(k)
End Function

'------------------------------------------------------------------------------
' Zurueckschreiben
'------------------------------------------------------------------------------

' Schreibt den Speicherstand in einem Vorgang zurueck. Geloeschte Zeilen werden
' entfernt, danach ist die Zeilennummerierung lueckenlos (Index wird neu gebaut).
Public Sub Flush()
    Dim tbl As ListObject, ws As Worksheet, wasProt As Boolean
    Dim outArr() As Variant, live As Long, i As Long, j As Long, k As Long
    Dim curRows As Long, nr As Long, ds As String, newData() As Variant, newDel() As Boolean
    Dim isText() As Boolean

    EnsureLoaded
    live = LiveCount
    Set tbl = modData.Lo(mName)
    Set ws = tbl.Parent
    curRows = tbl.ListRows.Count

    wasProt = modApp.UnprotectSheet(ws)
    On Error GoTo EH

    ' ueberzaehlige Zeilen am Ende entfernen
    If curRows > live Then
        tbl.DataBodyRange.Offset(live).Resize(curRows - live).Delete Shift:=xlShiftUp
    End If

    If live > 0 Then
        ' Spalten ohne Textformat: Excel wuerde Text wie "30", "01.12." oder "=x" beim
        ' Schreiben umdeuten. Solche Texte werden mit Apostroph als Text geschrieben.
        ReDim isText(1 To mCols)
        For j = 1 To mCols
            isText(j) = (tbl.HeaderRowRange.Cells(1, j).Offset(1, 0).NumberFormat = "@")
        Next j
        ReDim outArr(1 To live, 1 To mCols)
        k = 0
        For i = 1 To mRows
            If Not mDeleted(i) Then
                k = k + 1
                For j = 1 To mCols
                    If Not isText(j) And VarType(mData(i, j)) = vbString Then
                        If Len(mData(i, j)) > 0 Then
                            outArr(k, j) = "'" & mData(i, j)
                        Else
                            outArr(k, j) = Empty
                        End If
                    Else
                        outArr(k, j) = mData(i, j)
                    End If
                Next j
            End If
        Next i
        tbl.HeaderRowRange.Offset(1).Resize(live, mCols).Value = outArr
        If tbl.ListRows.Count <> live Then tbl.Resize tbl.HeaderRowRange.Resize(1 + live)
    End If

    If wasProt Then modApp.ProtectSheet ws
    On Error GoTo 0

    ' Speicher kompaktieren
    mCap = live
    If mCap < 16 Then mCap = 16
    ReDim newData(1 To mCap, 1 To mCols)
    ReDim newDel(1 To mCap)
    k = 0
    For i = 1 To mRows
        If Not mDeleted(i) Then
            k = k + 1
            For j = 1 To mCols
                newData(k, j) = mData(i, j)
            Next j
        End If
    Next i
    mData = newData
    mDeleted = newDel
    mRows = live
    If Not mIndex Is Nothing Then RebuildIndex
    mDirty = False
    Exit Sub
EH:
    nr = Err.Number
    ds = Err.Description
    If wasProt Then modApp.ProtectSheet ws
    Err.Raise nr, "clsTable.Flush(" & mName & ")", ds
End Sub

'------------------------------------------------------------------------------
' intern
'------------------------------------------------------------------------------

Private Sub EnsureLoaded()
    If Not mLoaded Then
        If Len(mName) = 0 Then modErr.RaiseErr ERR_BASE + 21, "clsTable", "clsTable ohne Init verwendet"
        Load
    End If
End Sub

Private Sub CheckRow(ByVal row As Long)
    EnsureLoaded
    If row < 1 Or row > mRows Then
        modErr.RaiseErr ERR_BASE + 22, "clsTable", "Zeile " & row & " ausserhalb von " & mName & " (1.." & mRows & ")"
    End If
End Sub

Private Sub Grow()
    Dim newData() As Variant, newDel() As Boolean, i As Long, j As Long, newCap As Long
    newCap = mCap * 2
    ReDim newData(1 To newCap, 1 To mCols)
    ReDim newDel(1 To newCap)
    For i = 1 To mRows
        newDel(i) = mDeleted(i)
        For j = 1 To mCols
            newData(i, j) = mData(i, j)
        Next j
    Next i
    mData = newData
    mDeleted = newDel
    mCap = newCap
End Sub

Private Function IndexColumn(ByVal colIdx As Long) As Boolean
    Dim i As Long
    If mIndex Is Nothing Then Exit Function
    For i = LBound(mIndexCols) To UBound(mIndexCols)
        If mIndexCols(i) = colIdx Then
            IndexColumn = True
            Exit Function
        End If
    Next i
End Function

Private Function RowKey(ByVal row As Long) As String
    Dim i As Long, k As String
    For i = LBound(mIndexCols) To UBound(mIndexCols)
        k = k & KEY_SEP & KeyPart(mData(row, mIndexCols(i)))
    Next i
    RowKey = k
End Function

Private Sub IndexAdd(ByVal row As Long)
    Dim k As String
    If mIndex Is Nothing Then Exit Sub
    If mDeleted(row) Then Exit Sub
    k = RowKey(row)
    mKeyCount(k) = mKeyCount(k) + 1
    If Not mIndex.Exists(k) Then
        mIndex.Add k, row
    ElseIf row < mIndex(k) Then
        mIndex(k) = row
    End If
End Sub

Private Sub IndexRemove(ByVal row As Long)
    Dim k As String, i As Long
    If mIndex Is Nothing Then Exit Sub
    If mDeleted(row) Then Exit Sub
    k = RowKey(row)
    If Not mKeyCount.Exists(k) Then Exit Sub
    mKeyCount(k) = mKeyCount(k) - 1
    If mKeyCount(k) <= 0 Then
        mKeyCount.Remove k
        If mIndex.Exists(k) Then mIndex.Remove k
    ElseIf mIndex(k) = row Then
        ' naechste lebende Zeile mit demselben Schluessel suchen (nur bei Dubletten)
        mIndex.Remove k
        For i = 1 To mRows
            If i <> row And Not mDeleted(i) Then
                If RowKey(i) = k Then
                    mIndex.Add k, i
                    Exit For
                End If
            End If
        Next i
    End If
End Sub

Private Sub RebuildIndex()
    Dim i As Long
    mIndex.RemoveAll
    mKeyCount.RemoveAll
    For i = 1 To mRows
        If Not mDeleted(i) Then IndexAdd i
    Next i
End Sub

' Einheitliche Schluesseldarstellung: Datum ISO, Zahlen ohne Gebietsschema,
' Text getrimmt (Vergleich ohne Gross-/Kleinschreibung ueber CompareMode).
Private Function KeyPart(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then
        KeyPart = ""
    ElseIf VarType(v) = vbDate Or (VarType(v) <> vbString And IsDate(v) And Not IsNumeric(v)) Then
        KeyPart = Format$(CDate(v), "yyyy-mm-dd")
    ElseIf VarType(v) = vbBoolean Then
        KeyPart = IIf(v, "TRUE", "FALSE")
    ElseIf IsNumeric(v) And VarType(v) <> vbString Then
        KeyPart = Trim$(Str$(v))
    Else
        KeyPart = Trim$(CStr(v))
    End If
End Function
