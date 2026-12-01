Attribute VB_Name = "modMaint"
'==============================================================================
' modMaint - Allgemeine Speicherlogik fuer Stammdaten (docs Kap. 3 V1, Kap. 9)
'
' Ein Datensatz ist ein Scripting.Dictionary (Spaltenname -> Wert). SaveRecord
'   - legt neue Zeilen an oder aktualisiert vorhandene (Suche ueber den Index von tb),
'   - setzt ANGELEGT_/GEAENDERT_-Spalten,
'   - setzt die Feldhoheit durch: Felder mit Quelle S (SAP) duerfen aus Formularen
'     (quelle "FORM") nicht ueberschrieben werden, sobald sie einen Wert haben und der
'     Datensatz aus einem Import stammt (IMPORT_ID gefuellt; Tabellen ohne IMPORT_ID
'     gelten immer als SAP-gefuehrt). Von Hand angelegte Vertraege bleiben korrigierbar,
'   - sammelt Aenderungen fuer tbl_Aenderung (CommitChanges schreibt sie in einem Vorgang).
'
' Ablauf:
'   modMaint.BeginChanges
'   modMaint.SaveRecord tb, T_PROJEKT, Array(COL_PROJEKT_ID), rec, "FORM"
'   tb.Flush
'   modMaint.CommitChanges
'==============================================================================
Option Explicit

Public Const QUELLE_FORM As String = "FORM"
Public Const QUELLE_IMPORT As String = "IMPORT"
Public Const QUELLE_SYSTEM As String = "SYSTEM"

Private mChanges As Collection
Private mLogOff As Boolean
Private mMeta As Object      ' Tabelle -> Dictionary(Spalte -> Array(Typ, Pflicht, Quelle))

'------------------------------------------------------------------------------
' Datensaetze
'------------------------------------------------------------------------------

Public Function NewRecord() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set NewRecord = d
End Function

' Alle Spalten einer Zeile als Datensatz.
Public Function RecordFromRow(ByVal tb As clsTable, ByVal row As Long) As Object
    Dim d As Object, j As Long
    Set d = NewRecord()
    For j = 1 To tb.ColCount
        d(tb.ColumnName(j)) = tb.ValueAt(row, j)
    Next j
    Set RecordFromRow = d
End Function

' Liefert Array(Typ, Pflicht, Quelle) oder Empty, wenn die Spalte nicht im Schema steht.
Public Function ColumnMeta(ByVal tableName As String, ByVal colName As String) As Variant
    Dim d As Object
    Set d = MetaFor(tableName)
    If d.Exists(colName) Then ColumnMeta = d(colName)
End Function

Private Function MetaFor(ByVal tableName As String) As Object
    Dim d As Object, items As Variant, i As Long, p As Variant
    If mMeta Is Nothing Then
        Set mMeta = CreateObject("Scripting.Dictionary")
        mMeta.CompareMode = vbTextCompare
    End If
    If Not mMeta.Exists(tableName) Then
        Set d = CreateObject("Scripting.Dictionary")
        d.CompareMode = vbTextCompare
        items = TableColumnMeta(tableName)
        For i = LBound(items) To UBound(items)
            p = Split(items(i), ":")
            If UBound(p) = 3 Then d(p(0)) = Array(CStr(p(1)), CStr(p(2)), CStr(p(3)))
        Next i
        mMeta.Add tableName, d
    End If
    Set MetaFor = mMeta(tableName)
End Function

' Technische Pruefung der Werte eines Datensatzes gegen die Spaltentypen.
' Liefert Meldungen (leer = in Ordnung). Fachliche Pruefungen macht das jeweilige Fachmodul.
Public Function ValidateTypes(ByVal tableName As String, ByVal rec As Object) As Collection
    Dim errs As Collection, k As Variant, m As Variant, v As Variant
    Set errs = New Collection
    For Each k In rec.Keys
        m = ColumnMeta(tableName, CStr(k))
        v = rec(k)
        If IsArray(m) And Not IsBlankValue(v) Then
            Select Case m(0)
                Case "ZAHL", "PROZENT"
                    If Not IsNumberValue(v) Then errs.Add modText.T("VAL_ZAHL", k)
                Case "GANZZAHL"
                    If Not IsNumberValue(v) Then
                        errs.Add modText.T("VAL_GANZZAHL", k)
                    ElseIf CDbl(v) <> Fix(CDbl(v)) Then
                        errs.Add modText.T("VAL_GANZZAHL", k)
                    End If
                Case "DATUM", "DATUMZEIT"
                    If VarType(v) <> vbDate Then errs.Add modText.T("VAL_DATUM", k)
                Case "BOOL"
                    If VarType(v) <> vbBoolean Then errs.Add modText.T("VAL_LISTE", k, CStr(v))
            End Select
        End If
    Next k
    Set ValidateTypes = errs
End Function

' Speichert einen Datensatz. tb muss geladen sein und einen Index ueber keyCols haben.
' Liefert die Zeilennummer in tb.
Public Function SaveRecord(ByVal tb As clsTable, ByVal tableName As String, ByVal keyCols As Variant, _
                           ByVal rec As Object, ByVal quelle As String) As Long
    Dim keyVals() As Variant, i As Long, r As Long, k As Variant, oldV As Variant, newV As Variant
    Dim m As Variant, changed As Boolean, keyText As String, isNew As Boolean

    ReDim keyVals(0 To UBound(keyCols) - LBound(keyCols))
    For i = LBound(keyCols) To UBound(keyCols)
        If Not rec.Exists(keyCols(i)) Then
            modErr.RaiseErr ERR_VALIDATION, "modMaint.SaveRecord", modText.T("VAL_PFLICHT", CStr(keyCols(i)))
        End If
        keyVals(i - LBound(keyCols)) = rec(keyCols(i))
        keyText = keyText & IIf(Len(keyText) > 0, " / ", "") & ValueText(rec(keyCols(i)))
    Next i

    r = tb.FindRowArr(keyVals)
    isNew = (r = 0)
    If isNew Then
        r = tb.AddRow
        For Each k In rec.Keys
            tb.SetValue r, CStr(k), rec(k)
        Next k
        If tb.HasColumn(COL_ANGELEGT_AM) Then tb.SetValue r, COL_ANGELEGT_AM, Now
        If tb.HasColumn(COL_ANGELEGT_VON) Then tb.SetValue r, COL_ANGELEGT_VON, modApp.CurrentUser()
        LogChange tableName, keyText, "*", "", "angelegt", quelle
    Else
        For Each k In rec.Keys
            oldV = tb.Value(r, CStr(k))
            newV = rec(k)
            If Not ValuesEqual(oldV, newV) Then
                m = ColumnMeta(tableName, CStr(k))
                If IsArray(m) And quelle = QUELLE_FORM Then
                    If m(2) = "S" And Not IsBlankValue(oldV) And IsFromImport(tb, r) Then
                        modErr.RaiseErr ERR_VALIDATION, "modMaint.SaveRecord", modText.T("ERR_FELDHOHEIT", k)
                    End If
                End If
                tb.SetValue r, CStr(k), newV
                LogChange tableName, keyText, CStr(k), ValueText(oldV), ValueText(newV), quelle
                changed = True
            End If
        Next k
        If changed Then
            If tb.HasColumn(COL_GEAENDERT_AM) Then tb.SetValue r, COL_GEAENDERT_AM, Now
            If tb.HasColumn(COL_GEAENDERT_VON) Then tb.SetValue r, COL_GEAENDERT_VON, modApp.CurrentUser()
        End If
    End If
    SaveRecord = r
End Function

' Stammt die Zeile aus einem SAP-Import? Ohne Spalte IMPORT_ID: ja (strenge Feldhoheit).
Public Function IsFromImport(ByVal tb As clsTable, ByVal row As Long) As Boolean
    If tb.HasColumn(COL_IMPORT_ID) Then
        IsFromImport = Not IsBlankValue(tb.Value(row, COL_IMPORT_ID))
    Else
        IsFromImport = True
    End If
End Function

' Loescht eine Zeile (nur fuer Tabellen ohne Soft-Delete) und protokolliert das.
Public Sub DeleteRecord(ByVal tb As clsTable, ByVal tableName As String, ByVal row As Long, _
                        ByVal keyText As String, ByVal quelle As String)
    LogChange tableName, keyText, "*", "vorhanden", "geloescht", quelle
    tb.DeleteRow row
End Sub

'------------------------------------------------------------------------------
' Aenderungsprotokoll (tbl_Aenderung)
'------------------------------------------------------------------------------

Public Sub BeginChanges()
    Set mChanges = New Collection
End Sub

Public Sub LogChange(ByVal tableName As String, ByVal keyText As String, ByVal feld As String, _
                     ByVal altWert As String, ByVal neuWert As String, ByVal quelle As String)
    If mLogOff Then Exit Sub
    If mChanges Is Nothing Then Set mChanges = New Collection
    mChanges.Add Array(Now, modApp.CurrentUser(), tableName, keyText, feld, altWert, neuWert, quelle)
End Sub

Public Function PendingChanges() As Long
    If Not mChanges Is Nothing Then PendingChanges = mChanges.Count
End Function

Public Sub DiscardChanges()
    Set mChanges = New Collection
End Sub

' Abschalten nur fuer Tests (Protokoll bleibt dann leer).
Public Sub SetChangeLog(ByVal enabled As Boolean)
    mLogOff = Not enabled
End Sub

' Schreibt die gesammelten Aenderungen in einem Vorgang nach tbl_Aenderung.
Public Sub CommitChanges()
    Dim tb As clsTable, c As Variant, r As Long
    If mChanges Is Nothing Then Exit Sub
    If mChanges.Count = 0 Then Exit Sub
    Set tb = New clsTable
    tb.Init T_AENDERUNG
    tb.Load
    For Each c In mChanges
        r = tb.AddRow
        tb.SetValue r, COL_ZEITPUNKT, c(0)
        tb.SetValue r, COL_BENUTZER, c(1)
        tb.SetValue r, COL_TABELLE, c(2)
        tb.SetValue r, COL_SCHLUESSEL, c(3)
        tb.SetValue r, COL_FELD, c(4)
        tb.SetValue r, COL_WERT_ALT, c(5)
        tb.SetValue r, COL_WERT_NEU, c(6)
        tb.SetValue r, COL_QUELLE, c(7)
    Next c
    tb.Flush
    Set mChanges = New Collection
End Sub

'------------------------------------------------------------------------------
' Wertvergleich und -darstellung
'------------------------------------------------------------------------------

Public Function IsBlankValue(ByVal v As Variant) As Boolean
    If IsEmpty(v) Or IsNull(v) Then
        IsBlankValue = True
    ElseIf VarType(v) = vbString Then
        IsBlankValue = (Len(Trim$(v)) = 0)
    End If
End Function

Public Function IsNumberValue(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbInteger, vbLong, vbSingle, vbDouble, vbCurrency, vbDecimal, vbByte
            IsNumberValue = True
    End Select
End Function

' Leer und "" sind gleich; Zahlen mit Toleranz; Text exakt (Gross-/Kleinschreibung zaehlt).
Public Function ValuesEqual(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsError(a) Or IsError(b) Then Exit Function
    If IsBlankValue(a) And IsBlankValue(b) Then
        ValuesEqual = True
    ElseIf IsBlankValue(a) Or IsBlankValue(b) Then
        ValuesEqual = False
    ElseIf VarType(a) = vbDate Or VarType(b) = vbDate Then
        If IsDate(a) And IsDate(b) Then ValuesEqual = (CDate(a) = CDate(b))
    ElseIf IsNumberValue(a) And IsNumberValue(b) Then
        ValuesEqual = (Abs(CDbl(a) - CDbl(b)) < 0.0000001)
    ElseIf VarType(a) = vbBoolean Or VarType(b) = vbBoolean Then
        If VarType(a) = VarType(b) Then ValuesEqual = (a = b)
    Else
        ValuesEqual = (StrComp(CStr(a), CStr(b), vbBinaryCompare) = 0)
    End If
End Function

' Lesbare Darstellung fuer das Aenderungsprotokoll.
Public Function ValueText(ByVal v As Variant) As String
    If IsError(v) Then
        ValueText = "#Fehler"
    ElseIf IsEmpty(v) Or IsNull(v) Then
        ValueText = ""
    ElseIf VarType(v) = vbDate Then
        If v = Int(v) Then
            ValueText = Format$(v, "dd.mm.yyyy")
        Else
            ValueText = Format$(v, "dd.mm.yyyy hh:nn")
        End If
    ElseIf VarType(v) = vbBoolean Then
        ValueText = IIf(v, "WAHR", "FALSCH")
    Else
        ValueText = CStr(v)
    End If
End Function
