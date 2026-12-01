Attribute VB_Name = "modConfig"
'==============================================================================
' modConfig - Zugriff auf tbl_Config
'
' Werte werden einmal geladen und im Speicher gehalten (Reload nach Aenderung).
' Die Spalte TYP (NUM, TEXT, BOOL, DATUM) bestimmt die Umwandlung.
' Getter mit Default liefern den Default, wenn der Schluessel fehlt; ohne
' Default wird ERR_CONFIG_MISSING ausgeloest.
'==============================================================================
Option Explicit

Private mCfg As Object   ' Dictionary: Schluessel -> Array(Wert, Typ, Zeilenindex)

Public Sub Reload()
    Set mCfg = Nothing
End Sub

Public Function Exists(ByVal key As String) As Boolean
    EnsureLoaded
    Exists = mCfg.Exists(key)
End Function

Public Function GetValue(ByVal key As String, Optional ByVal defaultValue As Variant) As Variant
    EnsureLoaded
    If mCfg.Exists(key) Then
        GetValue = mCfg(key)(0)
    ElseIf Not IsMissing(defaultValue) Then
        GetValue = defaultValue
    Else
        modErr.RaiseErr ERR_CONFIG_MISSING, "modConfig.GetValue", modText.T("ERR_CONFIG_FEHLT", key)
    End If
End Function

Public Function GetNum(ByVal key As String, Optional ByVal defaultValue As Variant) As Double
    Dim v As Variant
    v = GetValue(key, defaultValue)
    If IsEmpty(v) Then
        GetNum = 0
    ElseIf IsNumeric(v) Then
        GetNum = CDbl(v)
    Else
        modErr.RaiseErr ERR_CONFIG_INVALID, "modConfig.GetNum", key & ": " & CStr(v)
    End If
End Function

Public Function GetText(ByVal key As String, Optional ByVal defaultValue As Variant) As String
    Dim v As Variant
    v = GetValue(key, defaultValue)
    If IsEmpty(v) Or IsNull(v) Then
        GetText = ""
    Else
        GetText = CStr(v)
    End If
End Function

Public Function GetBool(ByVal key As String, Optional ByVal defaultValue As Variant) As Boolean
    Dim v As Variant
    v = GetValue(key, defaultValue)
    If VarType(v) = vbBoolean Then
        GetBool = v
    ElseIf IsNumeric(v) Then
        GetBool = (CDbl(v) <> 0)
    Else
        Select Case UCase$(Trim$(CStr(v)))
            Case "TRUE", "WAHR", "JA", "X": GetBool = True
            Case Else: GetBool = False
        End Select
    End If
End Function

Public Function GetDate(ByVal key As String, Optional ByVal defaultValue As Variant) As Date
    Dim v As Variant
    v = GetValue(key, defaultValue)
    If IsDate(v) Then
        GetDate = CDate(v)
    Else
        modErr.RaiseErr ERR_CONFIG_INVALID, "modConfig.GetDate", key & ": " & CStr(v)
    End If
End Function

' Aendert einen vorhandenen Parameter (Tabelle und Speicher).
Public Sub SetValue(ByVal key As String, ByVal value As Variant)
    Dim tbl As ListObject, entry As Variant
    EnsureLoaded
    If Not mCfg.Exists(key) Then
        modErr.RaiseErr ERR_CONFIG_MISSING, "modConfig.SetValue", modText.T("ERR_CONFIG_FEHLT", key)
    End If
    entry = mCfg(key)
    Set tbl = modData.Lo(T_CONFIG)
    modData.WriteCell tbl, CLng(entry(2)), COL_WERT, value
    entry(0) = value
    mCfg(key) = entry
End Sub

Private Sub EnsureLoaded()
    Dim d As Object, tbl As ListObject, data As Variant
    Dim i As Long, cK As Long, cW As Long, cT As Long, k As String

    If Not mCfg Is Nothing Then Exit Sub
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set tbl = modData.Lo(T_CONFIG)
    data = modData.ReadAll(tbl)
    If Not IsEmpty(data) Then
        cK = modData.ColIndex(tbl, COL_SCHLUESSEL)
        cW = modData.ColIndex(tbl, COL_WERT)
        cT = modData.ColIndex(tbl, COL_TYP)
        For i = 1 To UBound(data, 1)
            If Not IsError(data(i, cK)) Then
                k = Trim$(CStr(data(i, cK)))
                If Len(k) > 0 Then d(k) = Array(data(i, cW), UCase$(Trim$(CStr(data(i, cT)))), i)
            End If
        Next i
    End If
    Set mCfg = d
End Sub
