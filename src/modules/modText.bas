Attribute VB_Name = "modText"
'==============================================================================
' modText - Benutzertexte aus tbl_Text (Quelle: schema/seeds/texte.csv)
'
' Der VBA-Quelltext ist reines ASCII; alle Texte mit Umlauten kommen von hier.
' Platzhalter: {0}..{9} = Argumente, {n} = Zeilenumbruch.
' T() loest nie einen Fehler aus: fehlt ein Text, wird "[SCHLUESSEL] Argumente"
' geliefert, damit Fehlermeldungen auch bei defekter Struktur sichtbar bleiben.
'==============================================================================
Option Explicit

Private mTexts As Object
Private mLoading As Boolean

Public Function T(ByVal key As String, ParamArray args() As Variant) As String
    Dim s As String, i As Long

    EnsureLoaded
    If Not mTexts Is Nothing Then
        If mTexts.Exists(key) Then s = mTexts(key)
    End If

    If Len(s) = 0 Then
        s = "[" & key & "]"
        For i = LBound(args) To UBound(args)
            s = s & " " & ToStr(args(i))
        Next i
        T = s
        Exit Function
    End If

    For i = LBound(args) To UBound(args)
        s = Replace(s, "{" & CStr(i - LBound(args)) & "}", ToStr(args(i)))
    Next i
    T = Replace(s, "{n}", vbLf)
End Function

Public Sub Reload()
    Set mTexts = Nothing
End Sub

Private Sub EnsureLoaded()
    Dim d As Object, tbl As ListObject, data As Variant
    Dim i As Long, cK As Long, cT As Long

    If (Not mTexts Is Nothing) Or mLoading Then Exit Sub
    mLoading = True
    On Error GoTo Fail

    Set d = CreateObject("Scripting.Dictionary")
    Set tbl = modData.Lo(T_TEXT)
    data = modData.ReadAll(tbl)
    If Not IsEmpty(data) Then
        cK = modData.ColIndex(tbl, COL_SCHLUESSEL)
        cT = modData.ColIndex(tbl, COL_TEXT)
        For i = 1 To UBound(data, 1)
            If Len(ToStr(data(i, cK))) > 0 Then d(ToStr(data(i, cK))) = ToStr(data(i, cT))
        Next i
    End If
    Set mTexts = d
    mLoading = False
    Exit Sub
Fail:
    ' mTexts bleibt Nothing -> naechster Aufruf versucht erneut zu laden
    mLoading = False
End Sub

Private Function ToStr(ByVal v As Variant) As String
    If IsError(v) Or IsNull(v) Or IsEmpty(v) Then
        ToStr = ""
    Else
        ToStr = CStr(v)
    End If
End Function
