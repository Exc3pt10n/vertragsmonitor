Attribute VB_Name = "modIds"
'==============================================================================
' modIds - Vergabe technischer Schluessel aus tbl_Nummernkreis
'
'   id = modIds.NextId("VERTRAG")        ' -> "V000001"
'   ids = modIds.NextIds("CATS_OVERRIDE", 50)
'
' Jeder Aufruf schreibt den neuen Zaehlerstand sofort zurueck. Fuer Massen-
' vergaben NextIds verwenden (ein Schreibvorgang).
' Begruendung (docs Kap. 5.3): MAX()+1 ueber die Datentabelle bricht bei
' geloeschten oder archivierten Zeilen.
'==============================================================================
Option Explicit

Public Function NextId(ByVal objekt As String, Optional ByVal tableName As String = "") As String
    Dim ids As Variant
    ids = NextIds(objekt, 1, tableName)
    NextId = ids(1)
End Function

' Liefert ein Array (1..anzahl) aufeinanderfolgender Schluessel.
Public Function NextIds(ByVal objekt As String, ByVal anzahl As Long, Optional ByVal tableName As String = "") As Variant
    Dim tb As clsTable, r As Long, n As Long, stellen As Long, praefix As String
    Dim res() As String, i As Long

    If anzahl < 1 Then modErr.RaiseErr ERR_VALIDATION, "modIds.NextIds", "anzahl < 1"
    Set tb = New clsTable
    If Len(tableName) = 0 Then tableName = T_NUMMERNKREIS
    tb.Init tableName
    tb.Load
    tb.BuildIndex COL_OBJEKT
    r = tb.FindRow(objekt)
    If r = 0 Then modErr.RaiseErr ERR_CONFIG_MISSING, "modIds.NextIds", modText.T("ERR_NUMMERNKREIS_FEHLT", objekt)

    praefix = CStr(tb.Value(r, COL_PRAEFIX))
    stellen = CLng(Val(CStr(tb.Value(r, COL_STELLEN))))
    If stellen < 1 Then stellen = 6
    n = CLng(Val(CStr(tb.Value(r, COL_LETZTE_NR))))

    ReDim res(1 To anzahl)
    For i = 1 To anzahl
        res(i) = praefix & Format$(n + i, String$(stellen, "0"))
    Next i
    tb.SetValue r, COL_LETZTE_NR, n + anzahl
    tb.Flush
    NextIds = res
End Function
