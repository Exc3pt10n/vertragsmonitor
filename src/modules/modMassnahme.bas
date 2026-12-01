Attribute VB_Name = "modMassnahme"
'==============================================================================
' modMassnahme - Massnahmen zu Vertraegen (tbl_Massnahme, docs Kap. 10.3 frmMassnahme)
' Maske: frmMassnahme (Anlegen/Bearbeiten), Liste: L_Massnahmen, Anzeige im Vertrags-Dashboard.
'
' Regeln: Titel, Verantwortlich, Faellig und Status sind Pflicht; ERLEDIGT verlangt ein Ergebnis.
' Faellig darf bei neuen Massnahmen nicht in der Vergangenheit liegen (Bearbeiten alter Eintraege bleibt moeglich).
'==============================================================================
Option Explicit

Public Const STATUS_LISTE As String = "OFFEN,IN_ARBEIT,ERLEDIGT,VERWORFEN"

Public Function NewMassnahme(ByVal vertragId As String, ByVal titel As String, ByVal beschreibung As String, _
                             ByVal verantwortlich As String, ByVal faellig As Variant, ByVal status As String, _
                             ByVal ergebnis As String, Optional ByVal massnahmeId As String = "") As Object
    Dim r As Object
    Set r = modMaint.NewRecord()
    If Len(massnahmeId) > 0 Then r(COL_MASSNAHME_ID) = massnahmeId
    r(COL_VERTRAG_ID) = vertragId
    r(COL_TITEL) = Trim$(titel)
    r(COL_BESCHREIBUNG) = Trim$(beschreibung)
    r(COL_VERANTWORTLICH) = Trim$(verantwortlich)
    r(COL_FAELLIG) = faellig
    r(COL_STATUS) = UCase$(Trim$(status))
    r(COL_ERGEBNIS) = Trim$(ergebnis)
    Set NewMassnahme = r
End Function

' Pruefung ohne Tabellenzugriff
Public Function Validate(ByVal rec As Object, ByVal isNew As Boolean, ByVal heute As Date) As Collection
    Dim errs As Collection
    Set errs = New Collection
    If Len(CStr(rec(COL_VERTRAG_ID))) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_VERTRAG"))
    If Len(CStr(rec(COL_TITEL))) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("MN_TITEL"))
    If Len(CStr(rec(COL_VERANTWORTLICH))) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("MN_VERANTWORTLICH"))
    If VarType(rec(COL_FAELLIG)) <> vbDate Then
        errs.Add modText.T("VAL_DATUM", modText.T("MN_FAELLIG"))
    ElseIf isNew And rec(COL_FAELLIG) < heute Then
        errs.Add modText.T("MN_ERR_VERGANGEN")
    End If
    If InStr(1, "," & STATUS_LISTE & ",", "," & CStr(rec(COL_STATUS)) & ",", vbBinaryCompare) = 0 Or _
       Len(CStr(rec(COL_STATUS))) = 0 Then
        errs.Add modText.T("VAL_LISTE", modText.T("LBL_STATUS"), CStr(rec(COL_STATUS)))
    End If
    If CStr(rec(COL_STATUS)) = "ERLEDIGT" And Len(CStr(rec(COL_ERGEBNIS))) = 0 Then errs.Add modText.T("MN_ERR_ERGEBNIS")
    Set Validate = errs
End Function

Public Function Load(ByVal massnahmeId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_MASSNAHME
    tb.Load
    tb.BuildIndex COL_MASSNAHME_ID
    r = tb.FindRow(massnahmeId)
    If r > 0 Then Set Load = modMaint.RecordFromRow(tb, r)
End Function

' Speichert (neu: ID vergeben); Rueckgabe: Fehlerliste (leer = gespeichert)
Public Function Save(ByVal rec As Object) As Collection
    Dim errs As Collection, tb As clsTable, isNew As Boolean
    isNew = (Len(CStr(rec(COL_MASSNAHME_ID))) = 0)
    Set errs = Validate(rec, isNew, Date)
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_MASSNAHME
    tb.Load
    tb.BuildIndex COL_MASSNAHME_ID
    If isNew Then rec(COL_MASSNAHME_ID) = modIds.NextId("MASSNAHME")
    modMaint.SaveRecord tb, T_MASSNAHME, Array(COL_MASSNAHME_ID), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    Set Save = errs
End Function

Public Sub Delete(ByVal massnahmeId As String)
    Dim tb As clsTable, r As Long
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_MASSNAHME
    tb.Load
    tb.BuildIndex COL_MASSNAHME_ID
    r = tb.FindRow(massnahmeId)
    If r > 0 Then
        modMaint.DeleteRecord tb, T_MASSNAHME, r, massnahmeId, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
End Sub

' Massnahmen eines Vertrags fuer die Liste (2D, 0-basiert): ID, Titel, Faellig, Status, Verantwortlich
Public Function ListFor(ByVal vertragId As String) As Variant
    Dim tb As clsTable, r As Long, n As Long, a() As Variant, i As Long
    Set tb = New clsTable
    tb.Init T_MASSNAHME
    tb.Load
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId Then n = n + 1
    Next r
    If n = 0 Then Exit Function
    ReDim a(0 To n - 1, 0 To 4)
    For r = 1 To tb.RowCount
        If CStr(tb.Value(r, COL_VERTRAG_ID)) = vertragId Then
            a(i, 0) = CStr(tb.Value(r, COL_MASSNAHME_ID))
            a(i, 1) = CStr(tb.Value(r, COL_TITEL))
            a(i, 2) = modUI.FormatUserDate(tb.Value(r, COL_FAELLIG))
            a(i, 3) = StatusText(CStr(tb.Value(r, COL_STATUS)))
            a(i, 4) = CStr(tb.Value(r, COL_VERANTWORTLICH))
            i = i + 1
        End If
    Next r
    ListFor = a
End Function

Public Function StatusText(ByVal status As String) As String
    Select Case status
        Case "OFFEN": StatusText = modText.T("MN_ST_OFFEN")
        Case "IN_ARBEIT": StatusText = modText.T("MN_ST_IN_ARBEIT")
        Case "ERLEDIGT": StatusText = modText.T("MN_ST_ERLEDIGT")
        Case "VERWORFEN": StatusText = modText.T("MN_ST_VERWORFEN")
        Case Else: StatusText = status
    End Select
End Function

Public Function IstOffen(ByVal status As String) As Boolean
    IstOffen = (status = "OFFEN" Or status = "IN_ARBEIT")
End Function
