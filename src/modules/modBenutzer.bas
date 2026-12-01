Attribute VB_Name = "modBenutzer"
'==============================================================================
' modBenutzer - Pflege von tbl_Benutzer (Rollen fuer die Bedienoberflaeche, modSecurity)
' Maske: frmBenutzer (nur ADMIN). Rollen sind Bedienkomfort, keine Sicherheitsgrenze (docs Kap. 19, R3).
'
' Schutz vor Selbstaussperrung: Nach jeder Aenderung muss der angemeldete Benutzer weiterhin ADMIN sein
' (eine leere Tabelle zaehlt als "alle sind ADMIN").
'==============================================================================
Option Explicit

Public Const ROLLEN As String = "ADMIN,PFLEGE,LESER"

' Benutzer als Collection von Array(Kennung, Name, Rolle) in Tabellenreihenfolge
Public Function LoadBenutzer() As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_BENUTZER
    tb.Load
    For r = 1 To tb.RowCount
        If Len(Trim$(CStr(tb.Value(r, COL_KENNUNG)))) > 0 Then
            res.Add Array(Trim$(CStr(tb.Value(r, COL_KENNUNG))), CStr(tb.Value(r, COL_NAME)), _
                          UCase$(Trim$(CStr(tb.Value(r, COL_ROLLE)))))
        End If
    Next r
    Set LoadBenutzer = res
End Function

' Liste nach der Aenderung (kennung neu/geaendert bzw. entfernt), ohne Tabellenzugriff
Public Function NachAenderung(ByVal liste As Collection, ByVal kennung As String, ByVal anzeigeName As String, _
                              ByVal rolle As String, ByVal entfernen As Boolean) As Collection
    Dim res As Collection, x As Variant, gefunden As Boolean
    Set res = New Collection
    For Each x In liste
        If StrComp(CStr(x(0)), kennung, vbTextCompare) = 0 Then
            gefunden = True
            If Not entfernen Then res.Add Array(kennung, anzeigeName, rolle)
        Else
            res.Add x
        End If
    Next x
    If Not gefunden And Not entfernen Then res.Add Array(kennung, anzeigeName, rolle)
    Set NachAenderung = res
End Function

' Pruefung einer Aenderung; aktuell = Kennung des angemeldeten Benutzers
Public Function Validate(ByVal liste As Collection, ByVal kennung As String, ByVal rolle As String, _
                         ByVal entfernen As Boolean, ByVal aktuell As String) As Collection
    Dim errs As Collection, neu As Collection, x As Variant, ok As Boolean
    Set errs = New Collection
    If Len(Trim$(kennung)) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("BN_KENNUNG"))
    If Not entfernen And InStr(1, "," & ROLLEN & ",", "," & rolle & ",", vbBinaryCompare) = 0 Then
        errs.Add modText.T("VAL_LISTE", modText.T("BN_ROLLE"), rolle)
    End If
    If errs.Count > 0 Then
        Set Validate = errs
        Exit Function
    End If
    Set neu = NachAenderung(liste, Trim$(kennung), "", rolle, entfernen)
    If neu.Count > 0 Then
        For Each x In neu
            If StrComp(CStr(x(0)), aktuell, vbTextCompare) = 0 And CStr(x(2)) = "ADMIN" Then ok = True
        Next x
        If Not ok Then errs.Add modText.T("BN_ERR_AUSSPERREN", aktuell)
    End If
    Set Validate = errs
End Function

Public Function Save(ByVal kennung As String, ByVal anzeigeName As String, ByVal rolle As String) As Collection
    Dim errs As Collection, tb As clsTable, rec As Object
    kennung = Trim$(kennung)
    rolle = UCase$(Trim$(rolle))
    Set errs = Validate(LoadBenutzer(), kennung, rolle, False, modApp.CurrentUser())
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_BENUTZER
    tb.Load
    tb.BuildIndex COL_KENNUNG
    Set rec = modMaint.NewRecord()
    rec(COL_KENNUNG) = kennung
    rec(COL_NAME) = Trim$(anzeigeName)
    rec(COL_ROLLE) = rolle
    modMaint.SaveRecord tb, T_BENUTZER, Array(COL_KENNUNG), rec, modMaint.QUELLE_FORM
    tb.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modSecurity.Reset
    Set Save = errs
End Function

Public Function Delete(ByVal kennung As String) As Collection
    Dim errs As Collection, tb As clsTable, r As Long
    Set errs = Validate(LoadBenutzer(), kennung, "", True, modApp.CurrentUser())
    If errs.Count > 0 Then
        Set Delete = errs
        Exit Function
    End If
    modApp.BeginBulk
    modMaint.BeginChanges
    Set tb = New clsTable
    tb.Init T_BENUTZER
    tb.Load
    tb.BuildIndex COL_KENNUNG
    r = tb.FindRow(kennung)
    If r > 0 Then
        modMaint.DeleteRecord tb, T_BENUTZER, r, kennung, modMaint.QUELLE_FORM
        tb.Flush
    End If
    modMaint.CommitChanges
    modApp.EndBulk
    modSecurity.Reset
    Set Delete = errs
End Function
