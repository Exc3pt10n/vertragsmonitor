Attribute VB_Name = "modSperre"
'==============================================================================
' modSperre - Single-Writer-Sperre fuer lange Schreibvorgaenge (docs Kap. 7, tbl_Sperre auf S_System)
'
' Import, Neuberechnung und Neuzuordnung setzen die Sperre. Arbeitet ein anderer Benutzer gerade (Sperre juenger
' als SPERRE_MAX_STUNDEN), wird abgebrochen. Aeltere Sperren gelten als verwaist (z. B. Excel-Absturz) und werden
' uebernommen; beim Oeffnen der Mappe weist App_Init darauf hin. Verschachtelte Aufrufe (Import -> Neuberechnung)
' zaehlen mit: erst das letzte Loesen gibt die Sperre frei.
' Wirkt nur, wenn mehrere Personen dieselbe Datei bearbeiten (SharePoint, Phase 10); lokal ist sie unschaedlich.
' Einschraenkung (Phase 10 zu testen): Waehrend des Vorgangs ist AutoSave aus (modApp.BeginBulk); andere sehen die
' Sperre daher erst, wenn die Mappe synchronisiert wird. Ob ein explizites Speichern nach Setzen noetig ist,
' klaert der SharePoint-Test.
'==============================================================================
Option Explicit

Private mTiefe As Long

' Sperre setzen; False = ein anderer Benutzer arbeitet gerade (Meldung wurde angezeigt)
Public Function Setzen(ByVal vorgang As String) As Boolean
    Dim tb As clsTable, von As String, seit As Variant, alter As Double, r As Long
    Set tb = New clsTable
    tb.Init T_SPERRE
    tb.Load
    If tb.RowCount > 0 Then
        von = CStr(tb.Value(1, COL_GESPERRT_VON))
        seit = tb.Value(1, COL_GESPERRT_SEIT)
        If Len(von) > 0 And StrComp(von, modApp.CurrentUser(), vbTextCompare) <> 0 And VarType(seit) = vbDate Then
            alter = (Now - seit) * 24
            If alter < modConfig.GetNum("SPERRE_MAX_STUNDEN", 2) Then
                MsgBox modText.T("SP_GESPERRT", von, Format$(seit, "dd.mm.yyyy hh:nn"), _
                                 CStr(tb.Value(1, COL_VORGANG))), vbExclamation, modText.T("APP_TITEL")
                Exit Function
            End If
            modLog.LogWarn "modSperre", "Setzen", "Verwaiste Sperre von " & von & " uebernommen"
        End If
    End If
    If mTiefe = 0 Or tb.RowCount = 0 Then
        tb.Clear
        r = tb.AddRow
        tb.SetValue r, COL_GESPERRT_VON, modApp.CurrentUser()
        tb.SetValue r, COL_GESPERRT_SEIT, Now
        tb.SetValue r, COL_VORGANG, vorgang
        tb.Flush
    End If
    mTiefe = mTiefe + 1
    Setzen = True
End Function

Public Sub Loesen()
    Dim tb As clsTable
    If mTiefe > 0 Then mTiefe = mTiefe - 1
    If mTiefe > 0 Then Exit Sub
    On Error Resume Next
    Set tb = New clsTable
    tb.Init T_SPERRE
    tb.Load
    If tb.RowCount > 0 Then
        tb.Clear
        tb.Flush
    End If
End Sub

' Hinweistext zu einer vorhandenen Sperre beim Oeffnen ("" = keine). Eigene Sperre (Absturz) wird geloest.
Public Function PruefenBeimOeffnen() As String
    Dim tb As clsTable, von As String, seit As Variant
    On Error GoTo EH
    mTiefe = 0
    Set tb = New clsTable
    tb.Init T_SPERRE
    tb.Load
    If tb.RowCount = 0 Then Exit Function
    von = CStr(tb.Value(1, COL_GESPERRT_VON))
    seit = tb.Value(1, COL_GESPERRT_SEIT)
    If Len(von) = 0 Or StrComp(von, modApp.CurrentUser(), vbTextCompare) = 0 Then
        tb.Clear
        tb.Flush
        Exit Function
    End If
    If VarType(seit) = vbDate Then
        If (Now - seit) * 24 >= modConfig.GetNum("SPERRE_MAX_STUNDEN", 2) Then
            PruefenBeimOeffnen = modText.T("SP_VERWAIST", von, Format$(seit, "dd.mm.yyyy hh:nn"))
        Else
            PruefenBeimOeffnen = modText.T("SP_AKTIV", von, Format$(seit, "dd.mm.yyyy hh:nn"), CStr(tb.Value(1, COL_VORGANG)))
        End If
    End If
    Exit Function
EH:
    PruefenBeimOeffnen = ""
End Function

' Admin-Makro (Alt+F8): Sperre von Hand aufheben
Public Sub Admin_SperreAufheben()
    On Error GoTo EH
    mTiefe = 1
    Loesen
    MsgBox modText.T("SP_AUFGEHOBEN"), vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modSperre", "Admin_SperreAufheben"
End Sub
