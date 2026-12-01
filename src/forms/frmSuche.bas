Attribute VB_Name = "frmSuche"
'==============================================================================
' frmSuche - Globale Suche (Layout: schema/forms/frmSuche.csv, Logik: modSuche)
' Treffer werden per Doppelklick oder "Oeffnen" in ihrer Maske geoeffnet; danach
' wird die Suche wiederholt, damit Aenderungen sichtbar sind.
'==============================================================================
Option Explicit

Public Sub OpenSearch()
    lblAnzahl.Caption = ""
    Me.Show
End Sub

Private Sub RunSearch()
    Dim res As Variant, n As Long
    lstErgebnis.Clear
    If Len(Trim$(txtSuche.Value)) < 2 Then
        lblAnzahl.Caption = modText.T("SUCHE_MIN_ZEICHEN")
        cmdOeffnen.Enabled = False
        Exit Sub
    End If
    res = modSuche.Search(txtSuche.Value, CBool(chkMitarbeiter.Value), CBool(chkProjekte.Value), _
                          CBool(chkVertraege.Value), CBool(chkInaktive.Value))
    If Not IsEmpty(res) Then
        lstErgebnis.List = res
        lstErgebnis.ListIndex = 0
        n = UBound(res, 1) + 1
    End If
    lblAnzahl.Caption = modText.T("SUCHE_ANZAHL", n)
    cmdOeffnen.Enabled = (n > 0)
End Sub

Private Sub OpenSelected()
    Dim typ As String, key As String, idx As Long
    If lstErgebnis.ListIndex < 0 Then Exit Sub
    idx = lstErgebnis.ListIndex
    typ = CStr(lstErgebnis.List(idx, 0))
    key = CStr(lstErgebnis.List(idx, 2))
    Select Case typ
        Case modSuche.TYP_MA: modUI.OpenMitarbeiter key
        Case modSuche.TYP_PROJEKT: modUI.OpenProjekt key
        Case modSuche.TYP_VERTRAG: modUI.OpenVertrag key
    End Select
    RunSearch
    If idx < lstErgebnis.ListCount Then lstErgebnis.ListIndex = idx
End Sub

Private Sub cmdSuchen_Click()
    On Error GoTo EH
    RunSearch
    Exit Sub
EH:
    modErr.Handle "frmSuche", "cmdSuchen_Click"
End Sub

Private Sub cmdOeffnen_Click()
    On Error GoTo EH
    OpenSelected
    Exit Sub
EH:
    modErr.Handle "frmSuche", "cmdOeffnen_Click"
End Sub

Private Sub lstErgebnis_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo EH
    OpenSelected
    Exit Sub
EH:
    modErr.Handle "frmSuche", "lstErgebnis_DblClick"
End Sub

' Enter in der Trefferliste oeffnet den Treffer (statt der Standardschaltflaeche "Suchen")
Private Sub lstErgebnis_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    On Error GoTo EH
    If KeyCode = vbKeyReturn Then
        KeyCode = 0
        OpenSelected
    End If
    Exit Sub
EH:
    modErr.Handle "frmSuche", "lstErgebnis_KeyDown"
End Sub

Private Sub cmdSchliessen_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
