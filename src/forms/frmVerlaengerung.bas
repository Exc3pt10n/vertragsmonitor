Attribute VB_Name = "frmVerlaengerung"
'==============================================================================
' frmVerlaengerung - Folgevertrag anlegen oder verknuepfen (Layout: schema/forms/frmVerlaengerung.csv)
' Fachlogik: modVerlaengerung
'
'   Set f = New frmVerlaengerung: f.OpenFor vertragId, readOnly: msg = f.ResultText: Unload f
'==============================================================================
Option Explicit

Private mVertragId As String
Private mReadOnly As Boolean
Private mResult As String

Public Property Get ResultText() As String
    ResultText = mResult
End Property

Public Sub OpenFor(ByVal vertragId As String, Optional ByVal readOnly As Boolean = False)
    Dim alt As Object, v As Variant, a As Variant, nf As String
    mVertragId = vertragId
    mReadOnly = readOnly
    Set alt = modVertrag.LoadVertrag(vertragId)
    If alt Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmVerlaengerung", _
                        modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), vertragId)
    End If
    Me.Caption = modText.T("FRM_VERLAENGERUNG")
    lblVertrag.Caption = modText.T("VL_KOPF", vertragId, CStr(alt(COL_BEZEICHNUNG)), modUI.FormatUserDate(alt(COL_START)), _
                                   modUI.FormatUserDate(alt(COL_ENDE)), modUI.FormatUserNumber(alt(COL_BUDGET_PT)), _
                                   modUI.FormatUserNumber(alt(COL_BUDGET_EUR)))
    v = modVerlaengerung.Vorschlag(alt)
    txtEnde.Value = modUI.FormatUserDate(v(0))
    txtBudgetPt.Value = modUI.FormatUserNumber(v(1))
    txtBudgetEur.Value = ""
    txtSatz.Value = modUI.FormatUserNumber(v(3))
    chkZuordnungen.Value = True
    lstKandidaten.Clear
    a = modVerlaengerung.Kandidaten(alt)
    If Not IsEmpty(a) Then lstKandidaten.List = a
    optNeu.Value = True
    nf = modVerlaengerung.Nachfolger(vertragId)
    If Len(nf) > 0 Then
        lblInfo.Caption = modText.T("VL_HAT_NACHFOLGER", nf)
    Else
        lblInfo.Caption = modText.T("VL_INFO")
    End If
    If mReadOnly Then
        cmdAusfuehren.Enabled = False
        lblInfo.Caption = modText.T("INFO_NUR_LESEN")
    End If
    UpdateEnabled
    Me.Show
End Sub

Private Sub UpdateEnabled()
    Dim neu As Boolean
    neu = optNeu.Value
    txtEnde.Enabled = neu
    txtBudgetPt.Enabled = neu
    txtBudgetEur.Enabled = neu
    txtSatz.Enabled = neu
    chkZuordnungen.Enabled = neu
    lstKandidaten.Enabled = Not neu
End Sub

Private Sub optNeu_Click()
    UpdateEnabled
End Sub

Private Sub optVerknuepfen_Click()
    UpdateEnabled
End Sub

Private Function Zahl(ByVal t As String) As Variant
    Dim ok As Boolean
    Zahl = modUI.ParseUserNumber(t, ok)
    If Not ok Then Zahl = t      ' unlesbar: Text bleibt stehen, die Pruefung meldet ihn
End Function

Private Sub cmdAusfuehren_Click()
    Dim errs As Collection, neuId As String, ok As Boolean, ende As Variant, kand As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    If optNeu.Value Then
        ende = modUI.ParseUserDate(CStr(txtEnde.Value), ok)
        If Not ok Then ende = Empty
        Set errs = modVerlaengerung.NeuAnlegen(mVertragId, ende, Zahl(CStr(txtBudgetPt.Value)), _
                                               Zahl(CStr(txtBudgetEur.Value)), Zahl(CStr(txtSatz.Value)), _
                                               CStr(txtGrund.Value), CBool(chkZuordnungen.Value), neuId)
        If errs.Count = 0 Then mResult = modText.T("VL_NEU_ANGELEGT", neuId, mVertragId)
    Else
        If lstKandidaten.ListIndex >= 0 Then kand = CStr(lstKandidaten.List(lstKandidaten.ListIndex, 0))
        Set errs = modVerlaengerung.Verknuepfen(mVertragId, kand, CStr(txtGrund.Value))
        If errs.Count = 0 Then mResult = modText.T("VL_VERKNUEPFT", kand, mVertragId)
    End If
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        mResult = ""
        Exit Sub
    End If
    Me.Hide
    Exit Sub
EH:
    mResult = ""
    modErr.Handle "frmVerlaengerung", "cmdAusfuehren_Click"
End Sub

Private Sub cmdClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
