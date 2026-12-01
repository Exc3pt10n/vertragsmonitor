Attribute VB_Name = "frmMassnahme"
'==============================================================================
' frmMassnahme - Massnahmen zu einem Vertrag anlegen/bearbeiten (Layout: schema/forms/frmMassnahme.csv)
' Fachlogik: modMassnahme
'
'   Set f = New frmMassnahme: f.OpenFor vertragId, massnahmeId, readOnly: saved = f.Saved: Unload f
'==============================================================================
Option Explicit

Private mVertragId As String
Private mRecId As String            ' bearbeitete Massnahme ("" = neu)
Private mReadOnly As Boolean
Private mSaved As Boolean
Private mLoading As Boolean

Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

Public Sub OpenFor(ByVal vertragId As String, Optional ByVal massnahmeId As String = "", _
                   Optional ByVal readOnly As Boolean = False)
    Dim v As Object, a() As Variant, i As Long, s As Variant
    mVertragId = vertragId
    mReadOnly = readOnly
    mLoading = True
    Set v = modVertrag.LoadVertrag(vertragId)
    If v Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmMassnahme", _
                        modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), vertragId)
    End If
    Me.Caption = modText.T("FRM_MASSNAHME")
    lblVertrag.Caption = vertragId & " - " & CStr(v(COL_BEZEICHNUNG))
    ReDim a(0 To 3, 0 To 1)
    For Each s In Split(modMassnahme.STATUS_LISTE, ",")
        a(i, 0) = CStr(s)
        a(i, 1) = modMassnahme.StatusText(CStr(s))
        i = i + 1
    Next s
    cboStatus.List = a
    FillList
    If Len(massnahmeId) > 0 Then LoadMassnahme massnahmeId Else NeuLeeren
    If mReadOnly Then
        cmdNeu.Enabled = False
        cmdSpeichern.Enabled = False
        cmdLoeschen.Enabled = False
        lblInfo.Caption = modText.T("INFO_NUR_LESEN")
    End If
    mLoading = False
    Me.Show
End Sub

Private Sub FillList()
    Dim a As Variant
    lstMassnahmen.Clear
    a = modMassnahme.ListFor(mVertragId)
    If Not IsEmpty(a) Then lstMassnahmen.List = a
End Sub

Private Sub NeuLeeren()
    mRecId = ""
    txtTitel.Value = ""
    txtVerantw.Value = ""
    txtFaellig.Value = modUI.FormatUserDate(Date + 14)
    SelectStatus "OFFEN"
    txtBeschreibung.Value = ""
    txtErgebnis.Value = ""
    cmdLoeschen.Enabled = False
    lblInfo.Caption = modText.T("MN_INFO_NEU")
End Sub

Private Sub SelectStatus(ByVal status As String)
    Dim i As Long
    For i = 0 To cboStatus.ListCount - 1
        If cboStatus.List(i, 0) = status Then
            cboStatus.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Sub LoadMassnahme(ByVal massnahmeId As String)
    Dim m As Object
    Set m = modMassnahme.Load(massnahmeId)
    If m Is Nothing Then
        NeuLeeren
        Exit Sub
    End If
    mRecId = massnahmeId
    txtTitel.Value = CStr(m(COL_TITEL))
    txtVerantw.Value = CStr(m(COL_VERANTWORTLICH))
    txtFaellig.Value = modUI.FormatUserDate(m(COL_FAELLIG))
    SelectStatus CStr(m(COL_STATUS))
    txtBeschreibung.Value = CStr(m(COL_BESCHREIBUNG))
    txtErgebnis.Value = CStr(m(COL_ERGEBNIS))
    cmdLoeschen.Enabled = Not mReadOnly
    lblInfo.Caption = modText.T("MN_INFO_BEARBEITEN", massnahmeId)
End Sub

Private Sub lstMassnahmen_Click()
    If mLoading Then Exit Sub
    If lstMassnahmen.ListIndex >= 0 Then LoadMassnahme CStr(lstMassnahmen.List(lstMassnahmen.ListIndex, 0))
End Sub

Private Sub cmdNeu_Click()
    lstMassnahmen.ListIndex = -1
    NeuLeeren
End Sub

Private Sub cmdSpeichern_Click()
    Dim rec As Object, errs As Collection, ok As Boolean, f As Variant, st As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    f = modUI.ParseUserDate(CStr(txtFaellig.Value), ok)
    If Not ok Then f = Empty
    If cboStatus.ListIndex >= 0 Then st = CStr(cboStatus.List(cboStatus.ListIndex, 0))
    Set rec = modMassnahme.NewMassnahme(mVertragId, CStr(txtTitel.Value), CStr(txtBeschreibung.Value), _
                                        CStr(txtVerantw.Value), f, st, CStr(txtErgebnis.Value), mRecId)
    Set errs = modMassnahme.Save(rec)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    mSaved = True
    mLoading = True
    FillList
    mLoading = False
    LoadMassnahme CStr(rec(COL_MASSNAHME_ID))
    lblInfo.Caption = modText.T("MN_GESPEICHERT", CStr(rec(COL_MASSNAHME_ID)))
    Exit Sub
EH:
    modErr.Handle "frmMassnahme", "cmdSpeichern_Click"
End Sub

Private Sub cmdLoeschen_Click()
    On Error GoTo EH
    If mReadOnly Or Len(mRecId) = 0 Then Exit Sub
    If MsgBox(modText.T("MN_LOESCHEN_FRAGE", mRecId), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    modMassnahme.Delete mRecId
    mSaved = True
    mLoading = True
    FillList
    mLoading = False
    NeuLeeren
    Exit Sub
EH:
    modErr.Handle "frmMassnahme", "cmdLoeschen_Click"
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
