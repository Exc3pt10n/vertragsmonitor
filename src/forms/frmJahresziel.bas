Attribute VB_Name = "frmJahresziel"
'==============================================================================
' frmJahresziel - PT-Ziele je Kalenderjahr eines Vertrags pflegen (Layout: schema/forms/frmJahresziel.csv)
' Fachlogik: modJahresziel
'
'   Set f = New frmJahresziel: f.OpenFor vertragId, readOnly: saved = f.Saved: Unload f
'   Set f = New frmJahresziel: f.OpenFor maId, readOnly, True        ' Jahresziele eines Mitarbeiters
'==============================================================================
Option Explicit

Private mVertragId As String
Private mRecId As String            ' bearbeitetes Jahresziel ("" = neu)
Private mReadOnly As Boolean
Private mSaved As Boolean
Private mLoading As Boolean
Private mVertrag As Object          ' Bezug: Vertrag bzw. Mitarbeiter
Private mFuerMa As Boolean

Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

Public Sub OpenFor(ByVal vertragId As String, Optional ByVal readOnly As Boolean = False, _
                   Optional ByVal fuerMa As Boolean = False)
    mVertragId = vertragId
    mReadOnly = readOnly
    mFuerMa = fuerMa
    mLoading = True
    Set mVertrag = modJahresziel.LoadBezug(vertragId, fuerMa)
    If mVertrag Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmJahresziel", modText.T("VAL_NICHT_GEFUNDEN", _
                        modText.T(IIf(fuerMa, "LBL_MITARBEITER", "LBL_VERTRAG")), vertragId)
    End If
    If mFuerMa Then
        Me.Caption = modText.T("FRM_MA_JAHRESZIEL")
        lblVertrag.Caption = modMitarbeiter.DisplayName(mVertrag(COL_NACHNAME), mVertrag(COL_VORNAME)) & "  (" & _
                             vertragId & ", " & CStr(mVertrag(COL_MA_ART)) & ")"
        lblKopf.Caption = modText.T("JZ_MA_KOPF")
        cmdVorschlag.Enabled = False
    Else
        Me.Caption = modText.T("FRM_JAHRESZIEL")
        lblVertrag.Caption = vertragId & " - " & CStr(mVertrag(COL_BEZEICHNUNG)) & "  (" & _
                             modUI.FormatUserDate(mVertrag(COL_START)) & " - " & modUI.FormatUserDate(mVertrag(COL_ENDE)) & ")"
    End If
    FillList
    NeuLeeren
    If mReadOnly Then
        cmdNeu.Enabled = False
        cmdSpeichern.Enabled = False
        cmdLoeschen.Enabled = False
        cmdVorschlag.Enabled = False
        lblInfo.Caption = modText.T("INFO_NUR_LESEN")
    End If
    mLoading = False
    Me.Show
End Sub

Private Sub FillList()
    Dim a As Variant
    lstJahre.Clear
    a = modJahresziel.ListFor(mVertragId, mFuerMa)
    If Not IsEmpty(a) Then lstJahre.List = a
    lblSumme.Caption = modJahresziel.SummenText(mVertragId, mFuerMa)
End Sub

Private Sub NeuLeeren()
    Dim y As Long
    mRecId = ""
    y = Year(Date)
    If Not mFuerMa Then
        If VarType(mVertrag(COL_START)) = vbDate Then
            If y < Year(mVertrag(COL_START)) Then y = Year(mVertrag(COL_START))
        End If
    End If
    txtJahr.Value = CStr(y)
    txtZiel.Value = ""
    txtBemerkung.Value = ""
    cmdLoeschen.Enabled = False
    lblInfo.Caption = modText.T("JZ_INFO_NEU")
End Sub

Private Sub LoadZiel(ByVal jahreszielId As String)
    Dim z As Object
    Set z = modJahresziel.Load(jahreszielId, mFuerMa)
    If z Is Nothing Then
        NeuLeeren
        Exit Sub
    End If
    mRecId = jahreszielId
    txtJahr.Value = CStr(z(COL_JAHR))
    txtZiel.Value = modUI.FormatUserNumber(z(COL_ZIEL_PT), 1)
    txtBemerkung.Value = CStr(z(COL_BEMERKUNG))
    cmdLoeschen.Enabled = Not mReadOnly
    lblInfo.Caption = modText.T("JZ_INFO_BEARBEITEN", jahreszielId)
End Sub

Private Sub lstJahre_Click()
    Dim id As String
    If mLoading Then Exit Sub
    If lstJahre.ListIndex < 0 Then Exit Sub
    id = CStr(lstJahre.List(lstJahre.ListIndex, 0))
    If Len(id) > 0 Then
        LoadZiel id
    Else
        ' Jahr ohne Ziel (nur Ist/Forecast): neues Ziel fuer dieses Jahr vorbereiten
        NeuLeeren
        txtJahr.Value = CStr(lstJahre.List(lstJahre.ListIndex, 1))
    End If
End Sub

Private Sub cmdNeu_Click()
    lstJahre.ListIndex = -1
    NeuLeeren
End Sub

Private Sub cmdVorschlag_Click()
    Dim v As Variant, ok As Boolean, j As Variant
    On Error GoTo EH
    j = modUI.ParseUserNumber(CStr(txtJahr.Value), ok)
    If ok And Not IsEmpty(j) And Not mFuerMa Then v = modJahresziel.Vorschlag(mVertrag, CLng(j))
    If IsEmpty(v) Then
        lblInfo.Caption = modText.T("JZ_KEIN_VORSCHLAG")
    Else
        txtZiel.Value = modUI.FormatUserNumber(v, 1)
        lblInfo.Caption = modText.T("JZ_VORSCHLAG")
    End If
    Exit Sub
EH:
    modErr.Handle "frmJahresziel", "cmdVorschlag_Click"
End Sub

Private Sub cmdSpeichern_Click()
    Dim rec As Object, errs As Collection, ok As Boolean, j As Variant, z As Variant
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    j = modUI.ParseUserNumber(CStr(txtJahr.Value), ok)
    If Not ok Then j = Empty
    z = modUI.ParseUserNumber(CStr(txtZiel.Value), ok)
    If Not ok Then z = Empty
    Set rec = modJahresziel.NewJahresziel(mVertragId, j, z, CStr(txtBemerkung.Value), mRecId, mFuerMa)
    Set errs = modJahresziel.Save(rec, mFuerMa)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    mSaved = True
    mLoading = True
    FillList
    mLoading = False
    LoadZiel CStr(rec(COL_JAHRESZIEL_ID))
    lblInfo.Caption = modText.T("JZ_GESPEICHERT", CStr(rec(COL_JAHRESZIEL_ID)))
    Exit Sub
EH:
    modErr.Handle "frmJahresziel", "cmdSpeichern_Click"
End Sub

Private Sub cmdLoeschen_Click()
    On Error GoTo EH
    If mReadOnly Or Len(mRecId) = 0 Then Exit Sub
    If MsgBox(modText.T("JZ_LOESCHEN_FRAGE", mRecId), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    modJahresziel.Delete mRecId, mFuerMa
    mSaved = True
    mLoading = True
    FillList
    mLoading = False
    NeuLeeren
    Exit Sub
EH:
    modErr.Handle "frmJahresziel", "cmdLoeschen_Click"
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
