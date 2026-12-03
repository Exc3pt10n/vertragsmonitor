Attribute VB_Name = "frmJahresziel"
'==============================================================================
' frmJahresziel - PT-Ziele je Person und Kalenderjahr eines Vertrags (Layout: schema/forms/frmJahresziel.csv)
' Fachlogik: modJahresziel. Externe Vertraege haben eine Person (vorbelegt), interne ggf. mehrere.
'
'   Set f = New frmJahresziel: f.OpenFor vertragId, readOnly, maId: saved = f.Saved: Unload f
'==============================================================================
Option Explicit

Private mVertragId As String
Private mRecId As String            ' bearbeitetes Jahresziel ("" = neu)
Private mReadOnly As Boolean
Private mSaved As Boolean
Private mLoading As Boolean
Private mVertrag As Object
Private mPersonen As Object         ' MA_ID -> Name

Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

' maId: Person vorauswaehlen (z. B. Doppelklick in der Liste Jahresziele)
Public Sub OpenFor(ByVal vertragId As String, Optional ByVal readOnly As Boolean = False, Optional ByVal maId As String = "")
    Dim a() As Variant, i As Long, k As Variant
    mVertragId = vertragId
    mReadOnly = readOnly
    mLoading = True
    Set mVertrag = modVertrag.LoadVertrag(vertragId)
    If mVertrag Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmJahresziel", _
                        modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), vertragId)
    End If
    Me.Caption = modText.T("FRM_JAHRESZIEL")
    lblVertrag.Caption = vertragId & " - " & CStr(mVertrag(COL_BEZEICHNUNG)) & "  (" & _
                         modUI.FormatUserDate(mVertrag(COL_START)) & " - " & modUI.FormatUserDate(mVertrag(COL_ENDE)) & ")"
    Set mPersonen = modJahresziel.Personen(vertragId)
    cboPerson.Clear
    If mPersonen.Count > 0 Then
        ReDim a(0 To mPersonen.Count - 1, 0 To 1)
        For Each k In mPersonen.Keys
            a(i, 0) = CStr(k)
            a(i, 1) = mPersonen(k) & " (" & CStr(k) & ")"
            i = i + 1
        Next k
        cboPerson.List = a
    End If
    FillList
    NeuLeeren
    If Len(maId) > 0 Then SelectPerson maId
    If mPersonen.Count = 0 Then lblInfo.Caption = modText.T("JZ_KEINE_PERSON")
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
    a = modJahresziel.ListFor(mVertragId)
    If Not IsEmpty(a) Then lstJahre.List = a
    lblSumme.Caption = modJahresziel.SummenText(mVertragId)
End Sub

Private Sub SelectPerson(ByVal maId As String)
    Dim i As Long
    For i = 0 To cboPerson.ListCount - 1
        If CStr(cboPerson.List(i, 0)) = maId Then
            cboPerson.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Function GewaehltePerson() As String
    If cboPerson.ListIndex >= 0 Then GewaehltePerson = CStr(cboPerson.List(cboPerson.ListIndex, 0))
End Function

Private Sub NeuLeeren()
    Dim y As Long
    mRecId = ""
    y = Year(Date)
    If VarType(mVertrag(COL_START)) = vbDate Then
        If y < Year(mVertrag(COL_START)) Then y = Year(mVertrag(COL_START))
    End If
    txtJahr.Value = CStr(y)
    txtZiel.Value = ""
    txtBemerkung.Value = ""
    ' eine Person (extern): vorbelegt
    If cboPerson.ListCount = 1 Then cboPerson.ListIndex = 0 Else cboPerson.ListIndex = -1
    cboPerson.Enabled = True
    cmdLoeschen.Enabled = False
    lblInfo.Caption = modText.T("JZ_INFO_NEU")
End Sub

Private Sub LoadZiel(ByVal jahreszielId As String)
    Dim z As Object
    Set z = modJahresziel.Load(jahreszielId)
    If z Is Nothing Then
        NeuLeeren
        Exit Sub
    End If
    mRecId = jahreszielId
    SelectPerson CStr(z(COL_MA_ID))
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
    If Len(id) > 0 Then LoadZiel id
End Sub

Private Sub cmdNeu_Click()
    lstJahre.ListIndex = -1
    NeuLeeren
End Sub

Private Sub cmdVorschlag_Click()
    Dim v As Variant, ok As Boolean, j As Variant
    On Error GoTo EH
    j = modUI.ParseUserNumber(CStr(txtJahr.Value), ok)
    If ok And Not IsEmpty(j) Then v = modJahresziel.Vorschlag(mVertrag, CLng(j), mPersonen.Count)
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
    Set rec = modJahresziel.NewJahresziel(mVertragId, GewaehltePerson(), j, z, CStr(txtBemerkung.Value), mRecId)
    Set errs = modJahresziel.Save(rec)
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
    modJahresziel.Delete mRecId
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
