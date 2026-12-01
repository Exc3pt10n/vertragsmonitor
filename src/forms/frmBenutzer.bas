Attribute VB_Name = "frmBenutzer"
'==============================================================================
' frmBenutzer - Benutzer und Rollen pflegen (Layout: schema/forms/frmBenutzer.csv), Fachlogik: modBenutzer
'
'   Set f = New frmBenutzer: f.OpenFor readOnly: Unload f
'==============================================================================
Option Explicit

Private mReadOnly As Boolean

Public Sub OpenFor(Optional ByVal readOnly As Boolean = False)
    Dim a() As Variant, i As Long, r As Variant
    mReadOnly = readOnly
    Me.Caption = modText.T("FRM_BENUTZER")
    ReDim a(0 To 2, 0 To 1)
    For Each r In Split(modBenutzer.ROLLEN, ",")
        a(i, 0) = CStr(r)
        a(i, 1) = modSecurity.RoleText(CStr(r))
        i = i + 1
    Next r
    cboRolle.List = a
    cboRolle.ListIndex = 1
    FillList
    lblInfo.Caption = modText.T("BN_INFO")
    If mReadOnly Then
        cmdSpeichern.Enabled = False
        cmdLoeschen.Enabled = False
        cmdIch.Enabled = False
        lblInfo.Caption = modText.T("KF_NUR_ADMIN")
    End If
    Me.Show
End Sub

Private Sub FillList()
    Dim c As Collection, a() As Variant, i As Long, x As Variant
    lblAktuell.Caption = modText.T("BN_AKTUELL", modApp.CurrentUser(), modSecurity.RoleText(modSecurity.CurrentRole()))
    lstBenutzer.Clear
    Set c = modBenutzer.LoadBenutzer()
    If c.Count = 0 Then Exit Sub
    ReDim a(0 To c.Count - 1, 0 To 2)
    For Each x In c
        a(i, 0) = x(0)
        a(i, 1) = x(1)
        a(i, 2) = modSecurity.RoleText(CStr(x(2)))
        i = i + 1
    Next x
    lstBenutzer.List = a
End Sub

Private Sub lstBenutzer_Click()
    Dim c As Collection, x As Variant, i As Long
    If lstBenutzer.ListIndex < 0 Then Exit Sub
    Set c = modBenutzer.LoadBenutzer()
    x = c(lstBenutzer.ListIndex + 1)
    txtKennung.Value = x(0)
    txtName.Value = x(1)
    For i = 0 To cboRolle.ListCount - 1
        If cboRolle.List(i, 0) = x(2) Then cboRolle.ListIndex = i
    Next i
End Sub

Private Sub cmdIch_Click()
    txtKennung.Value = modApp.CurrentUser()
    cboRolle.ListIndex = 0
End Sub

Private Sub cmdSpeichern_Click()
    Dim errs As Collection, rolle As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    If cboRolle.ListIndex >= 0 Then rolle = CStr(cboRolle.List(cboRolle.ListIndex, 0))
    Set errs = modBenutzer.Save(CStr(txtKennung.Value), CStr(txtName.Value), rolle)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    FillList
    Exit Sub
EH:
    modErr.Handle "frmBenutzer", "cmdSpeichern_Click"
End Sub

Private Sub cmdLoeschen_Click()
    Dim errs As Collection
    On Error GoTo EH
    If mReadOnly Or Len(Trim$(CStr(txtKennung.Value))) = 0 Then Exit Sub
    If MsgBox(modText.T("BN_LOESCHEN_FRAGE", CStr(txtKennung.Value)), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    Set errs = modBenutzer.Delete(CStr(txtKennung.Value))
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    txtKennung.Value = ""
    txtName.Value = ""
    FillList
    Exit Sub
EH:
    modErr.Handle "frmBenutzer", "cmdLoeschen_Click"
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
