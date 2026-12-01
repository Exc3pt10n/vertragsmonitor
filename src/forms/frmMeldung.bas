Attribute VB_Name = "frmMeldung"
'==============================================================================
' frmMeldung - Meldung mit langer, scrollbarer und kopierbarer Liste (Layout: schema/forms/frmMeldung.csv)
'
'   Set f = New frmMeldung: f.Zeige titel, text: Unload f      (ueber modUI.ShowMeldung)
'==============================================================================
Option Explicit

Public Sub Zeige(ByVal titel As String, ByVal text As String)
    Me.Caption = modText.T("APP_TITEL")
    lblTitel.Caption = titel
    txtText.Value = text
    Me.Show
End Sub

Private Sub cmdKopieren_Click()
    txtText.SetFocus
    txtText.SelStart = 0
    txtText.SelLength = Len(txtText.Value)
    txtText.Copy
    cmdKopieren.Caption = modText.T("MELDUNG_KOPIERT")
End Sub

Private Sub cmdOk_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
