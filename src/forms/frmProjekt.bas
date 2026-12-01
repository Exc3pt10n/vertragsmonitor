Attribute VB_Name = "frmProjekt"
'==============================================================================
' frmProjekt - Projekt anlegen/bearbeiten inkl. Kontierungsmuster
' Layout: schema/forms/frmProjekt.csv   Fachlogik: modProjekt
'
'   Set f = New frmProjekt: f.OpenFor ""      ' neues Projekt
'   Set f = New frmProjekt: f.OpenFor "P-4711" ' vorhandenes Projekt
'==============================================================================
Option Explicit

Private mIsNew As Boolean
Private mRecId As String
Private mKont As Collection      ' Array(KONTIERUNG, KONT_TYP, PRIORITAET)
Private mDirty As Boolean
Private mLoading As Boolean
Private mReadOnly As Boolean
Private mSaved As Boolean

' True, wenn gespeichert wurde (fuer das Aktualisieren der Listen)
Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

Public Sub OpenFor(ByVal projektId As String, Optional ByVal readOnly As Boolean = False)
    mRecId = projektId
    mIsNew = (Len(projektId) = 0)
    mReadOnly = readOnly
    mLoading = True
    InitControls
    If Not mIsNew Then LoadData
    If mReadOnly Then ApplyReadOnly
    mLoading = False
    mDirty = False
    Me.Show
End Sub

Private Sub InitControls()
    cboStatus.List = Split(modProjekt.STATUS_LISTE, ",")
    cboKontTyp.List = Split(modProjekt.KONT_TYP_LISTE, ",")
    cboKontTyp.Value = "PSP"
    txtPrio.Value = CStr(modProjekt.PRIO_DEFAULT)
    Set mKont = New Collection
    If mIsNew Then
        Me.Caption = modText.T("FRM_PROJEKT_NEU")
        cboStatus.Value = "AKTIV"
        lblInfo.Caption = ""
    Else
        Me.Caption = modText.T("FRM_PROJEKT_BEARBEITEN", mRecId)
        txtId.Enabled = False
    End If
    RefreshKontList
End Sub

Private Sub ApplyReadOnly()
    Dim c As Object
    For Each c In Me.Controls
        Select Case TypeName(c)
            Case "TextBox", "ComboBox", "CheckBox", "OptionButton": c.Enabled = False
        End Select
    Next c
    cmdKontAdd.Enabled = False
    cmdKontDel.Enabled = False
    cmdSave.Enabled = False
    lblInfo.Caption = modText.T("INFO_NUR_LESEN")
End Sub

Private Sub LoadData()
    Dim rec As Object, k As Variant
    Set rec = modProjekt.LoadProjekt(mRecId)
    If rec Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmProjekt", modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_PROJEKT"), mRecId)
    End If
    txtId.Value = CStr(rec(COL_PROJEKT_ID))
    txtName.Value = CStr(rec(COL_PROJEKTNAME))
    txtVerantw.Value = CStr(rec(COL_VERANTWORTLICHER))
    txtBudget.Value = modUI.FormatUserNumber(rec(COL_BUDGET_EUR))
    SelectListValue cboStatus, CStr(rec(COL_STATUS))
    lblInfo.Caption = modText.T("INFO_ANGELEGT", modMaint.ValueText(rec(COL_ANGELEGT_AM)), CStr(rec(COL_ANGELEGT_VON)))
    If Not modMaint.IsBlankValue(rec(COL_GEAENDERT_AM)) Then
        lblInfo.Caption = lblInfo.Caption & vbLf & _
            modText.T("INFO_GEAENDERT", modMaint.ValueText(rec(COL_GEAENDERT_AM)), CStr(rec(COL_GEAENDERT_VON)))
    End If
    For Each k In modProjekt.LoadKontierungen(mRecId)
        mKont.Add k
    Next k
    RefreshKontList
End Sub

' Waehlt den Listeneintrag ohne Gross-/Kleinschreibung und Leerzeichen aus; unbekannte Werte
' bleiben unausgewaehlt (Style=2 wuerde beim direkten Setzen einen Laufzeitfehler ausloesen).
Private Sub SelectListValue(ByVal cbo As MSForms.ComboBox, ByVal v As String)
    Dim i As Long
    cbo.ListIndex = -1
    For i = 0 To cbo.ListCount - 1
        If StrComp(Trim$(cbo.List(i)), Trim$(v), vbTextCompare) = 0 Then
            cbo.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

Private Sub RefreshKontList()
    Dim a() As Variant, i As Long
    lstKont.Clear
    If mKont.Count = 0 Then Exit Sub
    ReDim a(0 To mKont.Count - 1, 0 To 2)
    For i = 1 To mKont.Count
        a(i - 1, 0) = mKont(i)(0)
        a(i - 1, 1) = mKont(i)(1)
        a(i - 1, 2) = CStr(mKont(i)(2))
    Next i
    lstKont.List = a
End Sub

Private Sub cmdKontAdd_Click()
    Dim k As String, prio As Variant, ok As Boolean, i As Long
    On Error GoTo EH
    k = Trim$(txtKont.Value)
    If Len(k) = 0 Then
        MsgBox modText.T("VAL_PFLICHT", modText.T("LBL_KONTIERUNG")), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    prio = modUI.ParseUserNumber(txtPrio.Value, ok)
    If Not ok Or IsEmpty(prio) Then
        MsgBox modText.T("VAL_GANZZAHL", modText.T("LBL_PRIORITAET")), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    If prio <> Fix(prio) Or prio < 0 Then
        MsgBox modText.T("VAL_GANZZAHL", modText.T("LBL_PRIORITAET")), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    For i = 1 To mKont.Count
        If StrComp(mKont(i)(0), k, vbTextCompare) = 0 Then
            MsgBox modText.T("VAL_KONT_DOPPELT", k), vbExclamation, modText.T("APP_TITEL")
            Exit Sub
        End If
    Next i
    mKont.Add Array(k, CStr(cboKontTyp.Value), CLng(prio))
    RefreshKontList
    txtKont.Value = ""
    txtKont.SetFocus
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmProjekt", "cmdKontAdd_Click"
End Sub

Private Sub cmdKontDel_Click()
    On Error GoTo EH
    If lstKont.ListIndex < 0 Then Exit Sub
    mKont.Remove lstKont.ListIndex + 1
    RefreshKontList
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmProjekt", "cmdKontDel_Click"
End Sub

Private Sub cmdSave_Click()
    Dim rec As Object, errs As Collection, budget As Variant, ok As Boolean
    On Error GoTo EH
    Set rec = modMaint.NewRecord()
    rec(COL_PROJEKT_ID) = Trim$(txtId.Value)
    rec(COL_PROJEKTNAME) = Trim$(txtName.Value)
    rec(COL_VERANTWORTLICHER) = Trim$(txtVerantw.Value)
    rec(COL_STATUS) = cboStatus.Text
    budget = modUI.ParseUserNumber(txtBudget.Value, ok)
    If Not ok Then
        MsgBox modText.T("VAL_ZAHL", modText.T("LBL_BUDGET_EUR")), vbExclamation, modText.T("APP_TITEL")
        txtBudget.SetFocus
        Exit Sub
    End If
    rec(COL_BUDGET_EUR) = budget

    Set errs = modProjekt.SaveProjekt(rec, mKont, mIsNew)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    MsgBox modText.T("MSG_GESPEICHERT", modText.T("LBL_PROJEKT"), CStr(rec(COL_PROJEKT_ID))), vbInformation, modText.T("APP_TITEL")
    mDirty = False
    mSaved = True
    Me.Hide
    Exit Sub
EH:
    modErr.Handle "frmProjekt", "cmdSave_Click"
End Sub

Private Sub cmdCancel_Click()
    If ConfirmDiscard() Then Me.Hide
End Sub

Private Function ConfirmDiscard() As Boolean
    If Not mDirty Then
        ConfirmDiscard = True
    Else
        ConfirmDiscard = (MsgBox(modText.T("MSG_UNGESPEICHERT"), vbQuestion + vbYesNo, modText.T("APP_TITEL")) = vbYes)
    End If
End Function

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        If ConfirmDiscard() Then Me.Hide
    End If
End Sub

' Aenderungen merken (fuer die Rueckfrage beim Abbrechen)
Private Sub txtId_Change()
    If Not mLoading Then mDirty = True
End Sub

Private Sub txtName_Change()
    If Not mLoading Then mDirty = True
End Sub

Private Sub txtVerantw_Change()
    If Not mLoading Then mDirty = True
End Sub

' Budget nach der Eingabe einheitlich formatieren (ungueltige Eingaben bleiben stehen)
Private Sub txtBudget_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    Dim v As Variant, ok As Boolean
    v = modUI.ParseUserNumber(txtBudget.Value, ok)
    If ok And Not IsEmpty(v) Then txtBudget.Value = modUI.FormatUserNumber(v)
End Sub

Private Sub txtBudget_Change()
    If Not mLoading Then mDirty = True
End Sub

Private Sub cboStatus_Change()
    If Not mLoading Then mDirty = True
End Sub
