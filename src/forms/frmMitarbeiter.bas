Attribute VB_Name = "frmMitarbeiter"
'==============================================================================
' frmMitarbeiter - Mitarbeiter anlegen/bearbeiten
' Layout: schema/forms/frmMitarbeiter.csv   Fachlogik: modMitarbeiter
'
'   Set f = New frmMitarbeiter: f.OpenFor "", False   ' neu
'   Set f = New frmMitarbeiter: f.OpenFor "MA000001"  ' bearbeiten
'   f.OpenFor "", False, "12345", "Muster, Max"         ' neu, vorbelegt (Klaerung unbekannter PERNR)
'==============================================================================
Option Explicit

Private mIsNew As Boolean
Private mRecId As String
Private mReadOnly As Boolean
Private mSaved As Boolean
Private mDirty As Boolean
Private mLoading As Boolean
Private mPernrAlt As String          ' geladene Personalnummer (Korrektur interner Mitarbeiter erkennen)

Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

Public Sub OpenFor(ByVal maId As String, Optional ByVal readOnly As Boolean = False, _
                   Optional ByVal prefillPernr As String = "", Optional ByVal prefillName As String = "")
    Dim p As Long
    mRecId = maId
    mIsNew = (Len(maId) = 0)
    mReadOnly = readOnly
    mLoading = True
    InitControls
    If Not mIsNew Then LoadData
    If mIsNew And Len(prefillPernr) > 0 Then
        txtPernr.Value = prefillPernr
        p = InStr(prefillName, ",")
        If p > 0 Then
            txtNachname.Value = Trim$(Left$(prefillName, p - 1))
            txtVorname.Value = Trim$(Right$(prefillName, Len(prefillName) - p))   ' nicht Mid$: Variable mRecId ueberdeckt Mid
        Else
            txtNachname.Value = Trim$(prefillName)
        End If
    End If
    UpdateArtState
    If mReadOnly Then ApplyReadOnly
    mLoading = False
    mDirty = False
    Me.Show
End Sub

Private Sub InitControls()
    Dim lief As Variant
    cboStatus.List = Split(modMitarbeiter.STATUS_LISTE, ",")
    lief = modMitarbeiter.ListLieferanten()
    cboLieferant.ColumnCount = 2
    cboLieferant.ColumnWidths = "80 pt;220 pt"
    cboLieferant.BoundColumn = 1
    cboLieferant.TextColumn = 1
    If Not IsEmpty(lief) Then cboLieferant.List = lief
    lblPernrHinweis.Caption = ""
    If mIsNew Then
        Me.Caption = modText.T("FRM_MITARBEITER_NEU")
        txtId.Value = modText.T("INFO_ID_NEU")
        optExtern.Value = True
        chkCats.Value = True
        cboStatus.Value = "AKTIV"
        lblInfo.Caption = ""
    Else
        Me.Caption = modText.T("FRM_MITARBEITER_BEARBEITEN", mRecId)
    End If
End Sub

Private Sub LoadData()
    Dim rec As Object
    Set rec = modMitarbeiter.LoadMitarbeiter(mRecId)
    If rec Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmMitarbeiter", modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_MITARBEITER"), mRecId)
    End If
    txtId.Value = CStr(rec(COL_MA_ID))
    If CStr(rec(COL_MA_ART)) = "INTERN" Then optIntern.Value = True Else optExtern.Value = True
    txtPernr.Value = CStr(rec(COL_PERNR))
    mPernrAlt = Trim$(CStr(rec(COL_PERNR)))
    If Len(mPernrAlt) > 0 Then
        If CStr(rec(COL_MA_ART)) = "INTERN" And modSecurity.IsAdmin() Then
            ' interne Mitarbeiter kommen nicht aus dem FLM-Import: Administratoren duerfen die Nummer korrigieren
            lblPernrHinweis.Caption = modText.T("INFO_PERNR_KORREKTUR")
        Else
            ' Feldhoheit: Personalnummer externer Mitarbeiter nur per SAP-Import aenderbar
            txtPernr.Enabled = False
            lblPernrHinweis.Caption = modText.T("INFO_PERNR_GESPERRT")
        End If
    End If
    chkCats.Value = (rec(COL_CATS_RELEVANT) = True)
    txtNachname.Value = CStr(rec(COL_NACHNAME))
    txtVorname.Value = CStr(rec(COL_VORNAME))
    txtOe.Value = CStr(rec(COL_OE))
    txtKst.Value = CStr(rec(COL_KOSTENSTELLE))
    cboLieferant.Value = CStr(rec(COL_LIEFERANT_ID))
    txtEintritt.Value = modUI.FormatUserDate(rec(COL_EINTRITT))
    txtAustritt.Value = modUI.FormatUserDate(rec(COL_AUSTRITT))
    SelectListValue cboStatus, CStr(rec(COL_STATUS))
    txtBemerkung.Value = CStr(rec(COL_BEMERKUNG))
    lblInfo.Caption = modText.T("INFO_ANGELEGT", modMaint.ValueText(rec(COL_ANGELEGT_AM)), CStr(rec(COL_ANGELEGT_VON)))
    If Not modMaint.IsBlankValue(rec(COL_GEAENDERT_AM)) Then
        lblInfo.Caption = lblInfo.Caption & vbLf & _
            modText.T("INFO_GEAENDERT", modMaint.ValueText(rec(COL_GEAENDERT_AM)), CStr(rec(COL_GEAENDERT_VON)))
    End If
End Sub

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

Private Sub ApplyReadOnly()
    Dim c As Object
    For Each c In Me.Controls
        Select Case TypeName(c)
            Case "TextBox", "ComboBox", "CheckBox", "OptionButton": c.Enabled = False
        End Select
    Next c
    cmdSave.Enabled = False
    lblInfo.Caption = modText.T("INFO_NUR_LESEN")
End Sub

' Lieferant nur bei externen Mitarbeitern
Private Sub UpdateArtState()
    If mReadOnly Then Exit Sub
    cboLieferant.Enabled = optExtern.Value
    lblLieferant.Enabled = optExtern.Value
End Sub

Private Sub cmdSave_Click()
    Dim rec As Object, errs As Collection, ok As Boolean, d As Variant, info As String
    On Error GoTo EH
    Set rec = modMaint.NewRecord()
    If Not mIsNew Then rec(COL_MA_ID) = mRecId
    rec(COL_MA_ART) = IIf(optIntern.Value, "INTERN", "EXTERN")
    ' gesperrte Personalnummer (aus SAP) nicht mitschreiben - sie bleibt unveraendert
    If txtPernr.Enabled Or mIsNew Then rec(COL_PERNR) = Trim$(txtPernr.Value)
    rec(COL_CATS_RELEVANT) = CBool(chkCats.Value)
    rec(COL_NACHNAME) = Trim$(txtNachname.Value)
    rec(COL_VORNAME) = Trim$(txtVorname.Value)
    rec(COL_OE) = Trim$(txtOe.Value)
    rec(COL_KOSTENSTELLE) = Trim$(txtKst.Value)
    If optExtern.Value Then
        rec(COL_LIEFERANT_ID) = modMitarbeiter.ResolveLieferant(cboLieferant.Text)
    Else
        rec(COL_LIEFERANT_ID) = ""
    End If
    d = modUI.ParseUserDate(txtEintritt.Value, ok)
    If Not ok Then
        MsgBox modText.T("VAL_DATUM", modText.T("LBL_EINTRITT")), vbExclamation, modText.T("APP_TITEL")
        txtEintritt.SetFocus
        Exit Sub
    End If
    rec(COL_EINTRITT) = d
    d = modUI.ParseUserDate(txtAustritt.Value, ok)
    If Not ok Then
        MsgBox modText.T("VAL_DATUM", modText.T("LBL_AUSTRITT")), vbExclamation, modText.T("APP_TITEL")
        txtAustritt.SetFocus
        Exit Sub
    End If
    rec(COL_AUSTRITT) = d
    rec(COL_STATUS) = cboStatus.Text
    rec(COL_BEMERKUNG) = Trim$(txtBemerkung.Value)

    Set errs = modMitarbeiter.Validate(rec, mIsNew)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    info = modMitarbeiter.SameNameInfo(rec)
    If Len(info) > 0 Then
        If MsgBox(modText.T("WARN_NAME_DOPPELT", modText.T("LBL_MITARBEITER"), info), vbQuestion + vbYesNo, _
                  modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    End If

    Set errs = modMitarbeiter.Save(rec, mIsNew)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    MsgBox modText.T("MSG_GESPEICHERT", modText.T("LBL_MITARBEITER"), _
                     modMitarbeiter.DisplayName(rec(COL_NACHNAME), rec(COL_VORNAME)) & " (" & rec(COL_MA_ID) & ")"), _
           vbInformation, modText.T("APP_TITEL")
    mDirty = False
    mSaved = True
    Me.Hide
    ' korrigierte Personalnummer: CATS-Buchungen dieser Nummer erst nach Neuzuordnung beim Mitarbeiter
    If Not mIsNew And Len(mPernrAlt) > 0 And rec.Exists(COL_PERNR) Then
        If modParse.NormKey(rec(COL_PERNR)) <> modParse.NormKey(mPernrAlt) Then
            If MsgBox(modText.T("MA_PERNR_NEU_ZUORDNEN", mPernrAlt, CStr(rec(COL_PERNR))), vbQuestion + vbYesNo, _
                      modText.T("APP_TITEL")) = vbYes Then
                info = modImportCATS.Neuzuordnen()
                If Len(info) > 0 Then MsgBox info, vbInformation, modText.T("APP_TITEL")
            End If
        End If
    End If
    Exit Sub
EH:
    modErr.Handle "frmMitarbeiter", "cmdSave_Click"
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

' Datumsfelder nach der Eingabe einheitlich anzeigen
Private Sub txtEintritt_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtEintritt
End Sub

Private Sub txtAustritt_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtAustritt
End Sub

Private Sub ReformatDate(ByVal tbx As MSForms.TextBox)
    Dim v As Variant, ok As Boolean
    v = modUI.ParseUserDate(tbx.Value, ok)
    If ok And Not IsEmpty(v) Then tbx.Value = modUI.FormatUserDate(v)
End Sub

' Aenderungen merken (Rueckfrage beim Abbrechen) und Abhaengigkeiten nachfuehren
Private Sub optIntern_Click()
    UpdateArtState
    MarkDirty
End Sub

Private Sub optExtern_Click()
    UpdateArtState
    MarkDirty
End Sub

Private Sub MarkDirty()
    If Not mLoading Then mDirty = True
End Sub

Private Sub txtPernr_Change()
    MarkDirty
End Sub

Private Sub chkCats_Click()
    MarkDirty
End Sub

Private Sub txtNachname_Change()
    MarkDirty
End Sub

Private Sub txtVorname_Change()
    MarkDirty
End Sub

Private Sub txtOe_Change()
    MarkDirty
End Sub

Private Sub txtKst_Change()
    MarkDirty
End Sub

Private Sub cboLieferant_Change()
    MarkDirty
End Sub

Private Sub txtEintritt_Change()
    MarkDirty
End Sub

Private Sub txtAustritt_Change()
    MarkDirty
End Sub

Private Sub cboStatus_Change()
    MarkDirty
End Sub

Private Sub txtBemerkung_Change()
    MarkDirty
End Sub
