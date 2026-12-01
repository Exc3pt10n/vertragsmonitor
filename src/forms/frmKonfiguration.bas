Attribute VB_Name = "frmKonfiguration"
'==============================================================================
' frmKonfiguration - Parameter und Ampel-Schwellwerte (Layout: schema/forms/frmKonfiguration.csv)
' Fachlogik: modKonfiguration (Pruefen, Speichern), modCalc.Recalculate (Neuberechnung)
'
'   Set f = New frmKonfiguration: f.OpenFor readOnly: msg = f.ResultText: Unload f
'
' "Uebernehmen" merkt eine Aenderung vor (Liste zeigt sie mit *), "Speichern" prueft und speichert alle
' vorgemerkten Aenderungen gemeinsam (z. B. Forecastgewichte mit Summe 1).
'==============================================================================
Option Explicit

Private mReadOnly As Boolean
Private mResult As String
Private mParams As Collection
Private mSchwellen As Collection
Private mOffenP As Object     ' Schluessel -> neuer Wert
Private mOffenS As Object     ' SchwelleKey -> Array(Aktiv, Gelb, Rot)

Public Property Get ResultText() As String
    ResultText = mResult
End Property

Public Sub OpenFor(Optional ByVal readOnly As Boolean = False)
    mReadOnly = readOnly
    Me.Caption = modText.T("FRM_KONFIGURATION")
    ResetPending
    LoadAll
    lblInfo.Caption = modText.T("KF_INFO")
    If mReadOnly Then
        txtParamWert.Enabled = False
        cmdParamUebernehmen.Enabled = False
        chkSwAktiv.Enabled = False
        txtSwGelb.Enabled = False
        txtSwRot.Enabled = False
        cmdSwUebernehmen.Enabled = False
        cmdSpeichern.Enabled = False
        cmdVerwerfen.Enabled = False
        cmdFtErzeugen.Enabled = False
        cmdFtHinzu.Enabled = False
        cmdFtEntfernen.Enabled = False
        cmdSaisonUebernehmen.Enabled = False
        cmdSaisonBerechnen.Enabled = False
        txtSaisonManuell.Enabled = False
        lblInfo.Caption = modText.T("KF_NUR_ADMIN")
    End If
    InitFeiertage
    FillSaison -1
    mpgKonfig.Value = 0
    Me.Show
End Sub

Private Sub ResetPending()
    Set mOffenP = CreateObject("Scripting.Dictionary")
    mOffenP.CompareMode = vbTextCompare
    Set mOffenS = CreateObject("Scripting.Dictionary")
    mOffenS.CompareMode = vbTextCompare
End Sub

Private Sub LoadAll()
    Set mParams = modKonfiguration.LoadParameter()
    Set mSchwellen = modKonfiguration.LoadSchwellen()
    FillParameter -1
    FillSchwellen -1
End Sub

'------------------------------------------------------------------------------
' Parameter
'------------------------------------------------------------------------------

Private Sub FillParameter(ByVal keepIndex As Long)
    Dim a As Variant
    lstParameter.Clear
    a = modKonfiguration.ParameterListe(mParams, mOffenP)
    If Not IsEmpty(a) Then lstParameter.List = a
    If keepIndex >= 0 And keepIndex < lstParameter.ListCount Then
        lstParameter.ListIndex = keepIndex
    Else
        ShowParameter
    End If
End Sub

Private Function CurrentParam() As Variant
    If lstParameter.ListIndex >= 0 Then CurrentParam = mParams(lstParameter.ListIndex + 1)
End Function

Private Sub ShowParameter()
    Dim p As Variant, v As Variant
    p = CurrentParam()
    If IsEmpty(p) Then
        lblParamName.Caption = modText.T("KF_KEIN_PARAMETER")
        txtParamWert.Value = ""
        lblParamHinweis.Caption = ""
        Exit Sub
    End If
    lblParamName.Caption = CStr(p(0))
    If mOffenP.Exists(p(0)) Then v = mOffenP(p(0)) Else v = p(1)
    txtParamWert.Value = modKonfiguration.DisplayValue(v, CStr(p(2)))
    lblParamHinweis.Caption = modText.T("KF_PARAM_HINWEIS", CStr(p(3)), TypText(CStr(p(2))))
    If Not mReadOnly Then
        txtParamWert.Enabled = modKonfiguration.IsEditable(CStr(p(0)))
        cmdParamUebernehmen.Enabled = txtParamWert.Enabled
    End If
End Sub

Private Function TypText(ByVal typ As String) As String
    Select Case typ
        Case modKonfiguration.TYP_NUM: TypText = modText.T("KF_TYP_NUM")
        Case modKonfiguration.TYP_BOOL: TypText = modText.T("KF_TYP_BOOL")
        Case modKonfiguration.TYP_DATUM: TypText = modText.T("KF_TYP_DATUM")
        Case Else: TypText = modText.T("KF_TYP_TEXT")
    End Select
End Function

Private Sub lstParameter_Click()
    ShowParameter
End Sub

Private Sub cmdParamUebernehmen_Click()
    Dim p As Variant, wert As Variant, fehler As String, idx As Long
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    p = CurrentParam()
    If IsEmpty(p) Then Exit Sub
    fehler = modKonfiguration.ParseParameter(CStr(p(0)), CStr(p(2)), CStr(txtParamWert.Value), wert)
    If Len(fehler) > 0 Then
        MsgBox fehler, vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    If modMaint.ValuesEqual(wert, p(1)) Then
        If mOffenP.Exists(p(0)) Then mOffenP.Remove p(0)
    Else
        mOffenP(p(0)) = wert
    End If
    idx = lstParameter.ListIndex
    FillParameter idx
    UpdateInfo
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdParamUebernehmen_Click"
End Sub

'------------------------------------------------------------------------------
' Schwellwerte
'------------------------------------------------------------------------------

Private Sub FillSchwellen(ByVal keepIndex As Long)
    Dim a As Variant
    lstSchwellen.Clear
    a = modKonfiguration.SchwellenListe(mSchwellen, mOffenS)
    If Not IsEmpty(a) Then lstSchwellen.List = a
    If keepIndex >= 0 And keepIndex < lstSchwellen.ListCount Then
        lstSchwellen.ListIndex = keepIndex
    Else
        ShowSchwelle
    End If
End Sub

Private Function CurrentSchwelle() As Variant
    If lstSchwellen.ListIndex >= 0 Then CurrentSchwelle = mSchwellen(lstSchwellen.ListIndex + 1)
End Function

Private Sub ShowSchwelle()
    Dim s As Variant, w As Variant, key As String
    s = CurrentSchwelle()
    If IsEmpty(s) Then
        lblSwName.Caption = modText.T("KF_KEINE_SCHWELLE")
        chkSwAktiv.Value = False
        txtSwGelb.Value = ""
        txtSwRot.Value = ""
        lblSwHinweis.Caption = ""
        Exit Sub
    End If
    key = modKonfiguration.SchwelleKey(CStr(s(0)), CStr(s(1)))
    If mOffenS.Exists(key) Then w = mOffenS(key) Else w = Array(s(2), s(3), s(4))
    If Len(CStr(s(1))) > 0 Then
        lblSwName.Caption = CStr(s(0)) & " (" & CStr(s(1)) & ")"
    Else
        lblSwName.Caption = CStr(s(0))
    End If
    chkSwAktiv.Value = CBool(w(0))
    txtSwGelb.Value = modKonfiguration.DisplayValue(w(1), modKonfiguration.TYP_NUM)
    txtSwRot.Value = modKonfiguration.DisplayValue(w(2), modKonfiguration.TYP_NUM)
    lblSwHinweis.Caption = modText.T("KF_SCHWELLE_HINWEIS", CStr(s(6)), CStr(s(5)))
End Sub

Private Sub lstSchwellen_Click()
    ShowSchwelle
End Sub

Private Sub cmdSwUebernehmen_Click()
    Dim s As Variant, wert As Variant, fehler As String, key As String, idx As Long
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    s = CurrentSchwelle()
    If IsEmpty(s) Then Exit Sub
    fehler = modKonfiguration.ParseSchwelle(CBool(chkSwAktiv.Value), CStr(txtSwGelb.Value), CStr(txtSwRot.Value), _
                                            CStr(s(5)), wert)
    If Len(fehler) > 0 Then
        MsgBox fehler, vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    key = modKonfiguration.SchwelleKey(CStr(s(0)), CStr(s(1)))
    If CBool(wert(0)) = CBool(s(2)) And modMaint.ValuesEqual(wert(1), s(3)) And modMaint.ValuesEqual(wert(2), s(4)) Then
        If mOffenS.Exists(key) Then mOffenS.Remove key
    Else
        mOffenS(key) = wert
    End If
    idx = lstSchwellen.ListIndex
    FillSchwellen idx
    UpdateInfo
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdSwUebernehmen_Click"
End Sub

'------------------------------------------------------------------------------
' Speichern / Verwerfen
'------------------------------------------------------------------------------

Private Sub UpdateInfo()
    Dim n As Long
    n = mOffenP.Count + mOffenS.Count
    If n = 0 Then
        lblInfo.Caption = modText.T("KF_INFO")
    Else
        lblInfo.Caption = modText.T("KF_OFFEN", CStr(n))
    End If
End Sub

Private Sub cmdSpeichern_Click()
    Dim errs As Collection, n As Long
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    n = mOffenP.Count + mOffenS.Count
    If n = 0 Then
        MsgBox modText.T("KF_NICHTS_OFFEN"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    Set errs = modKonfiguration.SaveParameter(mOffenP)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    Set errs = modKonfiguration.SaveSchwellen(mOffenS)
    If errs.Count > 0 Then
        ' Parameter sind bereits gespeichert
        mOffenP.RemoveAll
        modUI.ShowErrors errs
        LoadAll
        UpdateInfo
        Exit Sub
    End If
    ResetPending
    LoadAll
    UpdateInfo
    If MsgBox(modText.T("KF_GESPEICHERT_NEU", CStr(n)), vbQuestion + vbYesNo, modText.T("APP_TITEL")) = vbYes Then
        Me.Hide
        mResult = RunRecalc()
    Else
        mResult = modText.T("KF_GESPEICHERT", CStr(n))
    End If
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdSpeichern_Click"
End Sub

' Neuberechnung nach dem Speichern; ein Fehler macht die gespeicherten Werte nicht rueckgaengig
Private Function RunRecalc() As String
    On Error GoTo EH
    RunRecalc = modCalc.Recalculate()
    Exit Function
EH:
    modErr.Handle "frmKonfiguration", "RunRecalc", False
    RunRecalc = modText.T("FO_NEUBERECHNUNG_FEHLER")
End Function

Private Sub cmdVerwerfen_Click()
    If mOffenP.Count + mOffenS.Count = 0 Then Exit Sub
    ResetPending
    FillParameter lstParameter.ListIndex
    FillSchwellen lstSchwellen.ListIndex
    UpdateInfo
End Sub

Private Sub cmdClose_Click()
    If mOffenP.Count + mOffenS.Count > 0 Then
        If MsgBox(modText.T("KF_SCHLIESSEN_FRAGE"), vbQuestion + vbYesNo + vbDefaultButton2, _
                  modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    End If
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        cmdClose_Click
    End If
End Sub

'------------------------------------------------------------------------------
' Feiertage (Aenderungen werden sofort gespeichert)
'------------------------------------------------------------------------------

Private Sub InitFeiertage()
    Dim y As Long, a() As Variant, i As Long
    ReDim a(0 To 8)
    For y = Year(Date) - 3 To Year(Date) + 5
        a(i) = CStr(y)
        i = i + 1
    Next y
    cboJahr.List = a
    cboJahr.ListIndex = 3
    txtFtFaktor.Value = modUI.FormatUserNumber(1, 2)
    lblFtHinweis.Caption = modText.T("KF_FT_HINWEIS", modConfig.GetText("BUNDESLAND", "NW"))
    FillFeiertage
End Sub

Private Function Jahr() As Long
    If cboJahr.ListIndex >= 0 Then Jahr = CLng(cboJahr.List(cboJahr.ListIndex)) Else Jahr = Year(Date)
End Function

Private Sub FillFeiertage()
    Dim a As Variant
    lstFeiertage.Clear
    a = modKonfiguration.FeiertageListe(Jahr())
    If Not IsEmpty(a) Then lstFeiertage.List = a
End Sub

Private Sub cboJahr_Change()
    FillFeiertage
End Sub

Private Sub cmdFtErzeugen_Click()
    Dim n As Long
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    n = modKonfiguration.FeiertageErzeugen(Jahr())
    FillFeiertage
    MsgBox modText.T("KF_FT_ERZEUGT", CStr(n), CStr(Jahr())), vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdFtErzeugen_Click"
End Sub

Private Sub cmdFtHinzu_Click()
    Dim errs As Collection
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    Set errs = modKonfiguration.FeiertagHinzu(CStr(txtFtDatum.Value), CStr(txtFtBez.Value), CStr(txtFtFaktor.Value))
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    txtFtDatum.Value = ""
    txtFtBez.Value = ""
    FillFeiertage
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdFtHinzu_Click"
End Sub

Private Sub cmdFtEntfernen_Click()
    Dim d As String, land As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    If lstFeiertage.ListIndex < 0 Then Exit Sub
    d = CStr(lstFeiertage.List(lstFeiertage.ListIndex, 0))
    land = CStr(lstFeiertage.List(lstFeiertage.ListIndex, 3))
    If MsgBox(modText.T("KF_FT_LOESCHEN_FRAGE", d, CStr(lstFeiertage.List(lstFeiertage.ListIndex, 1))), _
              vbQuestion + vbYesNo + vbDefaultButton2, modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    modKonfiguration.FeiertagEntfernen d, land
    FillFeiertage
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdFtEntfernen_Click"
End Sub

'------------------------------------------------------------------------------
' Saisonfaktoren (Aenderungen werden sofort gespeichert)
'------------------------------------------------------------------------------

Private Sub FillSaison(ByVal keepIndex As Long)
    lstSaison.Clear
    lstSaison.List = modKonfiguration.SaisonListe()
    If keepIndex >= 0 Then lstSaison.ListIndex = keepIndex
    If modConfig.GetBool("FC_SAISON_AKTIV", False) Then
        lblSaisonHinweis.Caption = modText.T("KF_SAISON_HINWEIS") & vbLf & modText.T("KF_SAISON_AN")
    Else
        lblSaisonHinweis.Caption = modText.T("KF_SAISON_HINWEIS") & vbLf & modText.T("KF_SAISON_AUS")
    End If
End Sub

Private Sub lstSaison_Click()
    If lstSaison.ListIndex < 0 Then Exit Sub
    lblSaisonName.Caption = CStr(lstSaison.List(lstSaison.ListIndex, 0))
    txtSaisonManuell.Value = CStr(lstSaison.List(lstSaison.ListIndex, 1))
End Sub

Private Sub cmdSaisonUebernehmen_Click()
    Dim errs As Collection, idx As Long
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    idx = lstSaison.ListIndex
    If idx < 0 Then Exit Sub
    Set errs = modKonfiguration.SaisonManuell(idx + 1, CStr(txtSaisonManuell.Value))
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    FillSaison idx
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdSaisonUebernehmen_Click"
End Sub

Private Sub cmdSaisonBerechnen_Click()
    Dim msg As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    msg = modKonfiguration.SaisonBerechnen()
    FillSaison lstSaison.ListIndex
    MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "frmKonfiguration", "cmdSaisonBerechnen_Click"
End Sub
