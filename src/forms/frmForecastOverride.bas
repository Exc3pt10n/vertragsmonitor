Attribute VB_Name = "frmForecastOverride"
'==============================================================================
' frmForecastOverride - Manuelle Forecast-Anpassung (Layout: schema/forms/frmForecastOverride.csv)
' Fachlogik: modFcOverride (Pruefen, Speichern, Loeschen), modCalc (Vorschau, Neuberechnung)
'
'   Set f = New frmForecastOverride: f.OpenFor vertragId, readOnly: msg = f.ResultText: Unload f
'==============================================================================
Option Explicit

Private mVertragId As String
Private mVertrag As Object
Private mReadOnly As Boolean
Private mResult As String
Private mLoading As Boolean
Private mStichtag As Date    ' Datenstand: Bezugstag fuer "aktiv" wie in der Berechnung

Public Property Get ResultText() As String
    ResultText = mResult
End Property

Public Sub OpenFor(ByVal vertragId As String, Optional ByVal readOnly As Boolean = False)
    Dim a() As Variant, i As Long, art As Variant
    mVertragId = vertragId
    mReadOnly = readOnly
    mLoading = True
    mStichtag = modCalc.CurrentDatenstand()
    Set mVertrag = modVertrag.LoadVertrag(vertragId)
    If mVertrag Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmForecastOverride", _
                        modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), vertragId)
    End If
    Me.Caption = modText.T("FRM_FC_OVERRIDE")
    lblVertrag.Caption = modText.T("FO_VERTRAG", vertragId, CStr(mVertrag.Item(COL_BEZEICHNUNG)), _
                                   modUI.FormatUserDate(mVertrag.Item(COL_START)), modUI.FormatUserDate(mVertrag.Item(COL_ENDE)))
    ShowCurrent

    ReDim a(0 To 2, 0 To 1)
    i = 0
    For Each art In modFcOverride.Arten()
        a(i, 0) = CStr(art)
        a(i, 1) = ArtText(CStr(art))
        i = i + 1
    Next art
    cboArt.List = a
    cboArt.ListIndex = 0
    txtGueltigBis.Value = modUI.FormatUserDate(DateAdd("m", 3, Date))
    lblVorschau.Caption = ""
    lblInfo.Caption = ""
    FillList
    If mReadOnly Then
        cmdSpeichern.Enabled = False
        cmdLoeschen.Enabled = False
        lblInfo.Caption = modText.T("INFO_NUR_LESEN")
    End If
    UpdateHint
    mLoading = False
    Me.Show
End Sub

Private Sub ShowCurrent()
    Dim k As Object, reich As String
    Set k = modFcOverride.CurrentKennzahl(mVertragId)
    If k Is Nothing Then
        lblAktuell.Caption = modText.T("FO_NICHT_BERECHNET")
        Exit Sub
    End If
    If VarType(k.Item(COL_REICHWEITE_DATUM)) = vbDate Then
        reich = modUI.FormatUserDate(k.Item(COL_REICHWEITE_DATUM))
    Else
        reich = modText.T("FO_REICHWEITE_ENDE")
    End If
    lblAktuell.Caption = modText.T("FO_AKTUELL", modUI.FormatUserDate(k.Item(COL_DATENSTAND)), _
        modUI.FormatUserNumber(k.Item(COL_FC_PT_ENDE)), modUI.FormatUserNumber(k.Item(COL_FC_EUR_ENDE)), _
        modUI.FormatUserNumber(k.Item(COL_BUDGET_PT)), modUI.FormatUserNumber(k.Item(COL_BUDGET_EUR)), _
        modUI.FormatUserNumber(k.Item(COL_RATE_FC), 4), CStr(k.Item(COL_FC_METHODE)), reich)
End Sub

Private Sub FillList()
    Dim a As Variant
    lstOverrides.Clear
    a = modFcOverride.ListForDisplay(mVertragId, mStichtag)
    If Not IsEmpty(a) Then lstOverrides.List = a
    cmdLoeschen.Enabled = Not mReadOnly And lstOverrides.ListCount > 0
End Sub

Private Function CurrentArt() As String
    If cboArt.ListIndex >= 0 Then CurrentArt = CStr(cboArt.List(cboArt.ListIndex, 0))
End Function

Private Function ArtText(ByVal art As String) As String
    Select Case art
        Case modFcOverride.ART_RATE: ArtText = modText.T("FO_ART_RATE")
        Case modFcOverride.ART_END_PT: ArtText = modText.T("FO_ART_END_PT")
        Case Else: ArtText = modText.T("FO_ART_ENDE_EINSATZ")
    End Select
End Function

Private Sub UpdateHint()
    Select Case CurrentArt()
        Case modFcOverride.ART_RATE: lblWertHinweis.Caption = modText.T("FO_HINWEIS_RATE")
        Case modFcOverride.ART_END_PT: lblWertHinweis.Caption = modText.T("FO_HINWEIS_END_PT")
        Case Else: lblWertHinweis.Caption = modText.T("FO_HINWEIS_ENDE_EINSATZ")
    End Select
End Sub

Private Sub cboArt_Change()
    If mLoading Then Exit Sub
    UpdateHint
    lblVorschau.Caption = ""
End Sub

' Datensatz aus den Eingaben; Wert und Datum bleiben Empty, wenn unlesbar (Validate meldet das)
Private Function BuildRecord() As Object
    Dim ok As Boolean, w As Variant, gb As Variant
    If CurrentArt() = modFcOverride.ART_ENDE_EINSATZ Then
        w = modUI.ParseUserDate(CStr(txtWert.Value), ok)
    Else
        w = modUI.ParseUserNumber(CStr(txtWert.Value), ok)
    End If
    If Not ok Then w = Empty
    gb = modUI.ParseUserDate(CStr(txtGueltigBis.Value), ok)
    If Not ok Then gb = Empty
    Set BuildRecord = modFcOverride.NewOverride(mVertragId, CurrentArt(), w, gb, CStr(txtBegruendung.Value))
End Function

Private Sub cmdVorschau_Click()
    Dim rec As Object, k As Object, reich As String
    On Error GoTo EH
    Set rec = BuildRecord()
    If IsEmpty(rec.Item(COL_WERT)) Then
        lblVorschau.Caption = IIf(CurrentArt() = modFcOverride.ART_ENDE_EINSATZ, modText.T("FO_ERR_DATUM"), _
                                  modText.T("FO_ERR_ZAHL"))
        Exit Sub
    End If
    ' fuer die Vorschau gilt die Anpassung unabhaengig von "gueltig bis"
    rec.Item(COL_GUELTIG_BIS) = Empty
    Set k = modCalc.PreviewOverride(mVertragId, rec)
    If k Is Nothing Then
        lblVorschau.Caption = modText.T("FO_NICHT_BERECHNET")
        Exit Sub
    End If
    If VarType(k.Item(COL_REICHWEITE_DATUM)) = vbDate Then
        reich = modUI.FormatUserDate(k.Item(COL_REICHWEITE_DATUM))
    Else
        reich = modText.T("FO_REICHWEITE_ENDE")
    End If
    lblVorschau.Caption = modText.T("FO_VORSCHAU", modUI.FormatUserNumber(k.Item(COL_FC_PT_ENDE)), _
        modUI.FormatUserNumber(k.Item(COL_FC_EUR_ENDE)), CStr(k.Item(COL_FC_METHODE)), reich)
    Exit Sub
EH:
    modErr.Handle "frmForecastOverride", "cmdVorschau_Click"
End Sub

Private Sub cmdSpeichern_Click()
    Dim rec As Object, errs As Collection
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    Set rec = BuildRecord()
    Set errs = modFcOverride.Save(rec)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    Me.Hide
    mResult = modText.T("FO_GESPEICHERT", CStr(rec.Item(COL_OVERRIDE_ID)), RunRecalc())
    Exit Sub
EH:
    modErr.Handle "frmForecastOverride", "cmdSpeichern_Click"
End Sub

Private Sub cmdLoeschen_Click()
    Dim id As String
    On Error GoTo EH
    If mReadOnly Then Exit Sub
    If lstOverrides.ListIndex < 0 Then
        MsgBox modText.T("FO_KEINE_GEWAEHLT"), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = CStr(lstOverrides.List(lstOverrides.ListIndex, 0))
    If MsgBox(modText.T("FO_LOESCHEN_FRAGE", id), vbQuestion + vbYesNo + vbDefaultButton2, _
              modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    modFcOverride.Delete id
    Me.Hide
    mResult = modText.T("FO_GELOESCHT", id, RunRecalc())
    Exit Sub
EH:
    modErr.Handle "frmForecastOverride", "cmdLoeschen_Click"
End Sub

' Neuberechnung nach einer gespeicherten Aenderung; ein Fehler macht die Aenderung nicht rueckgaengig
Private Function RunRecalc() As String
    On Error GoTo EH
    RunRecalc = modCalc.Recalculate()
    Exit Function
EH:
    modErr.Handle "frmForecastOverride", "RunRecalc", False
    RunRecalc = modText.T("FO_NEUBERECHNUNG_FEHLER")
End Function

Private Sub cmdClose_Click()
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        Me.Hide
    End If
End Sub
