Attribute VB_Name = "frmVertrag"
'==============================================================================
' frmVertrag - Vertragsassistent (Layout: schema/forms/frmVertrag.csv, Logik: modVertrag)
'
' Seiten: 0 Stammdaten, 1 Laufzeit, 2 Budget und Saetze, 3 Mitarbeiter, 4 Pruefung
'   Set f = New frmVertrag: f.OpenFor "", False   ' neu
'   Set f = New frmVertrag: f.OpenFor "V000001"   ' bearbeiten
'==============================================================================
Option Explicit

Private Const LAST_PAGE As Long = 4

Private mIsNew As Boolean
Private mRecId As String
Private mReadOnly As Boolean
Private mSaved As Boolean
Private mDirty As Boolean
Private mLoading As Boolean
Private mFromImport As Boolean
Private mKond As Collection        ' Array(ID, AB, BIS, TAGESSATZ, STUNDENSATZ)
Private mZu As Collection          ' Array(ID, MA_ID, AB, BIS, KONTINGENT, AUSLASTUNG, NAME)
Private mOldRec As Object
Private mOldKond As Collection

Public Property Get Saved() As Boolean
    Saved = mSaved
End Property

Public Sub OpenFor(ByVal vertragId As String, Optional ByVal readOnly As Boolean = False)
    mRecId = vertragId
    mIsNew = (Len(vertragId) = 0)
    mReadOnly = readOnly
    mLoading = True
    Set mKond = New Collection
    Set mZu = New Collection
    InitControls
    If Not mIsNew Then LoadData
    If mFromImport Then ApplySapLock
    RefreshKond
    RefreshZu
    UpdateInfo
    If mReadOnly Then ApplyReadOnly
    mpgVertrag.Value = 0
    UpdateNav
    mLoading = False
    mDirty = False
    Me.Show
End Sub

'------------------------------------------------------------------------------
' Initialisierung und Laden
'------------------------------------------------------------------------------

Private Sub InitControls()
    cboArt.List = Split(modVertrag.ART_LISTE, ",")
    cboStatus.List = Split(modVertrag.STATUS_LISTE, ",")
    cboVerlBedarf.List = Split(modVertrag.VERL_BEDARF_LISTE, ",")
    cboAbrech.List = Split(modVertrag.ABRECH_LISTE, ",")
    SetupTwoColumn cboProjekt, modProjekt.ListProjekte(), "90 pt;300 pt"
    SetupTwoColumn cboLieferant, modMitarbeiter.ListLieferanten(), "80 pt;300 pt"
    SetupTwoColumn cboMa, modMitarbeiter.ListMitarbeiter(False), "70 pt;220 pt"
    lblSapHinweis.Caption = ""
    If mIsNew Then
        Me.Caption = modText.T("FRM_VERTRAG_NEU")
        cboArt.Value = "EXTERN_DL"
        cboStatus.Value = "ENTWURF"
        cboVerlBedarf.Value = "UNKLAR"
        cboAbrech.Value = "TAG"
        lblInfo.Caption = ""
    Else
        Me.Caption = modText.T("FRM_VERTRAG_BEARBEITEN", mRecId)
    End If
End Sub

' Kombinationsfeld mit Schluessel (Spalte 0) und Bezeichnung (Spalte 1)
Private Sub SetupTwoColumn(ByVal cbo As MSForms.ComboBox, ByVal items As Variant, ByVal widths As String)
    Dim a() As Variant, i As Long
    cbo.ColumnCount = 2
    cbo.ColumnWidths = widths
    cbo.BoundColumn = 1
    cbo.TextColumn = 1
    cbo.Clear
    If IsEmpty(items) Then Exit Sub
    ReDim a(LBound(items, 1) To UBound(items, 1), 0 To 1)
    For i = LBound(items, 1) To UBound(items, 1)
        a(i, 0) = items(i, LBound(items, 2))
        a(i, 1) = items(i, LBound(items, 2) + 1)
    Next i
    cbo.List = a
End Sub

Private Sub LoadData()
    Dim rec As Object, k As Variant
    Set rec = modVertrag.LoadVertrag(mRecId)
    If rec Is Nothing Then
        modErr.RaiseErr ERR_VALIDATION, "frmVertrag", modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), mRecId)
    End If
    Set mOldRec = rec
    mFromImport = Not modMaint.IsBlankValue(rec(COL_IMPORT_ID))

    txtBez.Value = CStr(rec(COL_BEZEICHNUNG))
    txtVertragsnr.Value = CStr(rec(COL_VERTRAGSNR))
    txtEbeln.Value = CStr(rec(COL_SAP_EBELN))
    txtEbelp.Value = CStr(rec(COL_SAP_EBELP))
    txtKontrakt.Value = CStr(rec(COL_SAP_KONTRAKT))
    txtKontierung.Value = CStr(rec(COL_KONTIERUNG))
    EnsureListKey cboProjekt, CStr(rec(COL_PROJEKT_ID))
    SelectKey cboProjekt, CStr(rec(COL_PROJEKT_ID))
    txtPl.Value = CStr(rec(COL_PROJEKTLEITER))
    txtVerantw.Value = CStr(rec(COL_VERTRAGSVERANTW))
    SelectKey cboArt, CStr(rec(COL_VERTRAGSART))
    SelectKey cboStatus, CStr(rec(COL_STATUS))
    cboLieferant.Value = CStr(rec(COL_LIEFERANT_ID))
    txtBemerkung.Value = CStr(rec(COL_BEMERKUNG))

    txtStart.Value = modUI.FormatUserDate(rec(COL_START))
    txtEnde.Value = modUI.FormatUserDate(rec(COL_ENDE))
    chkVerlOption.Value = (rec(COL_VERL_OPTION) = True)
    txtVerlBis.Value = modUI.FormatUserDate(rec(COL_VERL_OPTION_BIS))
    SelectKey cboVerlBedarf, CStr(rec(COL_VERL_BEDARF))
    txtKuend.Value = modUI.FormatUserNumber(rec(COL_KUEND_FRIST_TAGE), 0)
    txtVorlauf.Value = modUI.FormatUserNumber(rec(COL_BESCHAFF_VORLAUF_TAGE), 0)

    SelectKey cboAbrech, CStr(rec(COL_ABRECH_EINHEIT))
    txtStdPt.Value = modUI.FormatUserNumber(rec(COL_STD_JE_PT))
    txtBudgetPt.Value = modUI.FormatUserNumber(rec(COL_BUDGET_PT))
    txtBudgetEur.Value = modUI.FormatUserNumber(rec(COL_BUDGET_EUR))
    txtMaxPt.Value = modUI.FormatUserNumber(rec(COL_MAX_PT))
    txtMaxEur.Value = modUI.FormatUserNumber(rec(COL_MAX_EUR))

    Set mOldKond = modVertrag.LoadKonditionen(mRecId)
    For Each k In mOldKond
        mKond.Add k
    Next k
    For Each k In modVertrag.LoadZuordnungen(mRecId)
        mZu.Add k
    Next k

    lblInfo.Caption = modText.T("INFO_ANGELEGT", modMaint.ValueText(rec(COL_ANGELEGT_AM)), CStr(rec(COL_ANGELEGT_VON)))
    If Not modMaint.IsBlankValue(rec(COL_GEAENDERT_AM)) Then
        lblInfo.Caption = lblInfo.Caption & vbLf & _
            modText.T("INFO_GEAENDERT", modMaint.ValueText(rec(COL_GEAENDERT_AM)), CStr(rec(COL_GEAENDERT_VON)))
    End If
End Sub

' Waehlt den Eintrag mit passendem Schluessel (Spalte 0); unbekannte Werte bleiben unausgewaehlt.
Private Sub SelectKey(ByVal cbo As MSForms.ComboBox, ByVal key As String)
    Dim i As Long
    cbo.ListIndex = -1
    For i = 0 To cbo.ListCount - 1
        If StrComp(Trim$(CStr(cbo.List(i, 0))), Trim$(key), vbTextCompare) = 0 Then
            cbo.ListIndex = i
            Exit Sub
        End If
    Next i
End Sub

' Nimmt einen Schluessel in die Liste auf, falls er fehlt (z. B. inaktives Projekt eines alten Vertrags).
Private Sub EnsureListKey(ByVal cbo As MSForms.ComboBox, ByVal key As String)
    Dim i As Long
    If Len(key) = 0 Then Exit Sub
    For i = 0 To cbo.ListCount - 1
        If StrComp(CStr(cbo.List(i, 0)), key, vbTextCompare) = 0 Then Exit Sub
    Next i
    cbo.AddItem key
    cbo.List(cbo.ListCount - 1, 1) = key
End Sub

' Schluessel des gewaehlten Eintrags ("" wenn nichts gewaehlt)
Private Function SelectedKey(ByVal cbo As MSForms.ComboBox) As String
    If cbo.ListIndex >= 0 Then SelectedKey = CStr(cbo.List(cbo.ListIndex, 0))
End Function

Private Sub ApplySapLock()
    txtEbeln.Enabled = False
    txtEbelp.Enabled = False
    txtKontrakt.Enabled = False
    txtKontierung.Enabled = False
    txtBez.Enabled = False
    cboLieferant.Enabled = False
    txtStart.Enabled = False
    txtEnde.Enabled = False
    txtBudgetPt.Enabled = False
    txtBudgetEur.Enabled = False
    lblSapHinweis.Caption = modText.T("INFO_SAP_GESPERRT")
End Sub

Private Sub ApplyReadOnly()
    Dim c As Object
    For Each c In Me.Controls
        Select Case TypeName(c)
            Case "TextBox", "ComboBox", "CheckBox", "OptionButton": c.Enabled = False
        End Select
    Next c
    cmdKondAdd.Enabled = False
    cmdKondDel.Enabled = False
    cmdZuAdd.Enabled = False
    cmdZuDel.Enabled = False
    cmdMaNeu.Enabled = False
    cmdSave.Enabled = False
    lblInfo.Caption = modText.T("INFO_NUR_LESEN")
End Sub

'------------------------------------------------------------------------------
' Eingaben einsammeln
'------------------------------------------------------------------------------

Private Function DateOrEmpty(ByVal text As String, ByVal labelKey As String, ByVal errs As Collection) As Variant
    Dim ok As Boolean
    DateOrEmpty = modUI.ParseUserDate(text, ok)
    If Not ok Then
        errs.Add modText.T("VAL_DATUM", modText.T(labelKey))
        DateOrEmpty = Empty
    End If
End Function

Private Function NumberOrEmpty(ByVal text As String, ByVal labelKey As String, ByVal errs As Collection) As Variant
    Dim ok As Boolean
    NumberOrEmpty = modUI.ParseUserNumber(text, ok)
    If Not ok Then
        errs.Add modText.T("VAL_ZAHL", modText.T(labelKey))
        NumberOrEmpty = Empty
    End If
End Function

' Baut den Datensatz aus den Eingaben; Eingabefehler (Datum, Zahl) landen in errs.
Private Function BuildRec(ByVal errs As Collection) As Object
    Dim rec As Object
    Set rec = modMaint.NewRecord()
    If Not mIsNew Then rec(COL_VERTRAG_ID) = mRecId
    rec(COL_BEZEICHNUNG) = Trim$(txtBez.Value)
    rec(COL_VERTRAGSNR) = Trim$(txtVertragsnr.Value)
    rec(COL_SAP_EBELN) = Trim$(txtEbeln.Value)
    rec(COL_SAP_EBELP) = Trim$(txtEbelp.Value)
    rec(COL_SAP_KONTRAKT) = Trim$(txtKontrakt.Value)
    rec(COL_KONTIERUNG) = Trim$(txtKontierung.Value)
    rec(COL_PROJEKT_ID) = SelectedKey(cboProjekt)
    rec(COL_PROJEKTLEITER) = Trim$(txtPl.Value)
    rec(COL_VERTRAGSVERANTW) = Trim$(txtVerantw.Value)
    rec(COL_VERTRAGSART) = cboArt.Text
    rec(COL_STATUS) = cboStatus.Text
    If Left$(cboArt.Text, 6) = "EXTERN" Then
        rec(COL_LIEFERANT_ID) = modMitarbeiter.ResolveLieferant(cboLieferant.Text)
    Else
        rec(COL_LIEFERANT_ID) = ""
    End If
    rec(COL_BEMERKUNG) = Trim$(txtBemerkung.Value)
    rec(COL_START) = DateOrEmpty(txtStart.Value, "LBL_START", errs)
    rec(COL_ENDE) = DateOrEmpty(txtEnde.Value, "LBL_ENDE", errs)
    rec(COL_VERL_OPTION) = CBool(chkVerlOption.Value)
    rec(COL_VERL_OPTION_BIS) = DateOrEmpty(txtVerlBis.Value, "LBL_VERL_BIS", errs)
    rec(COL_VERL_BEDARF) = cboVerlBedarf.Text
    rec(COL_KUEND_FRIST_TAGE) = NumberOrEmpty(txtKuend.Value, "LBL_KUEND", errs)
    rec(COL_BESCHAFF_VORLAUF_TAGE) = NumberOrEmpty(txtVorlauf.Value, "LBL_VORLAUF", errs)
    rec(COL_ABRECH_EINHEIT) = cboAbrech.Text
    rec(COL_STD_JE_PT) = NumberOrEmpty(txtStdPt.Value, "LBL_STD_JE_PT", errs)
    rec(COL_BUDGET_PT) = NumberOrEmpty(txtBudgetPt.Value, "LBL_BUDGET_PT", errs)
    rec(COL_BUDGET_EUR) = NumberOrEmpty(txtBudgetEur.Value, "LBL_BUDGET_EUR", errs)
    rec(COL_MAX_PT) = NumberOrEmpty(txtMaxPt.Value, "LBL_MAX_PT", errs)
    rec(COL_MAX_EUR) = NumberOrEmpty(txtMaxEur.Value, "LBL_MAX_EUR", errs)
    If mFromImport Then
        ' gesperrte SAP-Felder unveraendert uebernehmen (keine Rundung/Trim ueber die Anzeige)
        Dim f As Variant
        For Each f In Array(COL_SAP_EBELN, COL_SAP_EBELP, COL_SAP_KONTRAKT, COL_KONTIERUNG, COL_BEZEICHNUNG, _
                            COL_LIEFERANT_ID, COL_START, COL_ENDE, COL_BUDGET_PT, COL_BUDGET_EUR)
            rec(f) = mOldRec(f)
        Next f
    End If
    Set BuildRec = rec
End Function

'------------------------------------------------------------------------------
' Anzeigen (Listen, berechnete Infos, Pruefung)
'------------------------------------------------------------------------------

Private Sub RefreshKond()
    Dim a() As Variant, i As Long, k As Variant
    Set mKond = modVertrag.SortByDate(mKond, 1)
    lstKond.Clear
    If mKond.Count = 0 Then Exit Sub
    ReDim a(0 To mKond.Count - 1, 0 To 3)
    For i = 1 To mKond.Count
        k = mKond(i)
        a(i - 1, 0) = modUI.FormatUserDate(k(1))
        a(i - 1, 1) = modUI.FormatUserDate(k(2))
        a(i - 1, 2) = modUI.FormatUserNumber(k(3))
        a(i - 1, 3) = modUI.FormatUserNumber(k(4))
    Next i
    lstKond.List = a
End Sub

Private Sub RefreshZu()
    Dim a() As Variant, i As Long, z As Variant
    Set mZu = modVertrag.SortByDate(mZu, 2)
    lstZu.Clear
    If mZu.Count > 0 Then
        ReDim a(0 To mZu.Count - 1, 0 To 5)
        For i = 1 To mZu.Count
            z = mZu(i)
            a(i - 1, 0) = CStr(z(1))
            a(i - 1, 1) = CStr(z(6))
            a(i - 1, 2) = modUI.FormatUserDate(z(2))
            a(i - 1, 3) = modUI.FormatUserDate(z(3))
            If modMaint.IsNumberValue(z(5)) Then a(i - 1, 4) = Format$(z(5), "0%")
            a(i - 1, 5) = modUI.FormatUserNumber(z(4))
        Next i
        lstZu.List = a
    End If
End Sub

' Berechnete Infos: Laufzeit/Entscheidungstermin, Plausibilitaet, Summen der Zuordnungen
Private Sub UpdateInfo()
    Dim errs As Collection, rec As Object, at As Double, et As Date, est As Double, sumK As Double, sumA As Double
    Dim z As Variant, first As Variant, sorted As Collection
    On Error GoTo EH
    Set errs = New Collection
    Set rec = BuildRec(errs)

    If VarType(rec(COL_START)) = vbDate And VarType(rec(COL_ENDE)) = vbDate Then
        If rec(COL_ENDE) >= rec(COL_START) Then
            modCalendar.Reset
            at = modCalendar.Arbeitstage(rec(COL_START), rec(COL_ENDE))
            et = modVertrag.Entscheidungstermin(rec(COL_ENDE), modVertrag.KuendTage(rec), modVertrag.VorlaufTage(rec))
            lblLaufzeitInfo.Caption = modText.T("INFO_LAUFZEIT", modUI.FormatUserNumber(at, 1), _
                modUI.FormatUserDate(rec(COL_START)), modUI.FormatUserDate(rec(COL_ENDE)), modUI.FormatUserDate(et), _
                modVertrag.KuendTage(rec), modVertrag.VorlaufTage(rec), CLng(et - Date))
        Else
            lblLaufzeitInfo.Caption = modText.T("VAL_ENDE_VOR_START")
        End If
    Else
        lblLaufzeitInfo.Caption = modText.T("INFO_LAUFZEIT_UNVOLLSTAENDIG")
    End If

    lblPlausi.Caption = ""
    If mKond.Count > 0 And modMaint.IsNumberValue(rec(COL_BUDGET_PT)) And modMaint.IsNumberValue(rec(COL_BUDGET_EUR)) Then
        Set sorted = modVertrag.SortByDate(mKond, 1)
        first = sorted(1)
        If modMaint.IsNumberValue(first(3)) And rec(COL_BUDGET_EUR) <> 0 Then
            est = rec(COL_BUDGET_PT) * first(3)
            lblPlausi.Caption = modText.T("INFO_PLAUSI", modUI.FormatUserNumber(est), _
                                          Format$((est - rec(COL_BUDGET_EUR)) / rec(COL_BUDGET_EUR), "+0.0%;-0.0%;0.0%"))
        End If
    End If

    For Each z In mZu
        If modMaint.IsNumberValue(z(4)) Then sumK = sumK + z(4)
        If modMaint.IsNumberValue(z(5)) Then sumA = sumA + z(5)
    Next z
    lblZuSumme.Caption = modText.T("INFO_ZU_SUMME", modUI.FormatUserNumber(sumK), _
                                   modUI.FormatUserNumber(IIf(IsEmpty(rec(COL_BUDGET_PT)), 0, rec(COL_BUDGET_PT))), _
                                   Format$(sumA, "0%"))
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "UpdateInfo"
End Sub

' Pruefseite fuellen: Fehler, Hinweise, erkannte Aenderungen
Private Sub RunCheck()
    Dim errs As Collection, rec As Object, lines As Collection, e As Variant, c As Variant, a() As Variant, i As Long
    Set errs = New Collection
    Set rec = BuildRec(errs)
    Set lines = New Collection
    For Each e In errs
        lines.Add modText.T("PRUEF_FEHLER", CStr(e))
    Next e
    For Each e In modVertrag.ValidateCore(rec, mKond, mZu)
        lines.Add modText.T("PRUEF_FEHLER", CStr(e))
    Next e
    For Each e In modVertrag.ValidateRefs(rec, mZu, mIsNew)
        lines.Add modText.T("PRUEF_FEHLER", CStr(e))
    Next e
    For Each e In modVertrag.Warnings(rec, mKond, mZu)
        lines.Add modText.T("PRUEF_HINWEIS", CStr(e))
    Next e
    For Each e In modVertrag.WarningsRefs(rec, mZu)
        lines.Add modText.T("PRUEF_HINWEIS", CStr(e))
    Next e
    If Not mIsNew Then
        For Each c In modVertrag.DetectChanges(mOldRec, rec, mOldKond, mKond)
            lines.Add modText.T("PRUEF_AENDERUNG", modVertrag.ChangeArtText(CStr(c(0))) & ": " & CStr(c(1)) & " -> " & CStr(c(2)))
        Next c
    End If
    If lines.Count = 0 Then lines.Add modText.T("PRUEF_OK")
    ReDim a(0 To lines.Count - 1)
    For i = 1 To lines.Count
        a(i - 1) = lines(i)
    Next i
    lstPruefung.Clear
    lstPruefung.List = a
End Sub

'------------------------------------------------------------------------------
' Navigation
'------------------------------------------------------------------------------

Private Sub UpdateNav()
    cmdZurueck.Enabled = (mpgVertrag.Value > 0)
    cmdWeiter.Enabled = (mpgVertrag.Value < LAST_PAGE)
End Sub

Private Sub mpgVertrag_Change()
    On Error GoTo EH
    If mLoading Then Exit Sub
    UpdateNav
    UpdateInfo
    If mpgVertrag.Value = LAST_PAGE Then RunCheck
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "mpgVertrag_Change"
End Sub

' Exit-Ereignisse einzelner Felder feuern nur innerhalb ihres Containers; beim Wechsel zu den
' Schaltflaechen unten feuert nur das Exit der MultiPage - dann die Anzeigen aktualisieren.
Private Sub mpgVertrag_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo EH
    UpdateInfo
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "mpgVertrag_Exit"
End Sub

Private Sub cmdWeiter_Click()
    If mpgVertrag.Value < LAST_PAGE Then mpgVertrag.Value = mpgVertrag.Value + 1
End Sub

Private Sub cmdZurueck_Click()
    If mpgVertrag.Value > 0 Then mpgVertrag.Value = mpgVertrag.Value - 1
End Sub

Private Sub cmdPruefen_Click()
    On Error GoTo EH
    RunCheck
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdPruefen_Click"
End Sub

'------------------------------------------------------------------------------
' Tagessaetze
'------------------------------------------------------------------------------

Private Sub cmdKondAdd_Click()
    Dim errs As Collection, rec As Object, ab As Variant, bis As Variant, satz As Variant, std As Variant
    On Error GoTo EH
    Set errs = New Collection
    Set rec = BuildRec(errs)
    ab = DateOrEmpty(txtKondAb.Value, "LBL_GUELTIG_AB", errs)
    bis = DateOrEmpty(txtKondBis.Value, "LBL_GUELTIG_BIS", errs)
    satz = NumberOrEmpty(txtTagessatz.Value, "LBL_TAGESSATZ", errs)
    std = NumberOrEmpty(txtStdSatz.Value, "LBL_STUNDENSATZ", errs)
    If IsEmpty(ab) And Len(Trim$(txtKondAb.Value)) = 0 Then ab = rec(COL_START)
    If IsEmpty(bis) And Len(Trim$(txtKondBis.Value)) = 0 Then bis = rec(COL_ENDE)
    If IsEmpty(satz) And Not IsEmpty(std) Then satz = std * modVertrag.StdJePT(rec)
    If IsEmpty(satz) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_TAGESSATZ"))
    If VarType(ab) <> vbDate Or VarType(bis) <> vbDate Then errs.Add modText.T("VAL_DATUM", modText.T("LBL_GUELTIG_AB"))
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    mKond.Add Array("", ab, bis, satz, std)
    RefreshKond
    UpdateInfo
    txtKondAb.Value = ""
    txtKondBis.Value = ""
    txtTagessatz.Value = ""
    txtStdSatz.Value = ""
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdKondAdd_Click"
End Sub

Private Sub cmdKondDel_Click()
    On Error GoTo EH
    If lstKond.ListIndex < 0 Then Exit Sub
    mKond.Remove lstKond.ListIndex + 1
    RefreshKond
    UpdateInfo
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdKondDel_Click"
End Sub

'------------------------------------------------------------------------------
' Zuordnungen
'------------------------------------------------------------------------------

Private Sub cmdZuAdd_Click()
    Dim errs As Collection, rec As Object, ab As Variant, bis As Variant, ausl As Variant, kont As Variant
    Dim maId As String, nm As String
    On Error GoTo EH
    Set errs = New Collection
    Set rec = BuildRec(errs)
    maId = SelectedKey(cboMa)
    If Len(maId) = 0 Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_MITARBEITER"))
    If cboMa.ListIndex >= 0 Then nm = CStr(cboMa.List(cboMa.ListIndex, 1))
    ab = DateOrEmpty(txtZuAb.Value, "LBL_GUELTIG_AB", errs)
    bis = DateOrEmpty(txtZuBis.Value, "LBL_GUELTIG_BIS", errs)
    ausl = NumberOrEmpty(txtAuslastung.Value, "LBL_AUSLASTUNG", errs)
    kont = NumberOrEmpty(txtKontingent.Value, "LBL_KONTINGENT", errs)
    If IsEmpty(ab) And Len(Trim$(txtZuAb.Value)) = 0 Then ab = rec(COL_START)
    If IsEmpty(bis) And Len(Trim$(txtZuBis.Value)) = 0 Then bis = rec(COL_ENDE)
    If Not IsEmpty(ausl) Then ausl = ausl / 100
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        Exit Sub
    End If
    mZu.Add Array("", maId, ab, bis, kont, ausl, nm)
    RefreshZu
    UpdateInfo
    cboMa.ListIndex = -1
    txtZuAb.Value = ""
    txtZuBis.Value = ""
    txtAuslastung.Value = ""
    txtKontingent.Value = ""
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdZuAdd_Click"
End Sub

Private Sub cmdZuDel_Click()
    On Error GoTo EH
    If lstZu.ListIndex < 0 Then Exit Sub
    mZu.Remove lstZu.ListIndex + 1
    RefreshZu
    UpdateInfo
    mDirty = True
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdZuDel_Click"
End Sub

Private Sub cmdMaNeu_Click()
    On Error GoTo EH
    modUI.OpenMitarbeiter ""
    SetupTwoColumn cboMa, modMitarbeiter.ListMitarbeiter(False), "70 pt;220 pt"
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdMaNeu_Click"
End Sub

'------------------------------------------------------------------------------
' Speichern / Abbrechen
'------------------------------------------------------------------------------

Private Sub cmdSave_Click()
    Dim errs As Collection, rec As Object
    On Error GoTo EH
    Set errs = New Collection
    Set rec = BuildRec(errs)
    If errs.Count = 0 Then Set errs = modVertrag.Save(rec, mKond, mZu, mIsNew, txtGrund.Text)
    If errs.Count > 0 Then
        modUI.ShowErrors errs
        If mpgVertrag.Value = LAST_PAGE Then RunCheck Else mpgVertrag.Value = LAST_PAGE
        Exit Sub
    End If
    MsgBox modText.T("MSG_GESPEICHERT", modText.T("LBL_VERTRAG"), CStr(rec(COL_VERTRAG_ID))), vbInformation, modText.T("APP_TITEL")
    mDirty = False
    mSaved = True
    Me.Hide
    Exit Sub
EH:
    modErr.Handle "frmVertrag", "cmdSave_Click"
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

'------------------------------------------------------------------------------
' Formatierung beim Verlassen und Aenderungsmerker
'------------------------------------------------------------------------------

Private Sub ReformatDate(ByVal tbx As MSForms.TextBox)
    Dim v As Variant, ok As Boolean
    v = modUI.ParseUserDate(tbx.Value, ok)
    If ok And Not IsEmpty(v) Then tbx.Value = modUI.FormatUserDate(v)
End Sub

Private Sub ReformatNumber(ByVal tbx As MSForms.TextBox, Optional ByVal decimals As Long = 2)
    Dim v As Variant, ok As Boolean
    v = modUI.ParseUserNumber(tbx.Value, ok)
    If ok And Not IsEmpty(v) Then tbx.Value = modUI.FormatUserNumber(v, decimals)
End Sub

Private Sub MarkDirty()
    If Not mLoading Then mDirty = True
End Sub

Private Sub txtStart_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtStart
    UpdateInfo
End Sub

Private Sub txtEnde_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtEnde
    UpdateInfo
End Sub

Private Sub txtVerlBis_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtVerlBis
End Sub

Private Sub txtKuend_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    UpdateInfo
End Sub

Private Sub txtVorlauf_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    UpdateInfo
End Sub

Private Sub txtBudgetPt_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatNumber txtBudgetPt
    UpdateInfo
End Sub

Private Sub txtBudgetEur_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatNumber txtBudgetEur
    UpdateInfo
End Sub

Private Sub txtMaxPt_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatNumber txtMaxPt
End Sub

Private Sub txtMaxEur_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatNumber txtMaxEur
End Sub

Private Sub txtKondAb_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtKondAb
End Sub

Private Sub txtKondBis_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtKondBis
End Sub

Private Sub txtZuAb_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtZuAb
End Sub

Private Sub txtZuBis_Exit(ByVal Cancel As MSForms.ReturnBoolean)
    ReformatDate txtZuBis
End Sub

Private Sub cboArt_Change()
    cboLieferant.Enabled = (Left$(cboArt.Text, 6) = "EXTERN") And Not mReadOnly And Not mFromImport
    MarkDirty
End Sub

Private Sub txtBez_Change()
    MarkDirty
End Sub

Private Sub txtVertragsnr_Change()
    MarkDirty
End Sub

Private Sub txtEbeln_Change()
    MarkDirty
End Sub

Private Sub txtKontierung_Change()
    MarkDirty
End Sub

Private Sub cboProjekt_Change()
    MarkDirty
End Sub

Private Sub txtVerantw_Change()
    MarkDirty
End Sub

Private Sub cboStatus_Change()
    MarkDirty
End Sub

Private Sub cboLieferant_Change()
    MarkDirty
End Sub

Private Sub txtStart_Change()
    MarkDirty
End Sub

Private Sub txtEnde_Change()
    MarkDirty
End Sub

Private Sub txtBudgetPt_Change()
    MarkDirty
End Sub

Private Sub txtBudgetEur_Change()
    MarkDirty
End Sub

Private Sub txtBemerkung_Change()
    MarkDirty
End Sub

Private Sub txtPl_Change()
    MarkDirty
End Sub

Private Sub txtEbelp_Change()
    MarkDirty
End Sub

Private Sub txtKontrakt_Change()
    MarkDirty
End Sub

Private Sub chkVerlOption_Click()
    MarkDirty
End Sub

Private Sub txtVerlBis_Change()
    MarkDirty
End Sub

Private Sub cboVerlBedarf_Change()
    MarkDirty
End Sub

Private Sub txtKuend_Change()
    MarkDirty
End Sub

Private Sub txtVorlauf_Change()
    MarkDirty
End Sub

Private Sub cboAbrech_Change()
    MarkDirty
End Sub

Private Sub txtStdPt_Change()
    MarkDirty
End Sub

Private Sub txtMaxPt_Change()
    MarkDirty
End Sub

Private Sub txtMaxEur_Change()
    MarkDirty
End Sub

Private Sub txtGrund_Change()
    MarkDirty
End Sub
