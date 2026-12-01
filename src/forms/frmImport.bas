Attribute VB_Name = "frmImport"
'==============================================================================
' frmImport - Importassistent (Layout: schema/forms/frmImport.csv)
' Seiten: 0 Datei, 1 Spalten, 2 Pruefung und Vorschau, 3 Ergebnis
' Importarten: FLM-Zuordnungen (modImportFLM), CATS (modImportCATS, mit Zeitraum auf Seite 2).
' Geschrieben wird erst mit "Importieren" (docs Kap. 11, Vorschau vor Commit).
'==============================================================================
Option Explicit

Private Const TYP_FLM As Long = 0
Private Const TYP_CATS As Long = 1

Private mPath As String
Private mHash As String
Private mData As Variant
Private mFirstRow As Long
Private mHeaderRow As Long
Private mMapping As Collection
Private mColMap As Object
Private mPlan As clsImportPlan
Private mState As Object
Private mRecords As Collection
Private mImported As Boolean
Private mLoading As Boolean

Public Property Get Imported() As Boolean
    Imported = mImported
End Property

' typ: 0 = FLM-Zuordnungen, 1 = CATS
Public Sub OpenWizard(Optional ByVal typ As Long = 0)
    mLoading = True
    cboTyp.Clear
    cboTyp.AddItem modText.T("IMP_TYP_FLM")
    cboTyp.AddItem modText.T("IMP_TYP_CATS")
    cboTyp.ListIndex = typ
    lblDateiInfo.Caption = ""
    lblInfo.Caption = ""
    mpgImport.Value = 0
    ApplyTyp
    UpdateButtons
    mLoading = False
    Me.Show
End Sub

Private Function CurrentTyp() As Long
    CurrentTyp = cboTyp.ListIndex
End Function

Private Function ImportTyp() As String
    If CurrentTyp() = TYP_CATS Then ImportTyp = modImportCATS.IMPORT_TYP Else ImportTyp = modImportFLM.IMPORT_TYP
End Function

Private Sub ApplyTyp()
    Dim cats As Boolean
    cats = (CurrentTyp() = TYP_CATS)
    If cats Then lblAnleitung.Caption = modText.T("IMP_ANLEITUNG_CATS") Else lblAnleitung.Caption = modText.T("IMP_ANLEITUNG_FLM")
    lblZeitraum.Visible = cats
    txtVon.Visible = cats
    lblBis.Visible = cats
    txtBis.Visible = cats
    cmdPruefen.Visible = cats
End Sub

Private Sub cboTyp_Change()
    On Error GoTo EH
    If mLoading Then Exit Sub
    ApplyTyp
    ResetSteps
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cboTyp_Change"
End Sub

' Bisherige Schritte verwerfen (neue Datei oder andere Importart)
Private Sub ResetSteps()
    Dim wasLoading As Boolean
    wasLoading = mLoading
    mLoading = True
    mImported = False
    mData = Empty
    mHeaderRow = 0
    Set mColMap = Nothing
    Set mPlan = Nothing
    Set mState = Nothing
    Set mRecords = Nothing
    lstSpalten.Clear
    lstVorschau.Clear
    lblSpaltenInfo.Caption = ""
    lblZusammenfassung.Caption = ""
    lblErgebnis.Caption = ""
    txtVon.Value = ""
    txtBis.Value = ""
    mLoading = wasLoading
End Sub

' Geaenderter Zeitraum: die Pruefung gilt nicht mehr, erst "Neu pruefen" erlaubt den Import
Private Sub txtVon_Change()
    If mLoading Or mImported Then Exit Sub
    Set mPlan = Nothing
    UpdateButtons
End Sub

Private Sub txtBis_Change()
    If mLoading Or mImported Then Exit Sub
    Set mPlan = Nothing
    UpdateButtons
End Sub

'------------------------------------------------------------------------------
' Schritt 1: Datei
'------------------------------------------------------------------------------

Private Sub cmdDatei_Click()
    Dim p As String, prev As String, parts As Variant, datum As String, impId As String
    On Error GoTo EH
    p = modFile.PickFile(modText.T("FRM_IMPORT"))
    If Len(p) = 0 Then Exit Sub
    ResetSteps
    mPath = p
    txtDatei.Value = p
    mHash = modFile.FileCrc32(p)
    lblDateiInfo.Caption = modText.T("IMP_DATEI_INFO", Mid$(p, InStrRev(p, "\") + 1), _
        Format$(FileLen(p) / 1024, "#,##0"), Format$(FileDateTime(p), "dd.mm.yyyy hh:nn"))
    prev = modImport.AlreadyImported(mHash)
    If Len(prev) > 0 Then
        parts = Split(prev, "|")
        datum = CStr(parts(0))
        If UBound(parts) >= 1 Then impId = CStr(parts(1))
        lblDateiInfo.Caption = lblDateiInfo.Caption & vbLf & modText.T("IMP_DATEI_SCHON_IMPORTIERT", datum, impId)
    End If
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cmdDatei_Click"
End Sub

'------------------------------------------------------------------------------
' Schritt 2: Spalten erkennen
'------------------------------------------------------------------------------

Private Function LoadColumns() As Boolean
    Dim m As Variant, a() As Variant, i As Long, miss As Collection, s As String, x As Variant, n As Long

    modApp.BeginBulk
    mData = modFile.ReadTable(mPath, mFirstRow)
    modApp.EndBulk
    Set mMapping = modImport.LoadMapping(ImportTyp())
    mHeaderRow = 0
    If mMapping.Count > 0 Then mHeaderRow = modImport.FindHeaderRow(mData, mMapping)
    lstSpalten.Clear
    If mHeaderRow = 0 Then
        lblSpaltenInfo.Caption = modText.T("IMP_KEINE_KOPFZEILE")
        Exit Function
    End If
    Set mColMap = modImport.BuildColumnMap(mData, mHeaderRow, mMapping)

    ReDim a(0 To mMapping.Count - 1, 0 To 3)
    i = 0
    For Each m In mMapping
        a(i, 0) = m(0)
        a(i, 1) = IIf(m(2), modText.T("IMP_PFLICHT_JA"), "")
        If mColMap.Exists(m(0)) Then
            a(i, 2) = modImport.TextValue(mData(mHeaderRow, mColMap(m(0))))
            If mHeaderRow < UBound(mData, 1) Then a(i, 3) = modImport.TextValue(mData(mHeaderRow + 1, mColMap(m(0))))
            n = n + 1
        Else
            a(i, 2) = "-"
        End If
        i = i + 1
    Next m
    lstSpalten.List = a

    Set miss = modImport.MissingRequired(mColMap, mMapping)
    lblSpaltenInfo.Caption = modText.T("IMP_KOPFZEILE", mFirstRow + mHeaderRow - 1, n, mMapping.Count)
    If miss.Count > 0 Then
        For Each x In miss
            s = s & IIf(Len(s) > 0, ", ", "") & x
        Next x
        lblSpaltenInfo.Caption = lblSpaltenInfo.Caption & vbLf & modText.T("IMP_PFLICHTSPALTEN_FEHLEN", s)
        Exit Function
    End If
    LoadColumns = True
End Function

'------------------------------------------------------------------------------
' Schritt 3: Pruefen und Vorschau
'------------------------------------------------------------------------------

Private Function RunAnalysis() As Boolean
    Dim lines As Collection
    Set lines = New Collection
    If CurrentTyp() = TYP_CATS Then
        If Not AnalyzeCats(lines) Then Exit Function
    Else
        AnalyzeFlm lines
    End If
    FillPreview lines
    RunAnalysis = True
End Function

Private Sub AnalyzeFlm(ByVal lines As Collection)
    Dim records As Collection, it As Variant, bereich As Variant

    modApp.BeginBulk
    Set mPlan = New clsImportPlan
    Set records = modImport.ExtractRecords(mData, mHeaderRow, mFirstRow, mColMap, mMapping, mPlan)
    Set mState = modImportFLM.LoadState()
    modImportFLM.Analyze records, mState, mPlan, modConfig.GetNum("STD_JE_PT_DEFAULT", 8), _
                         modConfig.GetBool("FLM_MENGE_JE_PERSON", True)
    modApp.EndBulk

    lblZusammenfassung.Caption = modImportFLM.Summary(mPlan)
    AddMessages lines
    For Each bereich In Array("LIEFERANT", "MITARBEITER", "VERTRAG", "KONDITION", "ZUORDNUNG")
        For Each it In mPlan.Area(CStr(bereich))
            If it(0) <> modImportFLM.AKT_GLEICH Then
                lines.Add Array(BereichText(CStr(bereich)), AktionText(CStr(it(0))), CStr(it(1)), CStr(it(3)))
            End If
        Next it
    Next bereich
End Sub

' CATS: Zeitraum aus den Feldern (beim ersten Mal aus der Datei vorgeschlagen)
Private Function AnalyzeCats(ByVal lines As Collection) As Boolean
    Dim von As Date, bis As Date, existing As Variant, n As Long, ci As Object, plan As clsImportPlan
    Dim k As Variant, m As Variant, parts As Variant, offene As Object

    Set plan = New clsImportPlan
    If mRecords Is Nothing Then
        Set mRecords = modImport.ExtractRecords(mData, mHeaderRow, mFirstRow, mColMap, mMapping, plan)
        If modImportCATS.SuggestPeriod(mRecords, von, bis) Then
            mLoading = True
            txtVon.Value = modUI.FormatUserDate(von)
            txtBis.Value = modUI.FormatUserDate(bis)
            mLoading = False
        End If
    Else
        ' Fehlermeldungen und Zaehler der Extraktion fuer den neuen Plan erneut erzeugen
        Set mRecords = modImport.ExtractRecords(mData, mHeaderRow, mFirstRow, mColMap, mMapping, plan)
    End If
    If Not modParse.TryParseDate(txtVon.Value, "", von) Or Not modParse.TryParseDate(txtBis.Value, "", bis) Then
        MsgBox modText.T("IMP_ZEITRAUM_UNGUELTIG"), vbExclamation, modText.T("APP_TITEL")
        Set mPlan = Nothing
        Exit Function
    End If
    If von > bis Then
        MsgBox modText.T("IMP_ZEITRAUM_UNGUELTIG"), vbExclamation, modText.T("APP_TITEL")
        Set mPlan = Nothing
        Exit Function
    End If

    modApp.BeginBulk
    modImportCATS.LoadExisting existing, n, ci
    Set mState = modCatsZuord.LoadState()
    modImportCATS.Analyze mRecords, plan, von, bis, existing, n, ci, mState, _
        modConfig.GetBool("ZUORD_R4_AKTIV", False), modConfig.GetBool("ZUORD_R5_AUTO", False), _
        modConfig.GetText("CATS_STATUS_FILTER", ""), Date
    modApp.EndBulk
    Set mPlan = plan

    lblZusammenfassung.Caption = modImportCATS.Summary(mPlan)
    AddMessages lines
    For Each k In mPlan.Monate.Keys
        m = mPlan.Monate(k)
        lines.Add Array(modText.T("IMP_BEREICH_MONAT"), modImportCATS.PeriodText(CLng(k)), "", _
            modText.T("IMP_CATS_MONAT_ZEILE", modUI.FormatUserNumber(m(0)), modUI.FormatUserNumber(m(1)), _
                      modUI.FormatUserNumber(m(2))))
    Next k
    Set offene = mPlan.Stats("OFFENE")
    For Each k In offene.Keys
        parts = Split(CStr(k), vbTab)
        lines.Add Array(modText.T("IMP_BEREICH_OFFEN"), "", CStr(parts(0)), _
            modText.T("IMP_CATS_OFFEN_ZEILE", CStr(parts(1)), modUI.FormatUserNumber(offene(k)), RegelText(CStr(parts(2)))))
    Next k
    AnalyzeCats = True
End Function

Private Function RegelText(ByVal regel As String) As String
    Select Case regel
        Case modCatsZuord.REGEL_OFFEN_PERNR: RegelText = modText.T("ZUORD_OFFEN_PERNR")
        Case modCatsZuord.REGEL_MEHRDEUTIG: RegelText = modText.T("ZUORD_OFFEN_MEHRDEUTIG")
        Case Else: RegelText = modText.T("ZUORD_OFFEN")
    End Select
End Function

Private Sub AddMessages(ByVal lines As Collection)
    Dim m As Variant
    For Each m In mPlan.Meldungen
        lines.Add Array(IIf(m(3) = "FEHLER", modText.T("IMP_BEREICH_FEHLER"), modText.T("IMP_BEREICH_HINWEIS")), _
                        IIf(Len(CStr(m(0))) > 0, modText.T("IMP_ZEILE", CStr(m(0))), ""), CStr(m(1)), CStr(m(4)))
    Next m
End Sub

Private Sub FillPreview(ByVal lines As Collection)
    Dim a() As Variant, i As Long, ln As Variant
    lstVorschau.Clear
    If lines.Count = 0 Then Exit Sub
    ReDim a(0 To lines.Count - 1, 0 To 3)
    i = 0
    For Each ln In lines
        a(i, 0) = ln(0)
        a(i, 1) = ln(1)
        a(i, 2) = ln(2)
        a(i, 3) = ln(3)
        i = i + 1
    Next ln
    lstVorschau.List = a
End Sub

Private Function BereichText(ByVal bereich As String) As String
    Select Case bereich
        Case "LIEFERANT": BereichText = modText.T("IMP_BEREICH_LIEFERANT")
        Case "MITARBEITER": BereichText = modText.T("IMP_BEREICH_MITARBEITER")
        Case "VERTRAG": BereichText = modText.T("IMP_BEREICH_VERTRAG")
        Case "KONDITION": BereichText = modText.T("IMP_BEREICH_KONDITION")
        Case Else: BereichText = modText.T("IMP_BEREICH_ZUORDNUNG")
    End Select
End Function

Private Function AktionText(ByVal aktion As String) As String
    If aktion = modImportFLM.AKT_NEU Then AktionText = modText.T("IMP_AKT_NEU") Else AktionText = modText.T("IMP_AKT_AENDERN")
End Function

Private Sub cmdPruefen_Click()
    On Error GoTo EH
    If IsEmpty(mData) Or mHeaderRow = 0 Or mImported Then Exit Sub
    RunAnalysis
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cmdPruefen_Click"
End Sub

'------------------------------------------------------------------------------
' Schritt 4: Importieren
'------------------------------------------------------------------------------

Private Sub cmdImport_Click()
    Dim quote As Double, maxQuote As Double, importId As String, summaryText As String, status As String
    Dim backup As String, backupText As String, gesperrt As Boolean
    On Error GoTo EH
    If mPlan Is Nothing Then Exit Sub
    If CurrentTyp() = TYP_FLM Then
        If mPlan.CountAll(modImportFLM.AKT_NEU) + mPlan.CountAll(modImportFLM.AKT_AENDERN) = 0 Then
            MsgBox modText.T("IMP_NICHTS_ZU_TUN"), vbInformation, modText.T("APP_TITEL")
            Exit Sub
        End If
    End If
    If mPlan.RowsRead > 0 Then quote = mPlan.ErrorRows() / mPlan.RowsRead
    maxQuote = modConfig.GetNum("IMPORT_FEHLERQUOTE_MAX", 0.05)
    If quote > maxQuote Then
        If MsgBox(modText.T("IMP_FEHLERQUOTE_HOCH", Format$(quote, "0%"), Format$(maxQuote, "0%")), _
                  vbQuestion + vbYesNo + vbDefaultButton2, modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    End If
    If CurrentTyp() = TYP_CATS Then
        If mPlan.Stats("ERSETZT") > 0 Then
            If MsgBox(modText.T("IMP_CATS_ERSETZEN_FRAGE", CStr(mPlan.Stats("ERSETZT")), _
                      modUI.FormatUserDate(mPlan.PeriodeVon), modUI.FormatUserDate(mPlan.PeriodeBis), _
                      CStr(mPlan.Stats("IMPORT"))), vbQuestion + vbYesNo + vbDefaultButton2, _
                      modText.T("APP_TITEL")) <> vbYes Then Exit Sub
        End If
    End If

    ' Sperre: niemand sonst importiert/rechnet gerade (docs Kap. 7)
    If Not modSperre.Setzen(modText.T("SP_V_IMPORT")) Then Exit Sub
    gesperrt = True
    ' Sicherungskopie vor dem Schreiben (docs Kap. 12.6)
    If modConfig.GetBool("SICHERUNG_VOR_IMPORT", True) Then
        backup = modFile.BackupWorkbook(ImportTyp(), CLng(modConfig.GetNum("SICHERUNG_ANZAHL", 5)))
        If Len(backup) > 0 Then
            backupText = modText.T("IMP_SICHERUNG", Mid$(backup, InStrRev(backup, "\") + 1))
        Else
            backupText = modText.T("IMP_SICHERUNG_KEINE")
        End If
    End If

    importId = modImport.NewImportId()
    If CurrentTyp() = TYP_CATS Then
        summaryText = modImportCATS.Commit(mPlan, importId)
    Else
        summaryText = modImportFLM.Commit(mPlan, importId, mState)
    End If
    If mPlan.MessageCount("FEHLER") + mPlan.MessageCount("WARNUNG") > 0 Then status = "OK_MIT_WARNUNG" Else status = "OK"
    modImport.WriteHistory importId, ImportTyp(), mPath, mHash, mPlan, status
    If CurrentTyp() = TYP_CATS Then
        lblErgebnis.Caption = modText.T("IMP_CATS_ERGEBNIS", importId, summaryText)
    Else
        modListen.RefreshAll
        lblErgebnis.Caption = modText.T("IMP_ERGEBNIS", importId, summaryText)
    End If
    ' erst nach WriteHistory: der Datenstand haengt vom Importzeitraum in tbl_Import ab
    lblErgebnis.Caption = lblErgebnis.Caption & vbLf & vbLf & modCalc.Recalculate()
    If Len(backupText) > 0 Then lblErgebnis.Caption = lblErgebnis.Caption & vbLf & vbLf & backupText
    mImported = True
    modSperre.Loesen
    gesperrt = False
    mpgImport.Value = 3
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cmdImport_Click"     ' zuerst: Loesen setzt Err zurueck
    If gesperrt Then modSperre.Loesen
    ' Teilweise geschriebener Import: nicht mit demselben Plan wiederholen (sonst doppelte Datensaetze),
    ' sondern Datei neu pruefen lassen (Schritt 2) - die Pruefung vergleicht dann mit dem neuen Bestand.
    Set mPlan = Nothing
    On Error Resume Next
    UpdateButtons
End Sub

'------------------------------------------------------------------------------
' Navigation
'------------------------------------------------------------------------------

Private Sub cmdWeiter_Click()
    On Error GoTo EH
    Select Case mpgImport.Value
        Case 0
            If Len(mPath) = 0 Then
                MsgBox modText.T("IMP_DATEI_WAEHLEN"), vbExclamation, modText.T("APP_TITEL")
                Exit Sub
            End If
            Set mRecords = Nothing
            Set mPlan = Nothing
            LoadColumns
            mpgImport.Value = 1
        Case 1
            ' CATS: auch bei ungueltigem Zeitraum auf Seite 3 wechseln, dort stehen die Zeitraumfelder
            If RunAnalysis() Or (CurrentTyp() = TYP_CATS And Not mRecords Is Nothing) Then mpgImport.Value = 2
    End Select
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cmdWeiter_Click"
End Sub

Private Sub cmdZurueck_Click()
    If mpgImport.Value > 0 And Not mImported Then mpgImport.Value = mpgImport.Value - 1
    UpdateButtons
End Sub

Private Sub UpdateButtons()
    Dim page As Long
    page = mpgImport.Value
    cmdZurueck.Enabled = (page > 0 And page < 3 And Not mImported)
    Select Case page
        Case 0: cmdWeiter.Enabled = (Len(mPath) > 0)
        Case 1: cmdWeiter.Enabled = (mHeaderRow > 0 And Not mColMap Is Nothing)
        Case Else: cmdWeiter.Enabled = False
    End Select
    If page = 1 And mHeaderRow > 0 And Not mColMap Is Nothing Then
        cmdWeiter.Enabled = (modImport.MissingRequired(mColMap, mMapping).Count = 0)
    End If
    cmdImport.Enabled = (page = 2 And Not mPlan Is Nothing And Not mImported)
    cmdPruefen.Enabled = Not mImported
End Sub

' Reiter direkt anklicken: nur bis zum bereits erreichten Schritt erlauben
Private Sub mpgImport_Change()
    If mLoading Then Exit Sub
    If mpgImport.Value = 1 And IsEmpty(mData) Then mpgImport.Value = 0
    If mpgImport.Value = 2 And mPlan Is Nothing And mRecords Is Nothing Then mpgImport.Value = IIf(IsEmpty(mData), 0, 1)
    If mpgImport.Value = 3 And Not mImported Then mpgImport.Value = 2
    UpdateButtons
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
