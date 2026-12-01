Attribute VB_Name = "frmImport"
'==============================================================================
' frmImport - Importassistent (Layout: schema/forms/frmImport.csv)
' Seiten: 0 Datei, 1 Spalten, 2 Pruefung und Vorschau, 3 Ergebnis
' Geschrieben wird erst mit "Importieren" auf Seite 3 (docs Kap. 11, Vorschau vor Commit).
'==============================================================================
Option Explicit

Private mPath As String
Private mHash As String
Private mData As Variant
Private mFirstRow As Long
Private mHeaderRow As Long
Private mMapping As Collection
Private mColMap As Object
Private mPlan As clsImportPlan
Private mState As Object
Private mImported As Boolean
Private mLoading As Boolean

Public Property Get Imported() As Boolean
    Imported = mImported
End Property

Public Sub OpenWizard()
    mLoading = True
    cboTyp.Clear
    cboTyp.AddItem modText.T("IMP_TYP_FLM")
    cboTyp.ListIndex = 0
    lblDateiInfo.Caption = ""
    lblInfo.Caption = ""
    mpgImport.Value = 0
    UpdateButtons
    mLoading = False
    Me.Show
End Sub

'------------------------------------------------------------------------------
' Schritt 1: Datei
'------------------------------------------------------------------------------

Private Sub cmdDatei_Click()
    Dim p As String, prev As String, parts As Variant, datum As String, impId As String
    On Error GoTo EH
    p = modFile.PickFile(modText.T("FRM_IMPORT"))
    If Len(p) = 0 Then Exit Sub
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
    ' neue Datei: bisherige Schritte verwerfen (auch nach einem Import, dann beginnt ein neuer Durchlauf)
    mImported = False
    lblErgebnis.Caption = ""
    mData = Empty
    mHeaderRow = 0
    Set mColMap = Nothing
    Set mPlan = Nothing
    Set mState = Nothing
    lstSpalten.Clear
    lstVorschau.Clear
    lblSpaltenInfo.Caption = ""
    lblZusammenfassung.Caption = ""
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
    Set mMapping = modImport.LoadMapping(modImportFLM.IMPORT_TYP)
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

Private Sub RunAnalysis()
    Dim records As Collection, lines As Collection, it As Variant, m As Variant, a() As Variant, i As Long
    Dim bereich As Variant

    modApp.BeginBulk
    Set mPlan = New clsImportPlan
    Set records = modImport.ExtractRecords(mData, mHeaderRow, mFirstRow, mColMap, mMapping, mPlan)
    Set mState = modImportFLM.LoadState()
    modImportFLM.Analyze records, mState, mPlan, modConfig.GetNum("STD_JE_PT_DEFAULT", 8), _
                         modConfig.GetBool("FLM_MENGE_JE_PERSON", True)
    modApp.EndBulk

    lblZusammenfassung.Caption = modImportFLM.Summary(mPlan)

    Set lines = New Collection
    For Each m In mPlan.Meldungen
        lines.Add Array(IIf(m(3) = "FEHLER", modText.T("IMP_BEREICH_FEHLER"), modText.T("IMP_BEREICH_HINWEIS")), _
                        IIf(Len(CStr(m(0))) > 0, modText.T("IMP_ZEILE", CStr(m(0))), ""), CStr(m(1)), CStr(m(4)))
    Next m
    For Each bereich In Array("LIEFERANT", "MITARBEITER", "VERTRAG", "KONDITION", "ZUORDNUNG")
        For Each it In mPlan.Area(CStr(bereich))
            If it(0) <> modImportFLM.AKT_GLEICH Then
                lines.Add Array(BereichText(CStr(bereich)), AktionText(CStr(it(0))), CStr(it(1)), CStr(it(3)))
            End If
        Next it
    Next bereich

    lstVorschau.Clear
    If lines.Count > 0 Then
        ReDim a(0 To lines.Count - 1, 0 To 3)
        For i = 1 To lines.Count
            a(i - 1, 0) = lines(i)(0)
            a(i - 1, 1) = lines(i)(1)
            a(i - 1, 2) = lines(i)(2)
            a(i - 1, 3) = lines(i)(3)
        Next i
        lstVorschau.List = a
    End If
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

'------------------------------------------------------------------------------
' Schritt 4: Importieren
'------------------------------------------------------------------------------

Private Sub cmdImport_Click()
    Dim quote As Double, maxQuote As Double, importId As String, summaryText As String, status As String
    On Error GoTo EH
    If mPlan Is Nothing Then Exit Sub
    If mPlan.CountAll(modImportFLM.AKT_NEU) + mPlan.CountAll(modImportFLM.AKT_AENDERN) = 0 Then
        MsgBox modText.T("IMP_NICHTS_ZU_TUN"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    If mPlan.RowsRead > 0 Then quote = mPlan.ErrorRows() / mPlan.RowsRead
    maxQuote = modConfig.GetNum("IMPORT_FEHLERQUOTE_MAX", 0.05)
    If quote > maxQuote Then
        If MsgBox(modText.T("IMP_FEHLERQUOTE_HOCH", Format$(quote, "0%"), Format$(maxQuote, "0%")), _
                  vbQuestion + vbYesNo + vbDefaultButton2, modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    End If

    importId = modImport.NewImportId()
    summaryText = modImportFLM.Commit(mPlan, importId, mState)
    If mPlan.MessageCount("FEHLER") + mPlan.MessageCount("WARNUNG") > 0 Then status = "OK_MIT_WARNUNG" Else status = "OK"
    modImport.WriteHistory importId, modImportFLM.IMPORT_TYP, mPath, mHash, mPlan, status
    modListen.RefreshAll
    mImported = True
    lblErgebnis.Caption = modText.T("IMP_ERGEBNIS", importId, summaryText)
    mpgImport.Value = 3
    UpdateButtons
    Exit Sub
EH:
    modErr.Handle "frmImport", "cmdImport_Click"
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
            LoadColumns
            mpgImport.Value = 1
        Case 1
            RunAnalysis
            mpgImport.Value = 2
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
End Sub

' Reiter direkt anklicken: nur bis zum bereits erreichten Schritt erlauben
Private Sub mpgImport_Change()
    If mLoading Then Exit Sub
    If mpgImport.Value = 1 And IsEmpty(mData) Then mpgImport.Value = 0
    If mpgImport.Value = 2 And mPlan Is Nothing Then mpgImport.Value = IIf(IsEmpty(mData), 0, 1)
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
