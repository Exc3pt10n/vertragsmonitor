Attribute VB_Name = "modVertrag"
'==============================================================================
' modVertrag - Fachlogik Vertraege, Tagessaetze und Zuordnungen (docs Kap. 9.2)
'
' Datenstrukturen fuer Formular und Pruefung:
'   Datensatz        Scripting.Dictionary (Spalte -> Wert) fuer tbl_Vertrag
'   Tagessatz (kond) Array(KONDITION_ID, GUELTIG_AB, GUELTIG_BIS, TAGESSATZ, STUNDENSATZ)
'   Zuordnung (zu)   Array(ZUORDNUNG_ID, MA_ID, GUELTIG_AB, GUELTIG_BIS, KONTINGENT_PT, AUSLASTUNG_PCT, Name)
'   Leere ID = neu (wird beim Speichern vergeben). Auslastung als Anteil (0,6 = 60 %).
'
' Pruefung in drei Stufen:
'   ValidateCore  reine Regeln ohne Tabellenzugriff (testbar)
'   ValidateRefs  Verweise: Projekt, Mitarbeiter, SAP-Bestellung eindeutig
'   Warnings*     Hinweise, die das Speichern nicht verhindern
' Aenderungen an Budget, Laufzeit, Status oder Tagessaetzen eines bestehenden Vertrags
' brauchen einen Grund und werden in tbl_Vertragsaenderung festgehalten.
'==============================================================================
Option Explicit

Public Const ART_LISTE As String = "EXTERN_DL,EXTERN_ANUE,EXTERN_WERK,INTERN"
Public Const STATUS_LISTE As String = "ENTWURF,AKTIV,ABGELAUFEN,GEKUENDIGT,STORNIERT,ABGESCHLOSSEN"
Public Const VERL_BEDARF_LISTE As String = "UNKLAR,JA,NEIN"
Public Const ABRECH_LISTE As String = "TAG,STUNDE"
Private Const PLAUSI_TOLERANZ As Double = 0.05

'------------------------------------------------------------------------------
' Laden
'------------------------------------------------------------------------------

Public Function LoadVertrag(ByVal vertragId As String) As Object
    Dim tb As clsTable, r As Long
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    tb.BuildIndex COL_VERTRAG_ID
    r = tb.FindRow(vertragId)
    If r > 0 Then Set LoadVertrag = modMaint.RecordFromRow(tb, r)
End Function

' Tagessaetze eines Vertrags, nach Gueltig-ab sortiert.
Public Function LoadKonditionen(ByVal vertragId As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_KONDITION
    tb.Load
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.Value(r, COL_VERTRAG_ID)), vertragId, vbTextCompare) = 0 Then
            res.Add Array(CStr(tb.Value(r, COL_KONDITION_ID)), tb.Value(r, COL_GUELTIG_AB), tb.Value(r, COL_GUELTIG_BIS), _
                          tb.Value(r, COL_TAGESSATZ), tb.Value(r, COL_STUNDENSATZ))
        End If
    Next r
    Set LoadKonditionen = SortByDate(res, 1)
End Function

' Aktive Zuordnungen eines Vertrags mit Mitarbeitername.
Public Function LoadZuordnungen(ByVal vertragId As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection, names As Object
    Set names = MaNames()
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_ZUORDNUNG
    tb.Load
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.Value(r, COL_VERTRAG_ID)), vertragId, vbTextCompare) = 0 And IsActive(tb.Value(r, COL_AKTIV)) Then
            res.Add Array(CStr(tb.Value(r, COL_ZUORDNUNG_ID)), CStr(tb.Value(r, COL_MA_ID)), tb.Value(r, COL_GUELTIG_AB), _
                          tb.Value(r, COL_GUELTIG_BIS), tb.Value(r, COL_KONTINGENT_PT), tb.Value(r, COL_AUSLASTUNG_PCT), _
                          CStr(names(CStr(tb.Value(r, COL_MA_ID)))))
        End If
    Next r
    Set LoadZuordnungen = SortByDate(res, 2)
End Function

' MA_ID -> "Nachname, Vorname"
Public Function MaNames() As Object
    Dim tb As clsTable, r As Long, d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    For r = 1 To tb.RowCount
        d(CStr(tb.Value(r, COL_MA_ID))) = modMitarbeiter.DisplayName(tb.Value(r, COL_NACHNAME), tb.Value(r, COL_VORNAME))
    Next r
    Set MaNames = d
End Function

' Auswahlliste: ID, Bezeichnung, Projekt, Lieferant, Ende, Status (0-basiert); Empty wenn leer.
Public Function ListVertraege() As Variant
    Dim tb As clsTable, r As Long, a() As Variant
    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    If tb.RowCount = 0 Then Exit Function
    ReDim a(0 To tb.RowCount - 1, 0 To 5)
    For r = 1 To tb.RowCount
        a(r - 1, 0) = CStr(tb.Value(r, COL_VERTRAG_ID))
        a(r - 1, 1) = CStr(tb.Value(r, COL_BEZEICHNUNG))
        a(r - 1, 2) = CStr(tb.Value(r, COL_PROJEKT_ID))
        a(r - 1, 3) = CStr(tb.Value(r, COL_LIEFERANT_ID))
        a(r - 1, 4) = modUI.FormatUserDate(tb.Value(r, COL_ENDE))
        a(r - 1, 5) = CStr(tb.Value(r, COL_STATUS))
    Next r
    ListVertraege = a
End Function

Public Function IsClosedStatus(ByVal status As Variant) As Boolean
    Select Case CStr(status)
        Case "ABGELAUFEN", "GEKUENDIGT", "STORNIERT", "ABGESCHLOSSEN": IsClosedStatus = True
    End Select
End Function

'------------------------------------------------------------------------------
' Berechnungen fuer die Anzeige
'------------------------------------------------------------------------------

Public Function StdJePT(ByVal rec As Object) As Double
    If modMaint.IsNumberValue(rec(COL_STD_JE_PT)) Then
        If rec(COL_STD_JE_PT) > 0 Then
            StdJePT = rec(COL_STD_JE_PT)
            Exit Function
        End If
    End If
    StdJePT = modConfig.GetNum("STD_JE_PT_DEFAULT", 8)
End Function

Public Function VorlaufTage(ByVal rec As Object) As Long
    If modMaint.IsNumberValue(rec(COL_BESCHAFF_VORLAUF_TAGE)) Then
        VorlaufTage = CLng(rec(COL_BESCHAFF_VORLAUF_TAGE))
    Else
        VorlaufTage = CLng(modConfig.GetNum("BESCHAFF_VORLAUF_TAGE", 42))
    End If
End Function

' Spaetester Entscheidungstermin = Ende - Kuendigungsfrist - Beschaffungsvorlauf (docs Kap. 1.12)
Public Function Entscheidungstermin(ByVal ende As Date, ByVal fristTage As Long, ByVal vorlaufInTagen As Long) As Date
    Entscheidungstermin = ende - fristTage - vorlaufInTagen
End Function

Public Function KuendTage(ByVal rec As Object) As Long
    If modMaint.IsNumberValue(rec(COL_KUEND_FRIST_TAGE)) Then KuendTage = CLng(rec(COL_KUEND_FRIST_TAGE))
End Function

'------------------------------------------------------------------------------
' Pruefung
'------------------------------------------------------------------------------

' Regeln ohne Tabellenzugriff.
Public Function ValidateCore(ByVal rec As Object, ByVal konds As Collection, ByVal zuords As Collection) As Collection
    Dim errs As Collection, art As String, t As Variant
    Set errs = New Collection

    If modMaint.IsBlankValue(rec(COL_BEZEICHNUNG)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_BEZEICHNUNG"))
    If modMaint.IsBlankValue(rec(COL_PROJEKT_ID)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_PROJEKT"))
    If modMaint.IsBlankValue(rec(COL_VERTRAGSVERANTW)) Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_VERANTWORTLICH"))
    CheckList errs, rec(COL_VERTRAGSART), ART_LISTE, "LBL_VERTRAGSART", False
    CheckList errs, rec(COL_STATUS), STATUS_LISTE, "LBL_STATUS", False
    CheckList errs, rec(COL_ABRECH_EINHEIT), ABRECH_LISTE, "LBL_ABRECH", False
    CheckList errs, rec(COL_VERL_BEDARF), VERL_BEDARF_LISTE, "LBL_VERL_BEDARF", True

    If VarType(rec(COL_START)) <> vbDate Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_START"))
    If VarType(rec(COL_ENDE)) <> vbDate Then errs.Add modText.T("VAL_PFLICHT", modText.T("LBL_ENDE"))
    If VarType(rec(COL_START)) = vbDate And VarType(rec(COL_ENDE)) = vbDate Then
        If rec(COL_ENDE) < rec(COL_START) Then errs.Add modText.T("VAL_ENDE_VOR_START")
    End If
    If rec(COL_VERL_OPTION) = True And VarType(rec(COL_VERL_OPTION_BIS)) = vbDate And VarType(rec(COL_ENDE)) = vbDate Then
        If rec(COL_VERL_OPTION_BIS) < rec(COL_ENDE) Then errs.Add modText.T("VAL_OPTION_VOR_ENDE")
    End If

    CheckNumber errs, rec(COL_BUDGET_PT), "LBL_BUDGET_PT", True, False
    CheckNumber errs, rec(COL_BUDGET_EUR), "LBL_BUDGET_EUR", True, False
    CheckNumber errs, rec(COL_MAX_PT), "LBL_MAX_PT", False, False
    CheckNumber errs, rec(COL_MAX_EUR), "LBL_MAX_EUR", False, False
    CheckNumber errs, rec(COL_KUEND_FRIST_TAGE), "LBL_KUEND", False, True
    CheckNumber errs, rec(COL_BESCHAFF_VORLAUF_TAGE), "LBL_VORLAUF", False, True
    CheckNumber errs, rec(COL_STD_JE_PT), "LBL_STD_JE_PT", False, False
    If modMaint.IsNumberValue(rec(COL_MAX_PT)) And modMaint.IsNumberValue(rec(COL_BUDGET_PT)) Then
        If rec(COL_MAX_PT) < rec(COL_BUDGET_PT) Then errs.Add modText.T("VAL_MAX_KLEINER", modText.T("LBL_MAX_PT"))
    End If
    If modMaint.IsNumberValue(rec(COL_MAX_EUR)) And modMaint.IsNumberValue(rec(COL_BUDGET_EUR)) Then
        If rec(COL_MAX_EUR) < rec(COL_BUDGET_EUR) Then errs.Add modText.T("VAL_MAX_KLEINER", modText.T("LBL_MAX_EUR"))
    End If
    If modMaint.IsNumberValue(rec(COL_STD_JE_PT)) Then
        If rec(COL_STD_JE_PT) <= 0 Then errs.Add modText.T("VAL_ZAHL", modText.T("LBL_STD_JE_PT"))
    End If

    art = CStr(rec(COL_VERTRAGSART))
    If Left$(art, 6) = "EXTERN" And modMaint.IsBlankValue(rec(COL_LIEFERANT_ID)) Then errs.Add modText.T("VAL_LIEFERANT_EXTERN")
    If art = "INTERN" And Not modMaint.IsBlankValue(rec(COL_LIEFERANT_ID)) Then errs.Add modText.T("VAL_LIEFERANT_INTERN_VERTRAG")

    ValidateKonditionen errs, rec, konds
    ValidateZuordnungen errs, rec, zuords

    ' Typpruefung nur fuer Felder, die oben nicht schon fachlich geprueft wurden (keine Doppelmeldungen)
    Dim rest As Object, key As Variant
    Set rest = modMaint.NewRecord()
    For Each key In rec.Keys
        Select Case UCase$(CStr(key))
            Case COL_BUDGET_PT, COL_BUDGET_EUR, COL_MAX_PT, COL_MAX_EUR, COL_KUEND_FRIST_TAGE, _
                 COL_BESCHAFF_VORLAUF_TAGE, COL_STD_JE_PT, COL_START, COL_ENDE
            Case Else
                rest(key) = rec(key)
        End Select
    Next key
    For Each t In modMaint.ValidateTypes(T_VERTRAG, rest)
        errs.Add t
    Next t
    Set ValidateCore = errs
End Function

Private Sub CheckList(ByVal errs As Collection, ByVal v As Variant, ByVal liste As String, ByVal labelKey As String, _
                      ByVal allowBlank As Boolean)
    If allowBlank And modMaint.IsBlankValue(v) Then Exit Sub
    If InStr(1, "," & liste & ",", "," & CStr(v) & ",", vbBinaryCompare) = 0 Or Len(CStr(v)) = 0 Then
        errs.Add modText.T("VAL_LISTE", modText.T(labelKey), CStr(v))
    End If
End Sub

Private Sub CheckNumber(ByVal errs As Collection, ByVal v As Variant, ByVal labelKey As String, _
                        ByVal required As Boolean, ByVal wholeNumber As Boolean)
    If modMaint.IsBlankValue(v) Then
        If required Then errs.Add modText.T("VAL_PFLICHT", modText.T(labelKey))
    ElseIf Not modMaint.IsNumberValue(v) Then
        errs.Add modText.T("VAL_ZAHL", modText.T(labelKey))
    ElseIf v < 0 Then
        errs.Add modText.T("VAL_NICHT_NEGATIV", modText.T(labelKey))
    ElseIf wholeNumber And v <> Fix(v) Then
        errs.Add modText.T("VAL_GANZZAHL", modText.T(labelKey))
    End If
End Sub

Private Sub ValidateKonditionen(ByVal errs As Collection, ByVal rec As Object, ByVal konds As Collection)
    Dim i As Long, k As Variant, sorted As Collection, prevBis As Date, ab As Date, bis As Date, datesOk As Boolean

    If konds.Count = 0 Then
        If CStr(rec(COL_STATUS)) <> "ENTWURF" Then errs.Add modText.T("VAL_KOND_FEHLT")
        Exit Sub
    End If
    datesOk = True
    For i = 1 To konds.Count
        k = konds(i)
        If VarType(k(1)) <> vbDate Or VarType(k(2)) <> vbDate Then
            errs.Add modText.T("VAL_DATUM", modText.T("LBL_TAGESSATZ") & " " & i)
            datesOk = False
        ElseIf k(1) > k(2) Then
            errs.Add modText.T("VAL_KOND_ZEITRAUM", CStr(i))
            datesOk = False
        End If
        If Not modMaint.IsNumberValue(k(3)) Then
            errs.Add modText.T("VAL_KOND_SATZ", CStr(i))
        ElseIf k(3) <= 0 Then
            errs.Add modText.T("VAL_KOND_SATZ", CStr(i))
        End If
    Next i
    If Not datesOk Then Exit Sub

    Set sorted = SortByDate(konds, 1)
    For i = 1 To sorted.Count
        k = sorted(i)
        ab = k(1)
        bis = k(2)
        If i > 1 Then
            If ab <= prevBis Then
                errs.Add modText.T("VAL_KOND_UEBERLAPPUNG", modUI.FormatUserDate(ab))
            ElseIf ab > prevBis + 1 Then
                errs.Add modText.T("VAL_KOND_LUECKE", modUI.FormatUserDate(prevBis + 1), modUI.FormatUserDate(ab - 1))
            End If
        End If
        If bis > prevBis Or i = 1 Then prevBis = bis
    Next i
    If VarType(rec(COL_START)) = vbDate Then
        If sorted(1)(1) > rec(COL_START) Then errs.Add modText.T("VAL_KOND_ABDECKUNG", modText.T("LBL_START"))
    End If
    If VarType(rec(COL_ENDE)) = vbDate Then
        If prevBis < rec(COL_ENDE) Then errs.Add modText.T("VAL_KOND_ABDECKUNG", modText.T("LBL_ENDE"))
    End If
End Sub

Private Sub ValidateZuordnungen(ByVal errs As Collection, ByVal rec As Object, ByVal zuords As Collection)
    Dim i As Long, j As Long, z As Variant, z2 As Variant, nm As String
    For i = 1 To zuords.Count
        z = zuords(i)
        nm = CStr(z(6))
        If Len(nm) = 0 Then nm = CStr(z(1))
        If VarType(z(2)) <> vbDate Or VarType(z(3)) <> vbDate Then
            errs.Add modText.T("VAL_DATUM", nm)
        ElseIf z(2) > z(3) Then
            errs.Add modText.T("VAL_ZU_ZEITRAUM", nm)
        ElseIf VarType(rec(COL_START)) = vbDate And VarType(rec(COL_ENDE)) = vbDate Then
            If z(2) < rec(COL_START) Or z(3) > rec(COL_ENDE) Then errs.Add modText.T("VAL_ZU_AUSSERHALB", nm)
        End If
        If modMaint.IsNumberValue(z(5)) Then
            If z(5) < 0 Or z(5) > 1 Then errs.Add modText.T("VAL_ZU_AUSLASTUNG", nm)
        End If
        If modMaint.IsNumberValue(z(4)) Then
            If z(4) < 0 Then errs.Add modText.T("VAL_NICHT_NEGATIV", modText.T("LBL_KONTINGENT"))
        End If
        For j = i + 1 To zuords.Count
            z2 = zuords(j)
            If StrComp(CStr(z(1)), CStr(z2(1)), vbTextCompare) = 0 Then
                If Overlaps(z(2), z(3), z2(2), z2(3)) Then errs.Add modText.T("VAL_ZU_DOPPELT", nm)
            End If
        Next j
    Next i
End Sub

Private Function Overlaps(ByVal a1 As Variant, ByVal b1 As Variant, ByVal a2 As Variant, ByVal b2 As Variant) As Boolean
    If VarType(a1) <> vbDate Or VarType(b1) <> vbDate Or VarType(a2) <> vbDate Or VarType(b2) <> vbDate Then Exit Function
    Overlaps = (a1 <= b2 And a2 <= b1)
End Function

' Verweise pruefen (liest Tabellen).
Public Function ValidateRefs(ByVal rec As Object, ByVal zuords As Collection, ByVal isNew As Boolean) As Collection
    Dim errs As Collection, names As Object, z As Variant, tb As clsTable, r As Long, self As String
    Dim ebeln As String, ebelp As String
    Set errs = New Collection
    If Not isNew Then
        self = CStr(rec(COL_VERTRAG_ID))
        If LoadVertrag(self) Is Nothing Then errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_VERTRAG"), self)
    End If
    If Not modMaint.IsBlankValue(rec(COL_PROJEKT_ID)) Then
        If Not modProjekt.ProjektExists(CStr(rec(COL_PROJEKT_ID))) Then
            errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_PROJEKT"), CStr(rec(COL_PROJEKT_ID)))
        End If
    End If
    Set names = MaNames()
    For Each z In zuords
        If Not names.Exists(CStr(z(1))) Then errs.Add modText.T("VAL_NICHT_GEFUNDEN", modText.T("LBL_MITARBEITER"), CStr(z(1)))
    Next z

    ebeln = modParse.NormKey(rec(COL_SAP_EBELN))
    ebelp = modParse.NormKey(rec(COL_SAP_EBELP))
    If Len(ebeln) > 0 Then
        Set tb = New clsTable
        tb.Init T_VERTRAG
        tb.Load
        For r = 1 To tb.RowCount
            If modParse.NormKey(tb.Value(r, COL_SAP_EBELN)) = ebeln And modParse.NormKey(tb.Value(r, COL_SAP_EBELP)) = ebelp _
               And CStr(tb.Value(r, COL_VERTRAG_ID)) <> self Then
                errs.Add modText.T("VAL_SAP_DOPPELT", CStr(rec(COL_SAP_EBELN)) & IIf(Len(ebelp) > 0, "/" & ebelp, ""), _
                                   CStr(tb.Value(r, COL_VERTRAG_ID)))
                Exit For
            End If
        Next r
    End If
    Set ValidateRefs = errs
End Function

' Hinweise ohne Tabellenzugriff (ausser Konfiguration).
Public Function Warnings(ByVal rec As Object, ByVal konds As Collection, ByVal zuords As Collection) As Collection
    Dim w As Collection, est As Double, dev As Double, z As Variant, sumK As Double, et As Date
    Dim sorted As Collection, first As Variant
    Set w = New Collection
    If konds.Count > 0 And modMaint.IsNumberValue(rec(COL_BUDGET_PT)) And modMaint.IsNumberValue(rec(COL_BUDGET_EUR)) Then
        Set sorted = SortByDate(konds, 1)
        first = sorted(1)
        If modMaint.IsNumberValue(first(3)) And rec(COL_BUDGET_EUR) > 0 Then
            est = rec(COL_BUDGET_PT) * first(3)
            dev = Abs(est - rec(COL_BUDGET_EUR)) / rec(COL_BUDGET_EUR)
            If dev > PLAUSI_TOLERANZ Then w.Add modText.T("WARN_PLAUSI_SATZ", modUI.FormatUserNumber(est), Format$(dev, "0.0%"))
        End If
    End If
    For Each z In zuords
        If modMaint.IsNumberValue(z(4)) Then sumK = sumK + z(4)
    Next z
    If modMaint.IsNumberValue(rec(COL_BUDGET_PT)) Then
        If sumK > rec(COL_BUDGET_PT) + 0.0001 Then
            w.Add modText.T("WARN_KONTINGENT", modUI.FormatUserNumber(sumK), modUI.FormatUserNumber(rec(COL_BUDGET_PT)))
        End If
    End If
    If VarType(rec(COL_ENDE)) = vbDate And CStr(rec(COL_STATUS)) = "AKTIV" And CStr(rec(COL_VERL_BEDARF)) <> "NEIN" Then
        et = Entscheidungstermin(rec(COL_ENDE), KuendTage(rec), VorlaufTage(rec))
        If et < Date Then w.Add modText.T("WARN_ENTSCHEIDUNG_VORBEI", modUI.FormatUserDate(et))
    End If
    Set Warnings = w
End Function

' Hinweis auf Ueberbuchung: Auslastung je Mitarbeiter inkl. anderer Vertraege > 100 %.
Public Function WarningsRefs(ByVal rec As Object, ByVal zuords As Collection) As Collection
    Dim w As Collection, tb As clsTable, r As Long, z As Variant, total As Double, self As String
    Set w = New Collection
    self = CStr(rec(COL_VERTRAG_ID))
    Set tb = New clsTable
    tb.Init T_ZUORDNUNG
    tb.Load
    For Each z In zuords
        If modMaint.IsNumberValue(z(5)) Then
            total = z(5)
            For r = 1 To tb.RowCount
                If StrComp(CStr(tb.Value(r, COL_MA_ID)), CStr(z(1)), vbTextCompare) = 0 _
                   And CStr(tb.Value(r, COL_VERTRAG_ID)) <> self And IsActive(tb.Value(r, COL_AKTIV)) Then
                    If Overlaps(z(2), z(3), tb.Value(r, COL_GUELTIG_AB), tb.Value(r, COL_GUELTIG_BIS)) _
                       And modMaint.IsNumberValue(tb.Value(r, COL_AUSLASTUNG_PCT)) Then
                        total = total + tb.Value(r, COL_AUSLASTUNG_PCT)
                    End If
                End If
            Next r
            If total > 1.0001 Then
                w.Add modText.T("WARN_UEBERBUCHUNG", CStr(z(6)), modUI.FormatUserDate(z(2)) & " - " & modUI.FormatUserDate(z(3)), _
                                Format$(total, "0%"))
            End If
        End If
    Next z
    Set WarningsRefs = w
End Function

'------------------------------------------------------------------------------
' Aenderungen (fuer tbl_Vertragsaenderung)
'------------------------------------------------------------------------------

' Liefert Array(ART, ALT, NEU) je geaenderter Gruppe.
Public Function DetectChanges(ByVal oldRec As Object, ByVal newRec As Object, ByVal oldKonds As Collection, _
                              ByVal newKonds As Collection) As Collection
    Dim res As Collection
    Set res = New Collection
    If oldRec Is Nothing Then
        Set DetectChanges = res
        Exit Function
    End If
    If Not modMaint.ValuesEqual(oldRec(COL_BUDGET_PT), newRec(COL_BUDGET_PT)) Or _
       Not modMaint.ValuesEqual(oldRec(COL_BUDGET_EUR), newRec(COL_BUDGET_EUR)) Then
        res.Add Array("BUDGET", BudgetText(oldRec), BudgetText(newRec))
    End If
    If Not modMaint.ValuesEqual(oldRec(COL_START), newRec(COL_START)) Or _
       Not modMaint.ValuesEqual(oldRec(COL_ENDE), newRec(COL_ENDE)) Then
        res.Add Array("LAUFZEIT", PeriodText(oldRec(COL_START), oldRec(COL_ENDE)), PeriodText(newRec(COL_START), newRec(COL_ENDE)))
    End If
    If Not modMaint.ValuesEqual(oldRec(COL_STATUS), newRec(COL_STATUS)) Then
        res.Add Array("STATUS", CStr(oldRec(COL_STATUS)), CStr(newRec(COL_STATUS)))
    End If
    If KondSummary(oldKonds) <> KondSummary(newKonds) Then
        res.Add Array("SATZ", KondSummary(oldKonds), KondSummary(newKonds))
    End If
    Set DetectChanges = res
End Function

Public Function ChangeArtText(ByVal art As String) As String
    Select Case art
        Case "BUDGET": ChangeArtText = modText.T("AEND_BUDGET")
        Case "LAUFZEIT": ChangeArtText = modText.T("AEND_LAUFZEIT")
        Case "STATUS": ChangeArtText = modText.T("AEND_STATUS")
        Case Else: ChangeArtText = modText.T("AEND_SATZ")
    End Select
End Function

Private Function BudgetText(ByVal rec As Object) As String
    BudgetText = modUI.FormatUserNumber(rec(COL_BUDGET_PT)) & " PT / " & modUI.FormatUserNumber(rec(COL_BUDGET_EUR)) & " EUR"
End Function

Private Function PeriodText(ByVal von As Variant, ByVal bis As Variant) As String
    PeriodText = modUI.FormatUserDate(von) & " - " & modUI.FormatUserDate(bis)
End Function

Public Function KondSummary(ByVal konds As Collection) As String
    Dim s As String, k As Variant
    For Each k In SortByDate(konds, 1)
        s = s & IIf(Len(s) > 0, "; ", "") & PeriodText(k(1), k(2)) & ": " & modUI.FormatUserNumber(k(3))
    Next k
    KondSummary = s
End Function

'------------------------------------------------------------------------------
' Speichern
'------------------------------------------------------------------------------

' Speichert Vertrag, Tagessaetze und Zuordnungen. Liefert Meldungen (leer = gespeichert).
' Bei Neuanlage wird VERTRAG_ID in rec gesetzt.
Public Function Save(ByVal rec As Object, ByVal konds As Collection, ByVal zuords As Collection, _
                     ByVal isNew As Boolean, ByVal grund As String) As Collection
    Dim errs As Collection, e As Variant, changes As Collection, c As Variant, s As String
    Dim tbV As clsTable, tbK As clsTable, tbZ As clsTable, tbA As clsTable, r As Long, id As String
    Dim keep As Object, k As Variant, z As Variant, kr As Object

    Set errs = ValidateCore(rec, konds, zuords)
    For Each e In ValidateRefs(rec, zuords, isNew)
        errs.Add e
    Next e
    If Not isNew Then
        Set changes = DetectChanges(LoadVertrag(CStr(rec(COL_VERTRAG_ID))), rec, LoadKonditionen(CStr(rec(COL_VERTRAG_ID))), konds)
        If changes.Count > 0 And Len(Trim$(grund)) = 0 Then
            For Each c In changes
                s = s & IIf(Len(s) > 0, ", ", "") & ChangeArtText(CStr(c(0)))
            Next c
            errs.Add modText.T("VAL_GRUND_PFLICHT", s)
        End If
    Else
        Set changes = New Collection
    End If
    If errs.Count > 0 Then
        Set Save = errs
        Exit Function
    End If

    modApp.BeginBulk
    modMaint.BeginChanges
    If isNew Then
        rec(COL_VERTRAG_ID) = modIds.NextId("VERTRAG")
        rec(COL_AKTIV) = True
    End If
    id = CStr(rec(COL_VERTRAG_ID))
    If Left$(CStr(rec(COL_VERTRAGSART)), 6) = "EXTERN" Then modMitarbeiter.EnsureLieferant CStr(rec(COL_LIEFERANT_ID))

    Set tbV = New clsTable
    tbV.Init T_VERTRAG
    tbV.Load
    tbV.BuildIndex COL_VERTRAG_ID
    modMaint.SaveRecord tbV, T_VERTRAG, Array(COL_VERTRAG_ID), rec, modMaint.QUELLE_FORM

    ' Tagessaetze: entfernte loeschen, uebrige speichern
    Set keep = CreateObject("Scripting.Dictionary")
    For Each k In konds
        If Len(CStr(k(0))) > 0 Then keep(CStr(k(0))) = True
    Next k
    Set tbK = New clsTable
    tbK.Init T_KONDITION
    tbK.Load
    tbK.BuildIndex COL_KONDITION_ID
    For r = 1 To tbK.RowCount
        If Not tbK.IsDeleted(r) Then
            If CStr(tbK.Value(r, COL_VERTRAG_ID)) = id And Not keep.Exists(CStr(tbK.Value(r, COL_KONDITION_ID))) Then
                modMaint.DeleteRecord tbK, T_KONDITION, r, CStr(tbK.Value(r, COL_KONDITION_ID)), modMaint.QUELLE_FORM
            End If
        End If
    Next r
    For Each k In konds
        Set kr = modMaint.NewRecord()
        If Len(CStr(k(0))) > 0 Then kr(COL_KONDITION_ID) = CStr(k(0)) Else kr(COL_KONDITION_ID) = modIds.NextId("KONDITION")
        kr(COL_VERTRAG_ID) = id
        kr(COL_GUELTIG_AB) = k(1)
        kr(COL_GUELTIG_BIS) = k(2)
        kr(COL_TAGESSATZ) = k(3)
        kr(COL_STUNDENSATZ) = k(4)
        modMaint.SaveRecord tbK, T_KONDITION, Array(COL_KONDITION_ID), kr, modMaint.QUELLE_FORM
    Next k

    ' Zuordnungen: entfernte deaktivieren (Historie bleibt), uebrige speichern
    Set keep = CreateObject("Scripting.Dictionary")
    For Each z In zuords
        If Len(CStr(z(0))) > 0 Then keep(CStr(z(0))) = True
    Next z
    Set tbZ = New clsTable
    tbZ.Init T_ZUORDNUNG
    tbZ.Load
    tbZ.BuildIndex COL_ZUORDNUNG_ID
    For r = 1 To tbZ.RowCount
        If CStr(tbZ.Value(r, COL_VERTRAG_ID)) = id And IsActive(tbZ.Value(r, COL_AKTIV)) _
           And Not keep.Exists(CStr(tbZ.Value(r, COL_ZUORDNUNG_ID))) Then
            Set kr = modMaint.NewRecord()
            kr(COL_ZUORDNUNG_ID) = CStr(tbZ.Value(r, COL_ZUORDNUNG_ID))
            kr(COL_AKTIV) = False
            modMaint.SaveRecord tbZ, T_ZUORDNUNG, Array(COL_ZUORDNUNG_ID), kr, modMaint.QUELLE_FORM
        End If
    Next r
    For Each z In zuords
        Set kr = modMaint.NewRecord()
        If Len(CStr(z(0))) > 0 Then kr(COL_ZUORDNUNG_ID) = CStr(z(0)) Else kr(COL_ZUORDNUNG_ID) = modIds.NextId("ZUORDNUNG")
        kr(COL_VERTRAG_ID) = id
        kr(COL_MA_ID) = CStr(z(1))
        kr(COL_GUELTIG_AB) = z(2)
        kr(COL_GUELTIG_BIS) = z(3)
        kr(COL_KONTINGENT_PT) = z(4)
        kr(COL_AUSLASTUNG_PCT) = z(5)
        kr(COL_AKTIV) = True
        modMaint.SaveRecord tbZ, T_ZUORDNUNG, Array(COL_ZUORDNUNG_ID), kr, modMaint.QUELLE_FORM
    Next z

    ' Fachliche Aenderungshistorie
    If changes.Count > 0 Then
        Set tbA = New clsTable
        tbA.Init T_VERTRAGSAENDERUNG
        tbA.Load
        For Each c In changes
            r = tbA.AddRow
            tbA.SetValue r, COL_AEND_ID, modIds.NextId("VERTRAGSAENDERUNG")
            tbA.SetValue r, COL_VERTRAG_ID, id
            tbA.SetValue r, COL_DATUM, Date
            tbA.SetValue r, COL_ART, CStr(c(0))
            tbA.SetValue r, COL_WERT_ALT, CStr(c(1))
            tbA.SetValue r, COL_WERT_NEU, CStr(c(2))
            tbA.SetValue r, COL_GRUND, Trim$(grund)
            tbA.SetValue r, COL_QUELLE, "MANUELL"
            tbA.SetValue r, COL_ANGELEGT_AM, Now
            tbA.SetValue r, COL_ANGELEGT_VON, modApp.CurrentUser()
        Next c
        tbA.Flush
    End If

    tbV.Flush
    tbK.Flush
    tbZ.Flush
    modMaint.CommitChanges
    modApp.EndBulk
    modLog.LogInfo "modVertrag", "Save", "Vertrag gespeichert: " & id
    Set Save = errs
End Function

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

Private Function IsActive(ByVal v As Variant) As Boolean
    IsActive = Not (VarType(v) = vbBoolean And v = False)
End Function

' Sortiert eine Collection von Arrays nach dem Datum im Element idx (leere Daten zuletzt).
Public Function SortByDate(ByVal items As Collection, ByVal idx As Long) As Collection
    Dim res As Collection, it As Variant, i As Long, placed As Boolean
    Set res = New Collection
    For Each it In items
        placed = False
        If VarType(it(idx)) = vbDate Then
            For i = 1 To res.Count
                If VarType(res(i)(idx)) <> vbDate Then
                    res.Add it, Before:=i
                    placed = True
                    Exit For
                ElseIf it(idx) < res(i)(idx) Then
                    res.Add it, Before:=i
                    placed = True
                    Exit For
                End If
            Next i
        End If
        If Not placed Then res.Add it
    Next it
    Set SortByDate = res
End Function
