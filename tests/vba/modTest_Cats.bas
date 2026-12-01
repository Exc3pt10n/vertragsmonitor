Attribute VB_Name = "modTest_Cats"
'==============================================================================
' Tests fuer modImportCATS / modCatsZuord (Phase 5a)
' Erwartungswerte: tests/golden/cats_zuordnung.csv aus tools/reference_cats.py,
' Testdaten: tests/data/cats_sample.xlsx und cats_<tabelle>.csv aus tools/gen_testdata.py.
' Stammdaten kommen aus den CSV-Dateien (BuildState); es werden keine Tabellen veraendert.
'==============================================================================
Option Explicit

Private Const CATS_HEADER_EXCEL_ROW As Long = 2

Private mRecords As Collection
Private mExtractPlan As clsImportPlan
Private mState As Object
Private mCi As Object
Private mGolden As Variant

Public Sub RunTests()
    CaseName "CATS Testdaten laden"
    If Not LoadInputs() Then Exit Sub
    modCalendar.InitGenerated "NW", 0.5, 0.5
    TestVariant "STANDARD", False, False
    TestVariant "R4R5", True, True
    TestIdempotenz
    TestTeilzeitraum
    TestMonatLeer
    TestKlaerungGolden
    TestValidateOverride
    TestKlaerungKreislauf
End Sub

Private Function DataPath(ByVal fileName As String) As String
    DataPath = RepoPath() & "\tests\data\" & fileName
End Function

Private Function LoadInputs() As Boolean
    Dim data As Variant, firstRow As Long, mapping As Collection, headerRow As Long, colMap As Object

    data = modFile.ReadTable(DataPath("cats_sample.xlsx"), firstRow)
    Set mapping = modImport.LoadMapping(modImportCATS.IMPORT_TYP)
    headerRow = modImport.FindHeaderRow(data, mapping)
    AssertEqual CATS_HEADER_EXCEL_ROW, firstRow + headerRow - 1, "Kopfzeile in Excel-Zeile"
    If headerRow = 0 Then Exit Function
    Set colMap = modImport.BuildColumnMap(data, headerRow, mapping)
    AssertEqual 0, modImport.MissingRequired(colMap, mapping).Count, "alle Pflichtspalten erkannt"
    Set mExtractPlan = New clsImportPlan
    Set mRecords = modImport.ExtractRecords(data, headerRow, firstRow, colMap, mapping, mExtractPlan)

    Set mState = modCatsZuord.BuildState(Stamm("mitarbeiter"), Stamm("vertrag"), Stamm("zuordnung"), _
                                         Stamm("kondition"), Stamm("kontierung"), Stamm("override"), 8)
    Set mCi = modCatsZuord.ColumnIndex(Nothing)
    mGolden = modFile.ReadCsvFile(RepoPath() & "\tests\golden\cats_zuordnung.csv", ";", "utf-8")
    LoadInputs = True
End Function

' Stammdaten-CSV -> Collection von Datensaetzen mit Datum/Zahl/Wahrheitswert wie in den Tabellen
Private Function Stamm(ByVal tabelle As String) As Collection
    Dim a As Variant, r As Long, c As Long, rec As Object, res As Collection, col As String, v As Variant
    Set res = New Collection
    a = modFile.ReadCsvFile(DataPath("cats_" & tabelle & ".csv"), ";", "utf-8")
    For r = 2 To UBound(a, 1)
        Set rec = modMaint.NewRecord()
        For c = 1 To UBound(a, 2)
            col = CStr(a(1, c))
            v = a(r, c)
            Select Case col
                Case COL_START, COL_ENDE, COL_GUELTIG_AB, COL_GUELTIG_BIS
                    If Len(CStr(v)) = 10 Then
                        v = DateSerial(CLng(Left$(v, 4)), CLng(Mid$(v, 6, 2)), CLng(Right$(v, 2)))
                    Else
                        v = Empty
                    End If
                Case COL_STD_JE_PT, COL_BUDGET_PT, COL_TAGESSATZ, COL_PRIORITAET
                    If Len(CStr(v)) > 0 Then v = Val(CStr(v)) Else v = Empty
                Case COL_AKTIV
                    v = (UCase$(CStr(v)) = "TRUE")
                Case Else
                    v = CStr(v)
            End Select
            rec(col) = v
        Next c
        res.Add rec
    Next r
    Set Stamm = res
End Function

Private Function EmptyExisting() As Variant
    Dim a() As Variant
    ReDim a(1 To 1, 1 To mCi.Count + 1)
    EmptyExisting = a
End Function

Private Function NewPlan() As clsImportPlan
    ' Extraktionszaehler und -fehler uebernehmen wie im Assistenten
    Dim p As clsImportPlan, m As Variant
    Set p = New clsImportPlan
    p.RowsRead = mExtractPlan.RowsRead
    p.RowsOk = mExtractPlan.RowsOk
    For Each m In mExtractPlan.Meldungen
        p.AddMessage m(0), CStr(m(1)), CStr(m(2)), CStr(m(3)), CStr(m(4))
    Next m
    Set NewPlan = p
End Function

Private Function RunAnalyze(ByVal existing As Variant, ByVal n As Long, ByVal von As Date, ByVal bis As Date, _
                            ByVal r4 As Boolean, ByVal r5 As Boolean, ByVal records As Collection, _
                            Optional ByVal st As Object = Nothing) As clsImportPlan
    Dim p As clsImportPlan
    If st Is Nothing Then Set st = mState
    Set p = NewPlan()
    modImportCATS.Analyze records, p, von, bis, existing, n, mCi, st, r4, r5, "30", DateSerial(2026, 12, 1)
    Set RunAnalyze = p
End Function

'------------------------------------------------------------------------------
' Golden-Vergleich je Variante
'------------------------------------------------------------------------------

Private Sub TestVariant(ByVal variante As String, ByVal r4 As Boolean, ByVal r5 As Boolean)
    Dim plan As clsImportPlan, rowOf As Object, i As Long, g As Long, n As Long, agg As Object
    Dim art As String, v As String, schluessel As String, feld As String, wert As String, actual As String
    Dim a As Variant, cSrc As Long, data As Variant

    CaseName "CATS Golden " & variante
    Set plan = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), r4, r5, mRecords)
    data = plan.Data
    cSrc = mCi.Count + 1
    Set rowOf = CreateObject("Scripting.Dictionary")
    For i = 1 To plan.DataRows
        rowOf(CStr(data(i, cSrc))) = i
    Next i
    Set agg = modCatsZuord.Aggregate(data, plan.DataRows, mCi, mState)

    For g = 2 To UBound(mGolden, 1)
        art = CStr(mGolden(g, 1))
        v = CStr(mGolden(g, 2))
        schluessel = CStr(mGolden(g, 3))
        feld = CStr(mGolden(g, 4))
        wert = CStr(mGolden(g, 5))
        If art = "COUNT" And v = "" And variante = "STANDARD" Then
            Select Case schluessel
                Case "FEHLER": AssertEqual CLng(wert), plan.MessageCount("FEHLER"), "Anzahl Fehler"
                Case "WARNUNG": AssertEqual CLng(wert), plan.MessageCount("WARNUNG"), "Anzahl Hinweise"
                Case Else: AssertEqual CLng(wert), CLng(plan.Stats(schluessel)), "Anzahl " & schluessel
            End Select
            n = n + 1
        ElseIf art = "FEHLER" And variante = "STANDARD" Then
            AssertTrue HasError(plan, schluessel, feld), "Fehler Zeile " & schluessel & " Feld " & feld
            n = n + 1
        ElseIf art = "COUNT" And v = variante And schluessel = "MONAT" Then
            AssertEqual CLng(wert), agg.Count, "Anzahl Monatszeilen"
            n = n + 1
        ElseIf art = "ZEILE" And v = variante Then
            If rowOf.Exists(schluessel) Then
                actual = GoldenText(data(rowOf(schluessel), mCi(feld)))
                AssertEqual wert, actual, "Zeile " & schluessel & " " & feld
            Else
                AssertTrue False, "Buchung aus Zeile " & schluessel & " fehlt"
            End If
            n = n + 1
        ElseIf art = "MONAT" And v = variante Then
            If agg.Exists(schluessel) Then
                a = agg(schluessel)
                Select Case feld
                    Case "STUNDEN": actual = GoldenText(a(4))
                    Case "PT": actual = GoldenText(a(5))
                    Case "EUR": actual = GoldenText(a(6))
                    Case "ARBEITSTAGE": actual = GoldenText(a(7))
                End Select
                AssertEqual wert, actual, "Monat " & schluessel & " " & feld
            Else
                AssertTrue False, "Monatszeile fehlt: " & schluessel
            End If
            n = n + 1
        End If
    Next g
    Note variante & ": " & n & " Referenzwerte geprueft"
End Sub

'------------------------------------------------------------------------------
' Periodenersatz
'------------------------------------------------------------------------------

' Zweiter Import derselben Datei auf den Bestand nach dem ersten: identischer Bestand
Private Sub TestIdempotenz()
    Dim p1 As clsImportPlan, p2 As clsImportPlan, i As Long, d1 As Variant, d2 As Variant, f As Variant, diff As Long
    CaseName "CATS Idempotenz"
    Set p1 = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), True, True, mRecords)
    Set p2 = RunAnalyze(p1.Data, p1.DataRows, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), True, True, mRecords)
    AssertEqual p1.DataRows, p2.DataRows, "gleiche Anzahl Buchungen"
    AssertEqual p1.DataRows, CLng(p2.Stats("ERSETZT")), "alle Buchungen ersetzt"
    d1 = p1.Data
    d2 = p2.Data
    For i = 1 To p1.DataRows
        For Each f In Array(COL_PERNR, COL_DATUM, COL_STUNDEN, COL_VERTRAG_ID, COL_ZUORD_REGEL, COL_PT, COL_EUR)
            If GoldenText(d1(i, mCi(CStr(f)))) <> GoldenText(d2(i, mCi(CStr(f)))) Then diff = diff + 1
        Next f
    Next i
    AssertEqual 0, diff, "keine abweichenden Werte"
End Sub

' Nur Februar ersetzen: Januar und Maerz bleiben, Februar kommt aus der Datei
Private Sub TestTeilzeitraum()
    Dim p1 As clsImportPlan, p2 As clsImportPlan, i As Long, d As Variant, feb As Long
    CaseName "CATS Teilzeitraum"
    Set p1 = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), False, False, mRecords)
    d = p1.Data
    For i = 1 To p1.DataRows
        If Month(d(i, mCi(COL_DATUM))) = 2 Then feb = feb + 1
    Next i
    Set p2 = RunAnalyze(p1.Data, p1.DataRows, DateSerial(2026, 2, 1), DateSerial(2026, 2, 28), False, False, mRecords)
    AssertEqual feb, CLng(p2.Stats("ERSETZT")), "Februar-Buchungen ersetzt"
    AssertEqual feb, CLng(p2.Stats("IMPORT")), "Februar-Buchungen aus der Datei"
    AssertEqual p1.DataRows, p2.DataRows, "Bestand gleich gross"
    AssertTrue CLng(p2.Stats("AUSSERHALB")) > 0, "uebrige Monate ausserhalb"
End Sub

' Datei ohne Buchungen fuer einen Monat mit Bestand: Warnung, Monat wuerde geleert
Private Sub TestMonatLeer()
    Dim p1 As clsImportPlan, p2 As clsImportPlan, i As Long, d As Variant, jan As Long, m As Variant, warn As Boolean
    CaseName "CATS Monat ohne Buchungen"
    Set p1 = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), False, False, mRecords)
    d = p1.Data
    For i = 1 To p1.DataRows
        If Month(d(i, mCi(COL_DATUM))) = 1 Then jan = jan + 1
    Next i
    Set p2 = New clsImportPlan
    modImportCATS.Analyze New Collection, p2, DateSerial(2026, 1, 1), DateSerial(2026, 1, 31), p1.Data, p1.DataRows, _
                          mCi, mState, False, False, "30", DateSerial(2026, 12, 1)
    AssertEqual p1.DataRows - jan, p2.DataRows, "Januar entfernt"
    For Each m In p2.Meldungen
        If CStr(m(1)) = COL_DATUM And CStr(m(2)) = "202601" Then warn = True
    Next m
    AssertTrue warn, "Warnung fuer leeren Monat 01/2026"
End Sub

'------------------------------------------------------------------------------
' Klaerung (Phase 5b)
'------------------------------------------------------------------------------

Private Function MaNamesFromStamm() As Object
    Dim d As Object, rec As Object
    Set d = CreateObject("Scripting.Dictionary")
    For Each rec In Stamm("mitarbeiter")
        d(CStr(rec(COL_MA_ID))) = CStr(rec(COL_NACHNAME)) & ", " & CStr(rec(COL_VORNAME))
    Next rec
    Set MaNamesFromStamm = d
End Function

Private Function Groups(ByVal plan As clsImportPlan, ByVal st As Object) As Collection
    Dim data As Variant
    data = plan.Data
    Set Groups = modKlaerung.BuildGroups(data, plan.DataRows, mCi, st, MaNamesFromStamm())
End Function

Private Sub TestKlaerungGolden()
    Dim plan As clsImportPlan, gs As Collection, byKey As Object, g As Variant, rang As Long, i As Long, n As Long
    Dim schluessel As String, feld As String, wert As String, actual As String

    CaseName "Klaerungsliste Golden"
    Set plan = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), False, False, mRecords)
    Set gs = Groups(plan, mState)
    Set byKey = CreateObject("Scripting.Dictionary")
    For Each g In gs
        rang = rang + 1
        byKey(CStr(g(modKlaerung.G_KEY))) = Array(rang, g)
    Next g
    For i = 2 To UBound(mGolden, 1)
        If CStr(mGolden(i, 2)) = "STANDARD" Then
            schluessel = CStr(mGolden(i, 3))
            feld = CStr(mGolden(i, 4))
            wert = CStr(mGolden(i, 5))
            If CStr(mGolden(i, 1)) = "COUNT" And schluessel = "KLAERUNG" Then
                AssertEqual CLng(wert), gs.Count, "Anzahl Klaerungsgruppen"
                n = n + 1
            ElseIf CStr(mGolden(i, 1)) = "KLAERUNG" Then
                If byKey.Exists(schluessel) Then
                    g = byKey(schluessel)(1)
                    Select Case feld
                        Case "RANG": actual = CStr(byKey(schluessel)(0))
                        Case "BUCHUNGEN": actual = GoldenText(g(modKlaerung.G_ANZ))
                        Case "STUNDEN": actual = GoldenText(g(modKlaerung.G_STD))
                        Case "VON": actual = GoldenText(g(modKlaerung.G_VON))
                        Case "BIS": actual = GoldenText(g(modKlaerung.G_BIS))
                        Case "VORSCHLAG": actual = CStr(g(modKlaerung.G_VORSCHLAG))
                    End Select
                    AssertEqual wert, actual, "Klaerung " & schluessel & " " & feld
                Else
                    AssertTrue False, "Klaerungsgruppe fehlt: " & schluessel
                End If
                n = n + 1
            End If
        End If
    Next i
    Note "Klaerung: " & n & " Referenzwerte geprueft"
    If byKey.Exists("9999|P-100-01|202601|OFFEN_PERNR") Then
        g = byKey("9999|P-100-01|202601|OFFEN_PERNR")(1)
        AssertEqual "Unbekannt, Udo", CStr(g(modKlaerung.G_NAME)), "Name aus CATS bei unbekannter PERNR"
    End If
    If byKey.Exists("1002|P-200-01|202601|OFFEN_MEHRDEUTIG") Then
        g = byKey("1002|P-200-01|202601|OFFEN_MEHRDEUTIG")(1)
        AssertEqual "Beispiel, Erika", CStr(g(modKlaerung.G_NAME)), "Name aus dem Mitarbeiterstamm"
    End If
End Sub

Private Sub TestValidateOverride()
    Dim ex As Collection, ids As Object
    CaseName "Klaerung Regelpruefung"
    Set ex = Stamm("override")
    Set ids = modKlaerung.ValidTargets(mState)
    AssertEqual 0, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "V000004", "Klaerung Test"), ex, ids).Count, "gueltige Regel"
    AssertEqual 0, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "IGNORIEREN", "Gemeinkosten"), ex, ids).Count, "IGNORIEREN ohne Kontierung"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "V000004", ""), ex, ids).Count, "Begruendung fehlt"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 2, 1), _
        DateSerial(2026, 1, 31), "V000004", "Klaerung Test"), ex, ids).Count, "ab nach bis"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", Empty, _
        DateSerial(2026, 1, 31), "V000004", "Klaerung Test"), ex, ids).Count, "ab fehlt"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "V000005", "Klaerung Test"), ex, ids).Count, "stornierter Vertrag"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "", "Klaerung Test"), ex, ids).Count, "kein Ziel"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("", "P-200-01", DateSerial(2026, 1, 1), _
        DateSerial(2026, 1, 31), "V000004", "Klaerung Test"), ex, ids).Count, "PERNR fehlt"
    AssertEqual 1, modKlaerung.ValidateOverride(modKlaerung.NewOverride("00001003", "int-admin", DateSerial(2026, 2, 15), _
        DateSerial(2026, 3, 15), "IGNORIEREN", "Gemeinkosten"), ex, ids).Count, "Ueberschneidung mit CO000001"
    AssertEqual 0, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1003", "INT-ADMIN", DateSerial(2026, 3, 1), _
        DateSerial(2026, 3, 31), "IGNORIEREN", "Gemeinkosten"), ex, ids).Count, "anschliessender Zeitraum"
    AssertEqual 0, modKlaerung.ValidateOverride(modKlaerung.NewOverride("1003", "KST-4711", DateSerial(2026, 2, 1), _
        DateSerial(2026, 2, 28), "V000004", "Klaerung Test"), ex, ids).Count, "andere Kontierung"
End Sub

' Regel fuer die mehrdeutigen Buchungen von 1002 anlegen -> Gruppe verschwindet, Buchungen R0
Private Sub TestKlaerungKreislauf()
    Dim ov As Collection, st2 As Object, plan As clsImportPlan, gs As Collection, g As Variant, found As Boolean
    Dim data As Variant, i As Long, r0 As Long
    CaseName "Klaerung Kreislauf"
    Set ov = Stamm("override")
    ov.Add modKlaerung.NewOverride("1002", "P-200-01", DateSerial(2026, 1, 1), DateSerial(2026, 1, 31), _
                                   "V000004", "Klaerung Test")
    Set st2 = modCatsZuord.BuildState(Stamm("mitarbeiter"), Stamm("vertrag"), Stamm("zuordnung"), _
                                      Stamm("kondition"), Stamm("kontierung"), ov, 8)
    Set plan = RunAnalyze(EmptyExisting(), 0, DateSerial(2026, 1, 1), DateSerial(2026, 3, 31), False, False, mRecords, st2)
    Set gs = Groups(plan, st2)
    AssertEqual 6, gs.Count, "eine Gruppe weniger"
    For Each g In gs
        If CStr(g(modKlaerung.G_PERNR)) = "1002" Then found = True
    Next g
    AssertTrue Not found, "Gruppe 1002 geklaert"
    data = plan.Data
    For i = 1 To plan.DataRows
        If modParse.NormKey(data(i, mCi(COL_PERNR))) = "1002" Then
            If CStr(data(i, mCi(COL_ZUORD_REGEL))) = "R0" And CStr(data(i, mCi(COL_VERTRAG_ID))) = "V000004" Then r0 = r0 + 1
        End If
    Next i
    AssertEqual 3, r0, "drei Buchungen ueber R0 auf V000004"
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

Private Function HasError(ByVal plan As clsImportPlan, ByVal zeile As String, ByVal feld As String) As Boolean
    Dim m As Variant
    For Each m In plan.Meldungen
        If m(3) = "FEHLER" And CStr(m(0)) = zeile And CStr(m(1)) = feld Then
            HasError = True
            Exit Function
        End If
    Next m
End Function

' Format wie tools/reference_cats.py fmt(): Datum ISO, Zahl mit Punkt und max. 4 Nachkommastellen
Private Function GoldenText(ByVal v As Variant) As String
    Dim s As String
    If IsEmpty(v) Or IsNull(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            GoldenText = Format$(v, "yyyy-mm-dd")
        Case vbDouble, vbSingle, vbCurrency, vbDecimal, vbInteger, vbLong
            s = Trim$(Str$(Round(CDbl(v), 4)))
            If Left$(s, 1) = "." Then s = "0" & s
            If Left$(s, 2) = "-." Then s = "-0" & Mid$(s, 2)
            If s = "-0" Then s = "0"
            GoldenText = s
        Case Else
            GoldenText = CStr(v)
    End Select
End Function
