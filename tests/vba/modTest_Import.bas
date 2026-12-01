Attribute VB_Name = "modTest_Import"
'==============================================================================
' Tests fuer modImport / modImportFLM (Phase 4)
' Erwartungswerte: tests/golden/import_flm.csv aus tools/reference_import_flm.py,
' Testdatei: tests/data/flm_sample.xlsx aus tools/gen_testdata.py.
' Die Analyse schreibt nichts; es werden keine echten Tabellen veraendert.
'==============================================================================
Option Explicit

Private Const FLM_HEADER_EXCEL_ROW As Long = 3

Public Sub RunTests()
    TestNormHeader
    TestTextValue
    TestParseField
    TestPatterns
    TestFlmGolden
End Sub

Private Sub TestNormHeader()
    CaseName "NormHeader"
    AssertEqual "einkaufsbeleg", modImport.NormHeader("  Einkaufsbeleg "), "Trim + klein"
    AssertEqual "gueltig ab", modImport.NormHeader("Gueltig" & ChrW$(160) & vbTab & "  Ab"), "Leerraum zusammengefasst"
    AssertEqual "", modImport.NormHeader(Empty), "Empty"
    AssertEqual "", modImport.NormHeader(Null), "Null"
End Sub

Private Sub TestTextValue()
    CaseName "TextValue"
    AssertEqual "90000001", modImport.TextValue(90000001#), "ganze Zahl ohne Komma"
    AssertEqual "00012345", modImport.TextValue("00012345"), "Text bleibt Text"
    AssertEqual "1.5", modImport.TextValue(1.5), "Dezimalzahl mit Punkt"
    AssertEqual "", modImport.TextValue(Empty), "Empty"
    AssertEqual "", modImport.TextValue(CVErr(2042)), "Fehlerwert"
End Sub

Private Sub TestParseField()
    Dim ok As Boolean, v As Variant
    CaseName "ParseField"
    v = modImport.ParseField("31.12.2026", "DATUM_DE", ok)
    AssertTrue ok, "Datum ok"
    AssertEqual DateSerial(2026, 12, 31), v, "Datum Wert"
    v = modImport.ParseField("31.02.2026", "DATUM_DE", ok)
    AssertTrue Not ok, "ungueltiges Datum"
    v = modImport.ParseField("1.234,5", "ZAHL_DE", ok)
    AssertTrue ok, "Zahl ok"
    AssertEqual 1234.5, v, "Zahl Wert"
    v = modImport.ParseField("abc", "ZAHL_DE", ok)
    AssertTrue Not ok, "ungueltige Zahl"
    v = modImport.ParseField("", "ZAHL_DE", ok)
    AssertTrue ok And IsEmpty(v), "leere Zahl = Empty"
    v = modImport.ParseField("  ", "DATUM_DE", ok)
    AssertTrue ok And IsEmpty(v), "leeres Datum = Empty"
    v = modImport.ParseField(Empty, "TEXT", ok)
    AssertTrue ok, "leerer Text ok"
    AssertEqual "", v, "leerer Text = """""
    v = modImport.ParseField(4711, "TEXT", ok)
    AssertEqual "4711", v, "Zahl als Text"
End Sub

Private Sub TestPatterns()
    Dim mu As Collection
    CaseName "Kontierungsmuster"
    AssertTrue modProjekt.PatternMatches("P-4711-01", "P-4711-*"), "Stern"
    AssertTrue modProjekt.PatternMatches("p-4711-01", "P-4711-*"), "ohne Gross-/Kleinschreibung"
    AssertTrue Not modProjekt.PatternMatches("P-4712-01", "P-4711-*"), "kein Treffer"
    AssertTrue modProjekt.PatternMatches("A#1", "A#1"), "# woertlich"
    AssertTrue Not modProjekt.PatternMatches("A51", "A#1"), "# ist kein Ziffernplatzhalter"
    AssertTrue Not modProjekt.PatternMatches("AB", "A?"), "? ist kein Platzhalter"

    Set mu = New Collection
    mu.Add Array("P-4711-*", "PRJ-A", 100)
    mu.Add Array("P-4711-01", "PRJ-B", 100)
    mu.Add Array("P-*", "PRJ-C", 50)
    mu.Add Array("Q-*", "PRJ-D", 10)
    AssertEqual "PRJ-C", modProjekt.FindProjektForKontierung("P-4711-01", mu), "kleinste Prioritaet gewinnt"
    mu.Remove 3
    AssertEqual "PRJ-B", modProjekt.FindProjektForKontierung("P-4711-01", mu), "gleiche Prioritaet: exakter Treffer"
    AssertEqual "PRJ-A", modProjekt.FindProjektForKontierung("P-4711-02", mu), "Muster"
    AssertEqual "", modProjekt.FindProjektForKontierung("X-1", mu), "kein Treffer"
    AssertEqual "", modProjekt.FindProjektForKontierung("", mu), "leere Kontierung"
End Sub

'------------------------------------------------------------------------------
' FLM-Beispieldatei gegen die Python-Referenz
'------------------------------------------------------------------------------

Private Sub TestFlmGolden()
    Dim data As Variant, firstRow As Long, mapping As Collection, headerRow As Long, colMap As Object
    Dim records As Collection, plan As clsImportPlan, g As Variant, i As Long, n As Long
    Dim art As String, bereich As String, schluessel As String, feld As String, wert As String
    Dim it As Variant, rec As Object, actual As String, plan2 As clsImportPlan, records2 As Collection
    Dim stdJePT As Double

    CaseName "FLM Kopfzeile"
    data = modFile.ReadTable(RepoPath() & "\tests\data\flm_sample.xlsx", firstRow)
    Set mapping = modImport.LoadMapping(modImportFLM.IMPORT_TYP)
    headerRow = modImport.FindHeaderRow(data, mapping)
    AssertEqual FLM_HEADER_EXCEL_ROW, firstRow + headerRow - 1, "Kopfzeile in Excel-Zeile"
    If headerRow = 0 Then Exit Sub
    Set colMap = modImport.BuildColumnMap(data, headerRow, mapping)
    AssertEqual 0, modImport.MissingRequired(colMap, mapping).Count, "alle Pflichtspalten erkannt"

    CaseName "FLM Analyse Golden"
    stdJePT = 8
    Set plan = New clsImportPlan
    Set records = modImport.ExtractRecords(data, headerRow, firstRow, colMap, mapping, plan)
    modImportFLM.Analyze records, modImportFLM.EmptyState(), plan, stdJePT, True

    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\import_flm.csv", ";", "utf-8")
    For i = 2 To UBound(g, 1)
        art = CStr(g(i, 1))
        bereich = CStr(g(i, 2))
        schluessel = CStr(g(i, 3))
        feld = CStr(g(i, 4))
        wert = CStr(g(i, 5))
        Select Case art
            Case "COUNT"
                Select Case bereich
                    Case "FEHLER": AssertEqual CLng(wert), plan.MessageCount("FEHLER"), "Anzahl Fehler"
                    Case "HINWEIS": AssertEqual CLng(wert), plan.MessageCount("WARNUNG"), "Anzahl Hinweise"
                    Case Else
                        AssertEqual CLng(wert), plan.CountOf(bereich, schluessel), "Anzahl " & bereich & " " & schluessel
                        AssertEqual plan.Area(bereich).Count, plan.CountOf(bereich, schluessel), _
                                    "nur " & schluessel & " in " & bereich
                End Select
            Case "FEHLER"
                AssertTrue HasError(plan, schluessel, feld), "Fehler Zeile " & schluessel & " Feld " & feld
            Case "FELD"
                it = plan.Find(bereich, schluessel)
                If IsEmpty(it) Then
                    AssertTrue False, bereich & " fehlt: " & schluessel
                Else
                    Set rec = it(2)
                    If rec.Exists(feld) Then actual = GoldenText(rec(feld)) Else actual = ""
                    AssertEqual wert, actual, bereich & " " & schluessel & " " & feld
                End If
        End Select
        n = n + 1
    Next i
    Note n & " Referenzwerte geprueft"

    ' zweiter Import derselben Datei auf den Bestand nach dem ersten: nichts zu tun
    CaseName "FLM Idempotenz"
    Set plan2 = New clsImportPlan
    Set records2 = modImport.ExtractRecords(data, headerRow, firstRow, colMap, mapping, plan2)
    modImportFLM.Analyze records2, modImportFLM.StateFromPlan(plan), plan2, stdJePT, True
    AssertEqual 0, plan2.CountAll(modImportFLM.AKT_NEU), "keine neuen Datensaetze"
    AssertEqual 0, plan2.CountAll(modImportFLM.AKT_AENDERN), "keine Aenderungen"
    AssertEqual plan.MessageCount("FEHLER"), plan2.MessageCount("FEHLER"), "gleiche Fehler"
End Sub

Private Function HasError(ByVal plan As clsImportPlan, ByVal zeile As String, ByVal feld As String) As Boolean
    Dim m As Variant
    For Each m In plan.Meldungen
        If m(3) = "FEHLER" And CStr(m(0)) = zeile And CStr(m(1)) = feld Then
            HasError = True
            Exit Function
        End If
    Next m
End Function

' Format wie tools/reference_import_flm.py fmt(): Datum ISO, Zahl mit Punkt und max. 4 Nachkommastellen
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
            GoldenText = s
        Case Else
            GoldenText = CStr(v)
    End Select
End Function
