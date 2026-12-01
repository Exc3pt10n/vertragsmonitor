Attribute VB_Name = "modTest_Ampel"
'==============================================================================
' Tests fuer modAmpel (Phase 7a)
' Erwartungswerte: tests/golden/ampel.csv aus tools/reference_ampel.py; Eingaben wie modTest_Calc,
' Schwellen aus schema/seeds/schwellwerte.csv. Es werden keine Tabellen veraendert.
'==============================================================================
Option Explicit

Private mGolden As Variant

Public Sub RunTests()
    modCalendar.InitGenerated "NW", 0.5, 0.5
    mGolden = modFile.ReadCsvFile(RepoPath() & "\tests\golden\ampel.csv", ";", "utf-8")
    TestBewerte
    TestVariant "STANDARD", True
    TestVariant "INTERN_AUS", False
End Sub

' Schwellen aus der Vorbelegung (Kommentarzeilen mit # werden uebersprungen)
Private Function Schwellen() As Object
    Dim a As Variant, r As Long, c As Long, hdr As Long, rec As Object, recs As Collection, col As String, v As Variant
    a = modFile.ReadCsvFile(RepoPath() & "\schema\seeds\schwellwerte.csv", ";", "utf-8")
    Set recs = New Collection
    For r = 1 To UBound(a, 1)
        If Left$(CStr(a(r, 1)), 1) <> "#" Then
            If hdr = 0 Then
                hdr = r
            Else
                Set rec = modMaint.NewRecord()
                For c = 1 To UBound(a, 2)
                    col = CStr(a(hdr, c))
                    v = CStr(a(r, c))
                    Select Case col
                        Case COL_GELB_AB, COL_ROT_AB
                            If Len(v) > 0 Then v = Val(v) Else v = Empty
                        Case COL_AKTIV
                            v = (UCase$(v) = "TRUE")
                    End Select
                    rec(col) = v
                Next c
                recs.Add rec
            End If
        End If
    Next r
    Set Schwellen = modAmpel.BuildSchwellen(recs)
End Function

Private Sub TestBewerte()
    CaseName "Ampel Bewertung"
    AssertEqual "ROT", modAmpel.Bewerte(1.2, Array(True, 0.8, 1#, ">=")), ">= rot"
    AssertEqual "GELB", modAmpel.Bewerte(0.9, Array(True, 0.8, 1#, ">=")), ">= gelb"
    AssertEqual "GRUEN", modAmpel.Bewerte(0.5, Array(True, 0.8, 1#, ">=")), ">= gruen"
    AssertEqual "ROT", modAmpel.Bewerte(0, Array(True, 90#, 0#, "<=")), "<= rot auf der Schwelle"
    AssertEqual "ROT", modAmpel.Bewerte(-1, Array(True, Empty, 0#, "<")), "< nur rot"
    AssertEqual "NA", modAmpel.Bewerte(Empty, Array(True, 0.8, 1#, ">=")), "ohne Messwert"
    AssertEqual "NA", modAmpel.Bewerte(2, Array(False, 0.8, 1#, ">=")), "inaktiv"
    AssertEqual "GELB", modAmpel.Bewerte(0.6, Array(True, 0.7, Empty, "<")), "Unterausschoepfung gelb"
    AssertEqual "GRUEN", modAmpel.Bewerte(0.8, Array(True, 0.7, Empty, "<")), "Unterausschoepfung gruen"
End Sub

Private Sub TestVariant(ByVal variante As String, ByVal internPersonenbezug As Boolean)
    Dim inp As Object, res As Object, det As Object, i As Long, n As Long, art As String, schluessel As String
    Dim feld As String, wert As String, bereich As Object, rec As Object, actual As Variant
    CaseName "Ampel Golden " & variante
    Set inp = modTest_Calc.CalcInputs(CreateObject("Scripting.Dictionary"))
    Set res = modCalc.CalcAll(inp, DateSerial(2026, 9, 30))
    Set det = modAmpel.Apply(inp, res, DateSerial(2026, 9, 30), Schwellen(), internPersonenbezug)
    For i = 2 To UBound(mGolden, 1)
        If CStr(mGolden(i, 2)) = variante Then
            art = CStr(mGolden(i, 1))
            schluessel = CStr(mGolden(i, 3))
            feld = CStr(mGolden(i, 4))
            wert = CStr(mGolden(i, 5))
            Select Case art
                Case "COUNT"
                    If schluessel = "DETAIL" Then
                        AssertEqual CLng(wert), det.Count, "Anzahl Detailzeilen"
                    Else
                        AssertEqual CLng(wert), res(schluessel).Count, "Anzahl " & schluessel
                    End If
                Case Else
                    If art = "DETAIL" Then Set bereich = det Else Set bereich = res(art)
                    If Not bereich.Exists(schluessel) Then
                        AssertTrue False, art & " fehlt: " & schluessel
                    ElseIf art = "DETAIL" Then
                        ' Detailzeilen sind Arrays (Feldreihenfolge DetailFelder)
                        actual = modCalc.FieldValue(bereich(schluessel), modAmpel.DetailFelder(), feld)
                        modTest_Calc.CompareValue wert, actual, art & " " & schluessel & " " & feld
                    Else
                        Set rec = bereich(schluessel)
                        If feld = "GRUENDE" Then feld = "_GRUENDE"
                        If rec.Exists(feld) Then actual = rec.Item(feld) Else actual = Empty
                        If art = "VERTRAG" Or art = "MA" Or art = "PROJEKT" Then
                            If feld = COL_AMPEL And CStr(actual) = "" And wert = "" Then actual = Empty
                        End If
                        modTest_Calc.CompareValue wert, actual, art & " " & schluessel & " " & feld
                    End If
            End Select
            n = n + 1
        End If
    Next i
    Note variante & ": " & n & " Referenzwerte geprueft"
End Sub
