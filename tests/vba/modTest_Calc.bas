Attribute VB_Name = "modTest_Calc"
'==============================================================================
' Tests fuer modCalc (Phase 6a, Kennzahlen auf Ist-Basis)
' Erwartungswerte: tests/golden/calc_kennzahlen.csv aus tools/reference_calc.py,
' Eingaben: tests/data/calc_<tabelle>.csv aus tools/testdata_calc.py (Datenstand 30.09.2026).
' Zahlen werden mit Toleranz 1e-6 verglichen. Es werden keine Tabellen veraendert.
'==============================================================================
Option Explicit

Private mGolden As Variant

Public Sub RunTests()
    modCalendar.InitGenerated "NW", 0.5, 0.5
    mGolden = modFile.ReadCsvFile(RepoPath() & "\tests\golden\calc_kennzahlen.csv", ";", "utf-8")
    TestDatenstand
    TestVariant "STANDARD", False
    TestVariant "SAISON", True
    TestOverrideValidate
End Sub

Private Function DataPath(ByVal fileName As String) As String
    DataPath = RepoPath() & "\tests\data\" & fileName
End Function

' Faelle wie DATENSTAND_FAELLE in tools/testdata_calc.py (manuell, Ende CATS-Zeitraum, heute)
Private Sub TestDatenstand()
    Dim erw As Object, i As Long, d As Date
    CaseName "Datenstand"
    Set erw = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(mGolden, 1)
        If CStr(mGolden(i, 1)) = "DATENSTAND" Then erw(CStr(mGolden(i, 3))) = CStr(mGolden(i, 5))
    Next i
    d = modCalc.Datenstand(Empty, DateSerial(2026, 9, 30), DateSerial(2026, 12, 1))
    AssertEqual erw("1"), Format$(d, "yyyy-mm-dd"), "Import bis Monatsende"
    d = modCalc.Datenstand(Empty, DateSerial(2026, 11, 30), DateSerial(2026, 11, 15))
    AssertEqual erw("2"), Format$(d, "yyyy-mm-dd"), "hoechstens Ende des Vormonats"
    d = modCalc.Datenstand(Empty, DateSerial(2026, 9, 15), DateSerial(2026, 12, 1))
    AssertEqual erw("3"), Format$(d, "yyyy-mm-dd"), "Zeitraum endet in der Monatsmitte"
    d = modCalc.Datenstand(Empty, Empty, DateSerial(2026, 12, 1))
    AssertEqual erw("4"), Format$(d, "yyyy-mm-dd"), "ohne CATS-Import"
    d = modCalc.Datenstand(DateSerial(2026, 6, 10), DateSerial(2026, 9, 30), DateSerial(2026, 12, 1))
    AssertEqual erw("5"), Format$(d, "yyyy-mm-dd"), "manuell"
End Sub

' Testdaten tests/data/calc_<tabelle>.csv als Datensaetze (auch fuer modTest_Ampel)
Public Function Records(ByVal tabelle As String) As Collection
    Dim a As Variant, r As Long, c As Long, rec As Object, res As Collection, col As String, v As Variant
    Set res = New Collection
    a = modFile.ReadCsvFile(DataPath("calc_" & tabelle & ".csv"), ";", "utf-8")
    For r = 2 To UBound(a, 1)
        Set rec = modMaint.NewRecord()
        For c = 1 To UBound(a, 2)
            col = CStr(a(1, c))
            v = CStr(a(r, c))
            Select Case col
                Case COL_START, COL_ENDE, COL_GUELTIG_AB, COL_GUELTIG_BIS, COL_AUSTRITT, COL_DATENSTAND, COL_DATUM, COL_EINTRITT
                    If Len(v) = 10 Then
                        v = DateSerial(CLng(Left$(v, 4)), CLng(Mid$(v, 6, 2)), CLng(Right$(v, 2)))
                    Else
                        v = Empty
                    End If
                Case COL_BUDGET_PT, COL_BUDGET_EUR, COL_KUEND_FRIST_TAGE, COL_BESCHAFF_VORLAUF_TAGE, COL_AUSLASTUNG_PCT, _
                     COL_PERIODE, COL_PT, COL_EUR, COL_TAGESSATZ, COL_FC_EUR_ENDE, COL_STUNDEN, COL_MAX_PT, COL_MAX_EUR, _
                     COL_JAHR, COL_ZIEL_PT
                    If Len(v) > 0 Then v = Val(v) Else v = Empty
                Case COL_WERT
                    ' Override-Wert: Datum (ENDE_EINSATZ) oder Zahl
                    If Len(v) = 10 And Mid$(v, 5, 1) = "-" Then
                        v = DateSerial(CLng(Left$(v, 4)), CLng(Mid$(v, 6, 2)), CLng(Right$(v, 2)))
                    ElseIf Len(v) > 0 Then
                        v = Val(v)
                    Else
                        v = Empty
                    End If
                Case COL_AKTIV, COL_CATS_RELEVANT
                    v = (UCase$(v) = "TRUE")
            End Select
            rec(col) = v
        Next c
        res.Add rec
    Next r
    Set Records = res
End Function

Private Sub TestVariant(ByVal variante As String, ByVal saisonAktiv As Boolean)
    Dim saison As Object, inp As Object, res As Object, i As Long, n As Long
    Dim art As String, schluessel As String, feld As String, wert As String, bereich As Object, rec As Object

    CaseName "Kennzahlen Golden " & variante
    Set saison = CreateObject("Scripting.Dictionary")
    If saisonAktiv Then
        saison(7&) = 0.85
        saison(8&) = 0.7
        saison(12&) = 0.6
    End If
    Set inp = CalcInputs(saison)
    Set res = modCalc.CalcAll(inp, DateSerial(2026, 9, 30))
    modAmpel.ApplyMaJahr res, modTest_Ampel.Schwellen()

    For i = 2 To UBound(mGolden, 1)
        If CStr(mGolden(i, 2)) = variante Then
            art = CStr(mGolden(i, 1))
            schluessel = CStr(mGolden(i, 3))
            feld = CStr(mGolden(i, 4))
            wert = CStr(mGolden(i, 5))
            If art = "COUNT" Then
                AssertEqual CLng(wert), res(schluessel).Count, "Anzahl " & schluessel
            Else
                Set bereich = res(art)
                If Not bereich.Exists(schluessel) Then
                    AssertTrue False, art & " fehlt: " & schluessel
                ElseIf art = "IST" Or art = "FC" Then
                    ' Monatszeilen sind Arrays (Feldreihenfolge MonatFelder)
                    CompareValue wert, modCalc.FieldValue(bereich(schluessel), modCalc.MonatFelder(), feld), _
                                 art & " " & schluessel & " " & feld
                ElseIf art = "MA_MONAT" Then
                    CompareValue wert, modCalc.FieldValue(bereich(schluessel), modCalc.MaMonatFelder(), feld), _
                                 art & " " & schluessel & " " & feld
                ElseIf art = "MA_JAHR_MONAT" Then
                    CompareValue wert, modCalc.FieldValue(bereich(schluessel), modCalc.MaJahrMonatFelder(), feld), _
                                 art & " " & schluessel & " " & feld
                ElseIf art = "MA_JAHR" Then
                    CompareValue wert, modCalc.FieldValue(bereich(schluessel), modCalc.MaJahrFelder(), feld), _
                                 art & " " & schluessel & " " & feld
                ElseIf art = "JAHR" Then
                    CompareValue wert, modCalc.FieldValue(bereich(schluessel), modCalc.JahrFelder(), feld), _
                                 art & " " & schluessel & " " & feld
                Else
                    Set rec = bereich(schluessel)
                    If rec.Exists(feld) Then
                        CompareValue wert, rec.Item(feld), art & " " & schluessel & " " & feld
                    Else
                        CompareValue wert, Empty, art & " " & schluessel & " " & feld
                    End If
                End If
            End If
            n = n + 1
        End If
    Next i
    Note variante & ": " & n & " Referenzwerte geprueft"
End Sub

' Leer, Datum (ISO), Zahl (Toleranz 1e-6) oder Text
Public Sub CompareValue(ByVal expected As String, ByVal actual As Variant, ByVal msg As String)
    If Len(expected) = 0 Then
        AssertTrue IsEmpty(actual) Or CStr(actual) = "", msg & " leer (ist: " & CStr(actual) & ")"
    ElseIf expected = "TRUE" Or expected = "FALSE" Then
        ' CStr(Boolean) ist sprachabhaengig (Wahr/Falsch) - als Wahrheitswert vergleichen
        If VarType(actual) = vbBoolean Then
            AssertEqual (expected = "TRUE"), actual, msg
        Else
            AssertTrue False, msg & ": Wahrheitswert erwartet, ist " & CStr(actual)
        End If
    ElseIf Len(expected) = 10 And Mid$(expected, 5, 1) = "-" And Mid$(expected, 8, 1) = "-" Then
        If VarType(actual) = vbDate Then
            AssertEqual expected, Format$(actual, "yyyy-mm-dd"), msg
        Else
            AssertTrue False, msg & ": Datum erwartet, ist " & CStr(actual)
        End If
    ElseIf IsPlainNumber(expected) Then
        If IsEmpty(actual) Then
            AssertTrue False, msg & ": erwartet " & expected & ", ist leer"
        ElseIf Not IsNumeric(actual) Then
            AssertTrue False, msg & ": erwartet " & expected & ", ist " & CStr(actual)
        Else
            AssertTrue Abs(CDbl(actual) - Val(expected)) <= 0.000001 * (1 + Abs(Val(expected))), _
                       msg & ": erwartet " & expected & ", ist " & CStr(actual)
        End If
    Else
        AssertEqual expected, CStr(actual), msg
    End If
End Sub

' Zahl im Format der Referenz (Ziffern, Punkt, Minus) - unabhaengig von den Landeseinstellungen
Private Function IsPlainNumber(ByVal s As String) As Boolean
    Dim i As Long, ch As String, digits As Long
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch Like "#" Then
            digits = digits + 1
        ElseIf ch = "." Or (ch = "-" And i = 1) Then
        Else
            Exit Function
        End If
    Next i
    IsPlainNumber = (digits > 0)
End Function

Private Sub TestOverrideValidate()
    Dim v As Object, ex As Collection, o As Object, heute As Date
    CaseName "Forecast-Anpassung Pruefung"
    heute = DateSerial(2026, 10, 15)
    Set v = modMaint.NewRecord()
    v.Item(COL_START) = DateSerial(2026, 1, 1)
    v.Item(COL_ENDE) = DateSerial(2026, 12, 31)
    Set ex = New Collection
    Set o = modFcOverride.NewOverride("C1", "RATE", 0.5, DateSerial(2026, 12, 31), "bestehende Anpassung")
    o.Item(COL_OVERRIDE_ID) = "FO000001"
    ex.Add o
    Set o = modFcOverride.NewOverride("C1", "END_PT", 120, DateSerial(2026, 9, 15), "abgelaufene Anpassung")
    o.Item(COL_OVERRIDE_ID) = "FO000002"
    ex.Add o
    AssertEqual 0, Check("END_PT", 150, DateSerial(2027, 1, 15), "Abstimmung mit PL", ex, v, heute), "gueltig (alte END_PT abgelaufen)"
    AssertEqual 1, Check("RATE", 0.8, DateSerial(2027, 1, 15), "Abstimmung mit PL", ex, v, heute), "zweite aktive RATE"
    AssertEqual 1, Check("END_PT", -5, DateSerial(2027, 1, 15), "Abstimmung mit PL", ex, v, heute), "negative Zahl"
    AssertEqual 1, Check("END_PT", Empty, DateSerial(2027, 1, 15), "Abstimmung mit PL", ex, v, heute), "Zahl fehlt"
    AssertEqual 0, Check("ENDE_EINSATZ", DateSerial(2026, 11, 30), DateSerial(2027, 1, 15), "Austritt angekuendigt", ex, v, heute), _
                "Einsatzende in der Laufzeit"
    AssertEqual 1, Check("ENDE_EINSATZ", DateSerial(2027, 2, 1), DateSerial(2027, 1, 15), "Austritt angekuendigt", ex, v, heute), _
                "Einsatzende nach Vertragsende"
    AssertEqual 1, Check("ENDE_EINSATZ", 5, DateSerial(2027, 1, 15), "Austritt angekuendigt", ex, v, heute), "kein Datum"
    AssertEqual 1, Check("END_PT", 150, DateSerial(2026, 10, 14), "Abstimmung mit PL", ex, v, heute), "gueltig bis vor heute"
    AssertEqual 1, Check("END_PT", 150, DateSerial(2027, 1, 15), "zu kurz", ex, v, heute), "Begruendung zu kurz"
    AssertEqual 1, Check("XYZ", 1, DateSerial(2027, 1, 15), "Abstimmung mit PL", ex, v, heute), "unbekannte Art"
    ' Wert mit falschem Zelltyp wird nach Art gelesen
    AssertEqual 0.5, modFcOverride.NormWert("RATE", CDate(0.5)), "Zahl, als Datum gelesen"
    AssertEqual DateSerial(2026, 9, 30), modFcOverride.NormWert("ENDE_EINSATZ", CDbl(DateSerial(2026, 9, 30))), "Datum, als Zahl gelesen"
    AssertTrue IsEmpty(modFcOverride.NormWert("RATE", "abc")), "Text ist kein Wert"
End Sub

Private Function Check(ByVal art As String, ByVal wert As Variant, ByVal gb As Variant, ByVal grund As String, _
                       ByVal ex As Collection, ByVal v As Object, ByVal heute As Date) As Long
    Check = modFcOverride.Validate(modFcOverride.NewOverride("C1", art, wert, gb, grund), ex, v, heute, _
                                   DateSerial(2026, 9, 30)).Count
End Function

' Eingaben der Szenarien (Variante STANDARD: leeres saison-Dictionary)
Public Function CalcInputs(ByVal saison As Object) As Object
    Dim cfg As Object
    Set cfg = CreateObject("Scripting.Dictionary")
    cfg("VORLAUF") = 42
    cfg("BURN_MIN") = 0.1
    cfg("TREND") = 0.05
    cfg("W3") = 0.5
    cfg("W6") = 0.3
    cfg("WG") = 0.2
    cfg("FC_MIN") = 3
    cfg("UNTERAUSSCH") = 0.25
    Dim inp As Object
    Set inp = modCalc.BuildInputs(Records("vertrag"), Records("zuordnung"), Records("mitarbeiter"), _
                                  Records("projekt"), Records("monat"), saison, cfg, _
                                  Records("kondition"), Records("fcoverride"), Records("snapshot"), _
                                  Records("jahresziel"))
    ' Jahresziele je Mitarbeiter: Stichtag 14.10.2026 (Testdaten testdata_calc.MA_STICHTAG)
    modCalc.SetMaJahrInputs inp, Records("ma_jahresziel"), Records("cats_einzel"), DateSerial(2026, 10, 14), True
    Set CalcInputs = inp
End Function
