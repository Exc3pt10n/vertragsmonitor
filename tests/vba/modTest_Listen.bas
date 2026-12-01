Attribute VB_Name = "modTest_Listen"
'==============================================================================
' Tests fuer Phase 7b: Auswahl/Reihenfolge der Listen (modListen) und Konfiguration (modKonfiguration)
' Erwartungswerte: tests/golden/listen.csv aus tools/reference_listen.py; Eingaben wie modTest_Ampel.
' Es werden keine Tabellen veraendert.
'==============================================================================
Option Explicit

Private Const D_STAND As Date = #9/30/2026#

Public Sub RunTests()
    modCalendar.InitGenerated "NW", 0.5, 0.5
    TestSortOrder
    TestAuslaufInfo
    TestGolden
    TestAmpelText
    TestParameter
    TestGewichte
    TestSchwelle
End Sub

Private Sub TestSortOrder()
    Dim prim(1 To 5) As Double, sec(1 To 5) As String, o() As Long
    CaseName "Listen Sortierung"
    prim(1) = 2: sec(1) = "B"
    prim(2) = 1: sec(2) = "Z"
    prim(3) = 2: sec(3) = "A"
    prim(4) = -5: sec(4) = "X"
    prim(5) = 1: sec(5) = "Z"
    o = modListen.SortOrder(prim, sec)
    AssertEqual 4, o(1), "kleinster Wert zuerst"
    AssertEqual 2, o(2), "Gleichstand: stabil (2 vor 5)"
    AssertEqual 5, o(3), "Gleichstand: stabil"
    AssertEqual 3, o(4), "Zweitschluessel A vor B"
    AssertEqual 1, o(5), "letzter"
End Sub

' Kennzahlzeile fuer AuslaufInfo
Private Function Kz(ByVal status As String, ByVal ende As Date, ByVal entsch As Variant, ByVal fcPt As Variant, _
                    ByVal budgetPt As Variant, ByVal trend As String) As Object
    Dim k As Object
    Set k = modMaint.NewRecord()
    k(COL_STATUS) = status
    k(COL_START) = DateSerial(2026, 1, 1)
    k(COL_ENDE) = ende
    k(COL_ENTSCHEIDUNG_BIS) = entsch
    k(COL_FC_PT_ENDE) = fcPt
    k(COL_BUDGET_PT) = budgetPt
    k(COL_FC_EUR_ENDE) = Empty
    k(COL_BUDGET_EUR) = Empty
    k(COL_TREND) = trend
    Set Kz = k
End Function

Private Sub TestAuslaufInfo()
    Dim a As Variant
    CaseName "Listen AuslaufInfo"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 30, D_STAND - 1, 50#, 100#, "STABIL"), "", D_STAND, 0.9)
    AssertEqual "30", a(modListen.AI_KLASSE_ENDE), "Ende in 30 Tagen"
    AssertEqual "UEBERFAELLIG", a(modListen.AI_KLASSE_ENTSCHEIDUNG), "Entscheidung ueberfaellig"
    AssertEqual -1, a(modListen.AI_TAGE_ENTSCHEIDUNG), "Tage bis Entscheidung"
    AssertEqual False, a(modListen.AI_VERLAENGERUNG), "FC 50 % - keine Verlaengerung"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 31, D_STAND + 60, 90#, 100#, "STABIL"), "", D_STAND, 0.9)
    AssertEqual "60", a(modListen.AI_KLASSE_ENDE), "31 Tage -> bis 60"
    AssertEqual "60", a(modListen.AI_KLASSE_ENTSCHEIDUNG), "60 Tage -> bis 60"
    AssertEqual True, a(modListen.AI_VERLAENGERUNG), "FC 90 % -> Verlaengerung vermutlich"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 200, D_STAND + 100, 10#, 100#, "STEIGEND"), "", D_STAND, 0.9)
    AssertTrue IsEmpty(a), "Ende und Entscheidung > 90 Tage -> nicht in der Liste"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 200, D_STAND + 80, 10#, 100#, "STEIGEND"), "", D_STAND, 0.9)
    AssertEqual True, a(modListen.AI_VERLAENGERUNG), "Trend steigend"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 200, D_STAND + 80, 10#, 100#, "STABIL"), "JA", D_STAND, 0.9)
    AssertEqual True, a(modListen.AI_VERLAENGERUNG), "Verlaengerungsbedarf JA"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND + 200, D_STAND + 80, 95#, 100#, "STABIL"), "NEIN", D_STAND, 0.9)
    AssertTrue IsEmpty(a), "Bedarf NEIN: keine Entscheidung"
    a = modListen.AuslaufInfo(Kz("BEENDET", D_STAND + 10, D_STAND - 5, 95#, 100#, "STABIL"), "", D_STAND, 0.9)
    AssertTrue IsEmpty(a), "Status BEENDET nicht in der Liste"
    a = modListen.AuslaufInfo(Kz("AKTIV", D_STAND, D_STAND - 50, 95#, 100#, "STABIL"), "", D_STAND, 0.9)
    AssertEqual "30", a(modListen.AI_KLASSE_ENDE), "endet am Datenstand"
    AssertEqual "", a(modListen.AI_KLASSE_ENTSCHEIDUNG), "Ende = D: keine Entscheidung mehr"
End Sub

Private Sub TestGolden()
    Dim g As Variant, inp As Object, res As Object, lst As Collection, x As Variant, k As Object, i As Long
    Dim rang As Object, aus As Object, art As String, key As String, feld As String, wert As String, info As Variant
    Dim n As Long, actual As Variant, row As Variant
    CaseName "Listen Golden"
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\listen.csv", ";", "utf-8")
    Set inp = modTest_Calc.CalcInputs(CreateObject("Scripting.Dictionary"))
    Set res = modCalc.CalcAll(inp, D_STAND)
    modAmpel.Apply inp, res, D_STAND, modTest_Ampel.Schwellen(), True

    Set rang = CreateObject("Scripting.Dictionary")
    Set lst = modListen.RisikoListe(res("VERTRAG").Items)
    For Each x In lst
        i = i + 1
        Set k = x
        rang(CStr(k.Item(COL_VERTRAG_ID))) = i
    Next x
    Set aus = CreateObject("Scripting.Dictionary")
    i = 0
    For Each row In modListen.AuslaufListe(res("VERTRAG").Items, inp("ALLV"), D_STAND, 0.9)
        i = i + 1
        info = row(1)
        Set k = row(0)
        aus(CStr(k.Item(COL_VERTRAG_ID))) = Array(i, info)
    Next row

    For i = 2 To UBound(g, 1)
        art = CStr(g(i, 1))
        key = CStr(g(i, 2))
        feld = CStr(g(i, 3))
        wert = CStr(g(i, 4))
        Select Case art
            Case "COUNT"
                If key = "RISIKEN" Then AssertEqual CLng(wert), rang.Count, "Anzahl Risiken"
                If key = "AUSLAUF" Then AssertEqual CLng(wert), aus.Count, "Anzahl Auslauf"
            Case "RISIKEN"
                If rang.Exists(key) Then
                    AssertEqual CLng(wert), CLng(rang(key)), "Rang " & key
                Else
                    AssertTrue False, "Risiko fehlt: " & key
                End If
            Case "AUSLAUF"
                If Not aus.Exists(key) Then
                    AssertTrue False, "Auslauf fehlt: " & key
                Else
                    info = aus(key)(1)
                    Select Case feld
                        Case "RANG": actual = aus(key)(0)
                        Case "KLASSE_ENDE": actual = info(modListen.AI_KLASSE_ENDE)
                        Case "KLASSE_ENTSCHEIDUNG": actual = info(modListen.AI_KLASSE_ENTSCHEIDUNG)
                        Case "TAGE_ENDE": actual = info(modListen.AI_TAGE_ENDE)
                        Case "TAGE_ENTSCHEIDUNG": actual = info(modListen.AI_TAGE_ENTSCHEIDUNG)
                        Case "VERLAENGERUNG": actual = info(modListen.AI_VERLAENGERUNG)
                    End Select
                    modTest_Calc.CompareValue wert, actual, "Auslauf " & key & " " & feld
                End If
        End Select
        n = n + 1
    Next i
    Note "Listen: " & n & " Referenzwerte geprueft"
End Sub

Private Sub TestAmpelText()
    CaseName "Listen Ampeltext"
    AssertTrue InStr(modListen.AmpelText("ROT"), modText.T("LST_AMPEL_ROT")) > 0, "Rot mit Text"
    AssertTrue AscW(Left$(modListen.AmpelText("ROT"), 1)) = &H25CF, "Rot mit Symbol"
    AssertTrue modListen.AmpelText("ROT") <> modListen.AmpelText("GRUEN"), "Rot und Gruen unterscheidbar"
    AssertEqual "", modListen.AmpelText(Empty), "leer"
    AssertEqual modText.T("LST_AMPEL_NA"), modListen.AmpelText("NA"), "nicht bewertet"
End Sub

' Dezimalzahl als Benutzereingabe (Trennzeichen des PCs)
Private Function Dez(ByVal x As Double) As String
    Dez = modUI.FormatUserNumber(x, 2)
End Function

Private Sub TestParameter()
    Dim w As Variant, e As String
    CaseName "Konfiguration Parameter"
    e = modKonfiguration.ParseParameter("FC_GEWICHT_3M", "NUM", Dez(0.4), w)
    AssertEqual "", e, "Gewicht 0,4 gueltig"
    AssertEqual 0.4, w, "Gewicht als Zahl", 0.000001
    e = modKonfiguration.ParseParameter("FC_GEWICHT_3M", "NUM", Dez(1.5), w)
    AssertTrue Len(e) > 0, "Gewicht > 1 abgelehnt"
    e = modKonfiguration.ParseParameter("FC_GEWICHT_3M", "NUM", "abc", w)
    AssertTrue Len(e) > 0, "keine Zahl abgelehnt"
    e = modKonfiguration.ParseParameter("FC_MIN_MONATE_IST", "NUM", Dez(2.5), w)
    AssertTrue Len(e) > 0, "Mindestmonate nur ganzzahlig"
    e = modKonfiguration.ParseParameter("STD_JE_PT_DEFAULT", "NUM", "0", w)
    AssertTrue Len(e) > 0, "Std/PT 0 abgelehnt"
    e = modKonfiguration.ParseParameter("BESCHAFF_VORLAUF_TAGE", "NUM", "-3", w)
    AssertTrue Len(e) > 0, "negativer Vorlauf abgelehnt"
    e = modKonfiguration.ParseParameter("INTERN_PERSONENBEZUG", "BOOL", "nein", w)
    AssertEqual "", e, "BOOL nein"
    AssertEqual False, w, "BOOL nein -> Falsch"
    e = modKonfiguration.ParseParameter("INTERN_PERSONENBEZUG", "BOOL", "vielleicht", w)
    AssertTrue Len(e) > 0, "BOOL unbekannt abgelehnt"
    e = modKonfiguration.ParseParameter("DATENSTAND_MANUELL", "TEXT", "", w)
    AssertEqual "", e, "Datenstand leer erlaubt"
    AssertTrue IsEmpty(w), "Datenstand leer -> Empty"
    e = modKonfiguration.ParseParameter("DATENSTAND_MANUELL", "TEXT", modUI.FormatUserDate(DateSerial(2026, 10, 31)), w)
    AssertEqual "", e, "Datenstand als Datum"
    AssertEqual DateSerial(2026, 10, 31), w, "Datenstand Wert"
    e = modKonfiguration.ParseParameter("DATENSTAND_MANUELL", "TEXT", "morgen", w)
    AssertTrue Len(e) > 0, "Datenstand kein Datum"
    e = modKonfiguration.ParseParameter("BUNDESLAND", "TEXT", "by", w)
    AssertEqual "BY", w, "Bundesland gross"
    e = modKonfiguration.ParseParameter("BUNDESLAND", "TEXT", "XX", w)
    AssertTrue Len(e) > 0, "Bundesland unbekannt"
    e = modKonfiguration.ParseParameter("CSV_TRENNZEICHEN", "TEXT", ";;", w)
    AssertTrue Len(e) > 0, "Trennzeichen genau ein Zeichen"
    e = modKonfiguration.ParseParameter("SCHEMA_VERSION", "NUM", "9", w)
    AssertTrue Len(e) > 0, "SCHEMA_VERSION nicht aenderbar"
    AssertEqual Dez(0.25), modKonfiguration.DisplayValue(0.25, "NUM"), "Anzeige Zahl"
    AssertEqual "8", modKonfiguration.DisplayValue(8, "NUM"), "Anzeige ganze Zahl"
    AssertEqual modText.T("LST_JA"), modKonfiguration.DisplayValue("TRUE", "BOOL"), "Anzeige BOOL als Text"
End Sub

Private Sub TestGewichte()
    Dim w As Object
    CaseName "Konfiguration Forecastgewichte"
    Set w = CreateObject("Scripting.Dictionary")
    w("FC_GEWICHT_3M") = 0.5
    w("FC_GEWICHT_6M") = 0.3
    w("FC_GEWICHT_GES") = 0.2
    AssertEqual 0, modKonfiguration.ValidateParameter(w).Count, "Summe 1"
    w("FC_GEWICHT_3M") = 0.4
    AssertEqual 1, modKonfiguration.ValidateParameter(w).Count, "Summe 0,9 abgelehnt"
    w("FC_GEWICHT_6M") = 0.4
    AssertEqual 0, modKonfiguration.ValidateParameter(w).Count, "gemeinsam geaendert: Summe 1"
End Sub

Private Sub TestSchwelle()
    Dim w As Variant, e As String
    CaseName "Konfiguration Schwellwerte"
    e = modKonfiguration.ParseSchwelle(True, Dez(0.8), Dez(1), ">=", w)
    AssertEqual "", e, ">= Gelb < Rot gueltig"
    AssertEqual True, w(0), "aktiv"
    AssertEqual 0.8, w(1), "Gelb", 0.000001
    e = modKonfiguration.ParseSchwelle(True, Dez(1.2), Dez(1), ">=", w)
    AssertTrue Len(e) > 0, ">= Gelb > Rot abgelehnt"
    e = modKonfiguration.ParseSchwelle(True, "90", "0", "<=", w)
    AssertEqual "", e, "<= Gelb > Rot gueltig"
    e = modKonfiguration.ParseSchwelle(True, "0", "90", "<=", w)
    AssertTrue Len(e) > 0, "<= Gelb < Rot abgelehnt"
    e = modKonfiguration.ParseSchwelle(True, "", "0", "<", w)
    AssertEqual "", e, "nur Rot gueltig"
    AssertTrue IsEmpty(w(1)), "Gelb leer"
    e = modKonfiguration.ParseSchwelle(True, "", "", ">", w)
    AssertTrue Len(e) > 0, "aktiv ohne Schwelle abgelehnt"
    e = modKonfiguration.ParseSchwelle(False, "", "", ">", w)
    AssertEqual "", e, "inaktiv ohne Schwelle erlaubt"
    e = modKonfiguration.ParseSchwelle(True, "x", "1", ">", w)
    AssertTrue Len(e) > 0, "Gelb keine Zahl"
    AssertEqual "FORECAST|", modKonfiguration.SchwelleKey("forecast", ""), "Schluessel"
End Sub
