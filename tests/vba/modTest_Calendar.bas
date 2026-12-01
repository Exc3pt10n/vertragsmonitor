Attribute VB_Name = "modTest_Calendar"
'==============================================================================
' Tests fuer modCalendar gegen die Golden Files aus tools/reference_calendar.py
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestEaster
    TestHolidaysGolden
    TestWorkdaysGolden
    TestBasics
    TestPeriods
    TestEnsureHolidays
    modCalendar.Reset
End Sub

Private Sub TestEaster()
    CaseName "Ostersonntag"
    AssertEqual DateSerial(2024, 3, 31), modCalendar.EasterSunday(2024), "2024"
    AssertEqual DateSerial(2025, 4, 20), modCalendar.EasterSunday(2025), "2025"
    AssertEqual DateSerial(2026, 4, 5), modCalendar.EasterSunday(2026), "2026"
    AssertEqual DateSerial(2027, 3, 28), modCalendar.EasterSunday(2027), "2027"
    AssertEqual DateSerial(2030, 4, 21), modCalendar.EasterSunday(2030), "2030"
    CaseName "Buss- und Bettag"
    AssertEqual DateSerial(2026, 11, 18), modCalendar.BussUndBettag(2026), "2026"
End Sub

' Jede Zeile der Golden-Datei muss genau einem generierten Feiertag entsprechen und umgekehrt.
Private Sub TestHolidaysGolden()
    Dim g As Variant, i As Long, expected As Object, actual As Object, k As Variant
    Dim land As String, y As Long, h As Collection, e As Variant, d As Date, keyStr As String

    CaseName "Feiertage Golden"
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\kalender_feiertage.csv", ";", "utf-8")
    Set expected = CreateObject("Scripting.Dictionary")
    Set actual = CreateObject("Scripting.Dictionary")
    For i = 2 To UBound(g, 1)
        modParse.TryParseDate g(i, 2), "", d
        keyStr = g(i, 1) & "|" & Format$(d, "yyyy-mm-dd") & "|" & g(i, 3) & "|" & Format$(Val(g(i, 4)), "0.0##")
        expected(keyStr) = True
        land = g(i, 1)
        y = Year(d)
        If Not actual.Exists("#" & land & y) Then
            actual("#" & land & y) = True
            Set h = modCalendar.Holidays(y, land, 0.5, 0.5)
            For Each e In h
                actual(land & "|" & Format$(e(0), "yyyy-mm-dd") & "|" & e(1) & "|" & Format$(e(2), "0.0##")) = True
            Next e
        End If
    Next i
    For Each k In expected.Keys
        AssertTrue actual.Exists(k), "Feiertag fehlt: " & k
    Next k
    For Each k In actual.Keys
        If Left$(k, 1) <> "#" Then AssertTrue expected.Exists(k), "Feiertag zu viel: " & k
    Next k
    Note expected.Count & " Feiertage gegen Referenz geprueft"
End Sub

Private Sub TestWorkdaysGolden()
    Dim g As Variant, i As Long, land As String, von As Date, bis As Date, n As Long

    CaseName "Arbeitstage Golden"
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\kalender_arbeitstage.csv", ";", "utf-8")
    For i = 2 To UBound(g, 1)
        If g(i, 1) <> land Then
            land = g(i, 1)
            modCalendar.InitGenerated land, 0.5, 0.5
        End If
        modParse.TryParseDate g(i, 2), "", von
        modParse.TryParseDate g(i, 3), "", bis
        AssertEqual Val(g(i, 4)), modCalendar.Arbeitstage(von, bis), _
                    "Arbeitstage " & land & " " & g(i, 2) & " bis " & g(i, 3)
        n = n + 1
    Next i
    Note n & " Zeitraeume gegen Referenz geprueft"
End Sub

Private Sub TestBasics()
    modCalendar.InitGenerated "NW", 0.5, 0.5
    CaseName "Tagesfaktoren"
    AssertEqual 0.5, modCalendar.WorkFactor(DateSerial(2026, 12, 24)), "Heiligabend 2026 (Do)"
    AssertEqual 0, modCalendar.WorkFactor(DateSerial(2026, 12, 25)), "1. Weihnachtstag"
    AssertEqual 0, modCalendar.WorkFactor(DateSerial(2026, 12, 5)), "Samstag"
    AssertEqual 1, modCalendar.WorkFactor(DateSerial(2026, 12, 7)), "normaler Montag"
    AssertEqual 0, modCalendar.WorkFactor(DateSerial(2026, 6, 4)), "Fronleichnam NW"
    CaseName "Zeitraeume"
    AssertEqual 0, modCalendar.Arbeitstage(DateSerial(2026, 12, 10), DateSerial(2026, 12, 1)), "bis vor von"
    AssertEqual 1, modCalendar.Arbeitstage(DateSerial(2026, 12, 7), DateSerial(2026, 12, 7)), "ein Tag"
    AssertEqual 21, modCalendar.Arbeitstage(DateSerial(2026, 12, 1), DateSerial(2026, 12, 31)), "Dezember 2026"
    AssertEqual 1, modCalendar.Arbeitstage(DateSerial(2026, 12, 7) + 0.75, DateSerial(2026, 12, 7) + 0.1), _
                "Uhrzeiten werden ignoriert"
    modCalendar.InitGenerated "BY", 0.5, 0.5
    AssertEqual 0, modCalendar.WorkFactor(DateSerial(2026, 1, 6)), "Heilige Drei Koenige BY"
    modCalendar.InitGenerated "NW", 0, 0
    AssertEqual 1, modCalendar.WorkFactor(DateSerial(2026, 12, 24)), "Heiligabend mit Faktor 0"
End Sub

' Feiertage in eine Tabelle schreiben: zweiter Lauf darf nichts ergaenzen, Dubletten werden entfernt.
' Die Tabelle ist wie tbl_Feiertag formatiert (Datum dd.mm.yyyy, Bundesland als Text).
Private Sub TestEnsureHolidays()
    Dim tbl As ListObject, tb As clsTable, n As Long, dup As Long, r As Long
    CaseName "EnsureHolidays"
    Set tbl = CreateTempTable(Array("DATUM", "BUNDESLAND", "BEZEICHNUNG", "FAKTOR"), Array("BUNDESLAND", "BEZEICHNUNG"))
    tbl.Parent.Columns(1).NumberFormat = "dd.mm.yyyy"
    n = modCalendar.EnsureHolidays(2026, 2026, TEST_TABLE, dup)
    AssertEqual 13, n, "erster Lauf: 13 Feiertage NW 2026 (inkl. halbe Tage)"
    n = modCalendar.EnsureHolidays(2026, 2026, TEST_TABLE, dup)
    AssertEqual 0, n, "zweiter Lauf ergaenzt nichts"
    AssertEqual 0, dup, "keine Dubletten"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    Note "Datum gelesen als " & TypeName(tb.Value(1, "DATUM"))
    r = tb.AddRow
    tb.SetValue r, "DATUM", DateSerial(2026, 1, 1)
    tb.SetValue r, "BUNDESLAND", "ALLE"
    tb.SetValue r, "BEZEICHNUNG", "Dublette"
    tb.SetValue r, "FAKTOR", 1
    tb.Flush
    n = modCalendar.EnsureHolidays(2026, 2026, TEST_TABLE, dup)
    AssertEqual 0, n, "dritter Lauf ergaenzt nichts"
    AssertEqual 1, dup, "Dublette entfernt"
    tb.Load
    AssertEqual 13, tb.RowCount, "13 Zeilen"

    ' Diagnose: alter Abgleich ueber den clsTable-Index (Datum zuerst im Schluessel)
    CaseName "Index mit Datum als erstem Schluesselteil"
    Dim h As Collection, e As Variant, hits As Long, firstMiss As String
    tb.Load
    tb.BuildIndex "DATUM", "BUNDESLAND"
    AssertTrue tb.FindRow(DateSerial(2026, 1, 1), "ALLE") > 0, "FindRow(DateSerial, ""ALLE"")"
    Set h = modCalendar.Holidays(2026, "NW", 0.5, 0.5)
    For Each e In h
        If tb.FindRow(e(0), IIf(e(3), "ALLE", "NW")) > 0 Then
            hits = hits + 1
        ElseIf Len(firstMiss) = 0 Then
            firstMiss = TypeName(e(0)) & " " & CStr(e(0)) & " / Tabelle: " & TypeName(tb.Value(1, "DATUM")) & " " & _
                        CStr(tb.Value(1, "DATUM")) & " / " & tb.Value(1, "BUNDESLAND")
        End If
    Next e
    AssertEqual 13, hits, "alle Feiertage ueber den Index gefunden"
    If Len(firstMiss) > 0 Then Note "erster Fehltreffer: " & firstMiss
    DropTempTable
End Sub

Private Sub TestPeriods()
    CaseName "Perioden"
    AssertEqual 202612, modCalendar.Periode(DateSerial(2026, 12, 31)), "Periode"
    AssertEqual 202701, modCalendar.PeriodeAdd(202612, 1), "PeriodeAdd +1"
    AssertEqual 202512, modCalendar.PeriodeAdd(202601, -1), "PeriodeAdd -1"
    AssertEqual 202612, modCalendar.PeriodeAdd(202512, 12), "PeriodeAdd +12"
    AssertEqual DateSerial(2026, 2, 1), modCalendar.PeriodeStart(202602), "PeriodeStart"
    AssertEqual DateSerial(2026, 2, 28), modCalendar.PeriodeEnde(202602), "PeriodeEnde"
    AssertEqual DateSerial(2028, 2, 29), modCalendar.PeriodeEnde(202802), "PeriodeEnde Schaltjahr"
    AssertEqual DateSerial(2026, 4, 30), modCalendar.MonatsEnde(DateSerial(2026, 4, 12)), "MonatsEnde"
End Sub
