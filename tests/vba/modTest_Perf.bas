Attribute VB_Name = "modTest_Perf"
'==============================================================================
' Performance-Test (Kriterium 17.3-4): 1.500 Vertraege / 150.000 CATS-Buchungen, Neuberechnung < 30 s.
' Start: Alt+F8 -> Test_Performance (nicht Teil von Test_RunAll).
' Alles im Speicher (keine Tabellen): Regelkaskade, Monatsverdichtung, Kennzahlen, Forecast und Ampeln.
' Liest nur die Schwellen aus tbl_Schwellwert.
' Das Schreiben der Tabellen ist nicht enthalten; Richtwert aus modTest_Table: 5.000 Zeilen in 0,1 s.
'==============================================================================
Option Explicit

Private Const ANZ_VERTRAG As Long = 1500
Private Const ANZ_MA As Long = 1000
Private Const BUCHUNGEN_JE_VERTRAG As Long = 100
Private Const LIMIT_SEKUNDEN As Double = 30

Public Sub RunTests()
    Dim ma As Collection, vt As Collection, zu As Collection, ko As Collection, leer As Collection
    Dim st As Object, ci As Object, data() As Variant, n As Long, i As Long, j As Long, t0 As Double, t1 As Double
    Dim agg As Object, monat As Collection, k As Variant, a As Variant, rec As Object, inp As Object, res As Object
    Dim cfg As Object, d As Date, total As Double, offen As Long, det As Object

    CaseName "Performance 17.3-4"
    modCalendar.InitGenerated "NW", 0.5, 0.5
    Set ma = New Collection
    Set vt = New Collection
    Set zu = New Collection
    Set ko = New Collection
    Set leer = New Collection
    For i = 1 To ANZ_MA
        Set rec = modMaint.NewRecord()
        rec(COL_MA_ID) = "M" & Format$(i, "000000")
        rec(COL_PERNR) = CStr(10000 + i)
        rec(COL_NACHNAME) = "Name" & i
        rec(COL_VORNAME) = "Test"
        ma.Add rec
    Next i
    For i = 1 To ANZ_VERTRAG
        Set rec = modMaint.NewRecord()
        rec(COL_VERTRAG_ID) = "V" & Format$(i, "000000")
        rec(COL_KONTIERUNG) = "P-" & i
        rec(COL_PROJEKT_ID) = "PRJ" & (i Mod 50)
        rec(COL_STATUS) = "AKTIV"
        rec(COL_START) = DateSerial(2026, 1, 1)
        rec(COL_ENDE) = DateSerial(2026, 12, 31)
        rec(COL_BUDGET_PT) = 120#
        rec(COL_BUDGET_EUR) = 114000#
        vt.Add rec
        Set rec = modMaint.NewRecord()
        rec(COL_VERTRAG_ID) = "V" & Format$(i, "000000")
        rec(COL_MA_ID) = "M" & Format$(((i - 1) Mod ANZ_MA) + 1, "000000")
        rec(COL_GUELTIG_AB) = DateSerial(2026, 1, 1)
        rec(COL_GUELTIG_BIS) = DateSerial(2026, 12, 31)
        rec(COL_AKTIV) = True
        zu.Add rec
        Set rec = modMaint.NewRecord()
        rec(COL_VERTRAG_ID) = "V" & Format$(i, "000000")
        rec(COL_GUELTIG_AB) = DateSerial(2026, 1, 1)
        rec(COL_GUELTIG_BIS) = DateSerial(2026, 12, 31)
        rec(COL_TAGESSATZ) = 950#
        ko.Add rec
    Next i

    ' Buchungen erzeugen (Januar bis September, je Vertrag 100 x 8 h auf seiner Kontierung)
    Set ci = modCatsZuord.ColumnIndex(Nothing)
    n = ANZ_VERTRAG * BUCHUNGEN_JE_VERTRAG
    ReDim data(1 To n, 1 To ci.Count + 1)
    j = 0
    For i = 1 To ANZ_VERTRAG
        For k = 1 To BUCHUNGEN_JE_VERTRAG
            j = j + 1
            d = DateSerial(2026, 1, 2) + ((i * 7 + k * 3) Mod 270)
            data(j, ci(COL_PERNR)) = CStr(10000 + ((i - 1) Mod ANZ_MA) + 1)
            data(j, ci(COL_DATUM)) = d
            data(j, ci(COL_STUNDEN)) = 8#
            data(j, ci(COL_KONTIERUNG)) = "P-" & i
        Next k
    Next i

    t0 = Timer
    Set st = modCatsZuord.BuildState(ma, vt, zu, ko, leer, leer, 8)
    modCatsZuord.Assign data, n, ci, st, False, False
    t1 = Timer
    Note "Regelkaskade " & n & " Buchungen: " & Format$(t1 - t0, "0.0") & " s"
    total = total + (t1 - t0)
    For i = 1 To n
        If CStr(data(i, ci(COL_VERTRAG_ID))) = modCatsZuord.V_OFFEN Then offen = offen + 1
    Next i
    AssertEqual 0, offen, "alle Buchungen zugeordnet"

    t0 = Timer
    Set agg = modCatsZuord.Aggregate(data, n, ci, st)
    Set monat = New Collection
    For Each k In agg.Keys
        a = agg(k)
        Set rec = modMaint.NewRecord()
        rec(COL_VERTRAG_ID) = a(0)
        rec(COL_MA_ID) = a(1)
        rec(COL_PERIODE) = a(2)
        rec(COL_PT) = a(5)
        rec(COL_EUR) = a(6)
        monat.Add rec
    Next k
    t1 = Timer
    Note "Monatsverdichtung (" & agg.Count & " Zeilen): " & Format$(t1 - t0, "0.0") & " s"
    total = total + (t1 - t0)

    t0 = Timer
    Set cfg = CreateObject("Scripting.Dictionary")
    cfg("VORLAUF") = 42
    cfg("BURN_MIN") = 0.1
    cfg("TREND") = 0.05
    cfg("W3") = 0.5
    cfg("W6") = 0.3
    cfg("WG") = 0.2
    cfg("FC_MIN") = 3
    Set inp = modCalc.BuildInputs(vt, zu, ma, leer, monat, CreateObject("Scripting.Dictionary"), cfg, ko, leer, leer)
    Note "  Eingaben vorbereiten (BuildInputs): " & Format$(Timer - t0, "0.00") & " s"
    Set res = modCalc.CalcAll(inp, DateSerial(2026, 9, 30))
    t1 = Timer
    Note "Kennzahlen und Forecast " & res("VERTRAG").Count & " Vertraege: " & Format$(t1 - t0, "0.0") & " s"
    AssertEqual ANZ_VERTRAG, res("VERTRAG").Count, "alle Vertraege berechnet"
    total = total + (t1 - t0)

    t0 = Timer
    Set det = modAmpel.Apply(inp, res, DateSerial(2026, 9, 30), modAmpel.LoadSchwellen(), True)
    t1 = Timer
    Note "Ampeln (" & det.Count & " Detailzeilen): " & Format$(t1 - t0, "0.0") & " s"
    total = total + (t1 - t0)
    For Each k In modCalc.LastTimings().Keys
        Note "  davon " & k & ": " & Format$(modCalc.LastTimings()(k), "0.00") & " s"
    Next k
    AssertTrue total < LIMIT_SEKUNDEN, "Zuordnung + Verdichtung + Berechnung unter " & LIMIT_SEKUNDEN & " s (" & Format$(total, "0.0") & " s)"
End Sub
