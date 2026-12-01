Attribute VB_Name = "modTest_CatsArchiv"
'==============================================================================
' Tests fuer modCatsArchiv (Stichperiode, Grenze, Zaehlung) - ohne Tabellen.
' Die Verdichtung selbst prueft der Handtest (build/ANLEITUNG.md, CATS-Verdichtung).
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim data() As Variant, z As Variant
    CaseName "CATS-Verdichtung"
    AssertEqual 202409, modCatsArchiv.Stichperiode(#9/30/2026#, 24), "24 Monate vor 09/2026"
    AssertEqual 202512, modCatsArchiv.Stichperiode(#1/31/2027#, 13), "ueber den Jahreswechsel"
    AssertTrue Not modCatsArchiv.IstArchiviert(202001, 0), "ohne Verdichtung nichts archiviert"
    AssertTrue modCatsArchiv.IstArchiviert(202409, 202409), "Grenzmonat archiviert"
    AssertTrue Not modCatsArchiv.IstArchiviert(202410, 202409), "Folgemonat nicht archiviert"
    AssertTrue Not modCatsArchiv.IstArchiviert(Empty, 202409), "leere Periode"
    AssertEqual "09/2024", modCatsArchiv.PeriodeText(202409), "Anzeige"
    ' Spalten: 1 Datum, 2 Stunden, 3 Vertrag
    ReDim data(1 To 4, 1 To 3)
    data(1, 1) = #9/30/2024#: data(1, 2) = 8: data(1, 3) = "V000001"
    data(2, 1) = #9/2/2024#: data(2, 2) = 4: data(2, 3) = modCatsZuord.V_OFFEN & "_PERNR"
    data(3, 1) = #10/1/2024#: data(3, 2) = 8: data(3, 3) = "V000001"
    data(4, 1) = Empty: data(4, 2) = 2: data(4, 3) = "V000001"
    z = modCatsArchiv.Zaehlen(data, 4, 1, 2, 3, 202409)
    AssertEqual 2, z(0), "zwei Buchungen bis 09/2024"
    AssertEqual 12, z(1), "12 Stunden"
    AssertEqual 4, z(2), "davon 4 offen"
End Sub
