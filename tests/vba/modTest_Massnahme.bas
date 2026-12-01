Attribute VB_Name = "modTest_Massnahme"
'==============================================================================
' Tests fuer modMassnahme.Validate und modVerlaengerung (Pruefregeln, Zyklus) - ohne Tabellenzugriff
'==============================================================================
Option Explicit

Private Const HEUTE As Date = #12/1/2026#

Public Sub RunTests()
    TestMassnahme
    TestVerlaengerung
End Sub

Private Sub TestMassnahme()
    Dim m As Object
    CaseName "Massnahme Pruefung"
    Set m = modMassnahme.NewMassnahme("V1", "Verlaengerung klaeren", "", "Frau X", #12/15/2026#, "OFFEN", "")
    AssertEqual 0, modMassnahme.Validate(m, True, HEUTE).Count, "gueltig"
    Set m = modMassnahme.NewMassnahme("V1", "", "", "", Empty, "OFFEN", "")
    AssertEqual 3, modMassnahme.Validate(m, True, HEUTE).Count, "Titel, Verantwortlich, Faellig fehlen"
    Set m = modMassnahme.NewMassnahme("V1", "T", "", "X", #11/1/2026#, "OFFEN", "")
    AssertEqual 1, modMassnahme.Validate(m, True, HEUTE).Count, "neu in der Vergangenheit"
    AssertEqual 0, modMassnahme.Validate(m, False, HEUTE).Count, "bestehend in der Vergangenheit erlaubt"
    Set m = modMassnahme.NewMassnahme("V1", "T", "", "X", #12/15/2026#, "ERLEDIGT", "")
    AssertEqual 1, modMassnahme.Validate(m, True, HEUTE).Count, "erledigt ohne Ergebnis"
    Set m = modMassnahme.NewMassnahme("V1", "T", "", "X", #12/15/2026#, "ERLEDIGT", "Verlaengert bis 2027")
    AssertEqual 0, modMassnahme.Validate(m, True, HEUTE).Count, "erledigt mit Ergebnis"
    Set m = modMassnahme.NewMassnahme("V1", "T", "", "X", #12/15/2026#, "FERTIG", "")
    AssertEqual 1, modMassnahme.Validate(m, True, HEUTE).Count, "unbekannter Status"
    AssertTrue modMassnahme.IstOffen("IN_ARBEIT"), "in Arbeit ist offen"
    AssertTrue Not modMassnahme.IstOffen("VERWORFEN"), "verworfen ist nicht offen"
End Sub

Private Sub TestVerlaengerung()
    Dim alt As Object, vorg As Object
    CaseName "Verlaengerung Pruefung"
    Set alt = modMaint.NewRecord()
    alt(COL_VERTRAG_ID) = "V1"
    alt(COL_START) = #1/1/2026#
    alt(COL_ENDE) = #12/31/2026#
    AssertEqual 0, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 100#, 95000#, 950#, "Bedarf 2027").Count, "gueltig"
    AssertEqual 0, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 100#, Empty, 950#, "Bedarf").Count, "EUR leer erlaubt"
    AssertEqual 1, modVerlaengerung.ValidateNeu(alt, #12/31/2026#, 100#, Empty, 950#, "Bedarf").Count, "Ende nicht nach altem Ende"
    AssertEqual 1, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 0#, Empty, 950#, "Bedarf").Count, "Budget PT 0"
    AssertEqual 1, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 100#, Empty, "abc", "Bedarf").Count, "Satz keine Zahl"
    AssertEqual 1, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 100#, Empty, 950#, " ").Count, "ohne Begruendung"
    alt(COL_ENDE) = Empty
    AssertEqual 1, modVerlaengerung.ValidateNeu(alt, #12/31/2027#, 100#, Empty, 950#, "x").Count, "alter Vertrag ohne Ende"

    CaseName "Verlaengerung Zyklus"
    Set vorg = CreateObject("Scripting.Dictionary")
    vorg("V3") = "V2"
    vorg("V2") = "V1"
    vorg("V1") = ""
    AssertTrue modVerlaengerung.WaereZyklus(vorg, "V3", "V1"), "V1 ist Vorgaenger von V3"
    AssertTrue Not modVerlaengerung.WaereZyklus(vorg, "V3", "V4"), "V4 frei"
    AssertTrue modVerlaengerung.WaereZyklus(vorg, "V2", "V2"), "sich selbst"
End Sub
