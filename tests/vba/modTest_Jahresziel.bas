Attribute VB_Name = "modTest_Jahresziel"
'==============================================================================
' Tests fuer modJahresziel (Pruefregeln, Vorschlag) und modListen.JahreszielListe (Reihenfolge) - ohne Tabellen.
' Die Berechnung (Ist/Forecast je Jahr, Ampel) pruefen modTest_Calc/modTest_Ampel gegen die Golden Files.
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestValidate
    TestVorschlag
    TestListe
End Sub

Private Function Vertrag() As Object
    Dim v As Object
    Set v = modMaint.NewRecord()
    v(COL_VERTRAG_ID) = "V1"
    v(COL_START) = #5/1/2026#
    v(COL_ENDE) = #4/30/2027#
    v(COL_BUDGET_PT) = 120
    Set Vertrag = v
End Function

Private Function Personen() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d("MA1") = "Muster, Max"
    d("MA2") = "Beispiel, Erika"
    Set Personen = d
End Function

Private Sub TestValidate()
    Dim z As Object, vorh As Collection
    CaseName "Jahresziel Pruefung (Vertrag + Person)"
    Set vorh = New Collection
    vorh.Add Array("JZ000001", 2026, "MA1")
    Set z = modJahresziel.NewJahresziel("V1", "MA1", 2027, 60, "")
    AssertEqual 0, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "gueltig"
    Set z = modJahresziel.NewJahresziel("V1", "MA1", 2026, 60, "")
    AssertEqual 1, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "Jahr doppelt fuer dieselbe Person"
    Set z = modJahresziel.NewJahresziel("V1", "MA2", 2026, 40, "")
    AssertEqual 0, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "zweite Person, gleiches Jahr"
    Set z = modJahresziel.NewJahresziel("V1", "MA1", 2026, 70, "", "JZ000001")
    AssertEqual 0, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "eigenen Eintrag bearbeiten"
    Set z = modJahresziel.NewJahresziel("V1", "MA9", 2026, 10, "")
    AssertEqual 1, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "Person nicht zugeordnet"
    Set z = modJahresziel.NewJahresziel("V1", "", 2026, 10, "")
    AssertEqual 1, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "Person fehlt"
    Set z = modJahresziel.NewJahresziel("V1", "MA1", 2028, 10, "")
    AssertEqual 1, modJahresziel.Validate(z, Vertrag(), Personen(), vorh).Count, "ausserhalb der Laufzeit"
    Set z = modJahresziel.NewJahresziel("V1", "MA1", 2026.5, -1, "")
    AssertEqual 2, modJahresziel.Validate(z, Vertrag(), Personen(), Nothing).Count, "Jahr ungueltig und Ziel negativ"
    Set z = modJahresziel.NewJahresziel("V1", "MA1", Empty, Empty, "")
    AssertEqual 2, modJahresziel.Validate(z, Vertrag(), Personen(), Nothing).Count, "Pflichtfelder"
    AssertEqual 1, modJahresziel.Validate(z, Nothing, Personen(), Nothing).Count, "Vertrag unbekannt"
End Sub

Private Sub TestVorschlag()
    Dim a As Variant, b As Variant
    CaseName "Jahresziel Vorschlag"
    a = modJahresziel.Vorschlag(Vertrag(), 2026)
    b = modJahresziel.Vorschlag(Vertrag(), 2027)
    AssertTrue a > b And b > 0, "Mai-Dez 2026 groesser als Jan-Apr 2027"
    AssertTrue Abs(a + b - 120) <= 0.1, "Summe = Budget (gerundet): " & a & " + " & b
    AssertTrue IsEmpty(modJahresziel.Vorschlag(Vertrag(), 2028)), "ausserhalb der Laufzeit"
    AssertTrue Abs(modJahresziel.Vorschlag(Vertrag(), 2026, 2) - a / 2) <= 0.06, "zwei Personen: Haelfte"
End Sub

Private Function KzZeile(ByVal vid As String, ByVal ziel As Variant, ByVal abw As Variant) As Object
    Dim k As Object
    Set k = modMaint.NewRecord()
    k(COL_VERTRAG_ID) = vid
    k(COL_JAHR_ZIEL_PT) = ziel
    k(COL_JAHR_ABW_PT) = abw
    Set KzZeile = k
End Function

Private Sub TestListe()
    Dim kz As Collection, amp As Object, res As Collection
    CaseName "Liste Jahresziele"
    Set kz = New Collection
    kz.Add KzZeile("A", 100, -5)
    kz.Add KzZeile("B", Empty, Empty)          ' ohne Ziel: nicht in der Liste
    kz.Add KzZeile("C", 100, 30)
    kz.Add KzZeile("D", 100, -40)
    kz.Add KzZeile("E", 50, 2)
    Set amp = CreateObject("Scripting.Dictionary")
    amp("A") = modAmpel.GRUEN
    amp("C") = modAmpel.ROT
    amp("D") = modAmpel.ROT
    amp("E") = modAmpel.GELB
    Set res = modListen.JahreszielListe(kz, amp)
    AssertEqual 4, res.Count, "nur Vertraege mit Ziel"
    AssertEqual "D", CStr(res(1).Item(COL_VERTRAG_ID)), "rot mit groesster Abweichung zuerst"
    AssertEqual "C", CStr(res(2).Item(COL_VERTRAG_ID)), "dann rot"
    AssertEqual "E", CStr(res(3).Item(COL_VERTRAG_ID)), "dann gelb"
    AssertEqual "A", CStr(res(4).Item(COL_VERTRAG_ID)), "zuletzt gruen"
End Sub
