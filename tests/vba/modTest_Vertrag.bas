Attribute VB_Name = "modTest_Vertrag"
'==============================================================================
' Tests fuer modVertrag: Pruefregeln (ohne Tabellenzugriff), Aenderungserkennung,
' Entscheidungstermin, Hinweise
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestValidRec
    TestStammdaten
    TestKonditionen
    TestZuordnungen
    TestChanges
    TestBerechnungen
End Sub

Private Function BaseRec() As Object
    Dim rec As Object
    Set rec = modMaint.NewRecord()
    rec(COL_BEZEICHNUNG) = "Entwicklung Test"
    rec(COL_PROJEKT_ID) = "P-TEST"
    rec(COL_VERTRAGSVERANTW) = "Frau Test"
    rec(COL_VERTRAGSART) = "EXTERN_DL"
    rec(COL_STATUS) = "AKTIV"
    rec(COL_ABRECH_EINHEIT) = "TAG"
    rec(COL_VERL_BEDARF) = "UNKLAR"
    rec(COL_LIEFERANT_ID) = "L-1"
    rec(COL_START) = DateSerial(2026, 1, 1)
    rec(COL_ENDE) = DateSerial(2026, 12, 31)
    rec(COL_VERL_OPTION) = False
    rec(COL_VERL_OPTION_BIS) = Empty
    rec(COL_BUDGET_PT) = 200#
    rec(COL_BUDGET_EUR) = 190000#
    rec(COL_MAX_PT) = Empty
    rec(COL_MAX_EUR) = Empty
    rec(COL_KUEND_FRIST_TAGE) = 90#
    rec(COL_BESCHAFF_VORLAUF_TAGE) = 42#
    rec(COL_STD_JE_PT) = Empty
    Set BaseRec = rec
End Function

Private Function OneKond() As Collection
    Dim c As Collection
    Set c = New Collection
    c.Add Array("", DateSerial(2026, 1, 1), DateSerial(2026, 12, 31), 950#, Empty)
    Set OneKond = c
End Function

Private Function Count(ByVal rec As Object, ByVal konds As Collection, ByVal zuords As Collection) As Long
    Count = modVertrag.ValidateCore(rec, konds, zuords).Count
End Function

Private Sub TestValidRec()
    CaseName "gueltiger Vertrag"
    AssertEqual 0, Count(BaseRec(), OneKond(), New Collection), "keine Meldungen"
End Sub

Private Sub TestStammdaten()
    Dim rec As Object
    CaseName "Pflichtfelder"
    Set rec = BaseRec()
    rec(COL_BEZEICHNUNG) = ""
    rec(COL_PROJEKT_ID) = ""
    rec(COL_VERTRAGSVERANTW) = " "
    AssertEqual 3, Count(rec, OneKond(), New Collection), "Bezeichnung, Projekt, Verantwortlich"

    CaseName "Laufzeit"
    Set rec = BaseRec()
    rec(COL_ENDE) = DateSerial(2025, 12, 31)
    AssertTrue Count(rec, OneKond(), New Collection) >= 1, "Ende vor Beginn"
    Set rec = BaseRec()
    rec(COL_VERL_OPTION) = True
    rec(COL_VERL_OPTION_BIS) = DateSerial(2026, 6, 30)
    AssertEqual 1, Count(rec, OneKond(), New Collection), "Option endet vor Vertragsende"

    CaseName "Budget"
    Set rec = BaseRec()
    rec(COL_BUDGET_PT) = Empty
    AssertEqual 1, Count(rec, OneKond(), New Collection), "Budget PT Pflicht"
    Set rec = BaseRec()
    rec(COL_MAX_PT) = 150#
    AssertEqual 1, Count(rec, OneKond(), New Collection), "Max PT kleiner Budget"
    Set rec = BaseRec()
    rec(COL_KUEND_FRIST_TAGE) = 1.5
    AssertEqual 1, Count(rec, OneKond(), New Collection), "Kuendigungsfrist ganzzahlig"

    CaseName "Lieferant"
    Set rec = BaseRec()
    rec(COL_LIEFERANT_ID) = ""
    AssertEqual 1, Count(rec, OneKond(), New Collection), "extern ohne Lieferant"
    rec(COL_VERTRAGSART) = "INTERN"
    AssertEqual 0, Count(rec, OneKond(), New Collection), "intern ohne Lieferant"
    rec(COL_LIEFERANT_ID) = "L-1"
    AssertEqual 1, Count(rec, OneKond(), New Collection), "intern mit Lieferant"

    CaseName "Listenwerte"
    Set rec = BaseRec()
    rec(COL_STATUS) = "OFFEN"
    rec(COL_ABRECH_EINHEIT) = "MONAT"
    AssertEqual 2, Count(rec, OneKond(), New Collection), "Status und Abrechnungseinheit"
End Sub

Private Sub TestKonditionen()
    Dim rec As Object, k As Collection
    Set rec = BaseRec()
    CaseName "Tagessaetze"
    AssertEqual 1, Count(rec, New Collection, New Collection), "ohne Tagessatz (Status AKTIV)"
    rec(COL_STATUS) = "ENTWURF"
    AssertEqual 0, Count(rec, New Collection, New Collection), "ohne Tagessatz im ENTWURF erlaubt"
    rec(COL_STATUS) = "AKTIV"

    Set k = New Collection
    k.Add Array("", DateSerial(2026, 7, 1), DateSerial(2026, 12, 31), 1000#, Empty)
    k.Add Array("", DateSerial(2026, 1, 1), DateSerial(2026, 6, 30), 950#, Empty)
    AssertEqual 0, Count(rec, k, New Collection), "zwei Saetze lueckenlos (unsortiert eingegeben)"

    Set k = New Collection
    k.Add Array("", DateSerial(2026, 1, 1), DateSerial(2026, 6, 30), 950#, Empty)
    k.Add Array("", DateSerial(2026, 7, 2), DateSerial(2026, 12, 31), 1000#, Empty)
    AssertEqual 1, Count(rec, k, New Collection), "Luecke am 01.07."

    Set k = New Collection
    k.Add Array("", DateSerial(2026, 1, 1), DateSerial(2026, 7, 31), 950#, Empty)
    k.Add Array("", DateSerial(2026, 7, 1), DateSerial(2026, 12, 31), 1000#, Empty)
    AssertEqual 1, Count(rec, k, New Collection), "Ueberlappung im Juli"

    Set k = New Collection
    k.Add Array("", DateSerial(2026, 2, 1), DateSerial(2026, 11, 30), 950#, Empty)
    AssertEqual 2, Count(rec, k, New Collection), "Beginn und Ende nicht abgedeckt"

    Set k = New Collection
    k.Add Array("", DateSerial(2026, 1, 1), DateSerial(2026, 12, 31), 0#, Empty)
    AssertEqual 1, Count(rec, k, New Collection), "Satz 0"
End Sub

Private Sub TestZuordnungen()
    Dim rec As Object, z As Collection
    Set rec = BaseRec()
    CaseName "Zuordnungen"
    Set z = New Collection
    z.Add Array("", "MA000001", DateSerial(2026, 1, 1), DateSerial(2026, 6, 30), 100#, 0.6, "Muster, Max")
    z.Add Array("", "MA000001", DateSerial(2026, 7, 1), DateSerial(2026, 12, 31), 100#, 0.6, "Muster, Max")
    AssertEqual 0, Count(rec, OneKond(), z), "gleicher MA, aufeinanderfolgende Zeitraeume"
    z.Add Array("", "MA000001", DateSerial(2026, 6, 1), DateSerial(2026, 6, 30), Empty, Empty, "Muster, Max")
    AssertEqual 1, Count(rec, OneKond(), z), "Ueberschneidung mit dem ersten Zeitraum"

    Set z = New Collection
    z.Add Array("", "MA000002", DateSerial(2025, 12, 1), DateSerial(2026, 3, 31), Empty, 1.2, "Test, Tina")
    AssertEqual 2, Count(rec, OneKond(), z), "ausserhalb der Laufzeit und Auslastung > 100 %"

    CaseName "Hinweise"
    rec(COL_VERL_BEDARF) = "NEIN"   ' sonst kaeme der Hinweis "Entscheidungstermin ueberschritten" (datumsabhaengig) hinzu
    Set z = New Collection
    z.Add Array("", "MA000001", DateSerial(2026, 1, 1), DateSerial(2026, 12, 31), 250#, 1, "Muster, Max")
    AssertEqual 1, modVertrag.Warnings(rec, OneKond(), z).Count, "Kontingent > Budget"
    rec(COL_BUDGET_EUR) = 100000#
    AssertEqual 2, modVertrag.Warnings(rec, OneKond(), z).Count, "zusaetzlich Plausibilitaet PT x Satz"
End Sub

Private Sub TestChanges()
    Dim oldRec As Object, newRec As Object, ch As Collection, k2 As Collection
    CaseName "Aenderungserkennung"
    Set oldRec = BaseRec()
    Set newRec = BaseRec()
    AssertEqual 0, modVertrag.DetectChanges(oldRec, newRec, OneKond(), OneKond()).Count, "unveraendert"
    newRec(COL_BUDGET_PT) = 220#
    newRec(COL_ENDE) = DateSerial(2027, 3, 31)
    newRec(COL_PROJEKTLEITER) = "anders"
    Set k2 = New Collection
    k2.Add Array("K1", DateSerial(2026, 1, 1), DateSerial(2027, 3, 31), 980#, Empty)
    Set ch = modVertrag.DetectChanges(oldRec, newRec, OneKond(), k2)
    AssertEqual 3, ch.Count, "Budget, Laufzeit, Tagessatz (Projektleiter zaehlt nicht)"
    AssertEqual "BUDGET", ch(1)(0), "erste Aenderung"
    AssertEqual "LAUFZEIT", ch(2)(0), "zweite Aenderung"
    AssertEqual "SATZ", ch(3)(0), "dritte Aenderung"
    AssertEqual 0, modVertrag.DetectChanges(Nothing, newRec, OneKond(), k2).Count, "Neuanlage ohne Aenderungen"
End Sub

Private Sub TestBerechnungen()
    Dim rec As Object, items As Collection, s As Collection
    CaseName "Entscheidungstermin"
    AssertEqual DateSerial(2026, 12, 31) - 90 - 42, _
                modVertrag.Entscheidungstermin(DateSerial(2026, 12, 31), 90, 42), "Ende - Frist - Vorlauf"
    Set rec = BaseRec()
    AssertEqual 90, modVertrag.KuendTage(rec), "Kuendigungsfrist aus Datensatz"
    AssertEqual 42, modVertrag.VorlaufTage(rec), "Vorlauf aus Datensatz"
    rec(COL_BESCHAFF_VORLAUF_TAGE) = Empty
    AssertEqual CLng(modConfig.GetNum("BESCHAFF_VORLAUF_TAGE", 42)), modVertrag.VorlaufTage(rec), "Vorlauf aus Konfiguration"
    AssertEqual modConfig.GetNum("STD_JE_PT_DEFAULT", 8), modVertrag.StdJePT(rec), "Stunden je PT Standard"

    CaseName "Sortierung"
    Set items = New Collection
    items.Add Array("b", DateSerial(2026, 5, 1))
    items.Add Array("leer", Empty)
    items.Add Array("a", DateSerial(2026, 1, 1))
    Set s = modVertrag.SortByDate(items, 1)
    AssertEqual "a", s(1)(0), "fruehestes Datum zuerst"
    AssertEqual "b", s(2)(0), "dann spaeteres"
    AssertEqual "leer", s(3)(0), "leere Daten zuletzt"
End Sub
