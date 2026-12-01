Attribute VB_Name = "modTest_Freigabe"
'==============================================================================
' Tests fuer modFreigabe.Entscheide (automatische Freigabe importierter Vertraege, Phase 8c)
' Entscheidungstabelle siehe docs Kap. 11.5a; keine Tabellen werden veraendert.
'==============================================================================
Option Explicit

Private Const HEUTE As Date = #12/1/2026#

Public Sub RunTests()
    CaseName "Freigabe Entscheidung"
    Dim e As Variant
    ' Projekt aus Muster, Verantwortlicher vom Projekt -> AKTIV
    e = modFreigabe.Entscheide(V("ENTWURF", "", "", "IMP1", #1/1/2026#, #12/31/2026#), "PRJ1", "Frau Eins", 1, False, HEUTE)
    AssertEqual "AKTIV", e(modFreigabe.E_STATUS), "freigegeben"
    AssertEqual "PRJ1", e(modFreigabe.E_PROJEKT), "Projekt aus Muster"
    AssertEqual "Frau Eins", e(modFreigabe.E_VERANTW), "Verantwortlicher vom Projekt"
    AssertEqual "", e(modFreigabe.E_GRUND), "kein Grund"
    ' Projekt und Verantwortlicher schon gepflegt: unveraendert lassen, nur Status
    e = modFreigabe.Entscheide(V("ENTWURF", "PRJ2", "Herr X", "IMP1", #1/1/2026#, #12/31/2026#), "", "Frau Eins", 1, False, HEUTE)
    AssertEqual "AKTIV", e(modFreigabe.E_STATUS), "gepflegt -> aktiv"
    AssertEqual "", e(modFreigabe.E_PROJEKT), "Projekt bleibt"
    AssertEqual "", e(modFreigabe.E_VERANTW), "Verantwortlicher bleibt"
    ' Ende vor heute -> ABGELAUFEN
    e = modFreigabe.Entscheide(V("ENTWURF", "PRJ1", "Herr X", "IMP1", #1/1/2025#, #6/30/2026#), "", "", 1, False, HEUTE)
    AssertEqual "ABGELAUFEN", e(modFreigabe.E_STATUS), "abgelaufen"
    ' kein Muster
    e = modFreigabe.Entscheide(V("ENTWURF", "", "", "IMP1", #1/1/2026#, #12/31/2026#), "", "", 1, False, HEUTE)
    AssertEqual "", e(modFreigabe.E_STATUS), "ohne Projekt Entwurf"
    AssertEqual modFreigabe.G_KEIN_PROJEKT, e(modFreigabe.E_GRUND), "Grund kein Projekt"
    ' Projekt ohne Verantwortlichen: Projekt wird trotzdem eingetragen
    e = modFreigabe.Entscheide(V("ENTWURF", "", "", "IMP1", #1/1/2026#, #12/31/2026#), "PRJ1", "", 1, False, HEUTE)
    AssertEqual "PRJ1", e(modFreigabe.E_PROJEKT), "Projekt trotzdem gesetzt"
    AssertEqual modFreigabe.G_KEIN_VERANTW, e(modFreigabe.E_GRUND), "Grund kein Verantwortlicher"
    ' ohne Tagessatz
    e = modFreigabe.Entscheide(V("ENTWURF", "PRJ1", "Herr X", "IMP1", #1/1/2026#, #12/31/2026#), "", "", 0, False, HEUTE)
    AssertEqual modFreigabe.G_KEIN_SATZ, e(modFreigabe.E_GRUND), "Grund kein Satz"
    ' ohne Ende
    e = modFreigabe.Entscheide(V("ENTWURF", "PRJ1", "Herr X", "IMP1", #1/1/2026#, Empty), "", "", 1, False, HEUTE)
    AssertEqual modFreigabe.G_KEINE_LAUFZEIT, e(modFreigabe.E_GRUND), "Grund Laufzeit"
    ' Status von Hand gesetzt
    e = modFreigabe.Entscheide(V("ENTWURF", "", "", "IMP1", #1/1/2026#, #12/31/2026#), "PRJ1", "Frau Eins", 1, True, HEUTE)
    AssertEqual "", e(modFreigabe.E_STATUS), "manuell: keine Freigabe"
    AssertEqual "", e(modFreigabe.E_PROJEKT), "manuell: kein Projekt gesetzt"
    AssertEqual modFreigabe.G_MANUELL, e(modFreigabe.E_GRUND), "Grund manuell"
    ' von Hand angelegt: nicht Sache der Automatik
    e = modFreigabe.Entscheide(V("ENTWURF", "", "", "", #1/1/2026#, #12/31/2026#), "PRJ1", "Frau Eins", 1, False, HEUTE)
    AssertTrue IsEmpty(e), "nicht importiert: keine Freigabe, nicht in der Liste"
    ' Ende vor Beginn
    e = modFreigabe.Entscheide(V("ENTWURF", "PRJ1", "Herr X", "IMP1", #12/31/2026#, #1/1/2026#), "", "", 1, False, HEUTE)
    AssertEqual modFreigabe.G_KEINE_LAUFZEIT, e(modFreigabe.E_GRUND), "Ende vor Beginn"
    ' ohne Budget
    Dim w As Object
    Set w = V("ENTWURF", "PRJ1", "Herr X", "IMP1", #1/1/2026#, #12/31/2026#)
    w(COL_BUDGET_EUR) = Empty
    e = modFreigabe.Entscheide(w, "", "", 1, False, HEUTE)
    AssertEqual modFreigabe.G_KEIN_BUDGET, e(modFreigabe.E_GRUND), "ohne Budget"
    ' extern ohne Lieferant
    Set w = V("ENTWURF", "PRJ1", "Herr X", "IMP1", #1/1/2026#, #12/31/2026#)
    w(COL_LIEFERANT_ID) = ""
    e = modFreigabe.Entscheide(w, "", "", 1, False, HEUTE)
    AssertEqual modFreigabe.G_KEIN_LIEFERANT, e(modFreigabe.E_GRUND), "extern ohne Lieferant"
    ' kein Entwurf
    e = modFreigabe.Entscheide(V("AKTIV", "PRJ1", "Herr X", "IMP1", #1/1/2026#, #12/31/2026#), "", "", 1, False, HEUTE)
    AssertTrue IsEmpty(e), "aktive Vertraege bleiben unberuehrt"
    AssertTrue Len(modFreigabe.GrundText(modFreigabe.G_KEIN_PROJEKT, "P-1")) > 0, "Grundtext"
End Sub

Private Function V(ByVal status As String, ByVal projekt As String, ByVal verantw As String, ByVal importId As String, _
                   ByVal startD As Variant, ByVal endeD As Variant) As Object
    Dim r As Object
    Set r = modMaint.NewRecord()
    r(COL_VERTRAG_ID) = "V1"
    r(COL_STATUS) = status
    r(COL_PROJEKT_ID) = projekt
    r(COL_VERTRAGSVERANTW) = verantw
    r(COL_IMPORT_ID) = importId
    r(COL_KONTIERUNG) = "P-1"
    r(COL_START) = startD
    r(COL_ENDE) = endeD
    r(COL_BUDGET_PT) = 100
    r(COL_BUDGET_EUR) = 95000
    r(COL_VERTRAGSART) = "EXTERN_DL"
    r(COL_LIEFERANT_ID) = "L1"
    Set V = r
End Function
