Attribute VB_Name = "modTest_Saison"
'==============================================================================
' Tests fuer modKonfiguration.SaisonFaktoren gegen tests/golden/saison.csv (tools/reference_saison.py)
' Eingabe: tests/data/saison_obs.csv. Keine Tabellen werden veraendert.
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim a As Variant, g As Variant, obs As Collection, wenig As Collection, r As Long, res As Variant, k As Long
    Dim roh As Variant, s As Variant, anz As Variant, o As Variant
    CaseName "Saisonfaktoren"
    a = modFile.ReadCsvFile(RepoPath() & "\tests\data\saison_obs.csv", ";", "utf-8")
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\saison.csv", ";", "utf-8")
    Set obs = New Collection
    Set wenig = New Collection
    For r = 2 To UBound(a, 1)
        o = Array(CStr(a(r, 1)), CLng(a(r, 2)), Val(CStr(a(r, 3))), Val(CStr(a(r, 4))))
        obs.Add o
        If CLng(Mid$(CStr(a(r, 1)), 2)) <= 9 Then wenig.Add o
    Next r
    res = modKonfiguration.SaisonFaktoren(obs, 0.5)
    AssertEqual True, res(0), "genug Beobachtungen"
    roh = res(1)
    s = res(2)
    anz = res(3)
    For r = 2 To UBound(g, 1)
        If IsNumeric(g(r, 1)) And Len(CStr(g(r, 1))) > 0 Then
            k = CLng(g(r, 1))
            modTest_Calc.CompareValue CStr(g(r, 2)), roh(k), "S_roh Monat " & k
            modTest_Calc.CompareValue CStr(g(r, 3)), s(k), "S Monat " & k
            AssertEqual CLng(g(r, 4)), anz(k), "Beobachtungen Monat " & k
        ElseIf CStr(g(r, 1)) = "WENIG" Then
            res = modKonfiguration.SaisonFaktoren(wenig, 0.5)
            AssertEqual (CStr(g(r, 2)) = "GUELTIG"), res(0), "zu wenig Beobachtungen"
        End If
    Next r
End Sub
