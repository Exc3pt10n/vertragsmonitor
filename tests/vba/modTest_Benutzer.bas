Attribute VB_Name = "modTest_Benutzer"
'==============================================================================
' Tests fuer modBenutzer.Validate (Schutz vor Selbstaussperrung) - ohne Tabellenzugriff
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim leer As Collection, liste As Collection
    CaseName "Benutzer Pruefung"
    Set leer = New Collection
    AssertEqual 1, modBenutzer.Validate(leer, "kollege", "LESER", False, "ich").Count, "erster Eintrag fremd: ausgesperrt"
    AssertEqual 0, modBenutzer.Validate(leer, "ich", "ADMIN", False, "ich").Count, "sich selbst als Admin"
    Set liste = New Collection
    liste.Add Array("ich", "Ich", "ADMIN")
    AssertEqual 0, modBenutzer.Validate(liste, "kollege", "PFLEGE", False, "ich").Count, "weiteren Benutzer"
    AssertEqual 1, modBenutzer.Validate(liste, "ich", "LESER", False, "ICH").Count, "eigene Rolle herabsetzen"
    AssertEqual 0, modBenutzer.Validate(liste, "ich", "", True, "ich").Count, "letzten Eintrag entfernen: leere Liste = alle Admin"
    liste.Add Array("kollege", "Kollege", "ADMIN")
    AssertEqual 1, modBenutzer.Validate(liste, "ich", "", True, "ich").Count, "sich selbst entfernen, andere bleiben"
    AssertEqual 1, modBenutzer.Validate(liste, "", "LESER", False, "ich").Count, "Kennung fehlt"
    AssertEqual 1, modBenutzer.Validate(liste, "x", "CHEF", False, "ich").Count, "unbekannte Rolle"
    AssertEqual 3, modBenutzer.NachAenderung(liste, "a", "A", "LESER", False).Count, "NachAenderung fuegt hinzu"
End Sub
