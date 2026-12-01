Attribute VB_Name = "modTest_Mitarbeiter"
'==============================================================================
' Tests fuer modMitarbeiter (Pruefregeln), modSecurity (Rollen) und modUI (Datumseingabe)
' Validate liest tbl_Mitarbeiter nur (Eindeutigkeit der Personalnummer), schreibt nicht.
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestValidate
    TestRoles
    TestUserDate
End Sub

Private Function ValidRec() As Object
    Dim rec As Object
    Set rec = modMaint.NewRecord()
    rec(COL_MA_ART) = "EXTERN"
    rec(COL_PERNR) = "99999999901"
    rec(COL_CATS_RELEVANT) = True
    rec(COL_NACHNAME) = "Testperson"
    rec(COL_VORNAME) = "Theo"
    rec(COL_OE) = ""
    rec(COL_KOSTENSTELLE) = ""
    rec(COL_LIEFERANT_ID) = "L-TEST"
    rec(COL_EINTRITT) = DateSerial(2026, 1, 1)
    rec(COL_AUSTRITT) = Empty
    rec(COL_STATUS) = "AKTIV"
    rec(COL_BEMERKUNG) = ""
    Set ValidRec = rec
End Function

Private Sub TestValidate()
    Dim rec As Object
    CaseName "gueltiger Mitarbeiter"
    AssertEqual 0, modMitarbeiter.Validate(ValidRec(), True).Count, "keine Meldungen"

    CaseName "Pflichtfelder"
    Set rec = ValidRec()
    rec(COL_NACHNAME) = ""
    rec(COL_VORNAME) = " "
    rec(COL_PERNR) = ""
    AssertEqual 3, modMitarbeiter.Validate(rec, True).Count, "Nachname, Vorname, Personalnummer (CATS)"
    rec(COL_CATS_RELEVANT) = False
    AssertEqual 2, modMitarbeiter.Validate(rec, True).Count, "ohne CATS keine Personalnummer noetig"

    CaseName "Datumsregeln"
    Set rec = ValidRec()
    rec(COL_AUSTRITT) = DateSerial(2025, 12, 31)
    AssertEqual 1, modMitarbeiter.Validate(rec, True).Count, "Austritt vor Eintritt"
    Set rec = ValidRec()
    rec(COL_STATUS) = "AUSGESCHIEDEN"
    AssertEqual 1, modMitarbeiter.Validate(rec, True).Count, "ausgeschieden ohne Austritt"
    rec(COL_AUSTRITT) = DateSerial(2026, 6, 30)
    AssertEqual 0, modMitarbeiter.Validate(rec, True).Count, "ausgeschieden mit Austritt"

    CaseName "Listenwerte"
    Set rec = ValidRec()
    rec(COL_MA_ART) = "INTERN"
    AssertEqual 1, modMitarbeiter.Validate(rec, True).Count, "intern mit Lieferant"
    rec(COL_LIEFERANT_ID) = ""
    AssertEqual 0, modMitarbeiter.Validate(rec, True).Count, "intern ohne Lieferant"
    rec(COL_MA_ART) = "X"
    rec(COL_STATUS) = "aktiv"
    AssertEqual 2, modMitarbeiter.Validate(rec, True).Count, "ungueltige Art und Status (Grossschreibung)"

    CaseName "Anzeigename"
    AssertEqual "Muster, Max", modMitarbeiter.DisplayName("Muster", "Max"), "mit Vorname"
    AssertEqual "Muster", modMitarbeiter.DisplayName("Muster", ""), "ohne Vorname"
End Sub

Private Sub TestRoles()
    Dim tb As clsTable, r As Long
    CaseName "Rollen"
    CreateTempTable Array("KENNUNG", "NAME", "ROLLE"), Array("KENNUNG", "NAME", "ROLLE")
    AssertEqual modSecurity.ROLE_ADMIN, modSecurity.RoleFor("irgendwer", TEST_TABLE), "leere Benutzertabelle = ADMIN"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    r = tb.AddRow
    tb.SetValue r, "KENNUNG", "Anna"
    tb.SetValue r, "ROLLE", "pflege"
    r = tb.AddRow
    tb.SetValue r, "KENNUNG", "Bert"
    tb.SetValue r, "ROLLE", "CHEF"
    tb.Flush
    AssertEqual modSecurity.ROLE_PFLEGE, modSecurity.RoleFor("anna", TEST_TABLE), "Rolle ohne Gross-/Kleinschreibung"
    AssertEqual modSecurity.ROLE_LESER, modSecurity.RoleFor("bert", TEST_TABLE), "unbekannte Rolle = LESER"
    AssertEqual modSecurity.ROLE_LESER, modSecurity.RoleFor("carla", TEST_TABLE), "nicht eingetragen = LESER"
    DropTempTable
End Sub

Private Sub TestUserDate()
    Dim ok As Boolean, v As Variant
    CaseName "Datumseingabe"
    v = modUI.ParseUserDate("heute", ok)
    AssertTrue ok, "heute erkannt"
    AssertEqual Date, v, "heute"
    v = modUI.ParseUserDate("+30", ok)
    AssertEqual Date + 30, v, "+30"
    v = modUI.ParseUserDate("-1", ok)
    AssertEqual Date - 1, v, "-1"
    v = modUI.ParseUserDate("31.12.2026", ok)
    AssertEqual DateSerial(2026, 12, 31), v, "TT.MM.JJJJ"
    v = modUI.ParseUserDate("1.2.27", ok)
    AssertEqual DateSerial(2027, 2, 1), v, "T.M.JJ"
    v = modUI.ParseUserDate("", ok)
    AssertTrue ok And IsEmpty(v), "leer erlaubt"
    v = modUI.ParseUserDate("morgen", ok)
    AssertTrue Not ok, "ungueltig"
    v = modUI.ParseUserDate("+", ok)
    AssertTrue Not ok, "nur Vorzeichen ungueltig"
End Sub
