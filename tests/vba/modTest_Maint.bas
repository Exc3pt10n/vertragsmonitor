Attribute VB_Name = "modTest_Maint"
'==============================================================================
' Tests fuer modMaint (Speichern, Aenderungsprotokoll, Feldhoheit, Vergleich)
' Arbeitet auf der temporaeren Tabelle; Metadaten werden von tbl_Vertrag geliehen
' (VERTRAG_ID = System, BUDGET_EUR = SAP, BEMERKUNG = Excel).
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestValuesEqual
    TestMeta
    TestSaveRecord
End Sub

Private Sub TestValuesEqual()
    CaseName "ValuesEqual"
    AssertTrue modMaint.ValuesEqual(Empty, ""), "leer = Leerstring"
    AssertTrue modMaint.ValuesEqual(1, 1#), "Long = Double"
    AssertTrue modMaint.ValuesEqual(DateSerial(2026, 1, 1), DateSerial(2026, 1, 1)), "Datum"
    AssertTrue Not modMaint.ValuesEqual("a", "A"), "Gross-/Kleinschreibung zaehlt"
    AssertTrue Not modMaint.ValuesEqual(Empty, 0), "leer ist nicht 0"
    AssertTrue Not modMaint.ValuesEqual(True, 1), "Boolean ist nicht Zahl"
    CaseName "ValueText"
    AssertEqual "31.12.2026", modMaint.ValueText(DateSerial(2026, 12, 31)), "Datum"
    AssertEqual "WAHR", modMaint.ValueText(True), "Boolean"
    AssertEqual "", modMaint.ValueText(Empty), "leer"
End Sub

Private Sub TestMeta()
    Dim m As Variant, rec As Object, errs As Collection
    CaseName "Spaltenmetadaten"
    m = modMaint.ColumnMeta(T_PROJEKT, COL_PROJEKT_ID)
    AssertTrue IsArray(m), "PROJEKT_ID bekannt"
    If IsArray(m) Then
        AssertEqual "TEXT", m(0), "Typ"
        AssertEqual "1", m(1), "Pflicht"
        AssertEqual "E", m(2), "Quelle"
    End If
    m = modMaint.ColumnMeta(T_VERTRAG, COL_BUDGET_EUR)
    If IsArray(m) Then AssertEqual "S", m(2), "BUDGET_EUR kommt aus SAP"
    AssertTrue IsEmpty(modMaint.ColumnMeta(T_PROJEKT, "GIBTSNICHT")), "unbekannte Spalte"

    CaseName "ValidateTypes"
    Set rec = modMaint.NewRecord()
    rec(COL_BUDGET_EUR) = "viel"
    rec(COL_PRIORITAET) = 1.5
    rec(COL_START) = "morgen"
    Set errs = modMaint.ValidateTypes(T_VERTRAG, rec)
    AssertEqual 2, errs.Count, "BUDGET_EUR und START falsch (PRIORITAET gibt es in tbl_Vertrag nicht)"
    Set errs = modMaint.ValidateTypes(T_KONTIERUNG, rec)
    AssertEqual 1, errs.Count, "PRIORITAET muss ganzzahlig sein"
End Sub

Private Sub TestSaveRecord()
    Dim tb As clsTable, rec As Object, r As Long, n0 As Long

    CreateTempTable Array("VERTRAG_ID", "BUDGET_EUR", "BEMERKUNG", "ANGELEGT_AM", "ANGELEGT_VON", _
                          "GEAENDERT_AM", "GEAENDERT_VON"), Array("VERTRAG_ID", "BEMERKUNG")
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    tb.BuildIndex "VERTRAG_ID"
    modMaint.BeginChanges

    CaseName "neuer Datensatz"
    Set rec = modMaint.NewRecord()
    rec("VERTRAG_ID") = "V1"
    rec("BUDGET_EUR") = 1000
    rec("BEMERKUNG") = "erste"
    r = modMaint.SaveRecord(tb, T_VERTRAG, Array("VERTRAG_ID"), rec, modMaint.QUELLE_FORM)
    AssertEqual 1, r, "Zeile"
    AssertEqual 1, modMaint.PendingChanges, "Anlage protokolliert"
    AssertEqual modApp.CurrentUser(), tb.Value(r, "ANGELEGT_VON"), "ANGELEGT_VON"
    AssertTrue IsDate(tb.Value(r, "ANGELEGT_AM")), "ANGELEGT_AM"

    CaseName "unveraendert speichern"
    r = modMaint.SaveRecord(tb, T_VERTRAG, Array("VERTRAG_ID"), rec, modMaint.QUELLE_FORM)
    AssertEqual 1, r, "gleiche Zeile"
    AssertEqual 1, modMaint.PendingChanges, "keine neue Aenderung"
    AssertTrue IsEmpty(tb.Value(r, "GEAENDERT_AM")), "GEAENDERT_AM bleibt leer"

    CaseName "Excel-Feld aendern"
    rec("BEMERKUNG") = "zweite"
    modMaint.SaveRecord tb, T_VERTRAG, Array("VERTRAG_ID"), rec, modMaint.QUELLE_FORM
    AssertEqual 2, modMaint.PendingChanges, "Aenderung protokolliert"
    AssertEqual "zweite", tb.Value(1, "BEMERKUNG"), "Wert geaendert"
    AssertEqual modApp.CurrentUser(), tb.Value(1, "GEAENDERT_VON"), "GEAENDERT_VON"

    CaseName "Feldhoheit SAP"
    rec("BUDGET_EUR") = 2000
    n0 = modMaint.PendingChanges
    On Error Resume Next
    modMaint.SaveRecord tb, T_VERTRAG, Array("VERTRAG_ID"), rec, modMaint.QUELLE_FORM
    AssertEqual ERR_VALIDATION, Err.Number, "Formular darf SAP-Feld nicht aendern"
    Err.Clear
    On Error GoTo 0
    AssertEqual 1000, tb.Value(1, "BUDGET_EUR"), "Wert unveraendert"
    modMaint.SaveRecord tb, T_VERTRAG, Array("VERTRAG_ID"), rec, modMaint.QUELLE_IMPORT
    AssertEqual 2000, tb.Value(1, "BUDGET_EUR"), "Import darf SAP-Feld aendern"
    AssertEqual n0 + 1, modMaint.PendingChanges, "Import-Aenderung protokolliert"

    CaseName "loeschen"
    modMaint.DeleteRecord tb, T_VERTRAG, 1, "V1", modMaint.QUELLE_FORM
    AssertEqual 0, tb.LiveCount, "Zeile geloescht"
    AssertEqual n0 + 2, modMaint.PendingChanges, "Loeschung protokolliert"

    modMaint.DiscardChanges
    AssertEqual 0, modMaint.PendingChanges, "verworfen"
    CaseName "Feldhoheit nur bei Importdaten"
    Dim tb2 As clsTable, rec2 As Object
    DropTempTable
    CreateTempTable Array("VERTRAG_ID", "BUDGET_EUR", "IMPORT_ID"), Array("VERTRAG_ID", "IMPORT_ID")
    Set tb2 = New clsTable
    tb2.Init TEST_TABLE
    tb2.Load
    tb2.BuildIndex "VERTRAG_ID"
    Set rec2 = modMaint.NewRecord()
    rec2("VERTRAG_ID") = "V2"
    rec2("BUDGET_EUR") = 100
    modMaint.SaveRecord tb2, T_VERTRAG, Array("VERTRAG_ID"), rec2, modMaint.QUELLE_FORM
    rec2("BUDGET_EUR") = 200
    modMaint.SaveRecord tb2, T_VERTRAG, Array("VERTRAG_ID"), rec2, modMaint.QUELLE_FORM
    AssertEqual 200, tb2.Value(1, "BUDGET_EUR"), "manuell angelegt: SAP-Feld per Formular aenderbar"
    tb2.SetValue 1, "IMPORT_ID", "I1"
    rec2("BUDGET_EUR") = 300
    On Error Resume Next
    modMaint.SaveRecord tb2, T_VERTRAG, Array("VERTRAG_ID"), rec2, modMaint.QUELLE_FORM
    AssertEqual ERR_VALIDATION, Err.Number, "aus Import: SAP-Feld per Formular gesperrt"
    Err.Clear
    On Error GoTo 0
    modMaint.DiscardChanges
    DropTempTable
End Sub
