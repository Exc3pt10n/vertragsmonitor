Attribute VB_Name = "modTest_Ids"
'==============================================================================
' Tests fuer modIds (auf temporaerem Nummernkreis)
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim tb As clsTable, r As Long, ids As Variant

    CreateTempTable Array("OBJEKT", "PRAEFIX", "STELLEN", "LETZTE_NR"), Array("OBJEKT", "PRAEFIX")
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    r = tb.AddRow
    tb.SetValue r, "OBJEKT", "TEST"
    tb.SetValue r, "PRAEFIX", "T"
    tb.SetValue r, "STELLEN", 4
    tb.SetValue r, "LETZTE_NR", 7
    tb.Flush

    CaseName "NextId"
    AssertEqual "T0008", modIds.NextId("TEST", TEST_TABLE), "erster Schluessel"
    AssertEqual "T0009", modIds.NextId("test", TEST_TABLE), "Objekt ohne Gross-/Kleinschreibung"

    CaseName "NextIds"
    ids = modIds.NextIds("TEST", 3, TEST_TABLE)
    AssertEqual 3, UBound(ids) - LBound(ids) + 1, "Anzahl"
    AssertEqual "T0010", ids(1), "erster"
    AssertEqual "T0012", ids(3), "letzter"
    tb.Load
    AssertEqual 12, tb.Value(1, "LETZTE_NR"), "Zaehlerstand gespeichert"

    CaseName "unbekanntes Objekt"
    On Error Resume Next
    modIds.NextId "GIBTSNICHT", TEST_TABLE
    AssertEqual ERR_CONFIG_MISSING, Err.Number, "Fehlernummer"
    Err.Clear
    On Error GoTo 0

    DropTempTable
End Sub
