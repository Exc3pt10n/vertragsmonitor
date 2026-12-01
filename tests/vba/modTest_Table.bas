Attribute VB_Name = "modTest_Table"
'==============================================================================
' Tests fuer clsTable (auf temporaerer Tabelle, echte Daten bleiben unberuehrt)
'==============================================================================
Option Explicit

Public Sub RunTests()
    Dim tb As clsTable, r As Long, t0 As Double, i As Long, ws As Worksheet

    CreateTempTable Array("ID", "DATUM", "WERT", "TEXT"), Array("ID", "TEXT")

    CaseName "leere Tabelle"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    AssertEqual 0, tb.RowCount, "Zeilen"
    AssertEqual 4, tb.ColCount, "Spalten"
    AssertEqual 3, tb.ColIndex("wert"), "Spaltenindex ohne Gross-/Kleinschreibung"

    CaseName "Zeilen anlegen und schreiben"
    AddTestRow tb, "A1", DateSerial(2026, 1, 1), 1.5, "eins"
    AddTestRow tb, "A2", DateSerial(2026, 2, 1), 2, "=keine Formel"
    AddTestRow tb, "00123", DateSerial(2026, 3, 1), 3, "30"
    AssertTrue tb.IsDirty, "geaendert"
    tb.Flush
    AssertTrue Not tb.IsDirty, "nach Flush nicht geaendert"

    CaseName "neu laden"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    AssertEqual 3, tb.RowCount, "Zeilen"
    AssertEqual "00123", tb.Value(3, "ID"), "Text mit fuehrenden Nullen"
    AssertEqual DateSerial(2026, 1, 1), tb.Value(1, "DATUM"), "Datum"
    AssertEqual 2, tb.Value(2, "WERT"), "Zahl"
    AssertEqual "=keine Formel", tb.Value(2, "TEXT"), "Text mit = bleibt Text"
    AssertEqual "30", tb.Value(3, "TEXT"), "Ziffern in Textspalte bleiben Text"

    CaseName "Index"
    tb.BuildIndex "ID"
    AssertEqual 2, tb.FindRow("A2"), "gefunden"
    AssertEqual 2, tb.FindRow("a2"), "ohne Gross-/Kleinschreibung"
    AssertEqual 0, tb.FindRow("X"), "nicht gefunden"
    tb.SetValue 2, "ID", "B2"
    AssertEqual 0, tb.FindRow("A2"), "alter Schluessel nach Aenderung weg"
    AssertEqual 2, tb.FindRow("B2"), "neuer Schluessel nach Aenderung"
    tb.BuildIndex "ID", "DATUM"
    AssertEqual 1, tb.FindRow("A1", DateSerial(2026, 1, 1)), "zusammengesetzter Schluessel"
    AssertEqual 0, tb.FindRow("A1", DateSerial(2026, 1, 2)), "zusammengesetzt, falsches Datum"
    Dim keys As Variant, d1 As Date, s1 As String
    keys = Array("A1", DateSerial(2026, 1, 1))
    Note "Index Zeile 1: " & tb.DebugRowKey(1)
    Note "Literal: " & tb.DebugKey("A1", DateSerial(2026, 1, 1))
    Note "Elemente: " & tb.DebugKey(keys(0), keys(1))
    s1 = keys(0)
    d1 = keys(1)
    Note "Variablen: " & tb.DebugKey(s1, d1)
    AssertEqual 1, tb.FindRowArr(Array(keys(0), keys(1))), "Umgehung 1: FindRowArr(Array(...))"
    AssertEqual 1, tb.FindRow(s1, d1), "Umgehung 2: typisierte Variablen"
    AssertEqual 1, tb.FindRow(keys(0), keys(1)), "Schluessel als Array-Elemente (Verweis im ParamArray)"
    tb.BuildIndex "DATUM", "ID"
    AssertEqual 1, tb.FindRow(keys(1), keys(0)), "Datum als erster Schluesselteil aus Array-Element"
    tb.BuildIndex "ID", "DATUM"

    CaseName "loeschen"
    tb.BuildIndex "ID"
    tb.DeleteRow 1
    AssertEqual 2, tb.LiveCount, "lebende Zeilen"
    AssertEqual 0, tb.FindRow("A1"), "geloeschte Zeile nicht im Index"
    tb.Flush
    AssertEqual 2, tb.RowCount, "nach Flush kompaktiert"
    AssertEqual 1, tb.FindRow("B2"), "Index nach Flush neu nummeriert"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    AssertEqual 2, tb.RowCount, "Zeilen in Excel"
    AssertEqual "B2", tb.Value(1, "ID"), "Reihenfolge erhalten"

    CaseName "geschuetztes Blatt"
    Set ws = modData.Lo(TEST_TABLE).Parent
    modApp.ProtectSheet ws
    AddTestRow tb, "C1", DateSerial(2026, 4, 1), 4, "vier"
    tb.Flush
    AssertTrue ws.ProtectContents, "Schutz bleibt aktiv"
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    AssertEqual 3, tb.RowCount, "Zeile trotz Blattschutz geschrieben"
    modApp.UnprotectSheet ws

    CaseName "leeren und neu befuellen"
    tb.Clear
    tb.Flush
    Set tb = New clsTable
    tb.Init TEST_TABLE
    tb.Load
    AssertEqual 0, tb.RowCount, "leer"
    AddTestRow tb, "D1", DateSerial(2026, 5, 1), 5, "fuenf"
    tb.Flush
    tb.Load
    AssertEqual 1, tb.RowCount, "eine Zeile nach Leeren"

    CaseName "Massendaten"
    t0 = Timer
    For i = 1 To 5000
        r = tb.AddRow
        tb.SetValue r, "ID", "M" & i
        tb.SetValue r, "WERT", i
    Next i
    tb.Flush
    tb.Load
    AssertEqual 5001, tb.RowCount, "5.000 Zeilen angehaengt"
    tb.BuildIndex "ID"
    AssertEqual 4001, tb.FindRow("M4000"), "Index bei Massendaten"
    Note "5.000 Zeilen schreiben und lesen: " & Format$(Timer - t0, "0.00") & " s"

    CaseName "Text in Spalte ohne Textformat"
    tb.Clear
    r = tb.AddRow
    tb.SetValue r, "ID", "T1"
    tb.SetValue r, "WERT", "30"
    r = tb.AddRow
    tb.SetValue r, "ID", "T2"
    tb.SetValue r, "WERT", "01.12.2026"
    r = tb.AddRow
    tb.SetValue r, "ID", "T3"
    tb.SetValue r, "WERT", 42
    tb.Flush
    tb.Load
    AssertEqual "30", tb.Value(1, "WERT"), "Ziffern-Text bleibt Text"
    AssertEqual "01.12.2026", tb.Value(2, "WERT"), "Datums-Text bleibt Text"
    AssertEqual 42, tb.Value(3, "WERT"), "Zahl bleibt Zahl"
    tb.Flush
    tb.Load
    AssertEqual "30", tb.Value(1, "WERT"), "auch nach erneutem Flush"

    CaseName "Dubletten im Index"
    tb.Clear
    AddTestRow tb, "X", DateSerial(2026, 1, 1), 1, "a"
    AddTestRow tb, "Y", DateSerial(2026, 1, 1), 2, "b"
    AddTestRow tb, "X", DateSerial(2026, 1, 1), 3, "c"
    tb.BuildIndex "ID"
    AssertEqual 1, tb.DuplicateCount, "eine Dublette"
    AssertEqual 1, tb.FindRow("X"), "erste Zeile gewinnt"
    tb.DeleteRow 1
    AssertEqual 3, tb.FindRow("X"), "nach Loeschen die naechste Zeile"
    AssertEqual 0, tb.DuplicateCount, "keine Dublette mehr"
    tb.SetValue 3, "ID", "Z"
    AssertEqual 0, tb.FindRow("X"), "Schluessel ganz weg"
    tb.SetValue 1, "ID", "W"
    AssertEqual 0, tb.FindRow("W"), "geloeschte Zeile kommt nicht in den Index"
    tb.Flush

    CaseName "Fehlerfaelle"
    On Error Resume Next
    tb.ColIndex "GIBTSNICHT"
    AssertEqual ERR_COLUMN_MISSING, Err.Number, "unbekannte Spalte"
    Err.Clear
    tb.Value 99999, "ID"
    AssertTrue Err.Number <> 0, "Zeile ausserhalb"
    Err.Clear
    On Error GoTo 0

    DropTempTable
End Sub

Private Sub AddTestRow(ByVal tb As clsTable, ByVal id As String, ByVal d As Date, ByVal w As Double, ByVal txt As String)
    Dim r As Long
    r = tb.AddRow
    tb.SetValue r, "ID", id
    tb.SetValue r, "DATUM", d
    tb.SetValue r, "WERT", w
    tb.SetValue r, "TEXT", txt
End Sub
