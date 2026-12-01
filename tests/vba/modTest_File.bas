Attribute VB_Name = "modTest_File"
'==============================================================================
' Tests fuer modFile (CSV-Parser, Zeichensaetze, XLSX, Pruefsumme)
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestParseCsvInline
    TestCsvFile "csv_utf8.csv"
    TestCsvFile "csv_ansi.csv"
    TestXlsx
    TestCrc
    TestExists
End Sub

Private Function DataPath(ByVal fileName As String) As String
    DataPath = RepoPath() & "\tests\data\" & fileName
End Function

Private Sub TestParseCsvInline()
    Dim a As Variant, txt As String
    CaseName "ParseCsv inline"
    txt = "a;b" & vbCrLf & """x;y"";""er sagte """"hi""""""" & vbLf & vbLf & "1;2;3" & vbCr
    a = modFile.ParseCsv(txt, ";")
    AssertEqual 3, UBound(a, 1), "Zeilen (Leerzeile uebersprungen)"
    AssertEqual 3, UBound(a, 2), "Spalten = maximale Spaltenzahl"
    AssertEqual "a", a(1, 1), "1/1"
    AssertEqual "", a(1, 3), "fehlende Spalte leer"
    AssertEqual "x;y", a(2, 1), "Trennzeichen in Anfuehrungszeichen"
    AssertEqual "er sagte ""hi""", a(2, 2), "verdoppelte Anfuehrungszeichen"
    AssertEqual "3", a(3, 3), "letzte Zeile mit CR"
    AssertTrue IsEmpty(modFile.ParseCsv("", ";")), "leerer Text"
    a = modFile.ParseCsv("ende;ohne;umbruch", ";")
    AssertEqual "umbruch", a(1, 3), "letzte Zeile ohne Zeilenende"
End Sub

Private Sub TestCsvFile(ByVal fileName As String)
    Dim a As Variant, d As Date, x As Double
    CaseName "CSV-Datei " & fileName
    a = modFile.ReadCsvFile(DataPath(fileName), ";", "")
    AssertEqual 4, UBound(a, 1), "Zeilen"
    AssertEqual 5, UBound(a, 2), "Spalten"
    AssertEqual "PERNR", a(1, 1), "Kopf"
    AssertEqual "00012345", a(2, 1), "fuehrende Nullen bleiben erhalten"
    AssertEqual "M" & ChrW$(&HFC) & "ller, J" & ChrW$(&HF6) & "rg", a(2, 2), "Umlaute und Komma im Feld"
    AssertEqual "Text mit ""Anf" & ChrW$(&HFC) & "hrung""", a(3, 2), "Anfuehrungszeichen im Feld"
    AssertEqual "Zeile mit" & vbCrLf & "Umbruch", a(4, 2), "Zeilenumbruch im Feld"
    AssertEqual "", a(4, 5), "leeres letztes Feld"
    AssertTrue modParse.TryParseNumber(a(3, 4), "ZAHL_DE", x), "Zahl 1.234,5 lesbar"
    AssertEqual 1234.5, x, "Zahl 1.234,5"
    AssertTrue modParse.TryParseNumber(a(4, 4), "ZAHL_SAP", x), "Zahl 8,00- lesbar"
    AssertEqual -8, x, "Zahl 8,00-"
    AssertTrue modParse.TryParseDate(a(4, 3), "DATUM_SAP", d), "Datum 20261203 lesbar"
    AssertEqual DateSerial(2026, 12, 3), d, "Datum 20261203"
End Sub

Private Sub TestXlsx()
    Dim a As Variant, firstRow As Long
    CaseName "XLSX"
    a = modFile.ReadXlsx(DataPath("sample.xlsx"), firstRow)
    AssertEqual 1, firstRow, "erste Zeile"
    AssertEqual 5, UBound(a, 1), "Zeilen (Titel, Leerzeile, Kopf, 2 Daten)"
    AssertEqual "PERNR", a(3, 1), "Kopfzeile in Zeile 3"
    AssertEqual "00012345", a(4, 1), "Text mit fuehrenden Nullen"
    AssertEqual DateSerial(2026, 12, 1), a(4, 2), "Datum"
    AssertEqual 7.5, a(4, 3), "Zahl"
    AssertEqual "12346", modParse.NormKey(a(5, 1)), "Zahl als Schluessel"
End Sub

Private Sub TestCrc()
    Dim g As Variant, i As Long
    CaseName "CRC32"
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\dateien.csv", ";", "utf-8")
    For i = 2 To UBound(g, 1)
        If Left$(g(i, 1), 5) = "TEXT:" Then
            AssertEqual g(i, 2), modFile.TextCrc32(Mid$(g(i, 1), 6)), "CRC32 Text " & g(i, 1)
        Else
            AssertEqual g(i, 2), modFile.FileCrc32(DataPath(CStr(g(i, 1)))), "CRC32 Datei " & g(i, 1)
        End If
    Next i
End Sub

Private Sub TestExists()
    CaseName "FileExists"
    AssertTrue modFile.FileExists(DataPath("csv_utf8.csv")), "vorhandene Datei"
    AssertTrue Not modFile.FileExists(DataPath("gibt_es_nicht.csv")), "fehlende Datei"
    AssertTrue Not modFile.FileExists(RepoPath() & "\tests\data"), "Ordner ist keine Datei"
End Sub
