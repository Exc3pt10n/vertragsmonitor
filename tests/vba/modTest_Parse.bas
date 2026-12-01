Attribute VB_Name = "modTest_Parse"
'==============================================================================
' Tests fuer modParse (Zahlen, Datum, Normalisierung)
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestNumbers
    TestDates
    TestNormalisation
End Sub

Private Sub Num(ByVal inputValue As Variant, ByVal fmt As String, ByVal expectOk As Boolean, _
                Optional ByVal expected As Double = 0)
    Dim ok As Boolean, res As Double, label As String
    label = "Zahl '" & CStr(inputValue) & "' (" & fmt & ")"
    CaseName label
    ok = modParse.TryParseNumber(inputValue, fmt, res)
    AssertEqual expectOk, ok, label & " erkannt"
    If expectOk And ok Then AssertEqual expected, res, label & " Wert"
End Sub

Private Sub Dat(ByVal inputValue As Variant, ByVal fmt As String, ByVal expectOk As Boolean, _
                Optional ByVal expected As Date = 0)
    Dim ok As Boolean, res As Date, label As String
    label = "Datum '" & CStr(inputValue) & "' (" & fmt & ")"
    CaseName label
    ok = modParse.TryParseDate(inputValue, fmt, res)
    AssertEqual expectOk, ok, label & " erkannt"
    If expectOk And ok Then AssertEqual expected, res, label & " Wert"
End Sub

Private Sub TestNumbers()
    Num "1.234,56", "ZAHL_DE", True, 1234.56
    Num "7,50", "ZAHL_DE", True, 7.5
    Num "120,00-", "ZAHL_SAP", True, -120
    Num "-3,5", "ZAHL_DE", True, -3.5
    Num "1.234", "ZAHL_DE", True, 1234
    Num "7.5", "ZAHL_DE", True, 7.5
    Num "1,234.56", "ZAHL_EN", True, 1234.56
    Num "1.234.567,8", "", True, 1234567.8
    Num "1,5", "", True, 1.5
    Num "1,234,567", "", True, 1234567
    Num " 8 ", "", True, 8
    Num ChrW$(160) & "42,0", "ZAHL_DE", True, 42
    Num "+5", "", True, 5
    Num 3.25, "ZAHL_DE", True, 3.25
    Num "12.34.5", "ZAHL_DE", False
    Num "1.23,4", "ZAHL_DE", False
    Num "abc", "", False
    Num "", "", False
    Num "-", "", False
    Num "1,2,3", "ZAHL_DE", False
End Sub

Private Sub TestDates()
    Dat "31.12.2026", "DATUM_DE", True, DateSerial(2026, 12, 31)
    Dat "1.2.26", "", True, DateSerial(2026, 2, 1)
    Dat "1.2.99", "", True, DateSerial(1999, 2, 1)
    Dat "20261231", "DATUM_SAP", True, DateSerial(2026, 12, 31)
    Dat "2026-12-31", "", True, DateSerial(2026, 12, 31)
    Dat "01.12.2026 00:00:00", "", True, DateSerial(2026, 12, 1)
    Dat DateSerial(2026, 5, 4), "", True, DateSerial(2026, 5, 4)
    Dat 46000, "", True, CDate(46000)
    Dat "31.02.2026", "", False
    Dat "13.13.2026", "", False
    Dat "x", "", False
    Dat "", "", False
    Dat "2026.12.31", "", False
End Sub

Private Sub TestNormalisation()
    CaseName "NormKey"
    AssertEqual "12345", modParse.NormKey("00012345"), "fuehrende Nullen"
    AssertEqual "12345", modParse.NormKey(12345#), "Zahl"
    AssertEqual "0", modParse.NormKey("0000"), "nur Nullen"
    AssertEqual "P-0001", modParse.NormKey("P-0001"), "kein reiner Ziffernschluessel"
    AssertEqual "AB", modParse.NormKey(" AB "), "Leerzeichen"
    AssertEqual "", modParse.NormKey(Empty), "leer"
    CaseName "NormText"
    AssertEqual "a b", modParse.NormText(ChrW$(160) & "a" & vbTab & "b "), "Leer- und Tabzeichen"
    CaseName "IsBlank"
    AssertTrue modParse.IsBlank("  "), "nur Leerzeichen"
    AssertTrue Not modParse.IsBlank("0"), "Null ist nicht leer"
End Sub
