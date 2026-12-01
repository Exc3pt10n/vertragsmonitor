Attribute VB_Name = "modTest_Uebernahme"
'==============================================================================
' Tests fuer modUebernahme (Spaltenzuordnung, Mischen, Policy) - ohne Arbeitsmappen und Tabellen.
' Den Ablauf mit einer echten alten Datei prueft der Handtest (build/ANLEITUNG.md, Datenuebernahme).
'==============================================================================
Option Explicit

Public Sub RunTests()
    TestPolicy
    TestMapRows
    TestMerge
    TestNormWert
End Sub

Private Sub TestPolicy()
    CaseName "Uebernahme Policy"
    AssertEqual modUebernahme.POL_KOPIE, modUebernahme.Policy(T_VERTRAG), "Vertraege kopieren"
    AssertEqual modUebernahme.POL_KOPIE, modUebernahme.Policy(T_JAHRESZIEL), "Jahresziele kopieren"
    AssertEqual modUebernahme.POL_KOPIE, modUebernahme.Policy(T_CATS), "CATS kopieren"
    AssertEqual modUebernahme.POL_KOPIE, modUebernahme.Policy(T_SNAPSHOT), "Snapshots kopieren (Historie)"
    AssertEqual modUebernahme.POL_KOPIE, modUebernahme.Policy(T_AENDERUNG), "Aenderungsprotokoll kopieren"
    AssertEqual modUebernahme.POL_MISCHEN, modUebernahme.Policy(T_CONFIG), "Konfiguration mischen"
    AssertEqual modUebernahme.POL_NEU, modUebernahme.Policy(T_KENNZAHL), "Kennzahlen neu berechnen"
    AssertEqual modUebernahme.POL_NEU, modUebernahme.Policy(T_TEXT), "Texte aus dem Repository"
    AssertEqual modUebernahme.POL_NEU, modUebernahme.Policy(T_IMPORTMAPPING), "Mapping aus dem Repository"
    AssertEqual modUebernahme.POL_NEU, modUebernahme.Policy(T_SPERRE), "Sperre nicht uebernehmen"
End Sub

Private Sub TestMapRows()
    Dim hdr() As Variant, src() As Variant, res As Variant, dropped As String, n As Long, fehler As Long
    CaseName "Uebernahme Spaltenzuordnung"
    ReDim hdr(1 To 3)
    ReDim src(1 To 4, 1 To 3)
    hdr(1) = "VERTRAG_ID": hdr(2) = "ALT_FELD": hdr(3) = "budget_pt"
    src(1, 1) = "V1": src(1, 2) = "x": src(1, 3) = 10
    src(2, 1) = Empty: src(2, 2) = "": src(2, 3) = Empty          ' leere Zeile: entfaellt
    src(3, 1) = "V2": src(3, 2) = "y": src(3, 3) = 20
    src(4, 1) = "V3": src(4, 2) = "z": src(4, 3) = CVErr(2042)     ' #NV -> leer
    res = modUebernahme.MapRows(hdr, src, 4, Array("VERTRAG_ID", "BUDGET_PT", "NEU_FELD"), dropped, n, fehler)
    AssertEqual 3, n, "Zeilen ohne Leerzeile"
    AssertEqual 1, fehler, "ein Fehlerwert"
    AssertTrue IsEmpty(res(3, 2)), "Fehlerwert geleert"
    AssertEqual 3, UBound(res, 2), "Zielspalten"
    AssertEqual "V2", CStr(res(2, 1)), "Spalte per Name"
    AssertEqual 20, res(2, 2), "Gross-/Kleinschreibung egal"
    AssertTrue IsEmpty(res(1, 3)), "neue Spalte leer"
    AssertEqual "ALT_FELD", dropped, "entfallene Spalte gemeldet"
    res = modUebernahme.MapRows(hdr, Empty, 0, Array("VERTRAG_ID"), dropped, n)
    AssertEqual 1, UBound(res, 1), "leere Quelle: eine leere Zeile"
End Sub

Private Sub TestMerge()
    Dim tgt() As Variant, src() As Variant, res As Variant, n As Long
    CaseName "Uebernahme Mischen"
    ReDim tgt(1 To 3, 1 To 3)
    ReDim src(1 To 3, 1 To 3)
    ' Ziel = neue Vorgaben: Schluessel, Wert, Beschreibung
    tgt(1, 1) = "A": tgt(1, 2) = 1: tgt(1, 3) = "neu A"
    tgt(2, 1) = "SCHEMA_VERSION": tgt(2, 2) = 11: tgt(2, 3) = "neu S"
    tgt(3, 1) = "NEUER_PARAM": tgt(3, 2) = 5: tgt(3, 3) = "neu N"
    src(1, 1) = "a": src(1, 2) = 7: src(1, 3) = "alt A"
    src(2, 1) = "SCHEMA_VERSION": src(2, 2) = 9: src(2, 3) = "alt S"
    src(3, 1) = "VERALTET": src(3, 2) = 3: src(3, 3) = "alt V"
    res = modUebernahme.MergeRows(tgt, 3, src, 3, 3, Array(1), Array(2), False, False, ",SCHEMA_VERSION,", n)
    AssertEqual 3, n, "Konfiguration: keine veralteten Parameter anhaengen"
    AssertEqual 7, res(1, 2), "Wert aus alt"
    AssertEqual "neu A", CStr(res(1, 3)), "Beschreibung bleibt neu"
    AssertEqual 11, res(2, 2), "SCHEMA_VERSION bleibt neu"
    AssertEqual 5, res(3, 2), "neuer Parameter bleibt"
    res = modUebernahme.MergeRows(tgt, 3, src, 3, 3, Array(1), Array(2), True, True, "", n)
    AssertEqual 4, n, "Nummernkreis: unbekannter Schluessel angehaengt"
    AssertEqual 7, res(1, 2), "Maximum 7 statt 1"
    AssertEqual 11, res(2, 2), "Maximum 11 statt 9"
    AssertEqual "VERALTET", CStr(res(4, 1)), "angehaengte Zeile"
    src(3, 1) = ""
    res = modUebernahme.MergeRows(tgt, 3, src, 3, 3, Array(1), Array(2), True, True, "", n)
    AssertEqual 3, n, "leerer Schluessel wird nicht angehaengt"
End Sub

Private Sub TestNormWert()
    Dim ok As Boolean
    CaseName "Uebernahme Typumwandlung"
    AssertEqual 1234.5, modUebernahme.NormWert("1.234,5", "ZAHL", ok), "Zahl als Text"
    AssertTrue ok, "Zahl ok"
    AssertEqual 17, modUebernahme.NormWert("17", "GANZZAHL", ok), "LETZTE_NR als Text"
    AssertEqual #3/31/2026#, modUebernahme.NormWert("31.03.2026", "DATUM", ok), "Datum als Text"
    AssertEqual True, modUebernahme.NormWert("WAHR", "BOOL", ok), "Wahrheitswert als Text"
    AssertEqual "0012345", modUebernahme.NormWert("0012345", "TEXT", ok), "Text bleibt Text"
    modUebernahme.NormWert "abc", "ZAHL", ok
    AssertTrue Not ok, "nicht umwandelbar gemeldet"
    AssertTrue IsEmpty(modUebernahme.NormWert("  ", "ZAHL", ok)), "Leertext wird leer"
End Sub
