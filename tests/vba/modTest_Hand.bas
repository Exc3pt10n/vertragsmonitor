Attribute VB_Name = "modTest_Hand"
'==============================================================================
' Automatisierter Handtest Phase 7b (Listen, Ampeln, Konfiguration) - build/ANLEITUNG.md
'
' Start: Alt+F8 -> Test_Handtest (modTestRunner). Laeuft NUR in einer Kopie der Arbeitsmappe, weil er echte
' Tabellen aendert (Vertrag aktiv setzen, Parameter und Schwellwerte speichern, neu berechnen). Die Kopie wird
' danach ohne Speichern geschlossen und geloescht.
' Erwartungswerte werden aus den Daten der Mappe abgeleitet, nicht fest vorgegeben - der Test passt damit zu
' jeder Testmappe mit mindestens einem Vertrag, der am Datenstand laeuft.
'==============================================================================
Option Explicit

Private mD As Date

Public Sub RunTests()
    Dim vid As String
    If Not modTestRunner.IsHandtestCopy() Then
        Err.Raise vbObjectError + 960, "modTest_Hand", "Handtest nur in der Kopie (Test_Handtest starten)"
    End If
    modConfig.Reload
    modCalendar.Reset
    TestAusgangslage
    vid = TestVertragRot()
    If Len(vid) > 0 Then TestSchwellwert vid
    TestParameter
    TestKalender
    TestDatenstandManuell
    TestDatenschutz
End Sub

'------------------------------------------------------------------------------
' Hilfen
'------------------------------------------------------------------------------

Private Function TabZeilen(ByVal tableName As String) As Collection
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    Set TabZeilen = tb.RowObjects()
End Function

Private Function RowById(ByVal tableName As String, ByVal keyCol As String, ByVal id As String) As Object
    Dim x As Object
    For Each x In TabZeilen(tableName)
        If CStr(x.Item(keyCol)) = id Then
            Set RowById = x
            Exit Function
        End If
    Next x
End Function

Private Function RowCount(ByVal tableName As String) As Long
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    RowCount = tb.RowCount
End Function

Private Function Liste(ByVal sheetName As String, ByVal listName As String) As ListObject
    Set Liste = ThisWorkbook.Worksheets(sheetName).ListObjects(listName)
End Function

' Spalte einer Liste ueber den Text der Ueberschrift (SP_...)
Private Function Spalte(ByVal lo As ListObject, ByVal headerKey As String) As Long
    Dim j As Long, h As String
    h = modText.T(headerKey)
    For j = 1 To lo.ListColumns.Count
        If CStr(lo.HeaderRowRange.Cells(1, j).Value) = h Then
            Spalte = j
            Exit Function
        End If
    Next j
    AssertTrue False, "Spalte " & h & " fehlt in " & lo.Name
End Function

Private Function Zelle(ByVal lo As ListObject, ByVal r As Long, ByVal c As Long) As Variant
    Zelle = lo.DataBodyRange.Cells(r, c).Value
End Function

Private Function ZeileVon(ByVal lo As ListObject, ByVal id As String) As Long
    Dim r As Long
    For r = 1 To lo.ListRows.Count
        If CStr(Zelle(lo, r, 1)) = id Then
            ZeileVon = r
            Exit Function
        End If
    Next r
End Function

Private Function Ergebnis(ByVal vid As String, ByVal ind As String) As String
    Dim x As Object
    For Each x In TabZeilen(T_AMPEL_DETAIL)
        If CStr(x.Item(COL_VERTRAG_ID)) = vid And CStr(x.Item(COL_INDIKATOR)) = ind Then
            Ergebnis = CStr(x.Item(COL_ERGEBNIS))
            Exit Function
        End If
    Next x
End Function

Private Sub Neuberechnen()
    Dim msg As String
    msg = modCalc.Recalculate()
    AssertTrue Len(msg) > 0, "Neuberechnung liefert eine Meldung"
    mD = modCalc.CurrentDatenstand()
End Sub

Private Function Offen() As Object
    Set Offen = CreateObject("Scripting.Dictionary")
    Offen.CompareMode = vbTextCompare
End Function

'------------------------------------------------------------------------------
' Schritte
'------------------------------------------------------------------------------

' Schritt 1/2/4: Neuberechnung, L_Vertraege, L_ImportHistorie
Private Sub TestAusgangslage()
    Dim lo As ListObject, r As Long, k As Object, cA As Long, c As Long, kz As Object, x As Object, n As Long
    Dim tb As clsTable
    CaseName "Handtest Ausgangslage"
    Neuberechnen
    Note "Datenstand " & Format$(mD, "dd.mm.yyyy") & ", " & RowCount(T_VERTRAG) & " Vertraege"
    Set lo = Liste(modListen.SHEET_L_VERTRAG, modListen.LIST_VERTRAG)
    AssertEqual RowCount(T_VERTRAG), lo.ListRows.Count, "L_Vertraege: eine Zeile je Vertrag"
    If lo.ListRows.Count = 0 Then
        Note "keine Vertraege - Listenpruefung uebersprungen"
        Exit Sub
    End If
    AssertTrue InStr(CStr(ThisWorkbook.Worksheets(modListen.SHEET_L_VERTRAG).Range("A2").Value), _
                     Format$(mD, "dd.mm.yyyy")) > 0, "L_Vertraege Zeile 2 nennt den Datenstand"
    cA = Spalte(lo, "SP_AMPEL")
    Set kz = CreateObject("Scripting.Dictionary")
    For Each x In TabZeilen(T_KENNZAHL)
        Set kz(CStr(x.Item(COL_VERTRAG_ID))) = x
    Next x
    For r = 1 To lo.ListRows.Count
        If kz.Exists(CStr(Zelle(lo, r, 1))) Then
            Set k = kz(CStr(Zelle(lo, r, 1)))
            AssertEqual modListen.AmpelText(k.Item(COL_AMPEL)), CStr(Zelle(lo, r, cA)), "Ampel " & CStr(Zelle(lo, r, 1))
            n = n + 1
        End If
    Next r
    AssertEqual kz.Count, n, "alle berechneten Vertraege in L_Vertraege"
    AssertEqual 4, lo.ListColumns(cA).DataBodyRange.FormatConditions.Count, "Ampelfarben (bedingte Formatierung)"
    c = Spalte(lo, "SP_RATE_FC")
    AssertEqual "0.0000", CStr(lo.ListColumns(c).DataBodyRange.Cells(1, 1).NumberFormat), "Rate mit 4 Nachkommastellen"
    c = Spalte(lo, "SP_RESTREICHWEITE")
    AssertTrue InStr(lo.ListColumns(c).DataBodyRange.Cells(1, 1).NumberFormat, "> 60") > 0, "Restreichweite > 60"

    CaseName "Handtest Importhistorie"
    Set lo = Liste(modListen.SHEET_L_IMPORT, modListen.LIST_IMPORT)
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    AssertEqual tb.RowCount, lo.ListRows.Count, "L_ImportHistorie: eine Zeile je Import"
    If tb.RowCount > 0 Then
        AssertEqual CStr(tb.Value(tb.RowCount, COL_IMPORT_ID)), CStr(Zelle(lo, 1, 1)), "neuester Import oben"
    End If
End Sub

' Schritt 3: Vertrag aktiv, Verlaengerungsbedarf JA, Entscheidung ueberfaellig -> rot; Risiken, Auslauf, MA, Snapshot
Private Function TestVertragRot() As String
    Dim x As Object, vid As String, tb As clsTable, r As Long, kuend As Long, k As Object, lo As ListObject
    Dim zr As Long, score As Double, maxScore As Double, i As Long, cS As Long, cE As Long, z As Object
    Dim m As Object, ok As Boolean
    CaseName "Handtest Vertrag rot"
    ' Vertrag, der am Datenstand laeuft
    For Each x In TabZeilen(T_KENNZAHL)
        If VarType(x.Item(COL_START)) = vbDate And VarType(x.Item(COL_ENDE)) = vbDate Then
            If x.Item(COL_START) <= mD And x.Item(COL_ENDE) > mD Then
                vid = CStr(x.Item(COL_VERTRAG_ID))
                Exit For
            End If
        End If
    Next x
    If Len(vid) = 0 Then
        Note "kein Vertrag laeuft am Datenstand - Schritte Vertrag rot und Schwellwert uebersprungen"
        Exit Function
    End If
    Note "Testvertrag " & vid

    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    tb.BuildIndex COL_VERTRAG_ID
    r = tb.FindRow(vid)
    kuend = CLng(tb.Value(r, COL_ENDE) - mD) + 30     ' Entscheidungstermin mind. 30 Tage vor dem Datenstand
    tb.SetValue r, COL_STATUS, "AKTIV"
    tb.SetValue r, COL_VERL_BEDARF, "JA"
    tb.SetValue r, COL_KUEND_FRIST_TAGE, kuend
    tb.Flush
    Neuberechnen

    Set k = RowById(T_KENNZAHL, COL_VERTRAG_ID, vid)
    AssertEqual "ROT", CStr(k.Item(COL_AMPEL)), "Gesamtampel rot"
    AssertEqual "ROT", Ergebnis(vid, "ENTSCHEIDUNG"), "Indikator Entscheidung rot"
    AssertTrue k.Item(COL_ENTSCHEIDUNG_BIS) < mD, "Entscheidungstermin vor dem Datenstand"
    AssertTrue k.Item(COL_RISIKO_SCORE) >= 3000000, "Risiko-Score >= 3.000.000"
    AssertTrue InStr(CStr(k.Item(COL_AMPEL_GRUND)), Format$(k.Item(COL_ENTSCHEIDUNG_BIS), "dd.mm.yyyy")) > 0, _
               "Begruendung nennt den Entscheidungstermin"

    ' L_Risiken: Vertrag enthalten, Reihenfolge nach Score absteigend, Rang 1..n
    Set lo = Liste(modListen.SHEET_L_RISIKEN, modListen.LIST_RISIKEN)
    zr = ZeileVon(lo, vid)
    AssertTrue zr > 0, "L_Risiken enthaelt den Vertrag"
    If zr > 0 Then AssertEqual modListen.AmpelText("ROT"), CStr(Zelle(lo, zr, Spalte(lo, "SP_AMPEL"))), "L_Risiken Ampel rot"
    cS = Spalte(lo, "SP_RISIKO_SCORE")
    For Each x In TabZeilen(T_KENNZAHL)
        Select Case CStr(x.Item(COL_AMPEL))
            Case "ROT", "GELB", "GRAU"
                If x.Item(COL_RISIKO_SCORE) > maxScore Then maxScore = x.Item(COL_RISIKO_SCORE)
                i = i + 1
        End Select
    Next x
    AssertEqual i, lo.ListRows.Count, "L_Risiken: alle roten/gelben/grauen Vertraege"
    AssertEqual maxScore, Zelle(lo, 1, cS), "L_Risiken: hoechster Score oben"
    ok = True
    For i = 2 To lo.ListRows.Count
        If Zelle(lo, i, cS) > Zelle(lo, i - 1, cS) Then ok = False
        If Zelle(lo, i, Spalte(lo, "SP_RANG")) <> i Then ok = False
    Next i
    AssertTrue ok, "L_Risiken absteigend sortiert, Rang fortlaufend"

    ' L_Auslauf
    Set lo = Liste(modListen.SHEET_L_AUSLAUF, modListen.LIST_AUSLAUF)
    zr = ZeileVon(lo, vid)
    AssertTrue zr > 0, "L_Auslauf enthaelt den Vertrag"
    If zr > 0 Then
        AssertEqual modText.T("LST_UEBERFAELLIG"), CStr(Zelle(lo, zr, Spalte(lo, "SP_ENTSCHEIDUNG"))), "Entscheidung ueberfaellig"
        AssertEqual CLng(k.Item(COL_ENTSCHEIDUNG_BIS) - mD), Zelle(lo, zr, Spalte(lo, "SP_TAGE_ENTSCHEIDUNG")), _
                    "Tage bis Entscheidung"
        AssertEqual modText.T("LST_JA"), CStr(Zelle(lo, zr, Spalte(lo, "SP_VERLAENGERUNG"))), "Verlaengerung vermutlich"
    End If
    cE = Spalte(lo, "SP_ENDE")
    ok = True
    For i = 2 To lo.ListRows.Count
        If Zelle(lo, i, cE) < Zelle(lo, i - 1, cE) Then ok = False
    Next i
    AssertTrue ok, "L_Auslauf nach Ende sortiert"

    ' Mitarbeiter mit aktiver Zuordnung am Datenstand: rot (sofern bewertet)
    For Each z In TabZeilen(T_ZUORDNUNG)
        If CStr(z.Item(COL_VERTRAG_ID)) = vid And Not (VarType(z.Item(COL_AKTIV)) = vbBoolean And z.Item(COL_AKTIV) = False) Then
            If ZuAm(z, mD) Then
                Set m = RowById(T_MA_KENNZAHL, COL_MA_ID, CStr(z.Item(COL_MA_ID)))
                If Not m Is Nothing Then
                    If Len(CStr(m.Item(COL_AMPEL))) > 0 Then
                        AssertEqual "ROT", CStr(m.Item(COL_AMPEL)), "Mitarbeiterampel " & CStr(z.Item(COL_MA_ID))
                    End If
                End If
            End If
        End If
    Next z
    ' Snapshot des Datenstands mit Ampel
    ok = False
    For Each x In TabZeilen(T_SNAPSHOT)
        If CStr(x.Item(COL_VERTRAG_ID)) = vid And VarType(x.Item(COL_DATENSTAND)) = vbDate Then
            If x.Item(COL_DATENSTAND) = mD Then ok = (CStr(x.Item(COL_AMPEL)) = "ROT")
        End If
    Next x
    AssertTrue ok, "Snapshot zum Datenstand mit Ampel rot"
    TestVertragRot = vid
End Function

Private Function ZuAm(ByVal z As Object, ByVal d As Date) As Boolean
    ZuAm = True
    If VarType(z.Item(COL_GUELTIG_AB)) = vbDate Then
        If z.Item(COL_GUELTIG_AB) > d Then ZuAm = False
    End If
    If VarType(z.Item(COL_GUELTIG_BIS)) = vbDate Then
        If z.Item(COL_GUELTIG_BIS) < d Then ZuAm = False
    End If
End Function

' Schritt 6: Rot-Schwelle Entscheidung unter die Ueberfaelligkeit -> Indikator gelb (wirkt nach Neuberechnung)
Private Sub TestSchwellwert(ByVal vid As String)
    Dim k As Object, ueber As Long, o As Object, errs As Collection, w As Variant, n0 As Long
    CaseName "Handtest Schwellwert"
    Set k = RowById(T_KENNZAHL, COL_VERTRAG_ID, vid)
    ueber = CLng(mD - k.Item(COL_ENTSCHEIDUNG_BIS))
    AssertTrue Len(modKonfiguration.ParseSchwelle(True, "30", "50", "<=", w)) > 0, "Gelb < Rot bei <= abgelehnt"
    AssertEqual "", modKonfiguration.ParseSchwelle(True, "30", CStr(-(ueber + 10)), "<=", w), "neue Rot-Schwelle gueltig"
    n0 = RowCount(T_AENDERUNG)
    Set o = Offen()
    o(modKonfiguration.SchwelleKey("ENTSCHEIDUNG", "")) = w
    Set errs = modKonfiguration.SaveSchwellen(o)
    AssertEqual 0, errs.Count, "Schwellwert gespeichert"
    AssertTrue RowCount(T_AENDERUNG) > n0, "Aenderungsprotokoll ergaenzt"
    AssertEqual "ROT", Ergebnis(vid, "ENTSCHEIDUNG"), "vor der Neuberechnung unveraendert"
    Neuberechnen
    AssertEqual "GELB", Ergebnis(vid, "ENTSCHEIDUNG"), "nach der Neuberechnung gelb (" & ueber & " Tage ueberfaellig)"
End Sub

' Schritt 5: Forecastgewichte nur gemeinsam aenderbar, Protokoll, gesperrte Parameter
Private Sub TestParameter()
    Dim g3 As Double, g6 As Double, o As Object, errs As Collection, n0 As Long, w As Variant
    CaseName "Handtest Parameter"
    modConfig.Reload
    g3 = modConfig.GetNum("FC_GEWICHT_3M")
    g6 = modConfig.GetNum("FC_GEWICHT_6M")
    If g3 < 0.1 Then
        Note "FC_GEWICHT_3M < 0,1 - Gewichtstest uebersprungen"
    Else
        n0 = RowCount(T_AENDERUNG)
        Set o = Offen()
        o("FC_GEWICHT_3M") = g3 - 0.1
        Set errs = modKonfiguration.SaveParameter(o)
        AssertEqual 1, errs.Count, "ein Gewicht allein: Summe <> 1 abgelehnt"
        AssertEqual g3, modConfig.GetNum("FC_GEWICHT_3M"), "nichts gespeichert"
        AssertEqual n0, RowCount(T_AENDERUNG), "kein Protokolleintrag"
        o("FC_GEWICHT_6M") = g6 + 0.1
        Set errs = modKonfiguration.SaveParameter(o)
        AssertEqual 0, errs.Count, "beide Gewichte gemeinsam gespeichert"
        AssertEqual g3 - 0.1, modConfig.GetNum("FC_GEWICHT_3M"), "neuer Wert wirksam"
        AssertEqual n0 + 2, RowCount(T_AENDERUNG), "zwei Protokolleintraege"
    End If
    AssertTrue Len(modKonfiguration.ParseParameter("SCHEMA_VERSION", "NUM", "1", w)) > 0, "SCHEMA_VERSION gesperrt"
    AssertTrue Len(modKonfiguration.ParseParameter("BUNDESLAND", "TEXT", "XX", w)) > 0, "Bundesland XX abgelehnt"
    AssertTrue Len(modKonfiguration.ParseParameter("FC_MIN_MONATE_IST", "NUM", modUI.FormatUserNumber(2.5, 1), w)) > 0, _
               "Mindestmonate 2,5 abgelehnt"
End Sub

' Faktor 24.12. aendern -> vorhandene Feiertagszeilen und Kalender
Private Sub TestKalender()
    Dim alt As Double, neu As Double, o As Object, errs As Collection, x As Object, n As Long, ok As Boolean
    Dim heiligabend As Date
    CaseName "Handtest Kalenderfaktor"
    alt = modConfig.GetNum("KAL_FAKTOR_24_12", 0.5)
    If alt = 0.25 Then neu = 0.75 Else neu = 0.25
    Set o = Offen()
    o("KAL_FAKTOR_24_12") = neu
    Set errs = modKonfiguration.SaveParameter(o)
    AssertEqual 0, errs.Count, "Faktor gespeichert"
    ok = True
    For Each x In TabZeilen(T_FEIERTAG)
        If IsDate(x.Item(COL_DATUM)) Then
            If Month(CDate(x.Item(COL_DATUM))) = 12 And Day(CDate(x.Item(COL_DATUM))) = 24 Then
                n = n + 1
                If Abs(CDbl(x.Item(COL_FAKTOR)) - neu) > 0.000001 Then ok = False
            End If
        End If
    Next x
    AssertTrue n > 0, "Feiertagszeilen 24.12. vorhanden"
    AssertTrue ok, "alle 24.12.-Zeilen mit neuem Faktor"
    ' naechster Heiligabend an einem Werktag
    heiligabend = DateSerial(Year(mD), 12, 24)
    Do While Weekday(heiligabend, vbMonday) > 5
        heiligabend = DateSerial(Year(heiligabend) + 1, 12, 24)
    Loop
    modCalendar.Reset
    modCalendar.InitFromTable
    AssertEqual 1 - neu, modCalendar.Arbeitstage(heiligabend, heiligabend), _
                "Arbeitstag " & Format$(heiligabend, "dd.mm.yyyy") & " = 1 - Faktor"
End Sub

' DATENSTAND_MANUELL setzen -> Monatsende des Datums; danach alten Wert wiederherstellen
Private Sub TestDatenstandManuell()
    Dim o As Object, errs As Collection, vorher As Date, w As Variant, alt As Variant
    CaseName "Handtest Datenstand manuell"
    vorher = modCalc.CurrentDatenstand()
    alt = modConfig.GetValue("DATENSTAND_MANUELL", Empty)
    Set o = Offen()
    AssertEqual "", modKonfiguration.ParseParameter("DATENSTAND_MANUELL", "TEXT", _
                    modUI.FormatUserDate(DateSerial(Year(vorher), Month(vorher) - 1, 15)), w), "Datum gueltig"
    o("DATENSTAND_MANUELL") = w
    Set errs = modKonfiguration.SaveParameter(o)
    AssertEqual 0, errs.Count, "gespeichert"
    AssertEqual DateSerial(Year(vorher), Month(vorher), 0), modCalc.CurrentDatenstand(), "Monatsende des Datums"
    Set o = Offen()
    o("DATENSTAND_MANUELL") = alt
    Set errs = modKonfiguration.SaveParameter(o)
    AssertEqual 0, errs.Count, "alter Wert wiederhergestellt"
    AssertEqual vorher, modCalc.CurrentDatenstand(), "wieder wie vorher"
End Sub

' Datenschutzschalter: interne Mitarbeiter ohne Ampel
Private Sub TestDatenschutz()
    Dim o As Object, errs As Collection, x As Object, nIntern As Long, ok As Boolean
    CaseName "Handtest Datenschutzschalter"
    Set o = Offen()
    o("INTERN_PERSONENBEZUG") = False
    Set errs = modKonfiguration.SaveParameter(o)
    AssertEqual 0, errs.Count, "Schalter gespeichert"
    Neuberechnen
    ok = True
    For Each x In TabZeilen(T_MA_KENNZAHL)
        If UCase$(CStr(x.Item(COL_MA_ART))) = "INTERN" Then
            nIntern = nIntern + 1
            If Len(CStr(x.Item(COL_AMPEL))) > 0 Then ok = False
        End If
    Next x
    AssertTrue ok, "interne Mitarbeiter ohne Ampel"
    Note "Datenschutz: " & nIntern & " interne Mitarbeiter in R_MaKennzahl"
End Sub
