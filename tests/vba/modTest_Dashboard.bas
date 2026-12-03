Attribute VB_Name = "modTest_Dashboard"
'==============================================================================
' Test Management-Dashboard (Phase 8a): Formelergebnisse gegen tests/golden/dashboard.csv
' (tools/reference_dashboard.py).
'
' Laeuft NUR in der Kopie der Arbeitsmappe (Test_Handtest), weil er die Ergebnistabellen, tbl_Vertrag und
' tbl_Snapshot mit den Testdaten (tests/data/calc_*.csv) ueberschreibt. Danach rechnet Excel die Dashboard-
' Formeln; geprueft werden Kennzahlen, Toplisten und Diagrammdaten fuer mehrere Filtereinstellungen.
'==============================================================================
Option Explicit

Private Const D_STAND As Date = #9/30/2026#
Private mWs As Worksheet

Public Sub RunTests()
    Dim g As Variant
    If Not modTestRunner.IsHandtestCopy() Then
        Err.Raise vbObjectError + 961, "modTest_Dashboard", "Dashboard-Test nur in der Kopie (Test_Handtest starten)"
    End If
    modCalendar.InitGenerated "NW", 0.5, 0.5
    CaseName "Dashboard Testdaten laden"
    modConfig.SetValue "INTERN_PERSONENBEZUG", True     ' der Handtest schaltet ihn vorher aus
    LadeTestdaten
    modDashboard.BuildManagement
    Set mWs = ThisWorkbook.Worksheets(modDashboard.SHEET_DB_MANAGEMENT)
    g = modFile.ReadCsvFile(RepoPath() & "\tests\golden\dashboard.csv", ";", "utf-8")
    Pruefe g, "ALLE", "", "", ""
    Pruefe g, "ART_ANUE", "EXTERN_ANUE", "", ""
    Pruefe g, "LIEF_L2", "", "L2", ""
    Pruefe g, "VERANTW_ZWEI", "", "", "Herr Zwei"
    Pruefe g, "DL_EINS", "EXTERN_DL", "", "Frau Eins"
    Pruefe g, "VERANTW_DREI", "", "", "Frau Drei"     ' Vertragsverantwortlicher vor Projektverantwortlichem
    Formeln
    ' Phase 8b: Vertrags- und Projekt-Dashboard
    modDashboard.BuildVertrag
    modDashboard.BuildProjekt
    Dim x As Variant
    For Each x In Array("C01", "C06", "C07", "C22")
        PruefeVertrag g, CStr(x)
    Next x
    For Each x In Array("PRJ1", "PRJ2")
        PruefeProjekt g, CStr(x)
    Next x
    FormelnBlatt modDashboard.SHEET_DB_VERTRAG, modDashboard.NAME_V_SEL, "C01", 4
    FormelnBlatt modDashboard.SHEET_DB_PROJEKT, modDashboard.NAME_P_SEL, "PRJ1", 2
    ' Phase 8c: Mitarbeiter-Dashboard
    modDashboard.BuildMitarbeiter
    For Each x In Array("M1", "M3", "M5")
        PruefeMitarbeiter g, CStr(x)
    Next x
    FormelnBlatt modDashboard.SHEET_DB_MITARBEITER, modDashboard.NAME_A_SEL, "M1", 1
    Datenschutz
    modCalendar.Reset
End Sub

' Testdaten wie modTest_Ampel rechnen und mit modCalc.WriteAll in die Tabellen schreiben
Private Sub LadeTestdaten()
    Dim inp As Object, res As Object, det As Object
    Set inp = modTest_Calc.CalcInputs(CreateObject("Scripting.Dictionary"))
    Set res = modCalc.CalcAll(inp, D_STAND)
    Set det = modAmpel.Apply(inp, res, D_STAND, modTest_Ampel.Schwellen(), True)
    ErsetzeTabelle T_VERTRAG, modTest_Calc.Records("vertrag")
    ErsetzeTabelle T_SNAPSHOT, modTest_Calc.Records("snapshot")
    ErsetzeTabelle T_KONDITION, modTest_Calc.Records("kondition")
    ErsetzeTabelle T_FORECASTOVERRIDE, modTest_Calc.Records("fcoverride")
    ErsetzeTabelle T_ZUORDNUNG, modTest_Calc.Records("zuordnung")
    ErsetzeTabelle T_MITARBEITER, modTest_Calc.Records("mitarbeiter")
    CaseName "Dashboard Testdaten laden: Ergebnisse schreiben (WriteAll)"
    modCalc.WriteAll res, det, D_STAND
    AssertEqual res("VERTRAG").Count, RowCountOf(T_KENNZAHL), "Kennzahlen geschrieben"
End Sub

Private Sub ErsetzeTabelle(ByVal tableName As String, ByVal recs As Collection)
    Dim tb As clsTable, rec As Object, r As Long, f As Variant
    CaseName "Dashboard Testdaten laden: " & tableName     ' bei Abbruch steht die Tabelle im Protokoll
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    tb.Clear
    For Each rec In recs
        r = tb.AddRow
        For Each f In rec.Keys
            If tb.HasColumn(CStr(f)) Then tb.SetValue r, CStr(f), rec(f)
        Next f
    Next rec
    tb.Flush
End Sub

Private Function RowCountOf(ByVal tableName As String) As Long
    Dim tb As clsTable
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    RowCountOf = tb.RowCount
End Function

Private Function NameRange(ByVal nm As String) As Range
    Set NameRange = ThisWorkbook.Names(nm).RefersToRange
End Function

' Ueberlaufbereich einer Ankerzelle (eine Zelle, wenn kein Ueberlauf)
Private Function Spill(ByVal addr As String) As Range
    If mWs.Range(addr).HasSpill Then Set Spill = mWs.Range(addr).SpillingToRange Else Set Spill = mWs.Range(addr)
End Function

Private Sub Pruefe(ByVal g As Variant, ByVal variante As String, ByVal art As String, ByVal lief As String, _
                   ByVal verantw As String)
    Dim i As Long, typ As String, key As String, feld As String, wert As String, actual As Variant, n As Long
    CaseName "Dashboard " & variante
    NameRange("DB_M_F_ART").Value = art
    NameRange("DB_M_F_LIEF").Value = lief
    NameRange("DB_M_F_VERANTW").Value = verantw
    Application.Calculate
    For i = 2 To UBound(g, 1)
        If CStr(g(i, 2)) = variante Then
            typ = CStr(g(i, 1))
            key = CStr(g(i, 3))
            feld = CStr(g(i, 4))
            wert = CStr(g(i, 5))
            Select Case typ
                Case "KPI"
                    actual = NameRange("DB_M_K_" & key).Value
                    modTest_Calc.CompareValue wert, actual, variante & " " & key
                Case "COUNT_TOP_RISIKO": AssertEqual CLng(wert), TopAnzahl("DB_M_TOP_RISIKO", 1, 10), variante & " Anzahl Top-Risiken"
                Case "COUNT_TOP_DELTA": AssertEqual CLng(wert), TopAnzahl("DB_M_TOP_DELTA", 0, 5), variante & " Anzahl Top-Veraenderung"
                Case "COUNT_TOP_KOSTEN": AssertEqual CLng(wert), TopAnzahl("DB_M_TOP_KOSTEN", 0, 5), variante & " Anzahl Top-Kosten"
                Case "TOP_RISIKO": AssertEqual wert, CStr(NameRange("DB_M_TOP_RISIKO").Offset(CLng(key) - 1, 1).Value), _
                                               variante & " Top-Risiko " & key
                Case "TOP_DELTA": AssertEqual wert, CStr(NameRange("DB_M_TOP_DELTA").Offset(CLng(key) - 1, 0).Value), _
                                              variante & " Top-Veraenderung " & key
                Case "TOP_KOSTEN": AssertEqual wert, CStr(NameRange("DB_M_TOP_KOSTEN").Offset(CLng(key) - 1, 0).Value), _
                                               variante & " Top-Kosten " & key
                Case "COUNT_CHART_ART": AssertEqual CLng(wert), Kategorien("P5"), variante & " Anzahl Vertragsarten"
                Case "CHART_ART"
                    actual = Diagrammwert("P5", key, Spalte(feld))
                    modTest_Calc.CompareValue wert, actual, variante & " Ampel " & key & " " & feld
                Case "COUNT_CHART_PROJ": AssertEqual CLng(wert), Kategorien("V5"), variante & " Anzahl Projekte"
                Case "CHART_PROJ"
                    actual = Diagrammwert("V5", key, IIf(feld = "BUDGET", 1, 2))
                    modTest_Calc.CompareValue wert, actual, variante & " Projekt " & key & " " & feld
                Case "COUNT_VERLAUF": AssertEqual CLng(wert), Kategorien("Z5"), "Anzahl Datenstaende im Verlauf"
                Case "VERLAUF"
                    actual = Diagrammwert("Z5", key, IIf(feld = "FC", 1, 2))
                    modTest_Calc.CompareValue wert, actual, "Verlauf " & key & " " & feld
            End Select
            n = n + 1
        End If
    Next i
    Note variante & ": " & n & " Referenzwerte geprueft"
End Sub

Private Function Spalte(ByVal feld As String) As Long
    Select Case feld
        Case "ROT": Spalte = 1
        Case "GELB": Spalte = 2
        Case "GRAU": Spalte = 3
        Case Else: Spalte = 4
    End Select
End Function

' Zeilen einer Topliste (Spalte idOffset relativ zur Ankerzelle); "keine" = 0
Private Function TopAnzahl(ByVal nm As String, ByVal idOffset As Long, ByVal maxN As Long) As Long
    Dim r As Range, i As Long
    Set r = NameRange(nm)
    If CStr(r.Value) = modText.T("DB_KEINE") Then Exit Function
    For i = 0 To maxN - 1
        If Len(CStr(r.Offset(i, idOffset).Value)) > 0 Then TopAnzahl = TopAnzahl + 1
    Next i
End Function

' Anzahl Kategorien eines Diagramms ("-" = keine)
Private Function Kategorien(ByVal anchor As String) As Long
    Dim r As Range
    Set r = Spill(anchor)
    If r.Rows.Count = 1 Then
        If IsError(r.Cells(1, 1).Value) Then Exit Function
        If CStr(r.Cells(1, 1).Value) = "-" Then Exit Function
    End If
    Kategorien = r.Rows.Count
End Function

' Wert der Kategorie key (Text oder ISO-Datum) in der Spalte abstand rechts der Kategorien
Private Function Diagrammwert(ByVal anchor As String, ByVal key As String, ByVal abstand As Long) As Variant
    Dim r As Range, i As Long, v As Variant, k As String
    Set r = Spill(anchor)
    For i = 1 To r.Rows.Count
        v = r.Cells(i, 1).Value
        If IsError(v) Then
            k = ""
        ElseIf VarType(v) = vbDate Then
            k = Format$(v, "yyyy-mm-dd")
        ElseIf Len(key) = 10 And Mid$(key, 5, 1) = "-" And IsNumeric(v) And Not IsEmpty(v) Then
            k = Format$(CDate(v), "yyyy-mm-dd")    ' Datum ohne Datumsformat
        Else
            k = CStr(v)
        End If
        If k = key Then
            Diagrammwert = r.Cells(i, 1).Offset(0, abstand).Value
            If IsError(Diagrammwert) Then Diagrammwert = Empty   ' #NV = Punkt wird nicht gezeichnet
            Exit Function
        End If
    Next i
    Diagrammwert = "(Kategorie fehlt)"
End Function

' Keine Formel des Dashboards darf einen Fehlerwert liefern
Private Sub Formeln()
    Dim c As Range, nErr As Long, fehler As String
    CaseName "Dashboard Formeln"
    NameRange("DB_M_F_ART").Value = ""
    NameRange("DB_M_F_LIEF").Value = ""
    NameRange("DB_M_F_VERANTW").Value = ""
    Application.Calculate
    For Each c In mWs.UsedRange
        If IsError(c.Value) Then
            nErr = nErr + 1
            If nErr <= 5 Then fehler = fehler & " " & c.Address(False, False)
        End If
    Next c
    AssertEqual 0, nErr, "Fehlerwerte in Zellen:" & fehler
    AssertEqual 3, mWs.ChartObjects.Count, "drei Diagramme"
End Sub

'------------------------------------------------------------------------------
' Phase 8b
'------------------------------------------------------------------------------

' Zeilen einer Tabelle im Dashboard (Ueberlauf ab Ankerzelle); "keine" = 0
Private Function TabAnzahl(ByVal nm As String) As Long
    Dim r As Range
    Set r = NameRange(nm)
    If IsError(r.Value) Then Exit Function
    If CStr(r.Value) = modText.T("DB_KEINE") Or Len(CStr(r.Value)) = 0 Then Exit Function
    If r.HasSpill Then TabAnzahl = r.SpillingToRange.Rows.Count Else TabAnzahl = 1
End Function

Private Function Feldwert(ByVal nm As String) As Variant
    Feldwert = NameRange(nm).Value
    If IsError(Feldwert) Then Feldwert = "(Fehler)"
End Function

Private Sub PruefeVertrag(ByVal g As Variant, ByVal vid As String)
    Dim i As Long, typ As String, key As String, feld As String, wert As String, n As Long, actual As Variant
    CaseName "Vertrags-Dashboard " & vid
    Set mWs = ThisWorkbook.Worksheets(modDashboard.SHEET_DB_VERTRAG)
    modDashboard.SetAuswahl modDashboard.NAME_V_SEL, vid
    Application.Calculate
    For i = 2 To UBound(g, 1)
        If CStr(g(i, 2)) = vid And Left$(CStr(g(i, 1)), 4) = "DBV_" Then
            typ = CStr(g(i, 1))
            key = CStr(g(i, 3))
            feld = CStr(g(i, 4))
            wert = CStr(g(i, 5))
            Select Case typ
                Case "DBV_KPI"
                    modTest_Calc.CompareValue wert, Feldwert("DB_V_K_" & key), vid & " " & key
                Case "DBV_COUNT"
                    Select Case key
                        Case "BURN": actual = Kategorien("P5")
                        Case "AMPEL": actual = TabAnzahl("DB_V_TAB_AMPEL")
                        Case "KOND": actual = TabAnzahl("DB_V_TAB_KOND")
                        Case "JAHR": actual = TabAnzahl("DB_V_TAB_JAHR")
                        Case "MJ": actual = TabAnzahl("DB_V_TAB_MJ")
                        Case Else: actual = Kategorien("Z5")
                    End Select
                    AssertEqual CLng(wert), actual, vid & " Anzahl " & key
                Case "DBV_BURN"
                    actual = Diagrammwert("P5", key, BurnSpalte(feld))
                    modTest_Calc.CompareValue wert, actual, vid & " Burn-up " & key & " " & feld
                Case "DBV_JAHR"
                    actual = Diagrammwert("AG5", key, JahrSpalte(feld))
                    modTest_Calc.CompareValue wert, actual, vid & " Jahresverlauf " & key & " " & feld
                Case "DBV_SNAP"
                    actual = Diagrammwert("Z5", key, IIf(feld = "FC", 1, 2))
                    modTest_Calc.CompareValue wert, actual, vid & " Prognoseverlauf " & key & " " & feld
            End Select
            n = n + 1
        End If
    Next i
    Note "Vertrag " & vid & ": " & n & " Referenzwerte geprueft"
End Sub

Private Function JahrSpalte(ByVal feld As String) As Long
    Select Case feld
        Case "ISTKUM": JahrSpalte = 1
        Case "FCKUM": JahrSpalte = 2
        Case "FC4KUM": JahrSpalte = 3
        Case "ZIEL": JahrSpalte = 4
        Case "SOLL": JahrSpalte = 5
    End Select
End Function

Private Function BurnSpalte(ByVal feld As String) As Long
    Select Case feld
        Case "ISTKUM": BurnSpalte = 1
        Case "FCKUM": BurnSpalte = 2
        Case "MIN": BurnSpalte = 3
        Case "MAX": BurnSpalte = 4
        Case Else: BurnSpalte = 5
    End Select
End Function

Private Sub PruefeProjekt(ByVal g As Variant, ByVal pid As String)
    Dim i As Long, typ As String, key As String, feld As String, wert As String, n As Long, actual As Variant
    CaseName "Projekt-Dashboard " & pid
    Set mWs = ThisWorkbook.Worksheets(modDashboard.SHEET_DB_PROJEKT)
    modDashboard.SetAuswahl modDashboard.NAME_P_SEL, pid
    Application.Calculate
    For i = 2 To UBound(g, 1)
        If CStr(g(i, 2)) = pid And Left$(CStr(g(i, 1)), 4) = "DBP_" Then
            typ = CStr(g(i, 1))
            key = CStr(g(i, 3))
            feld = CStr(g(i, 4))
            wert = CStr(g(i, 5))
            Select Case typ
                Case "DBP_KPI"
                    modTest_Calc.CompareValue wert, Feldwert("DB_P_K_" & key), pid & " " & key
                Case "DBP_COUNT"
                    If key = "VERTRAG" Then actual = TabAnzahl("DB_P_TAB_VERTRAG") Else actual = Kategorien("V5")
                    AssertEqual CLng(wert), actual, pid & " Anzahl " & key
                Case "DBP_VERTRAG"
                    AssertEqual wert, CStr(NameRange("DB_P_TAB_VERTRAG").Offset(CLng(key) - 1, 1).Value), _
                                pid & " Vertrag Rang " & key
                Case "DBP_VERLAUF"
                    actual = Diagrammwert("V5", key, IIf(feld = "ISTKUM", 1, 2))
                    modTest_Calc.CompareValue wert, actual, pid & " Verlauf " & key & " " & feld
            End Select
            n = n + 1
        End If
    Next i
    Note "Projekt " & pid & ": " & n & " Referenzwerte geprueft"
End Sub

' Sichtbarer Bereich (Spalten A..M) ohne Fehlerwerte; Diagrammanzahl
Private Sub FormelnBlatt(ByVal sheetName As String, ByVal selName As String, ByVal sel As String, ByVal nCharts As Long)
    Dim ws As Worksheet, c As Range, nErr As Long, fehler As String
    CaseName "Formeln " & sheetName
    Set ws = ThisWorkbook.Worksheets(sheetName)
    modDashboard.SetAuswahl selName, sel
    Application.Calculate
    For Each c In Intersect(ws.UsedRange, ws.Range("A:M"))
        If IsError(c.Value) Then
            nErr = nErr + 1
            If nErr <= 5 Then fehler = fehler & " " & c.Address(False, False)
        End If
    Next c
    AssertEqual 0, nErr, sheetName & ": Fehlerwerte in Zellen:" & fehler
    AssertEqual nCharts, ws.ChartObjects.Count, sheetName & ": Diagramme"
    ' leere Auswahl: keine Fehler in den sichtbaren Spalten
    modDashboard.SetAuswahl selName, ""
    Application.Calculate
    nErr = 0
    fehler = ""
    For Each c In Intersect(ws.UsedRange, ws.Range("A:M"))
        If IsError(c.Value) Then
            nErr = nErr + 1
            If nErr <= 5 Then fehler = fehler & " " & c.Address(False, False)
        End If
    Next c
    AssertEqual 0, nErr, sheetName & " ohne Auswahl: Fehlerwerte in Zellen:" & fehler
End Sub

'------------------------------------------------------------------------------
' Phase 8c
'------------------------------------------------------------------------------

Private Sub PruefeMitarbeiter(ByVal g As Variant, ByVal ma As String)
    Dim i As Long, typ As String, key As String, feld As String, wert As String, n As Long, actual As Variant
    CaseName "Mitarbeiter-Dashboard " & ma
    Set mWs = ThisWorkbook.Worksheets(modDashboard.SHEET_DB_MITARBEITER)
    modDashboard.SetAuswahl modDashboard.NAME_A_SEL, ma     ' Drilldown-Form: nur die ID
    Application.Calculate
    For i = 2 To UBound(g, 1)
        If CStr(g(i, 2)) = ma And Left$(CStr(g(i, 1)), 4) = "DBM_" Then
            typ = CStr(g(i, 1))
            key = CStr(g(i, 3))
            feld = CStr(g(i, 4))
            wert = CStr(g(i, 5))
            Select Case typ
                Case "DBM_KPI"
                    modTest_Calc.CompareValue wert, Feldwert("DB_A_K_" & key), ma & " " & key
                Case "DBM_COUNT"
                    Select Case key
                        Case "VERTRAG": actual = TabAnzahl("DB_A_TAB_VERTRAG")
                        Case "GANTT": actual = GanttEinsen()
                        Case Else: actual = Kategorien("P5")
                    End Select
                    AssertEqual CLng(wert), actual, ma & " Anzahl " & key
                Case "DBM_VERTRAG"
                    AssertEqual wert, CStr(NameRange("DB_A_TAB_VERTRAG").Offset(CLng(key) - 1, 0).Value), _
                                ma & " Vertrag Rang " & key
                Case "DBM_MONAT"
                    actual = Diagrammwert("P5", key, IIf(feld = "IST", 1, 2))
                    modTest_Calc.CompareValue wert, actual, ma & " Monat " & key & " " & feld
            End Select
            n = n + 1
        End If
    Next i
    Note "Mitarbeiter " & ma & ": " & n & " Referenzwerte geprueft"
End Sub

Private Function GanttEinsen() As Long
    Dim r As Range, c As Range
    Set r = NameRange("DB_A_TAB_GANTT")
    If Not r.HasSpill Then Exit Function
    For Each c In r.SpillingToRange
        If Not IsError(c.Value) Then
            If CStr(c.Value) = "1" Then GanttEinsen = GanttEinsen + 1
        End If
    Next c
End Function

' Datenschutzschalter aus: interne Mitarbeiter (M3) weder in der Auswahl noch per eingetippter ID sichtbar
Private Sub Datenschutz()
    Dim r As Range, c As Range, gefunden As Boolean
    CaseName "Mitarbeiter-Dashboard Datenschutz"
    Set mWs = ThisWorkbook.Worksheets(modDashboard.SHEET_DB_MITARBEITER)
    modConfig.SetValue "INTERN_PERSONENBEZUG", False
    modDashboard.SetAuswahl modDashboard.NAME_A_SEL, "M3"
    Application.Calculate
    AssertEqual "", CStr(NameRange("DB_A_ID").Value), "interne ID gesperrt"
    AssertEqual "", CStr(Feldwert("DB_A_K_NAME")), "kein Name"
    AssertEqual 0, TabAnzahl("DB_A_TAB_VERTRAG"), "keine Vertraege"
    Set r = Spill("AD5")
    For Each c In r
        If InStr(CStr(c.Value), "(M3)") > 0 Then gefunden = True
    Next c
    AssertTrue Not gefunden, "M3 nicht in der Auswahlliste"
    modConfig.SetValue "INTERN_PERSONENBEZUG", True
    Application.Calculate
    AssertEqual "M3", CStr(NameRange("DB_A_ID").Value), "Schalter an: sichtbar"
End Sub
