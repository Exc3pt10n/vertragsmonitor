Attribute VB_Name = "modImport"
'==============================================================================
' modImport - Allgemeiner Importrahmen (docs Kap. 11/12, Spezifikation:
' tools/reference_import_flm.py)
'
'   1. Datei lesen               modFile.ReadTable -> 2D-Array
'   2. Spaltenzuordnung laden    LoadMapping(Importtyp) aus tbl_ImportMapping
'   3. Kopfzeile finden          FindHeaderRow (Titelzeilen darueber sind erlaubt)
'   4. Spalten zuordnen          BuildColumnMap (Ueberschrift ohne Gross-/Kleinschreibung)
'   5. Zeilen einlesen           ExtractRecords -> Datensaetze (clsRow) + Meldungen
'   6. Historie schreiben        WriteHistory (tbl_Import, tbl_ImportFehler)
'
' Mapping-Eintrag: Array(ZIELFELD, Alternativen() normalisiert, PFLICHT As Boolean, FORMAT)
'==============================================================================
Option Explicit

Private Const MAX_HEADER_SCAN As Long = 30

Public Function LoadMapping(ByVal importTyp As String) As Collection
    Dim tb As clsTable, r As Long, res As Collection, alts As Variant, i As Long
    Set res = New Collection
    Set tb = New clsTable
    tb.Init T_IMPORTMAPPING
    tb.Load
    For r = 1 To tb.RowCount
        If StrComp(CStr(tb.Value(r, COL_IMPORT_TYP)), importTyp, vbTextCompare) = 0 Then
            alts = Split(CStr(tb.Value(r, COL_QUELLSPALTE)), "|")
            For i = LBound(alts) To UBound(alts)
                alts(i) = NormHeader(alts(i))
            Next i
            res.Add Array(UCase$(Trim$(CStr(tb.Value(r, COL_ZIELFELD)))), alts, (tb.Value(r, COL_PFLICHT) = True), _
                          UCase$(Trim$(CStr(tb.Value(r, COL_FORMAT)))))
        End If
    Next r
    Set LoadMapping = res
End Function

' Ueberschrift vergleichbar machen: getrimmt, Kleinbuchstaben, Mehrfach-Leerzeichen zu einem
Public Function NormHeader(ByVal v As Variant) As String
    Dim s As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    s = Replace(CStr(v), ChrW$(160), " ")
    s = Replace(s, vbTab, " ")
    s = Trim$(s)
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    NormHeader = LCase$(s)
End Function

' Zeile (1-basiert im Array) der Kopfzeile: erste Zeile, in der mindestens die Haelfte
' der Pflichtfelder erkannt wird. 0 = nicht gefunden.
Public Function FindHeaderRow(ByVal data As Variant, ByVal mapping As Collection) As Long
    Dim r As Long, c As Long, names As Object, m As Variant, req As Long, hits As Long, lastRow As Long
    If IsEmpty(data) Then Exit Function
    lastRow = UBound(data, 1)
    If lastRow > MAX_HEADER_SCAN Then lastRow = MAX_HEADER_SCAN
    For Each m In mapping
        If m(2) Then req = req + 1
    Next m
    If req = 0 Then Exit Function
    For r = 1 To lastRow
        Set names = CreateObject("Scripting.Dictionary")
        For c = 1 To UBound(data, 2)
            names(NormHeader(data(r, c))) = True
        Next c
        hits = 0
        For Each m In mapping
            If m(2) Then
                If AnyAlternative(names, m(1)) Then hits = hits + 1
            End If
        Next m
        If hits * 2 >= req Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r
End Function

Private Function AnyAlternative(ByVal names As Object, ByVal alts As Variant) As Boolean
    Dim i As Long
    For i = LBound(alts) To UBound(alts)
        If Len(alts(i)) > 0 Then
            If names.Exists(alts(i)) Then
                AnyAlternative = True
                Exit Function
            End If
        End If
    Next i
End Function

' ZIELFELD -> Spaltennummer (erste passende Spalte; bei doppelten Ueberschriften die erste)
Public Function BuildColumnMap(ByVal data As Variant, ByVal headerRow As Long, ByVal mapping As Collection) As Object
    Dim d As Object, m As Variant, c As Long, i As Long, alts As Variant
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = vbTextCompare
    For Each m In mapping
        alts = m(1)
        For c = 1 To UBound(data, 2)
            For i = LBound(alts) To UBound(alts)
                If Len(alts(i)) > 0 And NormHeader(data(headerRow, c)) = alts(i) Then
                    If Not d.Exists(m(0)) Then d.Add m(0), c
                End If
            Next i
            If d.Exists(m(0)) Then Exit For
        Next c
    Next m
    Set BuildColumnMap = d
End Function

Public Function MissingRequired(ByVal colMap As Object, ByVal mapping As Collection) As Collection
    Dim res As Collection, m As Variant
    Set res = New Collection
    For Each m In mapping
        If m(2) And Not colMap.Exists(m(0)) Then res.Add CStr(m(0))
    Next m
    Set MissingRequired = res
End Function

' Text aus einer Zelle: ganze Zahlen ohne Nachkommastellen (Personalnummer 90000001 statt 90000001,0)
Public Function TextValue(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Or IsNull(v) Then Exit Function
    If VarType(v) <> vbString And IsNumeric(v) And VarType(v) <> vbBoolean Then
        If CDbl(v) = Fix(CDbl(v)) Then
            TextValue = Format$(CDbl(v), "0")
        Else
            TextValue = Trim$(Str$(v))
        End If
    ElseIf VarType(v) = vbDate Then
        TextValue = Format$(v, "dd.mm.yyyy")
    Else
        TextValue = modParse.NormText(v)
    End If
End Function

' Wert gemaess FORMAT umwandeln. Leer -> Empty (ok). Unlesbar -> ok = False.
Public Function ParseField(ByVal raw As Variant, ByVal fmt As String, ByRef ok As Boolean) As Variant
    Dim d As Date, x As Double
    ok = True
    If IsError(raw) Then
        ok = False
        Exit Function
    End If
    If modParse.IsBlank(raw) Then
        If Left$(fmt, 5) = "DATUM" Or Left$(fmt, 4) = "ZAHL" Then
            ParseField = Empty
        Else
            ParseField = ""
        End If
        Exit Function
    End If
    If Left$(fmt, 5) = "DATUM" Then
        Select Case modParse.NormText(raw)
            Case "00.00.0000", "0", "00000000"      ' SAP-Leerdatum
                ParseField = Empty
                Exit Function
        End Select
        If modParse.TryParseDate(raw, fmt, d) Then ParseField = d Else ok = False
    ElseIf Left$(fmt, 4) = "ZAHL" Then
        If modParse.TryParseNumber(raw, fmt, x) Then ParseField = x Else ok = False
    Else
        ParseField = TextValue(raw)
    End If
End Function

' Liest die Datenzeilen unter der Kopfzeile. firstExcelRow = Excel-Zeile der ersten Arrayzeile.
' Zeilen mit fehlendem oder unlesbarem Pflichtfeld werden nicht uebernommen (Meldung FEHLER); ein unlesbares
' optionales Feld bleibt leer (Meldung WARNUNG). SAP-Leerdatum 00.00.0000 gilt als leer.
' Datensaetze sind clsRow (Zugriff ueber .Item) und enthalten zusaetzlich "_ROW" (Excel-Zeile).
Public Function ExtractRecords(ByVal data As Variant, ByVal headerRow As Long, ByVal firstExcelRow As Long, _
                               ByVal colMap As Object, ByVal mapping As Collection, ByVal plan As clsImportPlan) As Collection
    Dim res As Collection, r As Long, c As Long, m As Variant, rec As clsRow, bad As Boolean, idx As Object, vals() As Variant
    Dim excelRow As Long, raw As Variant, v As Variant, ok As Boolean, blank As Boolean, feld As String

    Set res = New Collection
    ' Feldindex einmal fuer alle Zeilen: zugeordnete Zielfelder + "_ROW" (Exists = Spalte vorhanden)
    Set idx = CreateObject("Scripting.Dictionary")
    idx.CompareMode = vbTextCompare
    For Each m In mapping
        If colMap.Exists(CStr(m(0))) And Not idx.Exists(CStr(m(0))) Then idx.Add CStr(m(0)), idx.Count
    Next m
    idx.Add "_ROW", idx.Count
    For r = headerRow + 1 To UBound(data, 1)
        blank = True
        For c = 1 To UBound(data, 2)
            If Not modParse.IsBlank(data(r, c)) Then
                blank = False
                Exit For
            End If
        Next c
        If Not blank Then
            excelRow = firstExcelRow + r - 1
            plan.RowsRead = plan.RowsRead + 1
            ReDim vals(0 To idx.Count - 1)
            vals(idx("_ROW")) = excelRow
            bad = False
            For Each m In mapping
                feld = CStr(m(0))
                If colMap.Exists(feld) Then
                    raw = data(r, colMap(feld))
                    v = ParseField(raw, CStr(m(3)), ok)
                    If Not ok And m(2) Then
                        plan.AddMessage excelRow, feld, TextValue(raw), "FEHLER", modText.T("IMP_WERT_UNGUELTIG", feld, TextValue(raw))
                        bad = True
                    ElseIf Not ok Then
                        ' optionales Feld unlesbar: Zeile bleibt, Feld leer
                        plan.AddMessage excelRow, feld, TextValue(raw), "WARNUNG", _
                                        modText.T("IMP_WERT_UNGUELTIG_OPT", feld, TextValue(raw))
                    ElseIf m(2) And (IsEmpty(v) Or CStr(v) = "") Then
                        plan.AddMessage excelRow, feld, "", "FEHLER", modText.T("IMP_PFLICHT_FEHLT", feld)
                        bad = True
                    Else
                        vals(idx(feld)) = v
                    End If
                End If
            Next m
            If Not bad Then
                Set rec = New clsRow
                rec.InitValues idx, vals
                res.Add rec
                plan.RowsOk = plan.RowsOk + 1
            End If
        End If
    Next r
    Set ExtractRecords = res
End Function

'------------------------------------------------------------------------------
' Historie
'------------------------------------------------------------------------------

Public Function NewImportId() As String
    NewImportId = "I" & Format$(Now, "yyyymmdd-hhnnss")
End Function

' Liefert "IMPORT_ID am Datum", wenn eine Datei mit derselben Pruefsumme schon importiert wurde.
Public Function AlreadyImported(ByVal hash As String) As String
    Dim tb As clsTable, r As Long
    If Len(hash) = 0 Then Exit Function
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    For r = tb.RowCount To 1 Step -1
        If CStr(tb.Value(r, COL_DATEI_HASH)) = hash And CStr(tb.Value(r, COL_STATUS)) <> "ABGEBROCHEN" Then
            AlreadyImported = modUI.FormatUserDate(tb.Value(r, COL_ZEITPUNKT)) & "|" & CStr(tb.Value(r, COL_IMPORT_ID))
            Exit Function
        End If
    Next r
End Function

Public Sub WriteHistory(ByVal importId As String, ByVal importTyp As String, ByVal path As String, _
                        ByVal hash As String, ByVal plan As clsImportPlan, ByVal status As String)
    Dim tb As clsTable, tbF As clsTable, r As Long, m As Variant
    Set tb = New clsTable
    tb.Init T_IMPORT
    tb.Load
    r = tb.AddRow
    tb.SetValue r, COL_IMPORT_ID, importId
    tb.SetValue r, COL_IMPORT_TYP, importTyp
    tb.SetValue r, COL_ZEITPUNKT, Now
    tb.SetValue r, COL_BENUTZER, modApp.CurrentUser()
    tb.SetValue r, COL_DATEINAME, Mid$(path, InStrRev(path, "\") + 1)
    On Error Resume Next
    tb.SetValue r, COL_DATEIGROESSE, FileLen(path)
    tb.SetValue r, COL_DATEI_AENDERUNG, FileDateTime(path)
    On Error GoTo 0
    tb.SetValue r, COL_DATEI_HASH, hash
    tb.SetValue r, COL_ZEILEN_GELESEN, plan.RowsRead
    tb.SetValue r, COL_ZEILEN_NEU, plan.CountAll("NEU")
    tb.SetValue r, COL_ZEILEN_GEAENDERT, plan.CountAll("AENDERN")
    tb.SetValue r, COL_ZEILEN_FEHLER, plan.ErrorRows()
    tb.SetValue r, COL_STATUS, status
    tb.SetValue r, COL_BEMERKUNG, plan.MessageCount("WARNUNG") & " Hinweise"
    If plan.Stats.Exists("IMPORT") Then
        ' Periodenersatz (CATS)
        tb.SetValue r, COL_PERIODE_VON, plan.PeriodeVon
        tb.SetValue r, COL_PERIODE_BIS, plan.PeriodeBis
        tb.SetValue r, COL_ZEILEN_NEU, plan.Stats("IMPORT")
        tb.SetValue r, COL_ZEILEN_ERSETZT, plan.Stats("ERSETZT")
        tb.SetValue r, COL_ZEILEN_OFFEN, plan.Stats("OFFEN")
        tb.SetValue r, COL_STD_GESAMT, plan.Stats("STD_NEU")
        tb.SetValue r, COL_STD_ZUGEORDNET, plan.Stats("STD_ZUGEORDNET")
    End If
    tb.Flush

    If plan.Meldungen.Count = 0 Then Exit Sub
    Set tbF = New clsTable
    tbF.Init T_IMPORTFEHLER
    tbF.Load
    For Each m In plan.Meldungen
        r = tbF.AddRow
        tbF.SetValue r, COL_IMPORT_ID, importId
        If IsNumeric(m(0)) And Not IsEmpty(m(0)) Then tbF.SetValue r, COL_ZEILE, CLng(m(0))
        tbF.SetValue r, COL_FELD, CStr(m(1))
        tbF.SetValue r, COL_WERT, CStr(m(2))
        tbF.SetValue r, COL_SCHWERE, CStr(m(3))
        tbF.SetValue r, COL_MELDUNG, CStr(m(4))
    Next m
    tbF.Flush
End Sub
