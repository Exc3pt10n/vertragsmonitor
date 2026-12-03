Attribute VB_Name = "modUebernahme"
'==============================================================================
' modUebernahme - Datenuebernahme aus einer aelteren Version der Arbeitsmappe (Update-Weg, docs Kap. 20.4a)
'
' Ablauf: neue Version per Build erzeugen (ohne Daten), oeffnen, Startseite "Daten aus alter Version" -> alte
' Datei waehlen. Die alte Datei wird als Kopie im TEMP-Ordner schreibgeschuetzt und ohne Makros geoeffnet; jede
' Tabelle wird spaltenweise ueber den Spaltennamen uebernommen und nach dem Spaltentyp der neuen Version
' umgewandelt (Zahl/Datum/Wahrheitswert als Text -> Wert).
'
' Regeln je Tabelle (Policy):
'   KOPIE  : gepflegte Daten und Historie (alle D_-Tabellen, Feiertage, Saison, Importhistorie, Importfehler,
'            Aenderungsprotokoll, Benutzer, Snapshots) - Inhalt wird ersetzt
'   LOG    : tbl_Log - alte Zeilen, danach die Zeilen der neuen Mappe (Build, Uebernahme)
'   MISCHEN: tbl_Config (Wert aus alt, neue Parameter bleiben, SCHEMA_VERSION neu), tbl_Schwellwert (Aktiv/Gelb/Rot
'            aus alt, eigene Zeilen aus alt ergaenzt), tbl_Nummernkreis (hoechste LETZTE_NR)
'   NEU    : Ergebnis-Tabellen (werden neu berechnet), Texte, Import-Mapping (aus dem Repository), Sperre
' Danach: fehlende Feiertage erzeugen, CATS neu zuordnen (baut tbl_CATS_Monat neu auf) und neu berechnen.
'==============================================================================
Option Explicit

Public Const POL_KOPIE As String = "KOPIE"
Public Const POL_LOG As String = "LOG"
Public Const POL_MISCHEN As String = "MISCHEN"
Public Const POL_NEU As String = "NEU"

Private mBericht As Collection      ' Berichtszeilen; ins Log erst nach der Uebernahme von tbl_Log

Public Function Policy(ByVal tableName As String) As String
    Select Case tableName
        Case T_FEIERTAG, T_SAISON, T_IMPORT, T_IMPORTFEHLER, T_AENDERUNG, T_BENUTZER, T_SNAPSHOT
            Policy = POL_KOPIE
        Case T_LOG
            Policy = POL_LOG
        Case T_CONFIG, T_SCHWELLWERT, T_NUMMERNKREIS
            Policy = POL_MISCHEN
        Case Else
            If Left$(modSchema.TableSheet(tableName), 2) = "D_" Then Policy = POL_KOPIE Else Policy = POL_NEU
    End Select
End Function

'------------------------------------------------------------------------------
' Reine Funktionen (testbar ohne Arbeitsmappe)
'------------------------------------------------------------------------------

' Ordnet Quellzeilen den Zielspalten ueber den Spaltennamen zu (Gross-/Kleinschreibung egal).
' srcHdr: 1-basiertes 1D-Array der Quellspalten; src: 2D (1..n, 1..Quellspalten); tgtCols: Array der Zielspalten.
' Vollstaendig leere Zeilen und Excel-Fehlerwerte (-> leer) werden ausgelassen bzw. bereinigt.
' Rueckgabe 2D (1..max(nOut,1), 1..Zielspalten); nOut = uebernommene Zeilen; dropped = Quellspalten ohne Ziel;
' fehler = Anzahl bereinigter Fehlerwerte.
Public Function MapRows(ByVal srcHdr As Variant, ByVal src As Variant, ByVal n As Long, ByVal tgtCols As Variant, _
                        ByRef dropped As String, ByRef nOut As Long, Optional ByRef fehler As Long) As Variant
    Dim m As Long, j As Long, i As Long, k As Long, srcIdx() As Long, res() As Variant, used() As Boolean
    Dim leer As Boolean, v As Variant
    m = UBound(tgtCols) - LBound(tgtCols) + 1
    ReDim srcIdx(1 To m)
    ReDim used(LBound(srcHdr) To UBound(srcHdr))
    For j = 1 To m
        For k = LBound(srcHdr) To UBound(srcHdr)
            If StrComp(CStr(srcHdr(k)), CStr(tgtCols(LBound(tgtCols) + j - 1)), vbTextCompare) = 0 Then
                srcIdx(j) = k
                used(k) = True
                Exit For
            End If
        Next k
    Next j
    dropped = ""
    For k = LBound(srcHdr) To UBound(srcHdr)
        If Not used(k) And Len(CStr(srcHdr(k))) > 0 Then
            If Len(dropped) > 0 Then dropped = dropped & ", "
            dropped = dropped & CStr(srcHdr(k))
        End If
    Next k
    If n < 1 Then ReDim res(1 To 1, 1 To m) Else ReDim res(1 To n, 1 To m)
    nOut = 0
    fehler = 0
    For i = 1 To n
        leer = True
        For k = LBound(srcHdr) To UBound(srcHdr)
            v = src(i, k)
            If IsError(v) Then
                leer = False
            ElseIf Not IsEmpty(v) Then
                If Len(CStr(v)) > 0 Then leer = False
            End If
            If Not leer Then Exit For
        Next k
        If Not leer Then
            nOut = nOut + 1
            For j = 1 To m
                If srcIdx(j) > 0 Then
                    v = src(i, srcIdx(j))
                    If IsError(v) Then
                        fehler = fehler + 1
                    Else
                        res(nOut, j) = v
                    End If
                End If
            Next j
        End If
    Next i
    MapRows = res
End Function

' Wandelt einen Wert in den Spaltentyp der neuen Version (nur Texte; Zahlen/Datum/Boolean bleiben).
' ok = False, wenn ein nicht leerer Text nicht umgewandelt werden konnte (Wert bleibt dann Text).
Public Function NormWert(ByVal v As Variant, ByVal typ As String, ByRef ok As Boolean) As Variant
    Dim x As Double, d As Date, s As String
    ok = True
    NormWert = v
    If VarType(v) <> vbString Then Exit Function
    s = Trim$(v)
    If Len(s) = 0 Then
        NormWert = Empty
        Exit Function
    End If
    Select Case typ
        Case "ZAHL", "GANZZAHL", "PROZENT"
            If modParse.TryParseNumber(s, "ZAHL_DE", x) Then NormWert = x Else ok = False
        Case "DATUM", "DATUMZEIT"
            If modParse.TryParseDate(s, "DATUM_DE", d) Then NormWert = d Else ok = False
        Case "BOOL"
            Select Case UCase$(s)
                Case "TRUE", "WAHR", "1", "JA", "X": NormWert = True
                Case "FALSE", "FALSCH", "0", "NEIN": NormWert = False
                Case Else: ok = False
            End Select
    End Select
End Function

' Mischt Quellzeilen (bereits auf die Zielspalten abgebildet) in die Zielzeilen.
' keyCols/valCols: 1-basierte Spaltenindizes. Gleicher Schluessel: valCols aus der Quelle uebernehmen
' (useMax: groesseren Zahlenwert), ausser der Schluessel steht in skipKeys (",KEY1,KEY2,"). Schluessel nur in der
' Quelle: anhaengen, wenn appendNew (leere Schluessel nie). Rueckgabe 2D (1..nOut, 1..Spalten).
Public Function MergeRows(ByVal tgt As Variant, ByVal nTgt As Long, ByVal src As Variant, ByVal nSrc As Long, _
                          ByVal nCols As Long, ByVal keyCols As Variant, ByVal valCols As Variant, _
                          ByVal useMax As Boolean, ByVal appendNew As Boolean, ByVal skipKeys As String, _
                          ByRef nOut As Long) As Variant
    Dim idx As Object, res() As Variant, i As Long, j As Long, r As Long, k As String, c As Variant
    Set idx = CreateObject("Scripting.Dictionary")
    ReDim res(1 To nTgt + nSrc + 1, 1 To nCols)
    For i = 1 To nTgt
        For j = 1 To nCols
            res(i, j) = tgt(i, j)
        Next j
        k = RowKey(tgt, i, keyCols)
        If Not idx.Exists(k) Then idx.Add k, i
    Next i
    nOut = nTgt
    For i = 1 To nSrc
        k = RowKey(src, i, keyCols)
        If idx.Exists(k) Then
            If InStr(1, skipKeys, "," & k & ",", vbTextCompare) = 0 Then
                r = idx(k)
                For Each c In valCols
                    If useMax Then
                        If modMaint.IsNumberValue(src(i, c)) Then
                            If Not modMaint.IsNumberValue(res(r, c)) Then
                                res(r, c) = src(i, c)
                            ElseIf src(i, c) > res(r, c) Then
                                res(r, c) = src(i, c)
                            End If
                        End If
                    Else
                        res(r, c) = src(i, c)
                    End If
                Next c
            End If
        ElseIf appendNew And Len(Replace(k, "|", "")) > 0 Then
            nOut = nOut + 1
            For j = 1 To nCols
                res(nOut, j) = src(i, j)
            Next j
            idx.Add k, nOut
        End If
    Next i
    MergeRows = res
End Function

Private Function RowKey(ByVal a As Variant, ByVal i As Long, ByVal keyCols As Variant) As String
    Dim c As Variant, s As String, first As Boolean, v As Variant
    first = True
    For Each c In keyCols
        If Not first Then s = s & "|"
        v = a(i, c)
        If Not IsError(v) Then s = s & UCase$(Trim$(CStr(v)))
        first = False
    Next c
    RowKey = s
End Function

'------------------------------------------------------------------------------
' Ablauf
'------------------------------------------------------------------------------

Public Sub Admin_DatenUebernehmen()
    Dim pfad As Variant, msg As String
    On Error GoTo EH
    If Not modSecurity.IsAdmin() Then
        MsgBox modText.T("UE_NUR_ADMIN"), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    If MsgBox(modText.T("UE_FRAGE"), vbQuestion + vbYesNo + vbDefaultButton2, modText.T("APP_TITEL")) <> vbYes Then Exit Sub
    pfad = Application.GetOpenFilename(modText.T("UE_FILTER"), , modText.T("UE_DATEI_WAEHLEN"))
    If VarType(pfad) = vbBoolean Then Exit Sub
    If StrComp(CStr(pfad), ThisWorkbook.FullName, vbTextCompare) = 0 Then
        MsgBox modText.T("UE_GLEICHE_DATEI"), vbExclamation, modText.T("APP_TITEL")
        Exit Sub
    End If
    msg = Uebernehmen(CStr(pfad))
    If Len(msg) > 0 Then modUI.ShowMeldung modText.T("UE_TITEL"), msg
    Exit Sub
EH:
    modErr.Handle "modUebernahme", "Admin_DatenUebernehmen"
End Sub

' Uebernimmt die Daten aus der Datei pfad; Rueckgabe: Bericht ("" = abgebrochen ohne Aenderung)
Public Function Uebernehmen(ByVal pfad As String) As String
    Dim wb As Workbook, kopie As String, sec As Long, secSet As Boolean, t As Variant, lo As ListObject
    Dim nr As Long, ds As String, gesperrt As Boolean, sicherung As String, zeile As Variant, calcMsg As String
    Dim dateiVersion As String, phase As Long, ext As String, p As Long, nDup As Long, bericht As String

    On Error GoTo EH
    Set mBericht = New Collection
    ' Sicherung vor der Sperre, damit die Sicherung keine Sperrzeile enthaelt
    sicherung = modFile.BackupWorkbook("vor-Uebernahme", modConfig.GetNum("SICHERUNG_ANZAHL", 10))
    If Len(sicherung) = 0 Then
        If MsgBox(modText.T("UE_OHNE_SICHERUNG"), vbExclamation + vbYesNo + vbDefaultButton2, _
                  modText.T("APP_TITEL")) <> vbYes Then Exit Function
        sicherung = modText.T("UE_KEINE_SICHERUNG")
    End If
    If Not modSperre.Setzen(modText.T("UE_TITEL")) Then Exit Function
    gesperrt = True
    modApp.BeginBulk modText.T("UE_LAEUFT")

    ' Phase 0: alte Datei oeffnen (noch nichts geaendert). Kopie mit eigenem Namen: Excel oeffnet keine zwei Mappen
    ' gleichen Namens; FileSystemObject kopiert auch eine geoeffnete Originaldatei, die unberuehrt bleibt.
    p = InStrRev(pfad, ".")
    If p > 0 Then ext = Mid$(pfad, p) Else ext = ".xlsm"
    kopie = Environ$("TEMP") & "\VM_Uebernahme_" & Format$(Now, "yyyymmdd_hhnnss") & ext
    CreateObject("Scripting.FileSystemObject").CopyFile pfad, kopie, True
    sec = Application.AutomationSecurity
    secSet = True
    Application.AutomationSecurity = 3          ' msoAutomationSecurityForceDisable: keine Makros der alten Datei
    Set wb = Workbooks.Open(Filename:=kopie, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.AutomationSecurity = sec
    secSet = False
    dateiVersion = AlteVersion(wb)
    If Not modMaint.IsNumberValue(Val(dateiVersion)) Or Val(dateiVersion) <= 0 Or Val(dateiVersion) > SCHEMA_VERSION Then
        If MsgBox(modText.T("UE_VERSION_FRAGE", dateiVersion, CStr(SCHEMA_VERSION)), _
                  vbExclamation + vbYesNo + vbDefaultButton2, modText.T("APP_TITEL")) <> vbYes Then
            wb.Close SaveChanges:=False
            Set wb = Nothing
            Kill kopie
            modApp.EndBulk
            modSperre.Loesen
            Exit Function
        End If
    End If

    ' Phase 1: Tabellen uebernehmen
    phase = 1
    For Each t In modSchema.AllTables()
        If Policy(CStr(t)) <> POL_NEU Then
            Set lo = FindLo(wb, CStr(t))
            If lo Is Nothing Then
                mBericht.Add modText.T("UE_TAB_FEHLT", CStr(t))
            Else
                mBericht.Add UebernimmTabelle(lo, CStr(t))
            End If
        End If
    Next t
    wb.Close SaveChanges:=False
    Set wb = Nothing
    On Error Resume Next
    Kill kopie
    On Error GoTo EH

    ' Phase 2: Folgearbeiten (Daten sind vollstaendig uebernommen - Fehler hier nur als Hinweis)
    phase = 2
    modConfig.Reload
    modCalendar.Reset
    modCalendar.EnsureHolidays Year(Date) - 3, Year(Date) + 5, "", nDup
    modCalendar.Reset
    modSecurity.Reset
    modApp.ApplySheetSettings
    zeile = modJahresziel.Migriere()
    If Len(zeile) > 0 Then mBericht.Add zeile
    For Each zeile In mBericht
        modLog.LogInfo "modUebernahme", "Uebernehmen", CStr(zeile)
    Next zeile
    ' CATS neu zuordnen baut tbl_CATS_Monat mit den Regeln der neuen Version auf und rechnet neu
    calcMsg = modImportCATS.Neuzuordnen()
    modListen.RefreshAll
    modListen.RefreshKlaerung
    modApp.EndBulk
    modSperre.Loesen
    gesperrt = False
    Uebernehmen = Berichtstext(pfad, dateiVersion, sicherung, calcMsg)
    modLog.LogInfo "modUebernahme", "Uebernehmen", "Datenuebernahme aus " & pfad & " abgeschlossen"
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    On Error Resume Next
    If secSet Then Application.AutomationSecurity = sec
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Len(kopie) > 0 Then Kill kopie
    modApp.EndBulk True
    If gesperrt Then modSperre.Loesen
    modLog.LogError "modUebernahme", "Uebernehmen", "Phase " & phase & ": " & ds, nr
    On Error GoTo 0
    Select Case phase
        Case 0
            Err.Raise nr, "modUebernahme.Uebernehmen", modText.T("UE_FEHLER_OHNE_AENDERUNG", ds)
        Case 1
            Err.Raise nr, "modUebernahme.Uebernehmen", modText.T("UE_FEHLER", ds, sicherung)
        Case Else
            ' Daten sind uebernommen: Bericht mit Hinweis statt Abbruch
            Uebernehmen = Berichtstext(pfad, dateiVersion, sicherung, modText.T("UE_FEHLER_NACHARBEIT", ds))
    End Select
End Function

Private Function Berichtstext(ByVal pfad As String, ByVal dateiVersion As String, ByVal sicherung As String, _
                              ByVal calcMsg As String) As String
    Dim s As String, zeile As Variant
    s = modText.T("UE_BERICHT_KOPF", pfad, dateiVersion, sicherung)
    For Each zeile In mBericht
        s = s & vbLf & CStr(zeile)
    Next zeile
    s = s & vbLf & vbLf & calcMsg
    If modSecurity.CurrentRole() <> "ADMIN" Then s = s & vbLf & vbLf & modText.T("UE_HINWEIS_ROLLE", modApp.CurrentUser())
    Berichtstext = s & vbLf & modText.T("UE_FERTIG")
End Function

Private Function FindLo(ByVal wb As Workbook, ByVal tableName As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In wb.Worksheets
        For Each lo In ws.ListObjects
            If StrComp(lo.Name, tableName, vbTextCompare) = 0 Then
                Set FindLo = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

' SCHEMA_VERSION der alten Datei aus tbl_Config ("" = nicht ermittelbar)
Private Function AlteVersion(ByVal wb As Workbook) As String
    Dim lo As ListObject, a As Variant, i As Long, cS As Long, cW As Long, j As Long
    Set lo = FindLo(wb, T_CONFIG)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    For j = 1 To lo.ListColumns.Count
        If StrComp(lo.ListColumns(j).Name, COL_SCHLUESSEL, vbTextCompare) = 0 Then cS = j
        If StrComp(lo.ListColumns(j).Name, COL_WERT, vbTextCompare) = 0 Then cW = j
    Next j
    If cS = 0 Or cW = 0 Or lo.ListColumns.Count < 2 Then Exit Function
    a = lo.DataBodyRange.Value
    If Not IsArray(a) Then Exit Function
    For i = 1 To UBound(a, 1)
        If Not IsError(a(i, cS)) Then
            If CStr(a(i, cS)) = "SCHEMA_VERSION" Then
                If Not IsError(a(i, cW)) Then AlteVersion = CStr(a(i, cW))
                Exit Function
            End If
        End If
    Next i
End Function

' Liest die Quelltabelle und schreibt sie gemaess Policy in die Zieltabelle; Rueckgabe: Berichtszeile
Private Function UebernimmTabelle(ByVal lo As ListObject, ByVal tableName As String) As String
    Dim hdr() As Variant, src As Variant, n As Long, j As Long, i As Long, tgtCols As Variant, dropped As String
    Dim mapped As Variant, tb As clsTable, cur As Variant, nCur As Long, nOut As Long, merged As Variant, m As Long
    Dim nMap As Long, fehler As Long, typen() As String, meta As Object, x As Variant, ok As Boolean, nichtUmw As Long
    Dim pol As String, h As Variant

    pol = Policy(tableName)
    ReDim hdr(1 To lo.ListColumns.Count)
    For j = 1 To lo.ListColumns.Count
        hdr(j) = lo.ListColumns(j).Name
    Next j
    n = lo.ListRows.Count
    If n > 0 Then
        src = lo.DataBodyRange.Value
        If Not IsArray(src) Then          ' eine Zelle
            ReDim h(1 To 1, 1 To 1)
            h(1, 1) = src
            src = h
        End If
    End If
    Set tb = New clsTable
    tb.Init tableName
    tb.Load (pol = POL_KOPIE)              ' KOPIE: alter Inhalt wird ohnehin ersetzt
    m = tb.ColCount
    ReDim tgtCols(0 To m - 1)
    For j = 1 To m
        tgtCols(j - 1) = tb.ColumnName(j)
    Next j
    mapped = MapRows(hdr, src, n, tgtCols, dropped, nMap, fehler)
    src = Empty

    ' Typ der neuen Version: Text-Zahlen, Text-Datum, Text-Wahrheitswerte umwandeln
    Set meta = CreateObject("Scripting.Dictionary")
    meta.CompareMode = vbTextCompare
    For Each x In modSchema.TableColumnMeta(tableName)
        meta(Split(CStr(x), ":")(0)) = Split(CStr(x), ":")(1)
    Next x
    ReDim typen(1 To m)
    For j = 1 To m
        If meta.Exists(tgtCols(j - 1)) Then typen(j) = meta(tgtCols(j - 1))
    Next j
    For i = 1 To nMap
        For j = 1 To m
            If VarType(mapped(i, j)) = vbString Then
                Select Case typen(j)
                    Case "ZAHL", "GANZZAHL", "PROZENT", "DATUM", "DATUMZEIT", "BOOL"
                        mapped(i, j) = NormWert(mapped(i, j), typen(j), ok)
                        If Not ok Then nichtUmw = nichtUmw + 1
                End Select
            End If
        Next j
    Next i

    Select Case pol
        Case POL_KOPIE
            tb.ReplaceData mapped, nMap
            tb.Flush
            UebernimmTabelle = modText.T("UE_TAB_KOPIE", tableName, CStr(nMap))
        Case POL_LOG
            ' alte Zeilen zuerst, dann die Zeilen dieser Mappe (Build, Sperre, Sicherung)
            nCur = tb.RowCount
            cur = tb.ToArray()
            ReDim merged(1 To nMap + nCur + 1, 1 To m)
            For i = 1 To nMap
                For j = 1 To m
                    merged(i, j) = mapped(i, j)
                Next j
            Next i
            For i = 1 To nCur
                For j = 1 To m
                    merged(nMap + i, j) = cur(i, j)
                Next j
            Next i
            tb.ReplaceData merged, nMap + nCur
            tb.Flush
            UebernimmTabelle = modText.T("UE_TAB_KOPIE", tableName, CStr(nMap))
        Case Else
            nCur = tb.RowCount
            cur = tb.ToArray()
            Select Case tableName
                Case T_CONFIG
                    merged = MergeRows(cur, nCur, mapped, nMap, m, Array(tb.ColIndex(COL_SCHLUESSEL)), _
                                       Array(tb.ColIndex(COL_WERT)), False, False, ",SCHEMA_VERSION,", nOut)
                Case T_SCHWELLWERT
                    merged = MergeRows(cur, nCur, mapped, nMap, m, _
                                       Array(tb.ColIndex(COL_INDIKATOR), tb.ColIndex(COL_GILT_FUER_ART)), _
                                       Array(tb.ColIndex(COL_AKTIV), tb.ColIndex(COL_GELB_AB), tb.ColIndex(COL_ROT_AB)), _
                                       False, True, "", nOut)
                Case Else    ' T_NUMMERNKREIS
                    merged = MergeRows(cur, nCur, mapped, nMap, m, Array(tb.ColIndex(COL_OBJEKT)), _
                                       Array(tb.ColIndex(COL_LETZTE_NR)), True, True, "", nOut)
            End Select
            tb.ReplaceData merged, nOut
            tb.Flush
            UebernimmTabelle = modText.T("UE_TAB_MISCHEN", tableName, CStr(nMap), CStr(nOut))
    End Select
    mapped = Empty
    If Len(dropped) > 0 Then UebernimmTabelle = UebernimmTabelle & " " & modText.T("UE_SPALTEN_ENTFALLEN", dropped)
    If fehler + nichtUmw > 0 Then _
        UebernimmTabelle = UebernimmTabelle & " " & modText.T("UE_WERTE_PRUEFEN", CStr(fehler), CStr(nichtUmw))
End Function
