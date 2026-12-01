Attribute VB_Name = "modUebernahme"
'==============================================================================
' modUebernahme - Datenuebernahme aus einer aelteren Version der Arbeitsmappe (Update-Weg, docs Kap. 20.7)
'
' Ablauf: neue Version per Build erzeugen (ohne Daten), oeffnen, Startseite "Daten aus alter Version
' uebernehmen" -> alte Datei waehlen. Die alte Datei wird als Kopie im TEMP-Ordner schreibgeschuetzt und ohne
' Makros geoeffnet; jede Tabelle wird spaltenweise ueber den Spaltennamen uebernommen.
'
' Regeln je Tabelle (Policy):
'   KOPIE  : gepflegte Daten und Historie (alle D_-Tabellen, Feiertage, Saison, Importhistorie, Importfehler,
'            Aenderungsprotokoll, Log, Benutzer, Snapshots) - Inhalt wird ersetzt
'   MISCHEN: tbl_Config (Wert aus alt, neue Parameter bleiben, SCHEMA_VERSION neu), tbl_Schwellwert (Aktiv/Gelb/Rot
'            aus alt, eigene Zeilen aus alt ergaenzt), tbl_Nummernkreis (hoechste LETZTE_NR)
'   NEU    : Ergebnis-Tabellen (werden neu berechnet), Texte, Import-Mapping (aus dem Repository), Sperre
' Spalten, die es nur in der alten Version gibt, entfallen (Protokoll); neue Spalten bleiben leer.
'==============================================================================
Option Explicit

Public Const POL_KOPIE As String = "KOPIE"
Public Const POL_MISCHEN As String = "MISCHEN"
Public Const POL_NEU As String = "NEU"

Public Function Policy(ByVal tableName As String) As String
    Select Case tableName
        Case T_FEIERTAG, T_SAISON, T_IMPORT, T_IMPORTFEHLER, T_AENDERUNG, T_LOG, T_BENUTZER, T_SNAPSHOT
            Policy = POL_KOPIE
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
' Rueckgabe 2D (1..max(n,1), 1..Zielspalten); dropped = Quellspalten ohne Ziel, mit ", " getrennt.
Public Function MapRows(ByVal srcHdr As Variant, ByVal src As Variant, ByVal n As Long, ByVal tgtCols As Variant, _
                        ByRef dropped As String) As Variant
    Dim m As Long, j As Long, i As Long, k As Long, srcIdx() As Long, res() As Variant, used() As Boolean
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
    For i = 1 To n
        For j = 1 To m
            If srcIdx(j) > 0 Then res(i, j) = src(i, srcIdx(j))
        Next j
    Next i
    MapRows = res
End Function

' Mischt Quellzeilen (bereits auf die Zielspalten abgebildet) in die Zielzeilen.
' keyCols/valCols: 1-basierte Spaltenindizes. Gleicher Schluessel: valCols aus der Quelle uebernehmen
' (useMax: groesseren Zahlenwert), ausser der Schluessel steht in skipKeys (",KEY1,KEY2,"). Schluessel nur in der
' Quelle: anhaengen, wenn appendNew. Rueckgabe 2D (1..nOut, 1..Spalten).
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
        ElseIf appendNew And Len(k) > 0 Then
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
    Dim c As Variant, s As String, first As Boolean
    first = True
    For Each c In keyCols
        If Not first Then s = s & "|"
        s = s & UCase$(Trim$(CStr(a(i, c))))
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

' Uebernimmt die Daten aus der Datei pfad; Rueckgabe: Bericht (eine Zeile je Tabelle)
Public Function Uebernehmen(ByVal pfad As String) As String
    Dim wb As Workbook, kopie As String, sec As Long, t As Variant, lo As ListObject, bericht As String
    Dim nr As Long, ds As String, gesperrt As Boolean, sicherung As String, zeile As String, calcMsg As String
    Dim dateiVersion As String

    If Not modSperre.Setzen(modText.T("UE_TITEL")) Then Exit Function
    gesperrt = True
    sicherung = modFile.BackupWorkbook("vor-Uebernahme", modConfig.GetNum("SICHERUNG_ANZAHL", 10))
    On Error GoTo EH
    modApp.BeginBulk modText.T("UE_LAEUFT")

    ' Kopie mit eigenem Namen: Excel oeffnet keine zwei Mappen gleichen Namens; die Originaldatei bleibt unberuehrt
    kopie = Environ$("TEMP") & "\VM_Uebernahme_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
    FileCopy pfad, kopie
    sec = Application.AutomationSecurity
    Application.AutomationSecurity = 3          ' msoAutomationSecurityForceDisable: keine Makros der alten Datei
    Set wb = Workbooks.Open(Filename:=kopie, UpdateLinks:=0, ReadOnly:=True, AddToMru:=False)
    Application.AutomationSecurity = sec
    dateiVersion = AlteVersion(wb)

    bericht = modText.T("UE_BERICHT_KOPF", pfad, dateiVersion, sicherung)
    For Each t In modSchema.AllTables()
        If Policy(CStr(t)) <> POL_NEU Then
            Set lo = FindLo(wb, CStr(t))
            If lo Is Nothing Then
                zeile = modText.T("UE_TAB_FEHLT", CStr(t))
            Else
                zeile = UebernimmTabelle(lo, CStr(t))
            End If
            bericht = bericht & vbLf & zeile
            modLog.LogInfo "modUebernahme", "Uebernehmen", zeile
        End If
    Next t
    wb.Close SaveChanges:=False
    Set wb = Nothing
    On Error Resume Next
    Kill kopie
    On Error GoTo EH

    modConfig.Reload
    modCalendar.Reset
    modApp.EndBulk
    modSperre.Loesen
    gesperrt = False
    ' Kennzahlen, Ampeln, Listen und Dashboards neu
    calcMsg = modCalc.Recalculate()
    modApp.BeginBulk
    modListen.RefreshAll
    modListen.RefreshKlaerung
    modApp.EndBulk
    bericht = bericht & vbLf & vbLf & calcMsg & vbLf & modText.T("UE_FERTIG")
    modLog.LogInfo "modUebernahme", "Uebernehmen", "Datenuebernahme aus " & pfad & " abgeschlossen"
    Uebernehmen = bericht
    Exit Function
EH:
    nr = Err.Number
    ds = Err.Description
    On Error Resume Next
    Application.AutomationSecurity = sec
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    If Len(kopie) > 0 Then Kill kopie
    modApp.EndBulk True
    If gesperrt Then modSperre.Loesen
    On Error GoTo 0
    Err.Raise nr, "modUebernahme.Uebernehmen", modText.T("UE_FEHLER", ds, sicherung)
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

' Version der alten Datei aus tbl_Config (APP_VERSION steht nicht in der Tabelle: SCHEMA_VERSION)
Private Function AlteVersion(ByVal wb As Workbook) As String
    Dim lo As ListObject, r As Range
    Set lo = FindLo(wb, T_CONFIG)
    If lo Is Nothing Then Exit Function
    If lo.DataBodyRange Is Nothing Then Exit Function
    For Each r In lo.ListColumns(COL_SCHLUESSEL).DataBodyRange.Cells
        If CStr(r.Value) = "SCHEMA_VERSION" Then
            AlteVersion = CStr(r.Offset(0, lo.ListColumns(COL_WERT).Index - lo.ListColumns(COL_SCHLUESSEL).Index).Value)
            Exit Function
        End If
    Next r
End Function

' Liest die Quelltabelle und schreibt sie gemaess Policy in die Zieltabelle; Rueckgabe: Berichtszeile
Private Function UebernimmTabelle(ByVal lo As ListObject, ByVal tableName As String) As String
    Dim hdr() As Variant, src As Variant, n As Long, j As Long, h As Variant, tgtCols As Variant, dropped As String
    Dim mapped As Variant, tb As clsTable, cur As Variant, nCur As Long, nOut As Long, merged As Variant, m As Long

    h = lo.HeaderRowRange.Value
    ReDim hdr(1 To lo.ListColumns.Count)
    For j = 1 To lo.ListColumns.Count
        hdr(j) = CStr(h(1, j))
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
    tb.Load
    m = tb.ColCount
    ReDim tgtCols(0 To m - 1)
    For j = 1 To m
        tgtCols(j - 1) = tb.ColumnName(j)
    Next j
    mapped = MapRows(hdr, src, n, tgtCols, dropped)

    If Policy(tableName) = POL_KOPIE Then
        tb.ReplaceData mapped, n
        tb.Flush
        UebernimmTabelle = modText.T("UE_TAB_KOPIE", tableName, CStr(n))
    Else
        nCur = tb.RowCount
        cur = tb.ToArray()
        Select Case tableName
            Case T_CONFIG
                merged = MergeRows(cur, nCur, mapped, n, m, Array(tb.ColIndex(COL_SCHLUESSEL)), _
                                   Array(tb.ColIndex(COL_WERT)), False, False, ",SCHEMA_VERSION,", nOut)
            Case T_SCHWELLWERT
                merged = MergeRows(cur, nCur, mapped, n, m, _
                                   Array(tb.ColIndex(COL_INDIKATOR), tb.ColIndex(COL_GILT_FUER_ART)), _
                                   Array(tb.ColIndex(COL_AKTIV), tb.ColIndex(COL_GELB_AB), tb.ColIndex(COL_ROT_AB)), _
                                   False, True, "", nOut)
            Case Else    ' T_NUMMERNKREIS
                merged = MergeRows(cur, nCur, mapped, n, m, Array(tb.ColIndex(COL_OBJEKT)), _
                                   Array(tb.ColIndex(COL_LETZTE_NR)), True, True, "", nOut)
        End Select
        tb.ReplaceData merged, nOut
        tb.Flush
        UebernimmTabelle = modText.T("UE_TAB_MISCHEN", tableName, CStr(n), CStr(nOut))
    End If
    If Len(dropped) > 0 Then UebernimmTabelle = UebernimmTabelle & " " & modText.T("UE_SPALTEN_ENTFALLEN", dropped)
End Function
