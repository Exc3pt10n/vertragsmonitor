Attribute VB_Name = "modListen"
'==============================================================================
' modListen - Listenblaetter L_* (docs Kap. 6.3, Variante B)
'
' VBA schreibt die Listen als Excel-Tabelle mit Werten (keine Formeln). Damit
' funktionieren Filtern, Sortieren und Kopieren - auch spaeter in Excel im Browser.
' Die Listen sind Ansichten: Sie werden nach jedem Speichern und bei jedem Build
' neu geschrieben; Aenderungen darin gehen verloren. Doppelklick oeffnet die Maske
' (modNavigation). Listenblaetter werden nicht geschuetzt, damit Sortieren und
' Filtern uneingeschraenkt funktionieren.
'==============================================================================
Option Explicit

Public Const SHEET_L_MA As String = "L_Mitarbeiter"
Public Const SHEET_L_PROJEKT As String = "L_Projekte"
Public Const LIST_MA As String = "lstMitarbeiter"
Public Const LIST_PROJEKT As String = "lstProjekte"
Public Const SHEET_L_VERTRAG As String = "L_Vertraege"
Public Const LIST_VERTRAG As String = "lstVertraege"
Public Const SHEET_L_KLAERUNG As String = "L_Klaerung"
Public Const LIST_KLAERUNG As String = "lstKlaerung"
' Spalten der Klaerungsliste, die der Doppelklick liest (1-basiert)
Public Const KL_COL_PERNR As Long = 1
Public Const KL_COL_KONT As Long = 3
Public Const KL_COL_PERIODE As Long = 12
Public Const KL_COL_REGEL As Long = 13
Private Const HEADER_ROW As Long = 4

Public Sub RefreshAll()
    RefreshMitarbeiter
    RefreshProjekte
    RefreshVertraege
End Sub

Public Sub RefreshVertraege()
    Dim tb As clsTable, tbZ As clsTable, r As Long, a() As Variant, n As Long, ma As Object, names As Object
    Dim id As String
    Set names = modVertrag.MaNames()
    Set ma = CreateObject("Scripting.Dictionary")
    ma.CompareMode = vbTextCompare
    Set tbZ = New clsTable
    tbZ.Init T_ZUORDNUNG
    tbZ.Load
    For r = 1 To tbZ.RowCount
        If Not (VarType(tbZ.Value(r, COL_AKTIV)) = vbBoolean And tbZ.Value(r, COL_AKTIV) = False) Then
            id = CStr(tbZ.Value(r, COL_VERTRAG_ID))
            ma(id) = ma(id) & IIf(Len(ma(id)) > 0, "; ", "") & names(CStr(tbZ.Value(r, COL_MA_ID)))
        End If
    Next r

    Set tb = New clsTable
    tb.Init T_VERTRAG
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 12)
        For r = 1 To n
            id = CStr(tb.Value(r, COL_VERTRAG_ID))
            a(r, 1) = id
            a(r, 2) = CStr(tb.Value(r, COL_BEZEICHNUNG))
            a(r, 3) = CStr(tb.Value(r, COL_PROJEKT_ID))
            a(r, 4) = CStr(tb.Value(r, COL_LIEFERANT_ID))
            a(r, 5) = CStr(tb.Value(r, COL_VERTRAGSART))
            a(r, 6) = CStr(tb.Value(r, COL_STATUS))
            a(r, 7) = tb.Value(r, COL_START)
            a(r, 8) = tb.Value(r, COL_ENDE)
            a(r, 9) = tb.Value(r, COL_BUDGET_PT)
            a(r, 10) = tb.Value(r, COL_BUDGET_EUR)
            a(r, 11) = CStr(ma(id))
            a(r, 12) = CStr(tb.Value(r, COL_SAP_EBELN)) & IIf(Len(CStr(tb.Value(r, COL_SAP_EBELP))) > 0, "/" & tb.Value(r, COL_SAP_EBELP), "")
        Next r
    End If
    WriteList SHEET_L_VERTRAG, LIST_VERTRAG, modText.T("LISTE_VERTRAEGE"), _
              Array("SP_ID", "SP_BEZEICHNUNG", "SP_PROJEKT", "SP_LIEFERANT", "SP_ART", "SP_STATUS", "SP_START", "SP_ENDE", _
                    "SP_BUDGET_PT", "SP_BUDGET_EUR", "SP_MITARBEITER", "SP_SAP_BESTELLUNG"), _
              Array("@", "@", "@", "@", "@", "@", "dd.mm.yyyy", "dd.mm.yyyy", "#,##0.00", "#,##0.00", "@", "@"), a, n
End Sub

Public Sub RefreshMitarbeiter()
    Dim tb As clsTable, r As Long, a() As Variant, n As Long
    Set tb = New clsTable
    tb.Init T_MITARBEITER
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 12)
        For r = 1 To n
            a(r, 1) = CStr(tb.Value(r, COL_MA_ID))
            a(r, 2) = CStr(tb.Value(r, COL_PERNR))
            a(r, 3) = CStr(tb.Value(r, COL_NACHNAME))
            a(r, 4) = CStr(tb.Value(r, COL_VORNAME))
            a(r, 5) = CStr(tb.Value(r, COL_MA_ART))
            a(r, 6) = CStr(tb.Value(r, COL_OE))
            a(r, 7) = CStr(tb.Value(r, COL_KOSTENSTELLE))
            a(r, 8) = CStr(tb.Value(r, COL_LIEFERANT_ID))
            a(r, 9) = tb.Value(r, COL_EINTRITT)
            a(r, 10) = tb.Value(r, COL_AUSTRITT)
            a(r, 11) = CStr(tb.Value(r, COL_STATUS))
            a(r, 12) = IIf(tb.Value(r, COL_CATS_RELEVANT) = True, "ja", "nein")
        Next r
    End If
    WriteList SHEET_L_MA, LIST_MA, modText.T("LISTE_MITARBEITER"), _
              Array("SP_ID", "SP_PERNR", "SP_NAME", "SP_VORNAME", "SP_ART", "SP_OE", "SP_KST", "SP_LIEFERANT", _
                    "SP_EINTRITT", "SP_AUSTRITT", "SP_STATUS", "SP_CATS"), _
              Array("@", "@", "@", "@", "@", "@", "@", "@", "dd.mm.yyyy", "dd.mm.yyyy", "@", "@"), a, n
End Sub

Public Sub RefreshProjekte()
    Dim tb As clsTable, tbK As clsTable, r As Long, a() As Variant, n As Long, kont As Object, id As String
    Set kont = CreateObject("Scripting.Dictionary")
    kont.CompareMode = vbTextCompare
    Set tbK = New clsTable
    tbK.Init T_KONTIERUNG
    tbK.Load
    For r = 1 To tbK.RowCount
        id = CStr(tbK.Value(r, COL_PROJEKT_ID))
        kont(id) = kont(id) & IIf(Len(kont(id)) > 0, ", ", "") & tbK.Value(r, COL_KONTIERUNG)
    Next r

    Set tb = New clsTable
    tb.Init T_PROJEKT
    tb.Load
    n = tb.RowCount
    If n > 0 Then
        ReDim a(1 To n, 1 To 6)
        For r = 1 To n
            id = CStr(tb.Value(r, COL_PROJEKT_ID))
            a(r, 1) = id
            a(r, 2) = CStr(tb.Value(r, COL_PROJEKTNAME))
            a(r, 3) = CStr(tb.Value(r, COL_VERANTWORTLICHER))
            a(r, 4) = tb.Value(r, COL_BUDGET_EUR)
            a(r, 5) = CStr(tb.Value(r, COL_STATUS))
            a(r, 6) = CStr(kont(id))
        Next r
    End If
    WriteList SHEET_L_PROJEKT, LIST_PROJEKT, modText.T("LISTE_PROJEKTE"), _
              Array("SP_ID", "SP_PROJEKTNAME", "SP_VERANTWORTLICH", "SP_BUDGET", "SP_STATUS", "SP_KONTIERUNGEN"), _
              Array("@", "@", "@", "#,##0.00", "@", "@"), a, n
End Sub

' Offene CATS-Stunden (modKlaerung.BuildGroups). Liest den ganzen CATS-Bestand; wird nach CATS-Import und
' "CATS neu zuordnen" aufgerufen, nicht bei jedem Speichern.
Public Sub RefreshKlaerung()
    Dim data As Variant, n As Long, ci As Object, st As Object, groups As Collection, g As Variant
    Dim a() As Variant, r As Long
    modImportCATS.LoadExisting data, n, ci
    Set st = modCatsZuord.LoadState()
    Set groups = modKlaerung.BuildGroups(data, n, ci, st, modVertrag.MaNames())
    If groups.Count > 0 Then
        ReDim a(1 To groups.Count, 1 To 13)
        For Each g In groups
            r = r + 1
            a(r, 1) = g(modKlaerung.G_PERNR)
            a(r, 2) = g(modKlaerung.G_NAME)
            a(r, 3) = g(modKlaerung.G_KONT)
            a(r, 4) = g(modKlaerung.G_PROJ)
            a(r, 5) = modImportCATS.PeriodText(CLng(g(modKlaerung.G_PERIODE)))
            a(r, 6) = modKlaerung.GrundText(CStr(g(modKlaerung.G_GRUND)))
            a(r, 7) = g(modKlaerung.G_ANZ)
            a(r, 8) = g(modKlaerung.G_STD)
            a(r, 9) = g(modKlaerung.G_VON)
            a(r, 10) = g(modKlaerung.G_BIS)
            a(r, 11) = Replace(CStr(g(modKlaerung.G_VORSCHLAG)), ",", ", ")
            a(r, 12) = g(modKlaerung.G_PERIODE)
            a(r, 13) = g(modKlaerung.G_GRUND)
        Next g
    End If
    WriteList SHEET_L_KLAERUNG, LIST_KLAERUNG, modText.T("LISTE_KLAERUNG"), _
              Array("SP_PERNR", "SP_NAME", "SP_KONTIERUNG", "SP_PROJEKT", "SP_MONAT", "SP_GRUND", "SP_BUCHUNGEN", _
                    "SP_STUNDEN", "SP_VON", "SP_BIS", "SP_VORSCHLAG", "SP_PERIODE", "SP_REGEL"), _
              Array("@", "@", "@", "@", "@", "@", "0", "#,##0.00", "dd.mm.yyyy", "dd.mm.yyyy", "@", "0", "@"), a, groups.Count
End Sub

' Schreibt Titel, Hinweis und Tabelle auf ein Listenblatt (vorhandener Inhalt wird ersetzt).
Private Sub WriteList(ByVal sheetName As String, ByVal listName As String, ByVal title As String, _
                      ByVal headerKeys As Variant, ByVal formats As Variant, ByRef data() As Variant, ByVal rowCount As Long)
    Dim ws As Worksheet, tbl As ListObject, n As Long, j As Long, hdr() As Variant, rng As Range

    Set ws = ThisWorkbook.Worksheets(sheetName)
    modApp.UnprotectSheet ws
    Do While ws.ListObjects.Count > 0
        ws.ListObjects(1).Delete
    Loop
    ws.Cells.Clear

    n = UBound(headerKeys) - LBound(headerKeys) + 1
    ReDim hdr(1 To 1, 1 To n)
    For j = 1 To n
        hdr(1, j) = modText.T(CStr(headerKeys(LBound(headerKeys) + j - 1)))
        ws.Columns(j).NumberFormat = formats(LBound(formats) + j - 1)
    Next j

    With ws.Range("A1")
        .Value = title
        .Font.Size = 14
        .Font.Bold = True
    End With
    With ws.Range("A2")
        .Value = modText.T("LISTE_HINWEIS", Format$(Now, "dd.mm.yyyy hh:nn"))
        .Font.Italic = True
        .NumberFormat = "@"
    End With
    ws.Rows(HEADER_ROW).NumberFormat = "@"
    ws.Cells(HEADER_ROW, 1).Resize(1, n).Value = hdr

    If rowCount > 0 Then
        ws.Cells(HEADER_ROW + 1, 1).Resize(rowCount, n).Value = data
        Set rng = ws.Cells(HEADER_ROW, 1).Resize(rowCount + 1, n)
    Else
        Set rng = ws.Cells(HEADER_ROW, 1).Resize(1, n)
    End If
    Set tbl = ws.ListObjects.Add(xlSrcRange, rng, , xlYes)
    tbl.Name = listName
    tbl.TableStyle = "TableStyleMedium2"
    If rowCount = 0 Then
        Do While tbl.ListRows.Count > 0
            tbl.ListRows(1).Delete
        Loop
    End If
    tbl.Range.Columns.AutoFit
    For j = 1 To n
        If ws.Columns(j).ColumnWidth > 50 Then ws.Columns(j).ColumnWidth = 50
        If ws.Columns(j).ColumnWidth < 10 Then ws.Columns(j).ColumnWidth = 10
    Next j
End Sub
