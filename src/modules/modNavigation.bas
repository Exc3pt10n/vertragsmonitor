Attribute VB_Name = "modNavigation"
'==============================================================================
' modNavigation - Doppelklick in Listenblaettern oeffnet die passende Maske
' Aufruf aus ThisWorkbook.Workbook_SheetBeforeDoubleClick.
'==============================================================================
Option Explicit

Public Sub OnDoubleClick(ByVal sh As Object, ByVal target As Range, ByRef cancel As Boolean)
    Dim listName As String, tbl As ListObject, key As String
    On Error GoTo EH
    If TypeName(sh) <> "Worksheet" Then Exit Sub
    If modApp.SheetPrefix(sh.Name) = "DB_" Then
        DashboardDrilldown sh, target, cancel
        Exit Sub
    End If

    Select Case sh.Name
        Case modListen.SHEET_L_MA: listName = modListen.LIST_MA
        Case modListen.SHEET_L_PROJEKT: listName = modListen.LIST_PROJEKT
        Case modListen.SHEET_L_VERTRAG: listName = modListen.LIST_VERTRAG
        Case modListen.SHEET_L_KLAERUNG: listName = modListen.LIST_KLAERUNG
        Case modListen.SHEET_L_RISIKEN: listName = modListen.LIST_RISIKEN
        Case modListen.SHEET_L_AUSLAUF: listName = modListen.LIST_AUSLAUF
        Case modListen.SHEET_L_FREIGABE: listName = modListen.LIST_FREIGABE
        Case modListen.SHEET_L_MASSNAHMEN: listName = modListen.LIST_MASSNAHMEN
        Case modListen.SHEET_L_JAHRESZIELE: listName = modListen.LIST_JAHRESZIELE
        Case modListen.SHEET_L_REGELN: listName = modListen.LIST_REGELN
        Case modListen.SHEET_L_MA_JAHRESZIELE: listName = modListen.LIST_MA_JAHRESZIELE
        Case Else: Exit Sub
    End Select

    Set tbl = FindList(sh, listName)
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(target, tbl.DataBodyRange) Is Nothing Then Exit Sub

    cancel = True
    If sh.Name = modListen.SHEET_L_KLAERUNG Then
        ' Gruppe aus PERNR, Kontierung, Periode und Grund der Zeile
        With tbl.Range
            modUI.OpenKlaerung CStr(sh.Cells(target.Row, .Column + modListen.KL_COL_PERNR - 1).Value), _
                               CStr(sh.Cells(target.Row, .Column + modListen.KL_COL_KONT - 1).Value), _
                               CLng(Val(sh.Cells(target.Row, .Column + modListen.KL_COL_PERIODE - 1).Value)), _
                               CStr(sh.Cells(target.Row, .Column + modListen.KL_COL_REGEL - 1).Value)
        End With
        Exit Sub
    End If
    If sh.Name = modListen.SHEET_L_MASSNAHMEN Then
        modUI.OpenMassnahme CStr(sh.Cells(target.Row, tbl.Range.Column).Value), _
                            CStr(sh.Cells(target.Row, tbl.Range.Column + modListen.MN_COL_ID - 1).Value)
        Exit Sub
    End If
    key = CStr(sh.Cells(target.Row, tbl.Range.Column).Value)
    If Len(key) = 0 Then Exit Sub
    Select Case sh.Name
        Case modListen.SHEET_L_MA: modUI.OpenMitarbeiter key
        Case modListen.SHEET_L_PROJEKT: modUI.OpenProjekt key
        Case modListen.SHEET_L_VERTRAG, modListen.SHEET_L_FREIGABE: modUI.OpenVertrag key
        Case modListen.SHEET_L_RISIKEN, modListen.SHEET_L_AUSLAUF: modUI.OpenVertragDashboard key   ' Auswertung
        Case modListen.SHEET_L_JAHRESZIELE: modUI.OpenJahresziel key
        Case modListen.SHEET_L_REGELN: modUI.OpenRegel key
        Case modListen.SHEET_L_MA_JAHRESZIELE
            modUI.OpenJahresziel key, CStr(sh.Cells(target.Row, tbl.Range.Column + modListen.LMJ_COL_MA - 1).Value)
    End Select
    Exit Sub
EH:
    modErr.Handle "modNavigation", "OnDoubleClick"
End Sub

' Doppelklick auf eine Vertrags- oder Projekt-ID in einem Dashboard oeffnet das passende Dashboard
' (Auswahlzellen C3 ausgenommen, dort bleibt die normale Eingabe).
Private Sub DashboardDrilldown(ByVal ws As Worksheet, ByVal target As Range, ByRef cancel As Boolean)
    Dim v As String
    If target.Cells(1, 1).Address(False, False) = "C3" Then Exit Sub
    If IsError(target.Cells(1, 1).Value) Then Exit Sub
    v = Trim$(CStr(target.Cells(1, 1).Value))
    If Len(v) = 0 Then Exit Sub
    If InColumn(T_KENNZAHL, COL_VERTRAG_ID, v) Then
        cancel = True
        modUI.OpenVertragDashboard v
    ElseIf InColumn(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID, v) Then
        cancel = True
        modUI.OpenProjektDashboard v
    End If
End Sub

Private Function InColumn(ByVal tableName As String, ByVal colName As String, ByVal v As String) As Boolean
    Dim rng As Range
    Set rng = modData.Lo(tableName).ListColumns(colName).DataBodyRange
    If rng Is Nothing Then Exit Function
    InColumn = (Application.WorksheetFunction.CountIf(rng, v) > 0)
End Function

Private Function FindList(ByVal ws As Worksheet, ByVal listName As String) As ListObject
    Dim tbl As ListObject
    For Each tbl In ws.ListObjects
        If StrComp(tbl.Name, listName, vbTextCompare) = 0 Then
            Set FindList = tbl
            Exit Function
        End If
    Next tbl
End Function
