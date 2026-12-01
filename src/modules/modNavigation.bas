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

    Select Case sh.Name
        Case modListen.SHEET_L_MA: listName = modListen.LIST_MA
        Case modListen.SHEET_L_PROJEKT: listName = modListen.LIST_PROJEKT
        Case modListen.SHEET_L_VERTRAG: listName = modListen.LIST_VERTRAG
        Case Else: Exit Sub
    End Select

    Set tbl = FindList(sh, listName)
    If tbl Is Nothing Then Exit Sub
    If tbl.DataBodyRange Is Nothing Then Exit Sub
    If Intersect(target, tbl.DataBodyRange) Is Nothing Then Exit Sub

    cancel = True
    key = CStr(sh.Cells(target.Row, tbl.Range.Column).Value)
    If Len(key) = 0 Then Exit Sub
    Select Case sh.Name
        Case modListen.SHEET_L_MA: modUI.OpenMitarbeiter key
        Case modListen.SHEET_L_PROJEKT: modUI.OpenProjekt key
        Case modListen.SHEET_L_VERTRAG: modUI.OpenVertrag key
    End Select
    Exit Sub
EH:
    modErr.Handle "modNavigation", "OnDoubleClick"
End Sub

Private Function FindList(ByVal ws As Worksheet, ByVal listName As String) As ListObject
    Dim tbl As ListObject
    For Each tbl In ws.ListObjects
        If StrComp(tbl.Name, listName, vbTextCompare) = 0 Then
            Set FindList = tbl
            Exit Function
        End If
    Next tbl
End Function
