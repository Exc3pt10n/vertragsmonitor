Attribute VB_Name = "frmAuswahl"
'==============================================================================
' frmAuswahl - Generische Auswahl mit Filter (Layout: schema/forms/frmAuswahl.csv)
'
'   key = f.Pick("Titel", items, "90 pt;200 pt")   ' items: 2D-Array, 0-basiert
' Spalte 0 ist der Rueckgabewert. Der Filter sucht in allen Spalten.
'==============================================================================
Option Explicit

Private mItems As Variant
Private mResult As String
Private mFiltered As Long

Public Function Pick(ByVal title As String, ByVal items As Variant, Optional ByVal colWidths As String = "") As String
    Me.Caption = title
    mItems = items
    mResult = ""
    lstItems.ColumnCount = UBound(items, 2) - LBound(items, 2) + 1
    If Len(colWidths) > 0 Then lstItems.ColumnWidths = colWidths
    ApplyFilter
    Me.Show
    Pick = mResult
End Function

Private Sub ApplyFilter()
    Dim f As String, i As Long, j As Long, n As Long, hit As Boolean, res() As Variant
    Dim rowsTotal As Long, cols As Long, map() As Long

    f = Trim$(txtFilter.Text)
    rowsTotal = UBound(mItems, 1) - LBound(mItems, 1) + 1
    cols = UBound(mItems, 2) - LBound(mItems, 2) + 1
    ReDim map(0 To rowsTotal - 1)
    For i = 0 To rowsTotal - 1
        hit = (Len(f) = 0)
        If Not hit Then
            For j = 0 To cols - 1
                If InStr(1, CStr(mItems(LBound(mItems, 1) + i, LBound(mItems, 2) + j)), f, vbTextCompare) > 0 Then
                    hit = True
                    Exit For
                End If
            Next j
        End If
        If hit Then
            map(n) = i
            n = n + 1
        End If
    Next i

    lstItems.Clear
    mFiltered = n
    If n > 0 Then
        ReDim res(0 To n - 1, 0 To cols - 1)
        For i = 0 To n - 1
            For j = 0 To cols - 1
                res(i, j) = CStr(mItems(LBound(mItems, 1) + map(i), LBound(mItems, 2) + j))
            Next j
        Next i
        lstItems.List = res
        lstItems.ListIndex = 0
    End If
    lblCount.Caption = modText.T("FRM_AUSWAHL_ANZAHL", n, rowsTotal)
    cmdOk.Enabled = (n > 0)
End Sub

Private Sub Accept()
    If lstItems.ListIndex < 0 Then Exit Sub
    mResult = CStr(lstItems.List(lstItems.ListIndex, 0))
    Me.Hide
End Sub

Private Sub txtFilter_Change()
    ApplyFilter
End Sub

Private Sub txtFilter_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    ' Pfeil nach unten springt in die Liste
    If KeyCode = vbKeyDown And mFiltered > 0 Then lstItems.SetFocus
End Sub

Private Sub lstItems_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Accept
End Sub

Private Sub cmdOk_Click()
    Accept
End Sub

Private Sub cmdCancel_Click()
    mResult = ""
    Me.Hide
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        mResult = ""
        Me.Hide
    End If
End Sub
