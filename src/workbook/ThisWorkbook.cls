VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'==============================================================================
' ThisWorkbook - Arbeitsmappen-Ereignisse
' Hinweis: In deutschem Excel heisst dieses Modul "DieseArbeitsmappe". Der Build
' schreibt den Code unabhaengig vom Namen in das Arbeitsmappen-Modul.
'==============================================================================
Option Explicit

Private Sub Workbook_Open()
    modApp.App_Init
End Sub

Private Sub Workbook_SheetBeforeDoubleClick(ByVal Sh As Object, ByVal Target As Range, Cancel As Boolean)
    modNavigation.OnDoubleClick Sh, Target, Cancel
End Sub
