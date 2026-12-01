Attribute VB_Name = "modLog"
'==============================================================================
' modLog - Anwendungsprotokoll in tbl_Log
'
' Protokollieren darf niemals selbst einen Fehler ausloesen: Wenn die Tabelle
' fehlt oder nicht beschreibbar ist, geht die Meldung ins Direktfenster.
' Die Tabelle wird auf LOG_MAX_ZEILEN begrenzt (aelteste 10 % werden entfernt).
'==============================================================================
Option Explicit

Public Sub LogInfo(ByVal modul As String, ByVal proc As String, ByVal msg As String)
    WriteLog "INFO", modul, proc, msg, 0
End Sub

Public Sub LogWarn(ByVal modul As String, ByVal proc As String, ByVal msg As String)
    WriteLog "WARN", modul, proc, msg, 0
End Sub

Public Sub LogError(ByVal modul As String, ByVal proc As String, ByVal msg As String, Optional ByVal errNr As Long = 0)
    WriteLog "ERROR", modul, proc, msg, errNr
End Sub

Private Sub WriteLog(ByVal level As String, ByVal modul As String, ByVal proc As String, _
                     ByVal msg As String, ByVal errNr As Long)
    Dim tbl As ListObject, r As Variant
    On Error GoTo Fallback

    Set tbl = modData.Lo(T_LOG)
    r = modData.NewRow(tbl)
    modData.SetField r, tbl, COL_ZEITPUNKT, Now
    modData.SetField r, tbl, COL_BENUTZER, modApp.CurrentUser()
    modData.SetField r, tbl, COL_LEVEL, level
    modData.SetField r, tbl, COL_MODUL, modul
    modData.SetField r, tbl, COL_PROZEDUR, proc
    modData.SetField r, tbl, COL_MELDUNG, Left$(msg, 30000)
    If errNr <> 0 Then modData.SetField r, tbl, COL_ERR_NR, errNr
    modData.AppendRow tbl, r
    Rotate tbl
    Exit Sub
Fallback:
    Debug.Print Format$(Now, "yyyy-mm-dd hh:nn:ss") & " " & level & " " & modul & "." & proc & ": " & msg
End Sub

Private Sub Rotate(ByVal tbl As ListObject)
    Dim maxRows As Long
    maxRows = CLng(modConfig.GetNum("LOG_MAX_ZEILEN", 5000))
    If maxRows < 100 Then maxRows = 100
    If tbl.ListRows.Count > maxRows Then
        modData.DeleteFirstRows tbl, tbl.ListRows.Count - maxRows + maxRows \ 10
    End If
End Sub
