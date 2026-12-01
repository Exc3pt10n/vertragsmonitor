Attribute VB_Name = "modErr"
'==============================================================================
' modErr - Zentrale Fehlerbehandlung
'
' Muster fuer jede oeffentliche Einstiegsprozedur:
'     Public Sub Btn_Xyz()
'         On Error GoTo EH
'         ...
'         Exit Sub
'     EH:
'         modErr.Handle "modXyz", "Btn_Xyz"
'     End Sub
'
' Fehlernummern:
'   ERR_BASE + 1..99    technische Fehler (Struktur, Konfiguration)
'   ERR_BASE + 100..999 fachliche Fehler (Validierung, Sperre) -> Meldung ohne Technikdetails
'==============================================================================
Option Explicit

Public Const ERR_BASE As Long = vbObjectError + 1000

' technische Fehler
Public Const ERR_TABLE_MISSING As Long = ERR_BASE + 1
Public Const ERR_COLUMN_MISSING As Long = ERR_BASE + 2
Public Const ERR_CONFIG_MISSING As Long = ERR_BASE + 3
Public Const ERR_CONFIG_INVALID As Long = ERR_BASE + 4

' fachliche Fehler
Public Const ERR_BUSINESS_FIRST As Long = ERR_BASE + 100
Public Const ERR_VALIDATION As Long = ERR_BASE + 100
Public Const ERR_LOCKED As Long = ERR_BASE + 110
Public Const ERR_BUSINESS_LAST As Long = ERR_BASE + 999

' Loest einen Anwendungsfehler aus.
Public Sub RaiseErr(ByVal nr As Long, ByVal source As String, ByVal description As String)
    Err.Raise nr, source, description
End Sub

' Behandelt den aktuellen Fehler: Excel-Zustand wiederherstellen, protokollieren, melden.
' Muss im Fehlerhandler aufgerufen werden, solange Err noch gesetzt ist.
Public Sub Handle(ByVal modul As String, ByVal proc As String, Optional ByVal showUser As Boolean = True)
    Dim nr As Long, ds As String, src As String

    ' Fehlerdaten sichern, bevor andere Aufrufe Err zuruecksetzen
    nr = Err.Number
    ds = Err.Description
    src = Err.Source

    On Error Resume Next
    modApp.EndBulk True
    modLog.LogError modul, proc, ds & " [Quelle: " & src & "]", nr

    If showUser Then
        If IsBusinessError(nr) Then
            MsgBox ds, vbExclamation, modText.T("APP_TITEL")
        Else
            MsgBox modText.T("ERR_UNERWARTET", modul, proc, ErrNrText(nr), ds), vbCritical, modText.T("APP_TITEL")
        End If
    End If
    On Error GoTo 0
End Sub

Public Function IsBusinessError(ByVal nr As Long) As Boolean
    IsBusinessError = (nr >= ERR_BUSINESS_FIRST And nr <= ERR_BUSINESS_LAST)
End Function

' Anwendungsfehler werden relativ zu vbObjectError angezeigt (z. B. "A-1001").
Public Function ErrNrText(ByVal nr As Long) As String
    If nr < 0 And nr >= vbObjectError Then
        ErrNrText = "A-" & CStr(nr - vbObjectError)
    Else
        ErrNrText = CStr(nr)
    End If
End Function
