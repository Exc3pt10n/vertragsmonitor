Attribute VB_Name = "modSecurity"
'==============================================================================
' modSecurity - Rollen fuer die Bedienoberflaeche (docs Kap. 9.5, tbl_Benutzer)
'
' ADMIN  : alles, inkl. Konfiguration
' PFLEGE : Stammdaten und Vertraege pflegen, Importe
' LESER  : nur ansehen (Masken oeffnen schreibgeschuetzt)
'
' Ist tbl_Benutzer leer, gilt jeder als ADMIN (Einrichtungsphase). Sobald Eintraege
' existieren, erhalten nicht eingetragene Benutzer die Rolle LESER.
' WICHTIG: Das ist Bedienkomfort, keine Sicherheitsgrenze (docs Kap. 19, R3).
'==============================================================================
Option Explicit

Public Const ROLE_ADMIN As String = "ADMIN"
Public Const ROLE_PFLEGE As String = "PFLEGE"
Public Const ROLE_LESER As String = "LESER"

Private mRole As String

Public Sub Reset()
    mRole = ""
End Sub

Public Function CurrentRole() As String
    If Len(mRole) = 0 Then mRole = RoleFor(modApp.CurrentUser(), T_BENUTZER)
    CurrentRole = mRole
End Function

' Rolle einer Kennung laut Benutzertabelle (tableName fuer Tests austauschbar).
Public Function RoleFor(ByVal kennung As String, ByVal tableName As String) As String
    Dim tb As clsTable, r As Long, cK As Long, cR As Long, n As Long, rolle As String
    Set tb = New clsTable
    tb.Init tableName
    tb.Load
    cK = tb.ColIndex(COL_KENNUNG)
    cR = tb.ColIndex(COL_ROLLE)
    RoleFor = ROLE_LESER
    For r = 1 To tb.RowCount
        If Len(Trim$(CStr(tb.ValueAt(r, cK)))) > 0 Then
            n = n + 1
            If StrComp(Trim$(CStr(tb.ValueAt(r, cK))), Trim$(kennung), vbTextCompare) = 0 Then
                rolle = UCase$(Trim$(CStr(tb.ValueAt(r, cR))))
                If rolle = ROLE_ADMIN Or rolle = ROLE_PFLEGE Or rolle = ROLE_LESER Then RoleFor = rolle
                Exit Function
            End If
        End If
    Next r
    If n = 0 Then RoleFor = ROLE_ADMIN
End Function

Public Function CanEdit() As Boolean
    CanEdit = (CurrentRole() = ROLE_ADMIN Or CurrentRole() = ROLE_PFLEGE)
End Function

Public Function IsAdmin() As Boolean
    IsAdmin = (CurrentRole() = ROLE_ADMIN)
End Function

Public Function RoleText(ByVal rolle As String) As String
    Select Case rolle
        Case ROLE_ADMIN: RoleText = modText.T("ROLLE_ADMIN")
        Case ROLE_PFLEGE: RoleText = modText.T("ROLLE_PFLEGE")
        Case Else: RoleText = modText.T("ROLLE_LESER")
    End Select
End Function

' Meldet fehlende Schreibberechtigung; liefert True, wenn bearbeitet werden darf.
Public Function RequireEdit() As Boolean
    If CanEdit() Then
        RequireEdit = True
    Else
        MsgBox modText.T("MSG_KEINE_BERECHTIGUNG", RoleText(CurrentRole())), vbExclamation, modText.T("APP_TITEL")
    End If
End Function
