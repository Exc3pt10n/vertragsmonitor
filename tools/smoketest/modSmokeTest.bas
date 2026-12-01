Attribute VB_Name = "modSmokeTest"
'==============================================================================
' Vertragsmonitor - Makro-Prueftest (Smoke Test)
' Zweck : Prueft, ob die technische Umgebung fuer den Vertragsmonitor geeignet ist.
' Start : Alt+F8 -> SmokeTest_Run -> Ausfuehren
' Ausgabe: Blatt "Smoketest" (wird neu angelegt bzw. ueberschrieben)
' Hinweis: Das Modul veraendert nichts ausser dem Blatt "Smoketest".
'==============================================================================
Option Explicit

Private ws As Worksheet
Private nextRow As Long
Private cntOk As Long, cntWarn As Long, cntErr As Long

Public Sub SmokeTest_Run()
    On Error GoTo EH
    PrepareSheet

    Report "Makroausfuehrung", "Makro laeuft", "OK", _
        "Makros sind beim Oeffnen dieser Datei auf diesem Weg erlaubt."

    CheckExcel
    CheckLocation
    CheckAutoSave
    CheckObject "Scripting.Dictionary", "Pflicht (Indizes im Speicher)", True
    CheckObject "ADODB.Stream", "Pflicht (CSV-Import mit UTF-8)", True
    CheckObject "Scripting.FileSystemObject", "Optional (Dateiinfos)", False
    CheckObject "VBScript.RegExp", "Optional (Mustererkennung)", False
    CheckFileDialog
    CheckDynamicArrays
    CheckRegional
    CheckVbaProjectAccess
    CheckUser

    ws.Columns("A:D").AutoFit
    If ws.Columns("D").ColumnWidth > 90 Then ws.Columns("D").ColumnWidth = 90
    ws.Columns("D").WrapText = True

    MsgBox "Pruefung abgeschlossen." & vbCrLf & vbCrLf & _
           "OK: " & cntOk & "   Warnung: " & cntWarn & "   Fehler: " & cntErr & vbCrLf & vbCrLf & _
           "Ergebnis steht im Blatt 'Smoketest'.", vbInformation, "Vertragsmonitor Smoke Test"
    Exit Sub
EH:
    MsgBox "Unerwarteter Fehler im Smoke Test: " & Err.Number & " - " & Err.Description, vbCritical
End Sub

'------------------------------------------------------------------------------
Private Sub PrepareSheet()
    Dim sh As Worksheet
    For Each sh In ThisWorkbook.Worksheets
        If sh.Name = "Smoketest" Then Set ws = sh
    Next sh
    If ws Is Nothing Then
        Set ws = ThisWorkbook.Worksheets.Add(Before:=ThisWorkbook.Worksheets(1))
        ws.Name = "Smoketest"
    End If
    ws.Cells.Clear
    ws.Range("A1:D1").Value = Array("Pruefung", "Ergebnis", "Status", "Hinweis")
    ws.Range("A1:D1").Font.Bold = True
    ws.Range("F1").Value = "Erstellt am"
    ws.Range("G1").Value = Now
    ws.Range("G1").NumberFormat = "dd.mm.yyyy hh:mm"
    nextRow = 2
    cntOk = 0: cntWarn = 0: cntErr = 0
End Sub

Private Sub Report(ByVal pruefung As String, ByVal ergebnis As String, _
                   ByVal status As String, Optional ByVal hinweis As String = "")
    ws.Cells(nextRow, 1).Value = pruefung
    ws.Cells(nextRow, 2).NumberFormat = "@"
    ws.Cells(nextRow, 2).Value = ergebnis
    ws.Cells(nextRow, 3).Value = status
    ws.Cells(nextRow, 4).Value = hinweis
    Select Case status
        Case "OK":      ws.Cells(nextRow, 3).Interior.Color = RGB(198, 239, 206): cntOk = cntOk + 1
        Case "WARNUNG": ws.Cells(nextRow, 3).Interior.Color = RGB(255, 235, 156): cntWarn = cntWarn + 1
        Case "FEHLER":  ws.Cells(nextRow, 3).Interior.Color = RGB(255, 199, 206): cntErr = cntErr + 1
    End Select
    nextRow = nextRow + 1
End Sub

'------------------------------------------------------------------------------
Private Sub CheckExcel()
    Dim bits As String
    #If Win64 Then
        bits = "64-bit"
    #Else
        bits = "32-bit"
    #End If
    Dim ver As String
    ver = Application.Version & " (Build " & Application.Build & "), " & bits
    If Val(Application.Version) >= 16 Then
        Report "Excel-Version", ver, "OK"
    Else
        Report "Excel-Version", ver, "FEHLER", "Excel 365 (Version 16) wird benoetigt."
    End If
    Report "Betriebssystem", Application.OperatingSystem, _
        IIf(InStr(1, Application.OperatingSystem, "Windows", vbTextCompare) > 0, "OK", "FEHLER"), _
        "Der Vertragsmonitor ist fuer Excel unter Windows ausgelegt."
End Sub

Private Sub CheckLocation()
    Dim p As String
    p = ThisWorkbook.FullName
    If LCase$(Left$(p, 4)) = "http" Then
        Report "Speicherort", p, "INFO", _
            "Datei wurde direkt von SharePoint/OneDrive (URL) geoeffnet."
    ElseIf InStr(1, p, "OneDrive", vbTextCompare) > 0 Or InStr(1, p, "SharePoint", vbTextCompare) > 0 Then
        Report "Speicherort", p, "INFO", _
            "Datei liegt in einem synchronisierten OneDrive/SharePoint-Ordner."
    Else
        Report "Speicherort", p, "INFO", "Lokale Datei bzw. Netzlaufwerk."
    End If
End Sub

Private Sub CheckAutoSave()
    Dim v As Variant
    On Error Resume Next
    v = ThisWorkbook.AutoSaveOn
    If Err.Number <> 0 Then
        Report "AutoSave steuerbar", "nicht lesbar (" & Err.Description & ")", "WARNUNG", _
            "AutoSave kann per VBA evtl. nicht abgeschaltet werden."
    Else
        Report "AutoSave steuerbar", "AutoSave ist " & IIf(v, "AN", "AUS"), "OK", _
            "Eigenschaft ist per VBA lesbar; wird bei Importen voruebergehend abgeschaltet."
    End If
    On Error GoTo 0
End Sub

Private Sub CheckObject(ByVal progId As String, ByVal zweck As String, ByVal pflicht As Boolean)
    Dim o As Object
    On Error Resume Next
    Set o = CreateObject(progId)
    If Err.Number = 0 And Not o Is Nothing Then
        Report "Objekt " & progId, "verfuegbar", "OK", zweck
    Else
        Report "Objekt " & progId, "NICHT verfuegbar (" & Err.Description & ")", _
            IIf(pflicht, "FEHLER", "WARNUNG"), zweck
    End If
    On Error GoTo 0
End Sub

Private Sub CheckFileDialog()
    Dim fd As Object
    On Error Resume Next
    Set fd = Application.FileDialog(3) ' msoFileDialogFilePicker
    If Err.Number = 0 And Not fd Is Nothing Then
        Report "Dateiauswahl-Dialog", "verfuegbar", "OK", "Wird fuer die Auswahl der SAP-Exportdateien benoetigt."
    Else
        Report "Dateiauswahl-Dialog", "NICHT verfuegbar", "FEHLER", Err.Description
    End If
    On Error GoTo 0
End Sub

Private Sub CheckDynamicArrays()
    Dim v As Variant
    On Error Resume Next
    v = Application.Evaluate("=ROWS(SEQUENCE(3))")
    If Err.Number = 0 And Not IsError(v) Then
        If v = 3 Then
            Report "Dynamische Arrays (FILTER/SEQUENZ)", "unterstuetzt", "OK", "Grundlage der Dashboards."
            Exit Sub
        End If
    End If
    Report "Dynamische Arrays (FILTER/SEQUENZ)", "NICHT unterstuetzt", "FEHLER", _
        "Excel 365 mit aktuellem Update-Kanal wird benoetigt."
    On Error GoTo 0
End Sub

Private Sub CheckRegional()
    Dim dec As String, lst As String, sysSep As String
    dec = Application.International(3)   ' xlDecimalSeparator
    lst = Application.International(5)   ' xlListSeparator
    sysSep = IIf(Application.UseSystemSeparators, "System", "Excel-eigen")
    Report "Dezimal-/Listentrennzeichen", "'" & dec & "' / '" & lst & "' (" & sysSep & ")", "INFO", _
        "Wichtig fuer das Einlesen von SAP-CSV-Dateien."
    Report "Datumsformat (Beispiel)", Format$(DateSerial(2026, 12, 31), "Short Date"), "INFO"
End Sub

Private Sub CheckVbaProjectAccess()
    Dim n As Long
    On Error Resume Next
    n = ThisWorkbook.VBProject.VBComponents.Count
    If Err.Number = 0 Then
        Report "Zugriff auf VBA-Projektobjektmodell", "erlaubt", "OK", _
            "Nur auf dem Entwickler-PC fuer den automatischen Build noetig."
    Else
        Report "Zugriff auf VBA-Projektobjektmodell", "nicht erlaubt", "WARNUNG", _
            "Nur auf dem Entwickler-PC noetig: Trust Center > Makroeinstellungen > " & _
            "'Zugriff auf das VBA-Projektobjektmodell vertrauen'. Fuer Anwender ohne Bedeutung."
    End If
    On Error GoTo 0
End Sub

Private Sub CheckUser()
    Report "Windows-Anmeldename", Environ$("USERNAME"), "INFO", "Grundlage des Rollenmodells."
    Report "Office-Benutzername", Application.UserName, "INFO"
End Sub
