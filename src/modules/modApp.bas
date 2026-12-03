Attribute VB_Name = "modApp"
'==============================================================================
' modApp - Anwendungsrahmen
'   - Programmversion
'   - Performancemodus (BeginBulk/EndBulk) inkl. AutoSave-Steuerung
'   - Blattschutz und Sichtbarkeit nach Blattpraefix
'   - Start (Workbook_Open), Nachbereitung des Builds, Selbsttest
'==============================================================================
Option Explicit

Public Const APP_VERSION As String = "0.22.0"

' Blattschutz verhindert versehentliche Eingaben. Er ist KEINE Sicherheitsgrenze
' (siehe docs Kap. 19, R3). Muss identisch mit SHEET_PWD in modBootstrap sein.
Public Const SHEET_PWD As String = ""

Public Const SHEET_START As String = "UI_Start"

Private mBulkDepth As Long
Private mScreen As Boolean
Private mEvents As Boolean
Private mCalc As Long
Private mStatus As Variant
Private mAutoSaveKnown As Boolean
Private mAutoSave As Boolean

'------------------------------------------------------------------------------
' Performancemodus
'------------------------------------------------------------------------------

' Schaltet Bildschirmaktualisierung, Ereignisse, Neuberechnung und AutoSave ab.
' Verschachtelbar; erst das letzte EndBulk stellt den Ausgangszustand wieder her.
Public Sub BeginBulk(Optional ByVal statusText As String = "")
    If mBulkDepth = 0 Then
        mScreen = Application.ScreenUpdating
        mEvents = Application.EnableEvents
        mCalc = Application.Calculation
        mStatus = Application.StatusBar
        mAutoSaveKnown = False
        On Error Resume Next
        mAutoSave = ThisWorkbook.AutoSaveOn
        If Err.Number = 0 Then
            mAutoSaveKnown = True
            If mAutoSave Then ThisWorkbook.AutoSaveOn = False
        End If
        Err.Clear
        On Error GoTo 0
        Application.ScreenUpdating = False
        Application.EnableEvents = False
        Application.Calculation = xlCalculationManual
    End If
    mBulkDepth = mBulkDepth + 1
    If Len(statusText) > 0 Then Application.StatusBar = statusText
End Sub

' force = True setzt unabhaengig von der Verschachtelung zurueck (Fehlerpfad).
Public Sub EndBulk(Optional ByVal force As Boolean = False)
    If mBulkDepth = 0 Then Exit Sub
    If force Then
        mBulkDepth = 0
    Else
        mBulkDepth = mBulkDepth - 1
    End If
    If mBulkDepth > 0 Then Exit Sub

    On Error Resume Next
    Application.Calculation = mCalc
    Application.EnableEvents = mEvents
    Application.ScreenUpdating = mScreen
    Application.StatusBar = mStatus
    If mAutoSaveKnown And mAutoSave Then ThisWorkbook.AutoSaveOn = True
    On Error GoTo 0
End Sub

Public Function IsBulk() As Boolean
    IsBulk = (mBulkDepth > 0)
End Function

'------------------------------------------------------------------------------
' Benutzer
'------------------------------------------------------------------------------

Public Function CurrentUser() As String
    CurrentUser = Environ$("USERNAME")
    If Len(CurrentUser) = 0 Then CurrentUser = Application.UserName
End Function

'------------------------------------------------------------------------------
' Blattschutz und Sichtbarkeit
'------------------------------------------------------------------------------

' Hebt den Schutz auf; liefert True, wenn das Blatt vorher geschuetzt war.
Public Function UnprotectSheet(ByVal ws As Worksheet) As Boolean
    If ws.ProtectContents Then
        ws.Unprotect Password:=SHEET_PWD
        UnprotectSheet = True
    End If
End Function

Public Sub ProtectSheet(ByVal ws As Worksheet)
    Dim isList As Boolean
    isList = (SheetPrefix(ws.Name) = "L_")
    ws.Protect Password:=SHEET_PWD, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
               UserInterfaceOnly:=True, AllowFormattingColumns:=True, _
               AllowSorting:=isList, AllowFiltering:=isList
End Sub

' Praefix eines Blattnamens inkl. Unterstrich ("D_Vertrag" -> "D_").
Public Function SheetPrefix(ByVal sheetName As String) As String
    Dim p As Long
    p = InStr(1, sheetName, "_")
    If p > 0 Then SheetPrefix = Left$(sheetName, p)
End Function

' Setzt Sichtbarkeit und Schutz aller Blaetter gemaess Praefix (docs Kap. 6.1).
' Im Entwicklermodus (DEV_MODUS) sind alle Blaetter sichtbar und ungeschuetzt.
Public Sub ApplySheetSettings()
    Dim ws As Worksheet, dev As Boolean

    dev = modConfig.GetBool("DEV_MODUS", False)

    ' zuerst alles sichtbar, damit nie alle Blaetter gleichzeitig ausgeblendet sind
    For Each ws In ThisWorkbook.Worksheets
        If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    Next ws

    For Each ws In ThisWorkbook.Worksheets
        If dev Then
            UnprotectSheet ws
        Else
            Select Case SheetPrefix(ws.Name)
                Case "D_", "R_": ws.Visible = xlSheetHidden
                Case "S_", "X_": ws.Visible = xlSheetVeryHidden
            End Select
            Select Case SheetPrefix(ws.Name)
                Case "UI_", "DB_", "D_", "R_", "S_": ProtectSheet ws   ' L_ bleibt frei (Sortieren/Filtern)
            End Select
        End If
    Next ws
End Sub

' Admin-Makro: Entwicklermodus umschalten (Alt+F8).
Public Sub Admin_DevModusUmschalten()
    On Error GoTo EH
    modConfig.SetValue "DEV_MODUS", Not modConfig.GetBool("DEV_MODUS", False)
    ApplySheetSettings
    MsgBox "DEV_MODUS = " & CStr(modConfig.GetBool("DEV_MODUS")), vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modApp", "Admin_DevModusUmschalten"
End Sub

'------------------------------------------------------------------------------
' Start und Build
'------------------------------------------------------------------------------

' Wird aus ThisWorkbook.Workbook_Open aufgerufen.
Public Sub App_Init()
    On Error GoTo EH
    modData.ClearCache
    modConfig.Reload
    modText.Reload
    ApplySheetSettings
    RefreshUserInfo
    CheckSchemaVersion
    GotoStart
    Dim sperre As String
    sperre = modSperre.PruefenBeimOeffnen()
    If Len(sperre) > 0 Then MsgBox sperre, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modApp", "App_Init"
End Sub

' Wird vom Build (modBootstrap) per Application.Run aufgerufen.
' Liefert das Ergebnis des Selbsttests zeilenweise ("OK: ..." / "FEHLER: ...").
Public Function App_AfterBuild() As String
    Dim res As String
    On Error GoTo EH
    modData.ClearCache
    modConfig.Reload
    modText.Reload
    BuildStartSheet
    Dim nNeu As Long, nDup As Long
    res = "INFO: Feiertag-Datum vor dem Abgleich gelesen als " & modCalendar.HolidayDateDiagnosis() & vbLf
    nNeu = modCalendar.EnsureHolidays(Year(Date) - 3, Year(Date) + 5, "", nDup)
    res = res & "OK: Feiertage ergaenzt: " & nNeu & ", Dubletten entfernt: " & nDup & vbLf
    ' Jahresziele: Altbestand (nur je Vertrag bzw. nur je Person) auf Vertrag + Person umstellen
    Dim mig As String
    mig = modJahresziel.Migriere()
    If Len(mig) > 0 Then res = res & "INFO: " & mig & vbLf
    modSecurity.Reset
    modListen.RefreshAll
    res = res & modDashboard.BuildAll()
    modUI.EnsureNavButtons
    res = res & SelfCheck()
    ApplySheetSettings
    GotoStart
    modLog.LogInfo "modApp", "App_AfterBuild", "Build abgeschlossen, Version " & APP_VERSION
    App_AfterBuild = res
    Exit Function
EH:
    App_AfterBuild = res & "FEHLER: App_AfterBuild " & Err.Number & " - " & Err.Description
End Function

' Benutzer und Rolle auf der Startseite fuer die Person aktualisieren, die die Datei oeffnet.
Private Sub RefreshUserInfo()
    Dim ws As Worksheet, wasProt As Boolean
    modSecurity.Reset
    Set ws = ThisWorkbook.Worksheets(SHEET_START)
    wasProt = UnprotectSheet(ws)
    modUI.UpdateUserInfo ws
    If wasProt Then ProtectSheet ws
End Sub

Private Sub CheckSchemaVersion()
    Dim v As Double
    v = modConfig.GetNum("SCHEMA_VERSION", 0)
    If v <> SCHEMA_VERSION Then
        MsgBox modText.T("WARN_SCHEMA_VERSION", v, SCHEMA_VERSION), vbExclamation, modText.T("APP_TITEL")
    End If
End Sub

Private Sub GotoStart()
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(SHEET_START)
    If Not ws Is Nothing Then Application.Goto ws.Range("A1"), True
    On Error GoTo 0
End Sub

' Vorlaeufige Startseite (wird in Phase 3 ausgebaut).
Private Sub BuildStartSheet()
    Dim ws As Worksheet, wasProt As Boolean
    Set ws = ThisWorkbook.Worksheets(SHEET_START)
    wasProt = UnprotectSheet(ws)
    ws.Cells.Clear
    With ws
        .Range("A1").Value = modText.T("START_TITEL")
        .Range("A1").Font.Size = 20
        .Range("A1").Font.Bold = True
        .Range("A2").Value = modText.T("START_UNTERTITEL")
        .Range("A4").Value = modText.T("START_VERSION")
        .Range("B4").NumberFormat = "@"
        .Range("B4").Value = APP_VERSION
        .Range("A5").Value = modText.T("START_SCHEMA")
        .Range("B5").Value = SCHEMA_VERSION
        .Range("B5").HorizontalAlignment = xlLeft
        .Range("A6").Value = modText.T("START_BUILD")
        .Range("B6").Value = Now
        .Range("B6").NumberFormat = "dd.mm.yyyy hh:mm"
        .Range("B6").HorizontalAlignment = xlLeft
        .Range("A8").Value = modText.T("START_HINWEIS")
        .Range("A8").Font.Italic = True
        .Columns("A").ColumnWidth = 22
        .Columns("B").ColumnWidth = 20
    End With
    HideGridlines ws
    modUI.BuildStartButtons ws
    If wasProt Then ProtectSheet ws
End Sub

Private Sub HideGridlines(ByVal ws As Worksheet)
    ' Gitternetzlinien der Startseite ausblenden (nur wenn ein Fenster existiert)
    Dim w As Window
    On Error Resume Next
    For Each w In ThisWorkbook.Windows
        If w.ActiveSheet Is ws Then w.DisplayGridlines = False ' lint:allow
    Next w
    On Error GoTo 0
End Sub

' Prueft Struktur, Konfiguration, Texte und Protokoll.
Public Function SelfCheck() As String
    Dim out As String, tables As Variant, cols As Variant
    Dim i As Long, j As Long, tbl As ListObject, nTab As Long, nErr As Long

    tables = AllTables()
    For i = LBound(tables) To UBound(tables)
        If modData.TableExists(CStr(tables(i))) Then
            Set tbl = modData.Lo(CStr(tables(i)))
            cols = TableColumns(CStr(tables(i)))
            For j = LBound(cols) To UBound(cols)
                If Not modData.HasColumn(tbl, CStr(cols(j))) Then
                    out = out & "FEHLER: Spalte " & cols(j) & " fehlt in " & tables(i) & vbLf
                    nErr = nErr + 1
                End If
            Next j
            nTab = nTab + 1
        Else
            out = out & "FEHLER: Tabelle " & tables(i) & " fehlt" & vbLf
            nErr = nErr + 1
        End If
    Next i
    out = out & "OK: " & nTab & " von " & (UBound(tables) - LBound(tables) + 1) & " Tabellen vorhanden" & vbLf

    On Error Resume Next
    Dim stdPt As Double
    stdPt = modConfig.GetNum("STD_JE_PT_DEFAULT")
    If Err.Number <> 0 Then
        out = out & "FEHLER: Konfiguration nicht lesbar (" & Err.Description & ")" & vbLf
        Err.Clear
    Else
        out = out & "OK: Konfiguration lesbar (STD_JE_PT_DEFAULT = " & stdPt & ")" & vbLf
    End If

    If Left$(modText.T("APP_TITEL"), 1) = "[" Then
        out = out & "FEHLER: Texte nicht lesbar" & vbLf
    Else
        out = out & "OK: Texte lesbar" & vbLf
    End If

    Dim nFt As Double
    modCalendar.Reset
    nFt = modCalendar.Arbeitstage(DateSerial(Year(Date), 1, 1), DateSerial(Year(Date), 12, 31))
    If Err.Number <> 0 Then
        out = out & "FEHLER: Kalender (" & Err.Description & ")" & vbLf
        Err.Clear
    ElseIf nFt >= 260 Then
        out = out & "FEHLER: keine Feiertage fuer " & Year(Date) & " in tbl_Feiertag" & vbLf
    Else
        out = out & "OK: Kalender " & Year(Date) & ": " & nFt & " Arbeitstage" & vbLf
    End If

    Dim nLog As Long
    nLog = modData.Lo(T_LOG).ListRows.Count
    modLog.LogInfo "modApp", "SelfCheck", "Selbsttest"
    If modData.Lo(T_LOG).ListRows.Count = nLog + 1 Then
        out = out & "OK: Protokoll beschreibbar" & vbLf
    Else
        out = out & "FEHLER: Protokoll nicht beschreibbar" & vbLf
    End If
    If Err.Number <> 0 Then out = out & "FEHLER: " & Err.Description & vbLf
    On Error GoTo 0

    SelfCheck = out
End Function
