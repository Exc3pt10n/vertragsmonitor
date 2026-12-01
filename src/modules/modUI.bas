Attribute VB_Name = "modUI"
'==============================================================================
' modUI - Einstiegspunkte der Oberflaeche (Schaltflaechen) und UI-Hilfen
'
' Schaltflaechen auf UI_Start rufen Btn_*-Makros auf. Formulare werden immer als
' neue Instanz geoeffnet (Set f = New frmX) und nach dem Schliessen entladen.
'==============================================================================
Option Explicit

Private Const BTN_PREFIX As String = "btn"

'------------------------------------------------------------------------------
' Schaltflaechen
'------------------------------------------------------------------------------

Public Sub Btn_ProjektNeu()
    On Error GoTo EH
    OpenProjekt ""
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ProjektNeu"
End Sub

Public Sub Btn_ProjektBearbeiten()
    Dim items As Variant, id As String
    On Error GoTo EH
    items = modProjekt.ListProjekte()
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", "Projekte"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_PROJEKT"), items, "80 pt;195 pt;65 pt;80 pt")
    If Len(id) > 0 Then OpenProjekt id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ProjektBearbeiten"
End Sub

Public Sub Btn_Tests()
    On Error GoTo EH
    Application.Run "'" & ThisWorkbook.Name & "'!modTestRunner.Test_RunAll"
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Tests"
End Sub

Private Sub OpenProjekt(ByVal projektId As String)
    Dim f As frmProjekt
    Set f = New frmProjekt
    f.OpenFor projektId
    Unload f
End Sub

'------------------------------------------------------------------------------
' Dialog-Hilfen
'------------------------------------------------------------------------------

' Auswahl aus einer Liste (2D-Array, 0-basiert, Spalte 0 = Schluessel). "" bei Abbruch.
Public Function PickFromList(ByVal title As String, ByVal items As Variant, Optional ByVal colWidths As String = "") As String
    Dim f As frmAuswahl
    Set f = New frmAuswahl
    PickFromList = f.Pick(title, items, colWidths)
    Unload f
End Function

' Zeigt Validierungsmeldungen als Liste.
Public Sub ShowErrors(ByVal errs As Collection)
    Dim s As String, e As Variant
    For Each e In errs
        s = s & vbLf & "- " & e
    Next e
    MsgBox modText.T("VAL_TITEL") & vbLf & s, vbExclamation, modText.T("APP_TITEL")
End Sub

' Zahl aus einer Benutzereingabe gemaess Dezimaltrennzeichen des PCs.
' Leere Eingabe -> Empty und ok = True; ungueltige Eingabe -> ok = False.
Public Function ParseUserNumber(ByVal text As String, ByRef ok As Boolean) As Variant
    Dim x As Double, fmt As String
    ok = True
    If Len(Trim$(text)) = 0 Then
        ParseUserNumber = Empty
        Exit Function
    End If
    If Application.International(xlDecimalSeparator) = "," Then fmt = "ZAHL_DE" Else fmt = "ZAHL_EN"
    If Not Application.UseSystemSeparators Then
        If Application.DecimalSeparator = "," Then fmt = "ZAHL_DE" Else fmt = "ZAHL_EN"
    End If
    If modParse.TryParseNumber(text, fmt, x) Then
        ParseUserNumber = x
    Else
        ok = False
    End If
End Function

Public Function FormatUserNumber(ByVal v As Variant, Optional ByVal decimals As Long = 2) As String
    If IsEmpty(v) Or IsNull(v) Or IsError(v) Then Exit Function
    If Not IsNumeric(v) Then
        FormatUserNumber = CStr(v)
    ElseIf decimals = 0 Then
        FormatUserNumber = Format$(v, "#,##0")
    Else
        FormatUserNumber = Format$(v, "#,##0." & String$(decimals, "0"))
    End If
End Function

Public Function FormatUserDate(ByVal v As Variant) As String
    If IsDate(v) And Not IsEmpty(v) Then FormatUserDate = Format$(v, "dd.mm.yyyy")
End Function

'------------------------------------------------------------------------------
' Startseite
'------------------------------------------------------------------------------

' Legt die Schaltflaechen auf der Startseite neu an (Blatt muss ungeschuetzt sein).
Public Sub BuildStartButtons(ByVal ws As Worksheet)
    Dim i As Long
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(BTN_PREFIX)) = BTN_PREFIX Then ws.Shapes(i).Delete
    Next i

    SectionLabel ws, "A10", modText.T("START_BEREICH_STAMMDATEN")
    AddButton ws, "btnProjektNeu", modText.T("BTN_PROJEKT_NEU"), "modUI.Btn_ProjektNeu", ws.Range("A11")
    AddButton ws, "btnProjektBearbeiten", modText.T("BTN_PROJEKT_BEARBEITEN"), "modUI.Btn_ProjektBearbeiten", _
              ws.Range("C11")
    If modConfig.GetBool("DEV_MODUS", False) Then
        SectionLabel ws, "A15", modText.T("START_BEREICH_ENTWICKLUNG")
        AddButton ws, "btnTests", modText.T("BTN_TESTS"), "modUI.Btn_Tests", ws.Range("A16")
    End If
End Sub

Private Sub SectionLabel(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String)
    With ws.Range(addr)
        .Value = caption
        .Font.Bold = True
        .Font.Size = 12
    End With
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal caption As String, _
                      ByVal macroName As String, ByVal anchor As Range)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(5, anchor.Left, anchor.Top + 2, 170, 30)   ' msoShapeRoundedRectangle
    shp.Name = nm
    shp.OnAction = macroName   ' ohne Dateinamen: bleibt nach Umbenennen/Kopieren gueltig
    shp.Placement = xlFreeFloating
    With shp.Fill
        .Visible = msoTrue
        .ForeColor.RGB = RGB(31, 78, 121)
    End With
    shp.Line.Visible = msoFalse
    With shp.TextFrame2
        .TextRange.Text = caption
        .TextRange.Font.Size = 11
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
    End With
End Sub
