Attribute VB_Name = "modUI"
'==============================================================================
' modUI - Einstiegspunkte der Oberflaeche (Schaltflaechen) und UI-Hilfen
'
' Schaltflaechen auf UI_Start rufen Btn_*-Makros auf. Formulare werden immer als
' neue Instanz geoeffnet (Set f = New frmX) und nach dem Schliessen entladen.
'==============================================================================
Option Explicit

Private Const BTN_PREFIX As String = "btn"
Private Const NAV_BUTTON As String = "navStartseite"   ' bewusst ohne Praefix btn (Startseite raeumt nur btn* ab)

'------------------------------------------------------------------------------
' Schaltflaechen
'------------------------------------------------------------------------------

Public Sub Btn_ProjektNeu()
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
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

Public Sub Btn_MitarbeiterNeu()
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
    OpenMitarbeiter ""
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_MitarbeiterNeu"
End Sub

Public Sub Btn_MitarbeiterBearbeiten()
    Dim items As Variant, id As String
    On Error GoTo EH
    items = modMitarbeiter.ListMitarbeiter(True)
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", modText.T("LBL_MITARBEITER")), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_MITARBEITER"), items, "65 pt;160 pt;70 pt;55 pt;70 pt")
    If Len(id) > 0 Then OpenMitarbeiter id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_MitarbeiterBearbeiten"
End Sub

Public Sub Btn_VertragNeu()
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
    OpenVertrag ""
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_VertragNeu"
End Sub

Public Sub Btn_VertragBearbeiten()
    Dim items As Variant, id As String
    On Error GoTo EH
    items = modVertrag.ListVertraege()
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", modText.T("LISTE_VERTRAEGE")), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_VERTRAG"), items, "60 pt;150 pt;70 pt;60 pt;55 pt;60 pt")
    If Len(id) > 0 Then OpenVertrag id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_VertragBearbeiten"
End Sub

Public Sub Btn_ListeVertraege()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_VERTRAG
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeVertraege"
End Sub

Public Sub Btn_Suche()
    Dim f As frmSuche
    On Error GoTo EH
    Set f = New frmSuche
    f.OpenSearch
    Unload f
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Suche"
End Sub

Public Sub Btn_ListeMitarbeiter()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_MA
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeMitarbeiter"
End Sub

Public Sub Btn_ListeProjekte()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_PROJEKT
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeProjekte"
End Sub

' Offene Entwuerfe: Freigabe erneut pruefen und Liste zeigen
Public Sub Btn_Freigabe()
    On Error GoTo EH
    Dim frei As Boolean
    If modSecurity.CanEdit() Then
        modFreigabe.Ausfuehren
        frei = (modFreigabe.LetzteFreigaben() > 0)
    End If
    modApp.BeginBulk
    modListen.RefreshFreigabe
    If frei Then modListen.RefreshVertraege
    modApp.EndBulk
    GotoSheet modListen.SHEET_L_FREIGABE
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Freigabe"
End Sub

Public Sub Btn_ListeRisiken()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_RISIKEN
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeRisiken"
End Sub

Public Sub Btn_ListeAuslauf()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_AUSLAUF
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeAuslauf"
End Sub

Public Sub Btn_ImportHistorie()
    On Error GoTo EH
    GotoSheet modListen.SHEET_L_IMPORT
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ImportHistorie"
End Sub

Public Sub Btn_Dashboard()
    On Error GoTo EH
    GotoSheet modDashboard.SHEET_DB_MANAGEMENT
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Dashboard"
End Sub

' Management-Dashboard als PDF (Ordner Export neben der Arbeitsmappe)
Public Sub Btn_DashboardPdf()
    Dim path As String
    On Error GoTo EH
    path = modDashboard.ExportPdf(modDashboard.SHEET_DB_MANAGEMENT)
    MsgBox modText.T("DB_PDF_FERTIG", path), vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_DashboardPdf"
End Sub

' Parameter und Schwellwerte; nur ADMIN darf aendern, alle anderen sehen die Werte
Public Sub Btn_Konfiguration()
    Dim f As frmKonfiguration, msg As String
    On Error GoTo EH
    Set f = New frmKonfiguration
    f.OpenFor Not modSecurity.IsAdmin()
    msg = f.ResultText
    Unload f
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Konfiguration"
End Sub

' Zurueck zur Startseite (Schaltflaeche auf Listen und Dashboards)
Public Sub Btn_Startseite()
    On Error GoTo EH
    GotoSheet modApp.SHEET_START
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Startseite"
End Sub

' Schaltflaeche "Startseite" auf allen Listen- (L_) und Dashboardblaettern (DB_); vorhandene wird ersetzt.
' Listen: in der freien Zeile 3 ueber der Tabelle; Dashboards: oben rechts (Spalte L).
Public Sub EnsureNavButtons()
    Dim ws As Worksheet, wasProt As Boolean, i As Long, y As Double, x As Double
    For Each ws In ThisWorkbook.Worksheets
        Select Case modApp.SheetPrefix(ws.Name)
            Case "L_", "DB_"
                wasProt = modApp.UnprotectSheet(ws)
                For i = ws.Shapes.Count To 1 Step -1
                    If Left$(ws.Shapes(i).Name, Len(NAV_BUTTON)) = NAV_BUTTON Then ws.Shapes(i).Delete
                Next i
                If modApp.SheetPrefix(ws.Name) = "L_" Then
                    ws.Rows(3).RowHeight = 24
                    x = 2
                    y = ws.Rows(3).Top
                ElseIf ws.Name = modDashboard.SHEET_DB_VERTRAG Then
                    x = ws.Range("M1").Left      ' fuenf Schaltflaechen: E1, G1, I1, K1, M1
                    y = ws.Range("M1").Top
                Else
                    x = ws.Range("L1").Left
                    y = ws.Range("L1").Top
                End If
                AddButton ws, NAV_BUTTON, modText.T("BTN_STARTSEITE"), "modUI.Btn_Startseite", x, y, 120, 20, 9
                NichtDrucken ws.Shapes(NAV_BUTTON)
                ' Dashboards: PDF-Export (und im Vertrags-Dashboard "Vertrag bearbeiten") links daneben
                Select Case ws.Name
                    Case modDashboard.SHEET_DB_MANAGEMENT: NavExtra ws, "Pdf", "BTN_ALS_PDF", "modUI.Btn_DashboardPdf", "J1"
                    Case modDashboard.SHEET_DB_PROJEKT: NavExtra ws, "Pdf", "BTN_ALS_PDF", "modUI.Btn_PdfProjekt", "J1"
                    Case modDashboard.SHEET_DB_MITARBEITER: NavExtra ws, "Pdf", "BTN_ALS_PDF", "modUI.Btn_PdfMitarbeiter", "J1"
                    Case modDashboard.SHEET_DB_VERTRAG
                        NavExtra ws, "Pdf", "BTN_ALS_PDF", "modUI.Btn_PdfVertrag", "K1"
                        NavExtra ws, "Bearbeiten", "BTN_VERTRAG_OEFFNEN", "modUI.Btn_VertragAusDashboard", "I1"
                        NavExtra ws, "Massnahmen", "BTN_MASSNAHMEN", "modUI.Btn_MassnahmeAusDashboard", "G1"
                        NavExtra ws, "Verlaengerung", "BTN_FOLGEVERTRAG", "modUI.Btn_VerlaengerungAusDashboard", "E1"
                        NavExtra ws, "Jahresziele", "BTN_JAHRESZIELE", "modUI.Btn_JahreszielAusDashboard", "O1"
                End Select
                If wasProt Then modApp.ProtectSheet ws
        End Select
    Next ws
End Sub

Private Sub NavExtra(ByVal ws As Worksheet, ByVal suffix As String, ByVal textKey As String, ByVal macroName As String, _
                     ByVal addr As String)
    AddButton ws, NAV_BUTTON & suffix, modText.T(textKey), macroName, ws.Range(addr).Left, ws.Range(addr).Top, 120, 20, 9
    NichtDrucken ws.Shapes(NAV_BUTTON & suffix)
End Sub

' Drilldown: Vertrags- bzw. Projekt-Dashboard mit Auswahl oeffnen
Public Sub OpenVertragDashboard(ByVal vertragId As String)
    modDashboard.SetAuswahl modDashboard.NAME_V_SEL, vertragId
    GotoSheet modDashboard.SHEET_DB_VERTRAG
End Sub

Public Sub OpenProjektDashboard(ByVal projektId As String)
    modDashboard.SetAuswahl modDashboard.NAME_P_SEL, projektId
    GotoSheet modDashboard.SHEET_DB_PROJEKT
End Sub

Public Sub Btn_VertragDashboard()
    On Error GoTo EH
    GotoSheet modDashboard.SHEET_DB_VERTRAG
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_VertragDashboard"
End Sub

Public Sub Btn_ProjektDashboard()
    On Error GoTo EH
    GotoSheet modDashboard.SHEET_DB_PROJEKT
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ProjektDashboard"
End Sub

' Gewaehlten Vertrag des Dashboards in der Maske oeffnen
Public Sub Btn_VertragAusDashboard()
    Dim id As String
    On Error GoTo EH
    id = modDashboard.Auswahl(modDashboard.NAME_V_SEL)
    If Len(id) = 0 Then
        MsgBox modText.T("DB_KEINE_AUSWAHL"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    OpenVertrag id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_VertragAusDashboard"
End Sub

' Massnahmen eines Vertrags (massnahmeId leer = neue anlegen); Listen danach aktualisieren
Public Sub OpenMassnahme(ByVal vertragId As String, Optional ByVal massnahmeId As String = "")
    Dim f As frmMassnahme, saved As Boolean
    Set f = New frmMassnahme
    f.OpenFor vertragId, massnahmeId, Not modSecurity.CanEdit()
    saved = f.Saved
    Unload f
    If saved Then modListen.RefreshMassnahmen
End Sub

' Jahresziele eines Vertrags; nach Aenderungen auf Wunsch neu berechnen (Ampeln, Liste, Dashboard)
Public Sub OpenJahresziel(ByVal vertragId As String)
    Dim f As frmJahresziel, saved As Boolean, msg As String
    Set f = New frmJahresziel
    f.OpenFor vertragId, Not modSecurity.CanEdit()
    saved = f.Saved
    Unload f
    If saved Then
        If MsgBox(modText.T("JZ_NEU_RECHNEN"), vbQuestion + vbYesNo, modText.T("APP_TITEL")) = vbYes Then
            msg = modCalc.Recalculate()
            If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
        End If
    End If
End Sub

' Verlaengerung / Folgevertrag; danach Listen aktualisieren
Public Sub OpenVerlaengerung(ByVal vertragId As String)
    Dim f As frmVerlaengerung, msg As String
    Set f = New frmVerlaengerung
    f.OpenFor vertragId, Not modSecurity.CanEdit()
    msg = f.ResultText
    Unload f
    If Len(msg) > 0 Then
        modApp.BeginBulk
        modListen.RefreshVertraege
        modApp.EndBulk
        MsgBox msg, vbInformation, modText.T("APP_TITEL")
    End If
End Sub

Public Sub Btn_Verlaengerung()
    Dim items As Variant, id As String
    On Error GoTo EH
    items = modVertrag.ListVertraege()
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", modText.T("LISTE_VERTRAEGE")), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_VERTRAG"), items, "65 pt;160 pt;70 pt;55 pt;70 pt;60 pt")
    If Len(id) > 0 Then OpenVerlaengerung id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Verlaengerung"
End Sub

Public Sub Btn_VerlaengerungAusDashboard()
    Dim id As String
    On Error GoTo EH
    id = modDashboard.Auswahl(modDashboard.NAME_V_SEL)
    If Len(id) = 0 Then
        MsgBox modText.T("DB_KEINE_AUSWAHL"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    OpenVerlaengerung id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_VerlaengerungAusDashboard"
End Sub

Public Sub Btn_MassnahmeAusDashboard()
    Dim id As String
    On Error GoTo EH
    id = modDashboard.Auswahl(modDashboard.NAME_V_SEL)
    If Len(id) = 0 Then
        MsgBox modText.T("DB_KEINE_AUSWAHL"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    OpenMassnahme id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_MassnahmeAusDashboard"
End Sub

Public Sub Btn_JahreszielAusDashboard()
    Dim id As String
    On Error GoTo EH
    id = modDashboard.Auswahl(modDashboard.NAME_V_SEL)
    If Len(id) = 0 Then
        MsgBox modText.T("DB_KEINE_AUSWAHL"), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    OpenJahresziel id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_JahreszielAusDashboard"
End Sub

' Startseite: Vertrag auswaehlen, dann Jahresziele pflegen
Public Sub Btn_Jahresziele()
    Dim items As Variant, id As String
    On Error GoTo EH
    items = modVertrag.ListVertraege()
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", modText.T("LISTE_VERTRAEGE")), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_VERTRAG"), items, "65 pt;160 pt;70 pt;55 pt;70 pt;60 pt")
    If Len(id) > 0 Then OpenJahresziel id
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Jahresziele"
End Sub

Public Sub Btn_ListeJahresziele()
    On Error GoTo EH
    modApp.BeginBulk
    modListen.RefreshJahresziele
    modApp.EndBulk
    GotoSheet modListen.SHEET_L_JAHRESZIELE
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeJahresziele"
End Sub

Public Sub Btn_ListeMassnahmen()
    On Error GoTo EH
    modApp.BeginBulk
    modListen.RefreshMassnahmen
    modApp.EndBulk
    GotoSheet modListen.SHEET_L_MASSNAHMEN
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ListeMassnahmen"
End Sub

Public Sub Btn_PdfVertrag()
    On Error GoTo EH
    PdfExport modDashboard.SHEET_DB_VERTRAG, modDashboard.Auswahl(modDashboard.NAME_V_SEL)
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_PdfVertrag"
End Sub

Public Sub Btn_MaDashboard()
    On Error GoTo EH
    GotoSheet modDashboard.SHEET_DB_MITARBEITER
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_MaDashboard"
End Sub

Public Sub Btn_PdfMitarbeiter()
    On Error GoTo EH
    PdfExport modDashboard.SHEET_DB_MITARBEITER, modDashboard.Auswahl(modDashboard.NAME_A_SEL)
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_PdfMitarbeiter"
End Sub

Public Sub Btn_PdfProjekt()
    On Error GoTo EH
    PdfExport modDashboard.SHEET_DB_PROJEKT, modDashboard.Auswahl(modDashboard.NAME_P_SEL)
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_PdfProjekt"
End Sub

Private Sub PdfExport(ByVal sheetName As String, ByVal zusatz As String)
    Dim path As String
    On Error GoTo EH
    path = modDashboard.ExportPdf(sheetName, zusatz)
    MsgBox modText.T("DB_PDF_FERTIG", path), vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "PdfExport"
End Sub

' Schaltflaeche nicht drucken (PrintObject gibt es nur am DrawingObject, nicht am Shape)
Private Sub NichtDrucken(ByVal shp As Shape)
    On Error Resume Next
    shp.DrawingObject.PrintObject = False
End Sub

Private Sub GotoSheet(ByVal sheetName As String)
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If ws.Visible <> xlSheetVisible Then ws.Visible = xlSheetVisible
    Application.Goto ws.Range("A1"), True
End Sub

' Importassistent FLM-Zuordnungen (nur mit Schreibrecht)
Public Sub Btn_ImportFLM()
    Dim f As frmImport
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
    Set f = New frmImport
    f.OpenWizard
    Unload f
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ImportFLM"
End Sub

'' Importassistent CATS-Arbeitszeiten (nur mit Schreibrecht)
Public Sub Btn_ImportCATS()
    Dim f As frmImport
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
    Set f = New frmImport
    f.OpenWizard 1
    Unload f
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_ImportCATS"
End Sub

' Regelkaskade fuer alle CATS-Buchungen neu ausfuehren (nach Pflege von Zuordnungen/Kontierungen)
Public Sub Btn_CatsNeuzuordnen()
    Dim msg As String
    On Error GoTo EH
    If Not modSecurity.RequireEdit() Then Exit Sub
    msg = modImportCATS.Neuzuordnen()
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_CatsNeuzuordnen"
End Sub

' Kennzahlen neu berechnen (auch automatisch nach Importen und "CATS neu zuordnen")
Public Sub Btn_Neuberechnen()
    Dim msg As String
    On Error GoTo EH
    msg = modCalc.Recalculate()
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Neuberechnen"
End Sub

' Forecast-Anpassung: Vertrag waehlen, Maske oeffnen (ohne Schreibrecht nur Ansicht)
Public Sub Btn_FcOverride()
    Dim items As Variant, id As String, f As frmForecastOverride, msg As String
    On Error GoTo EH
    items = modVertrag.ListVertraege()
    If IsEmpty(items) Then
        MsgBox modText.T("MSG_KEINE_DATEN", modText.T("LISTE_VERTRAEGE")), vbInformation, modText.T("APP_TITEL")
        Exit Sub
    End If
    id = PickFromList(modText.T("FRM_AUSWAHL_VERTRAG_FC"), items, "65 pt;160 pt;70 pt;55 pt;70 pt;60 pt")
    If Len(id) = 0 Then Exit Sub
    Set f = New frmForecastOverride
    f.OpenFor id, Not modSecurity.CanEdit()
    msg = f.ResultText
    Unload f
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_FcOverride"
End Sub

' Klaerungsliste aktualisieren und anzeigen
Public Sub Btn_Klaerung()
    On Error GoTo EH
    modApp.BeginBulk
    modListen.RefreshKlaerung
    modApp.EndBulk
    GotoSheet modListen.SHEET_L_KLAERUNG
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Klaerung"
End Sub

' Klaerung einer Gruppe der Klaerungsliste (Doppelklick)
Public Sub OpenKlaerung(ByVal pernr As String, ByVal kont As String, ByVal per As Long, ByVal grund As String)
    Dim g As Variant, f As frmKlaerung, msg As String
    g = modKlaerung.FindGroup(pernr, kont, per, grund)
    If IsEmpty(g) Then
        MsgBox modText.T("KL_SCHON_ERLEDIGT"), vbInformation, modText.T("APP_TITEL")
        modApp.BeginBulk
        modListen.RefreshKlaerung
        modApp.EndBulk
        Exit Sub
    End If
    Set f = New frmKlaerung
    f.OpenFor g, Not modSecurity.CanEdit()
    msg = f.ResultText
    Unload f
    If Len(msg) > 0 Then MsgBox msg, vbInformation, modText.T("APP_TITEL")
End Sub

Public Sub Btn_Tests()
    On Error GoTo EH
    Application.Run "'" & ThisWorkbook.Name & "'!modTestRunner.Test_RunAll"
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Tests"
End Sub

' Oeffnet die Projektmaske (leere ID = neu); ohne Schreibrecht nur zur Ansicht.
Public Sub OpenProjekt(ByVal projektId As String)
    Dim f As frmProjekt, saved As Boolean, msg As String
    Set f = New frmProjekt
    f.OpenFor projektId, Not modSecurity.CanEdit()
    saved = f.Saved
    Unload f
    If saved Then
        modListen.RefreshProjekte
        ' neue Kontierungsmuster koennen Entwuerfe freigeben
        msg = modFreigabe.AusfuehrenSicher()
        modListen.RefreshFreigabe
        If modFreigabe.LetzteFreigaben() > 0 Then
            modListen.RefreshVertraege
            MsgBox msg & vbLf & vbLf & modText.T("FG_NEU_BERECHNEN"), vbInformation, modText.T("APP_TITEL")
        End If
    End If
End Sub

' Oeffnet den Vertragsassistenten (leere ID = neu); ohne Schreibrecht nur zur Ansicht.
Public Sub OpenVertrag(ByVal vertragId As String)
    Dim f As frmVertrag, saved As Boolean
    Set f = New frmVertrag
    f.OpenFor vertragId, Not modSecurity.CanEdit()
    saved = f.Saved
    Unload f
    If saved Then
        ' ergaenzte Pflichtangaben koennen einen importierten Entwurf freigeben
        If modSecurity.CanEdit() Then modFreigabe.AusfuehrenSicher
        modListen.RefreshVertraege
        modListen.RefreshProjekte
        modListen.RefreshFreigabe
    End If
End Sub

' Oeffnet die Mitarbeitermaske (leere ID = neu); ohne Schreibrecht nur zur Ansicht.
Public Sub OpenMitarbeiter(ByVal maId As String)
    Dim f As frmMitarbeiter, saved As Boolean
    Set f = New frmMitarbeiter
    f.OpenFor maId, Not modSecurity.CanEdit()
    saved = f.Saved
    Unload f
    If saved Then
        modListen.RefreshMitarbeiter
        modListen.RefreshVertraege
    End If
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
    If errs.Count > 8 Then
        ShowMeldung modText.T("VAL_TITEL"), Mid$(Replace(s, vbLf, vbCrLf), 3)   ' lange Listen scrollbar/kopierbar
    Else
        MsgBox modText.T("VAL_TITEL") & vbLf & s, vbExclamation, modText.T("APP_TITEL")
    End If
End Sub

' Lange Meldung in einem scrollbaren, kopierbaren Dialog
Public Sub ShowMeldung(ByVal titel As String, ByVal text As String)
    Dim f As frmMeldung
    Set f = New frmMeldung
    f.Zeige titel, text
    Unload f
End Sub

' Benutzer und Rollen (nur ADMIN aendert)
Public Sub Btn_Benutzer()
    Dim f As frmBenutzer, ws As Worksheet, wasProt As Boolean
    On Error GoTo EH
    Set f = New frmBenutzer
    f.OpenFor Not modSecurity.IsAdmin()
    Unload f
    Set ws = ThisWorkbook.Worksheets(modApp.SHEET_START)
    wasProt = modApp.UnprotectSheet(ws)
    UpdateUserInfo ws
    If wasProt Then modApp.ProtectSheet ws
    Exit Sub
EH:
    modErr.Handle "modUI", "Btn_Benutzer"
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

' Datum aus einer Benutzereingabe: TT.MM.JJJJ (auch T.M.JJ), "heute", +N / -N Tage ab heute.
' Leere Eingabe -> Empty und ok = True; ungueltige Eingabe -> ok = False.
Public Function ParseUserDate(ByVal text As String, ByRef ok As Boolean) As Variant
    Dim s As String, d As Date
    ok = True
    s = LCase$(Trim$(text))
    If Len(s) = 0 Then
        ParseUserDate = Empty
    ElseIf s = "heute" Or s = "h" Then
        ParseUserDate = Date
    ElseIf (Left$(s, 1) = "+" Or Left$(s, 1) = "-") And IsAllDigits(Mid$(s, 2)) Then
        ParseUserDate = Date + CLng(Mid$(s, 2)) * IIf(Left$(s, 1) = "-", -1, 1)
    ElseIf modParse.TryParseDate(s, "", d) Then
        ParseUserDate = d
    Else
        ok = False
    End If
End Function

Private Function IsAllDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Or Len(s) > 5 Then Exit Function
    For i = 1 To Len(s)
        If Not Mid$(s, i, 1) Like "#" Then Exit Function
    Next i
    IsAllDigits = True
End Function

Public Function FormatUserDate(ByVal v As Variant) As String
    If IsDate(v) And Not IsEmpty(v) Then FormatUserDate = Format$(v, "dd.mm.yyyy")
End Function

'------------------------------------------------------------------------------
' Startseite
'------------------------------------------------------------------------------

' Legt die Schaltflaechen auf der Startseite neu an (Blatt muss ungeschuetzt sein).
Public Sub BuildStartButtons(ByVal ws As Worksheet)
    Dim i As Long, x0 As Double, x1 As Double, x2 As Double
    For i = ws.Shapes.Count To 1 Step -1
        If Left$(ws.Shapes(i).Name, Len(BTN_PREFIX)) = BTN_PREFIX Then ws.Shapes(i).Delete
    Next i
    x0 = 2
    x1 = 192
    x2 = 382

    UpdateUserInfo ws
    SectionLabel ws, "A10", modText.T("START_BEREICH_STAMMDATEN")
    AddButton ws, "btnProjektNeu", modText.T("BTN_PROJEKT_NEU"), "modUI.Btn_ProjektNeu", x0, ws.Range("A11").Top
    AddButton ws, "btnProjektBearbeiten", modText.T("BTN_PROJEKT_BEARBEITEN"), "modUI.Btn_ProjektBearbeiten", _
              x1, ws.Range("A11").Top
    AddButton ws, "btnJahresziele", modText.T("BTN_JAHRESZIELE_PFLEGEN"), "modUI.Btn_Jahresziele", x2, ws.Range("A11").Top
    AddButton ws, "btnMitarbeiterNeu", modText.T("BTN_MITARBEITER_NEU"), "modUI.Btn_MitarbeiterNeu", _
              x0, ws.Range("A14").Top
    AddButton ws, "btnMitarbeiterBearbeiten", modText.T("BTN_MITARBEITER_BEARBEITEN"), _
              "modUI.Btn_MitarbeiterBearbeiten", x1, ws.Range("A14").Top

    AddButton ws, "btnVertragNeu", modText.T("BTN_VERTRAG_NEU"), "modUI.Btn_VertragNeu", x0, ws.Range("A17").Top
    AddButton ws, "btnVertragBearbeiten", modText.T("BTN_VERTRAG_BEARBEITEN"), "modUI.Btn_VertragBearbeiten", _
              x1, ws.Range("A17").Top
    AddButton ws, "btnFreigabe", modText.T("BTN_FREIGABE"), "modUI.Btn_Freigabe", x2, ws.Range("A17").Top
    AddButton ws, "btnVerlaengerung", modText.T("BTN_VERLAENGERUNG"), "modUI.Btn_Verlaengerung", x2, ws.Range("A14").Top

    SectionLabel ws, "A21", modText.T("START_BEREICH_SUCHE")
    AddButton ws, "btnSuche", modText.T("BTN_SUCHE"), "modUI.Btn_Suche", x0, ws.Range("A22").Top
    AddButton ws, "btnListeVertraege", modText.T("BTN_LISTE_VERTRAEGE"), "modUI.Btn_ListeVertraege", _
              x1, ws.Range("A22").Top
    AddButton ws, "btnListeMitarbeiter", modText.T("BTN_LISTE_MITARBEITER"), "modUI.Btn_ListeMitarbeiter", _
              x2, ws.Range("A22").Top
    AddButton ws, "btnListeProjekte", modText.T("BTN_LISTE_PROJEKTE"), "modUI.Btn_ListeProjekte", _
              x2, ws.Range("A25").Top
    AddButton ws, "btnListeJahresziele", modText.T("BTN_LISTE_JAHRESZIELE"), "modUI.Btn_ListeJahresziele", _
              x0, ws.Range("A25").Top

    SectionLabel ws, "A28", modText.T("START_BEREICH_IMPORT")
    AddButton ws, "btnImportFLM", modText.T("BTN_IMPORT_FLM"), "modUI.Btn_ImportFLM", x0, ws.Range("A29").Top
    AddButton ws, "btnImportCATS", modText.T("BTN_IMPORT_CATS"), "modUI.Btn_ImportCATS", x1, ws.Range("A29").Top
    AddButton ws, "btnCatsNeu", modText.T("BTN_CATS_NEU"), "modUI.Btn_CatsNeuzuordnen", x2, ws.Range("A29").Top
    AddButton ws, "btnKlaerung", modText.T("BTN_KLAERUNG"), "modUI.Btn_Klaerung", x0, ws.Range("A32").Top
    AddButton ws, "btnNeuberechnen", modText.T("BTN_NEUBERECHNEN"), "modUI.Btn_Neuberechnen", x1, ws.Range("A32").Top
    AddButton ws, "btnFcOverride", modText.T("BTN_FC_OVERRIDE"), "modUI.Btn_FcOverride", x2, ws.Range("A32").Top

    SectionLabel ws, "A35", modText.T("START_BEREICH_AUSWERTUNG")
    AddButton ws, "btnListeRisiken", modText.T("BTN_LISTE_RISIKEN"), "modUI.Btn_ListeRisiken", x0, ws.Range("A36").Top
    AddButton ws, "btnListeAuslauf", modText.T("BTN_LISTE_AUSLAUF"), "modUI.Btn_ListeAuslauf", x1, ws.Range("A36").Top
    AddButton ws, "btnImportHistorie", modText.T("BTN_IMPORTHISTORIE"), "modUI.Btn_ImportHistorie", x2, ws.Range("A36").Top

    AddButton ws, "btnDashboard", modText.T("BTN_DASHBOARD"), "modUI.Btn_Dashboard", x0, ws.Range("A39").Top
    AddButton ws, "btnProjektDashboard", modText.T("BTN_PROJEKT_DASHBOARD"), "modUI.Btn_ProjektDashboard", x1, _
              ws.Range("A39").Top
    AddButton ws, "btnVertragDashboard", modText.T("BTN_VERTRAG_DASHBOARD"), "modUI.Btn_VertragDashboard", x2, _
              ws.Range("A39").Top
    AddButton ws, "btnDashboardPdf", modText.T("BTN_DASHBOARD_PDF"), "modUI.Btn_DashboardPdf", x0, ws.Range("A42").Top
    AddButton ws, "btnMaDashboard", modText.T("BTN_MA_DASHBOARD"), "modUI.Btn_MaDashboard", x1, ws.Range("A42").Top
    AddButton ws, "btnMassnahmen", modText.T("BTN_LISTE_MASSNAHMEN"), "modUI.Btn_ListeMassnahmen", x2, ws.Range("A42").Top

    SectionLabel ws, "A45", modText.T("START_BEREICH_VERWALTUNG")
    AddButton ws, "btnKonfiguration", modText.T("BTN_KONFIGURATION"), "modUI.Btn_Konfiguration", x0, ws.Range("A46").Top
    AddButton ws, "btnBenutzer", modText.T("BTN_BENUTZER"), "modUI.Btn_Benutzer", x1, ws.Range("A46").Top
    AddButton ws, "btnUebernahme", modText.T("BTN_UEBERNAHME"), "modUebernahme.Admin_DatenUebernehmen", x2, _
              ws.Range("A46").Top

    If modConfig.GetBool("DEV_MODUS", False) Then
        SectionLabel ws, "A50", modText.T("START_BEREICH_ENTWICKLUNG")
        AddButton ws, "btnTests", modText.T("BTN_TESTS"), "modUI.Btn_Tests", x0, ws.Range("A51").Top
    End If
End Sub

' Zeile "Angemeldet als ... (Rolle ...)" - wird bei jedem Oeffnen fuer den aktuellen Benutzer geschrieben.
Public Sub UpdateUserInfo(ByVal ws As Worksheet)
    ws.Range("A7").Value = modText.T("START_BENUTZER", modApp.CurrentUser(), _
                                     modSecurity.RoleText(modSecurity.CurrentRole()))
End Sub

Private Sub SectionLabel(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String)
    With ws.Range(addr)
        .Value = caption
        .Font.Bold = True
        .Font.Size = 12
    End With
End Sub

Private Sub AddButton(ByVal ws As Worksheet, ByVal nm As String, ByVal caption As String, _
                      ByVal macroName As String, ByVal x As Double, ByVal y As Double, _
                      Optional ByVal w As Double = 180, Optional ByVal h As Double = 30, _
                      Optional ByVal fontSize As Single = 11)
    Dim shp As Shape
    Set shp = ws.Shapes.AddShape(5, x, y + 2, w, h)   ' msoShapeRoundedRectangle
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
        .TextRange.Font.Size = fontSize
        .TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
        .TextRange.ParagraphFormat.Alignment = msoAlignCenter
        .VerticalAnchor = msoAnchorMiddle
    End With
End Sub
