Attribute VB_Name = "modDashboard"
'==============================================================================
' modDashboard - Dashboards per VBA-Builder (docs Kap. 16), Phase 8a: Management-Dashboard
'
' Der Builder legt Layout, Formeln, Namen, Diagramme und Formate an; die Werte rechnet Excel per Formel
' (FILTER, SORTBY, XLOOKUP, MAP) aus den R_-Tabellen. Damit ist das Dashboard ohne Makros lesbar und
' umschaltbar (Excel im Browser), und nach jeder Neuberechnung automatisch aktuell.
' Aufbau beim Build (modApp.App_AfterBuild) oder per Alt+F8 -> Admin_DashboardsNeuAufbauen.
' Spezifikation der Kennzahlen: tools/reference_dashboard.py, Test: tests/vba/modTest_Dashboard.bas.
'
' Namen (Arbeitsmappe): DB_M_F_* Filterzellen, DB_M_K_* Kennzahlen, DB_M_TOP_* erste Zelle der Toplisten,
' DB_M_C_* Diagrammdaten (Ueberlaufbereiche), DB_M_MASKE Filtermaske je Zeile von tbl_Kennzahl.
'==============================================================================
Option Explicit

Public Const SHEET_DB_MANAGEMENT As String = "DB_Management"
Private Const PFX As String = "DB_M_"

' Zellen (Layout A4 quer, Spalten B..M; Hilfsspalten ab P ausgeblendet)
Private Const C_D As String = "D2"
Private Const C_QUOTE As String = "G2"
Private Const C_IMPORT As String = "J2"
Private Const C_F_ART As String = "C3"
Private Const C_F_VERANTW As String = "F3"
Private Const C_F_LIEF As String = "I3"
Private Const ROW_TOP_RISIKO As Long = 50
Private Const ROW_TOP_KLEIN As Long = 64

Private mSchritt As String    ' aktueller Aufbauschritt (fuer Fehlermeldungen im Build-Protokoll)

'------------------------------------------------------------------------------
' Aufbau
'------------------------------------------------------------------------------

' Baut alle Dashboards neu auf; Rueckgabe fuer das Build-Protokoll ("OK: ..." / "FEHLER: ...")
Public Function BuildAll() As String
    On Error GoTo EH
    BuildManagement
    BuildAll = "OK: Dashboard " & SHEET_DB_MANAGEMENT & " aufgebaut" & vbLf
    Exit Function
EH:
    BuildAll = "FEHLER: Dashboard " & SHEET_DB_MANAGEMENT & " (Schritt " & mSchritt & "): " & Err.Number & " - " & _
               Err.Description & vbLf
End Function

' Admin-Makro (Alt+F8): Dashboards neu aufbauen (Filter werden zurueckgesetzt)
Public Sub Admin_DashboardsNeuAufbauen()
    Dim msg As String
    On Error GoTo EH
    modApp.BeginBulk
    msg = BuildAll()
    modApp.EndBulk
    MsgBox msg, vbInformation, modText.T("APP_TITEL")
    Exit Sub
EH:
    modErr.Handle "modDashboard", "Admin_DashboardsNeuAufbauen"
End Sub

Public Sub BuildManagement()
    Dim ws As Worksheet
    Set ws = ThisWorkbook.Worksheets(SHEET_DB_MANAGEMENT)
    mSchritt = "Blattschutz": modApp.UnprotectSheet ws
    mSchritt = "Leeren": ClearSheet ws
    mSchritt = "Layout": LayoutBasics ws
    mSchritt = "Hilfsbereiche": Helpers ws
    mSchritt = "Kopf": Header ws
    mSchritt = "Kacheln": Kacheln ws
    mSchritt = "Termine": Termine ws
    mSchritt = "Toplisten": Toplisten ws
    mSchritt = "Diagramme": Diagramme ws
    mSchritt = "Druck": Druck ws
    mSchritt = "Schutz"
    ws.Cells.Locked = True
    ws.Range(C_F_ART & "," & C_F_VERANTW & "," & C_F_LIEF).Locked = False
    If Not modConfig.GetBool("DEV_MODUS", False) Then modApp.ProtectSheet ws
    mSchritt = "Navigation": modUI.EnsureNavButtons
    mSchritt = ""
End Sub

Private Sub ClearSheet(ByVal ws As Worksheet)
    Dim i As Long, nm As Name
    For i = ws.ChartObjects.Count To 1 Step -1
        ws.ChartObjects(i).Delete
    Next i
    ws.Cells.FormatConditions.Delete
    ws.Cells.Validation.Delete
    ws.Cells.Clear
    ws.Columns.Hidden = False
    For i = ThisWorkbook.Names.Count To 1 Step -1
        Set nm = ThisWorkbook.Names(i)
        If Left$(nm.Name, Len(PFX)) = PFX Then nm.Delete
    Next i
End Sub

Private Sub LayoutBasics(ByVal ws As Worksheet)
    Dim j As Long
    ws.Cells.Font.Name = "Calibri"
    ws.Cells.Font.Size = 10
    ws.Columns("A").ColumnWidth = 2
    For j = 2 To 13
        ws.Columns(j).ColumnWidth = 13
    Next j
    ws.Columns("I").ColumnWidth = 16
    ws.Range("A1:N80").Interior.Color = RGB(255, 255, 255)   ' wirkt wie ausgeblendete Gitternetzlinien
End Sub

'------------------------------------------------------------------------------
' Formelbausteine
'------------------------------------------------------------------------------

Private Function K(ByVal col As String) As String
    K = TC(T_KENNZAHL, col)
End Function

' Strukturierter Verweis Tabelle[Spalte]
Private Function TC(ByVal tableName As String, ByVal col As String) As String
    TC = tableName & "[" & col & "]"
End Function

Private Function Q(ByVal s As String) As String
    Q = """" & Replace(s, """", """""") & """"
End Function

Private Sub SetF(ByVal ws As Worksheet, ByVal addr As String, ByVal f As String, Optional ByVal nm As String = "", _
                 Optional ByVal fmt As String = "")
    ws.Range(addr).Formula2 = "=" & f
    If Len(fmt) > 0 Then ws.Range(addr).NumberFormat = fmt
    If Len(nm) > 0 Then AddName nm, "=" & ws.Name & "!" & ws.Range(addr).Address
End Sub

Private Sub AddName(ByVal nm As String, ByVal refersTo As String)
    ThisWorkbook.Names.Add Name:=nm, RefersTo:=refersTo
End Sub

' Ueberlaufbereich als Name (z. B. =DB_Management!$P$5#)
Private Sub AddSpillName(ByVal ws As Worksheet, ByVal nm As String, ByVal addr As String)
    AddName nm, "=" & ws.Name & "!" & ws.Range(addr).Address & "#"
End Sub

' Ampelcode -> Symbol + Text (wie modListen.AmpelText), elementweise fuer Arrays
Private Function AmpelF(ByVal expr As String) As String
    AmpelF = "LET(a_," & expr & ",IF(a_=""ROT"",UNICHAR(9679)&" & Q(" " & modText.T("LST_AMPEL_ROT")) & _
             ",IF(a_=""GELB"",UNICHAR(9650)&" & Q(" " & modText.T("LST_AMPEL_GELB")) & _
             ",IF(a_=""GRAU"",UNICHAR(9632)&" & Q(" " & modText.T("LST_AMPEL_GRAU")) & _
             ",IF(a_=""GRUEN"",UNICHAR(9675)&" & Q(" " & modText.T("LST_AMPEL_GRUEN")) & ","""")))))"
End Function

' leere Zellen als "" statt 0
Private Function Blank(ByVal ref As String) As String
    Blank = "IF(" & ref & "="""",""""," & ref & ")"
End Function

Private Function MaskeN() As String
    MaskeN = PFX & "MASKE"
End Function

Private Function StandN() As String
    StandN = PFX & "D"
End Function

'------------------------------------------------------------------------------
' Hilfsbereiche (Spalten P..AI, ausgeblendet)
'------------------------------------------------------------------------------

Private Sub Helpers(ByVal ws As Worksheet)
    ' Auswahllisten der Filter
    ws.Range("AD4").Value = "Liste Art"
    SetF ws, "AD5", "IFERROR(SORT(UNIQUE(FILTER(" & K(COL_VERTRAGSART) & "," & K(COL_VERTRAGSART) & "<>""""))),"""")"
    AddSpillName ws, PFX & "L_ART", "AD5"
    ws.Range("AE4").Value = "Liste Verantwortlich"
    SetF ws, "AE5", "IFERROR(SORT(UNIQUE(FILTER(" & TC(T_PROJEKT_KENNZAHL, COL_VERANTWORTLICHER) & "," & _
                    TC(T_PROJEKT_KENNZAHL, COL_VERANTWORTLICHER) & "<>""""))),"""")"
    AddSpillName ws, PFX & "L_VERANTW", "AE5"
    ws.Range("AF4").Value = "Liste Lieferant"
    SetF ws, "AF5", "IFERROR(SORT(UNIQUE(FILTER(" & K(COL_LIEFERANT_ID) & "," & K(COL_LIEFERANT_ID) & "<>""""))),"""")"
    AddSpillName ws, PFX & "L_LIEF", "AF5"

    ' Filterzellen (Namen vor der Maske)
    AddName PFX & "F_ART", "=" & ws.Name & "!" & ws.Range(C_F_ART).Address
    AddName PFX & "F_VERANTW", "=" & ws.Name & "!" & ws.Range(C_F_VERANTW).Address
    AddName PFX & "F_LIEF", "=" & ws.Name & "!" & ws.Range(C_F_LIEF).Address

    ' Filtermaske je Zeile von tbl_Kennzahl (1 = Zeile gehoert zur Auswahl)
    ws.Range("AH4").Value = "Maske"
    SetF ws, "AH5", "SIGN(ROW(" & K(COL_VERTRAG_ID) & "))" & _
        "*IF(" & PFX & "F_ART="""",1,--(" & K(COL_VERTRAGSART) & "=" & PFX & "F_ART))" & _
        "*IF(" & PFX & "F_LIEF="""",1,--(" & K(COL_LIEFERANT_ID) & "&""""=" & PFX & "F_LIEF&""""))" & _
        "*IF(" & PFX & "F_VERANTW="""",1,--(XLOOKUP(" & K(COL_PROJEKT_ID) & "," & TC(T_PROJEKT_KENNZAHL, COL_PROJEKT_ID) & "," & _
        TC(T_PROJEKT_KENNZAHL, COL_VERANTWORTLICHER) & ","""")&""""=" & PFX & "F_VERANTW&""""))"
    AddSpillName ws, MaskeN(), "AH5"
    ' Verlaengerungsbedarf je Zeile aus tbl_Vertrag
    ws.Range("AI4").Value = "Verl.-Bedarf"
    SetF ws, "AI5", "XLOOKUP(" & K(COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_VERTRAG_ID) & "," & TC(T_VERTRAG, COL_VERL_BEDARF) & ","""")&"""""
    AddSpillName ws, PFX & "VERL", "AI5"

    ' Diagramm Ampel je Vertragsart
    ws.Range("P4").Resize(1, 5).Value = Array("Art", "Rot", "Gelb", "Grau", "Gruen")
    SetF ws, "P5", "LET(m_," & MaskeN() & "*(" & K(COL_VERTRAGSART) & "<>""""),IF(SUM(m_)=0,""-""," & _
                   "SORT(UNIQUE(FILTER(" & K(COL_VERTRAGSART) & ",m_)))))"
    AddSpillName ws, PFX & "C_ART", "P5"
    ArtSerie ws, "Q5", "ROT", "C_ROT"
    ArtSerie ws, "R5", "GELB", "C_GELB"
    ArtSerie ws, "S5", "GRAU", "C_GRAU"
    ArtSerie ws, "T5", "GRUEN", "C_GRUEN"

    ' Diagramm Budget/Forecast je Projekt
    ws.Range("V4").Resize(1, 3).Value = Array("Projekt", "Budget", "Forecast")
    SetF ws, "V5", "LET(m_," & MaskeN() & "*(" & K(COL_PROJEKT_ID) & "<>""""),IF(SUM(m_)=0,""-""," & _
                   "SORT(UNIQUE(FILTER(" & K(COL_PROJEKT_ID) & ",m_)))))"
    AddSpillName ws, PFX & "C_PROJ", "V5"
    SetF ws, "W5", "MAP(" & PFX & "C_PROJ,LAMBDA(p_,SUM(" & MaskeN() & "*(" & K(COL_PROJEKT_ID) & "=p_)*" & _
                   K(COL_BUDGET_EUR) & ")))"
    AddSpillName ws, PFX & "C_PROJ_BUDGET", "W5"
    SetF ws, "X5", "MAP(" & PFX & "C_PROJ,LAMBDA(p_,SUM(" & MaskeN() & "*(" & K(COL_PROJEKT_ID) & "=p_)*" & FcOderIst() & ")))"
    AddSpillName ws, PFX & "C_PROJ_FC", "X5"

    ' Prognoseverlauf aus tbl_Snapshot (ohne Filter)
    ws.Range("Z4").Resize(1, 3).Value = Array("Datenstand", "Forecast", "Budget")
    ws.Range("Z5").Resize(500, 1).NumberFormat = "dd.mm.yyyy"   ' Ueberlaufzellen erben das Format nicht
    SetF ws, "Z5", "LET(d_," & TC(T_SNAPSHOT, COL_DATENSTAND) & ",IF(COUNT(d_)=0,""-"",SORT(UNIQUE(FILTER(d_,d_<>"""")))))", , "dd.mm.yyyy"
    AddSpillName ws, PFX & "C_DAT", "Z5"
    SetF ws, "AA5", "MAP(" & PFX & "C_DAT,LAMBDA(x_,SUM((" & TC(T_SNAPSHOT, COL_DATENSTAND) & "=x_)*" & TC(T_SNAPSHOT, COL_FC_EUR_ENDE) & ")))"
    AddSpillName ws, PFX & "C_DAT_FC", "AA5"
    SetF ws, "AB5", "MAP(" & PFX & "C_DAT,LAMBDA(x_,SUM((" & TC(T_SNAPSHOT, COL_DATENSTAND) & "=x_)*" & TC(T_SNAPSHOT, COL_BUDGET_EUR) & ")))"
    AddSpillName ws, PFX & "C_DAT_BUDGET", "AB5"

    ws.Range("P:AI").EntireColumn.Hidden = True
End Sub

Private Sub ArtSerie(ByVal ws As Worksheet, ByVal addr As String, ByVal code As String, ByVal nm As String)
    SetF ws, addr, "MAP(" & PFX & "C_ART,LAMBDA(a_,SUM(" & MaskeN() & "*(" & K(COL_VERTRAGSART) & "=a_)*(" & _
                   K(COL_AMPEL) & "=" & Q(code) & "))))"
    AddSpillName ws, PFX & nm, addr
End Sub

' Forecast EUR, ersatzweise Ist EUR (elementweise)
Private Function FcOderIst() As String
    FcOderIst = "IF(" & K(COL_FC_EUR_ENDE) & "=""""," & K(COL_IST_EUR) & "," & K(COL_FC_EUR_ENDE) & ")"
End Function

'------------------------------------------------------------------------------
' Kopf, Kacheln, Termine
'------------------------------------------------------------------------------

Private Sub Header(ByVal ws As Worksheet)
    Dim impMaske As String
    With ws.Range("B1")
        .Value = modText.T("DB_M_TITEL")
        .Font.Size = 18
        .Font.Bold = True
    End With
    ws.Range("C2").Value = modText.T("DB_DATENSTAND")
    SetF ws, C_D, "IF(MAX(" & K(COL_DATENSTAND) & ")=0,""""," & "MAX(" & K(COL_DATENSTAND) & "))", PFX & "D", "dd.mm.yyyy"
    ws.Range("F2").Value = modText.T("DB_ZUORDNUNG")
    ' letzter nicht abgebrochener CATS-Import
    impMaske = "(" & TC(T_IMPORT, COL_IMPORT_TYP) & "=" & Q(modImportCATS.IMPORT_TYP) & ")*(" & TC(T_IMPORT, COL_STATUS) & _
          "<>""ABGEBROCHEN"")"
    SetF ws, C_QUOTE, "LET(t_," & impMaske & ",z_,XLOOKUP(1,t_," & TC(T_IMPORT, COL_STD_ZUGEORDNET) & ","""",0,-1)," & _
         "g_,XLOOKUP(1,t_," & TC(T_IMPORT, COL_STD_GESAMT) & ","""",0,-1),IFERROR(z_/g_,""""))", PFX & "K_QUOTE", "0.0%"
    ws.Range("I2").Value = modText.T("DB_IMPORT_VOM")
    SetF ws, C_IMPORT, "XLOOKUP(1," & impMaske & "," & TC(T_IMPORT, COL_ZEITPUNKT) & ","""",0,-1)", , "dd.mm.yyyy"
    ws.Range("C2,F2,I2").HorizontalAlignment = xlRight
    ws.Range("B2:M2").Font.Color = RGB(89, 89, 89)

    ' Filter
    ws.Range("B3").Value = modText.T("DB_F_ART")
    ws.Range("E3").Value = modText.T("DB_F_VERANTW")
    ws.Range("H3").Value = modText.T("DB_F_LIEF")
    ws.Range("K3").Value = modText.T("DB_F_HINWEIS")
    ws.Range("K3").Font.Italic = True
    ws.Range("B3,E3,H3").HorizontalAlignment = xlRight
    FilterZelle ws, C_F_ART, PFX & "L_ART"
    FilterZelle ws, C_F_VERANTW, PFX & "L_VERANTW"
    FilterZelle ws, C_F_LIEF, PFX & "L_LIEF"
End Sub

Private Sub FilterZelle(ByVal ws As Worksheet, ByVal addr As String, ByVal listName As String)
    With ws.Range(addr)
        .NumberFormat = "@"
        .Interior.Color = RGB(255, 242, 204)
        .Borders.LineStyle = xlContinuous
        .Borders.Color = RGB(191, 191, 191)
        .Validation.Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="=" & listName
        .Validation.IgnoreBlank = True
        .Validation.InCellDropdown = True
    End With
End Sub

Private Sub Kacheln(ByVal ws As Worksheet)
    Dim b As String
    Kachel ws, "B5:C8", modText.T("DB_K_AKTIV")
    SetF ws, "B6", "SUM(" & MaskeN() & "*(" & K(COL_STATUS) & "=""AKTIV""))", PFX & "K_AKTIV", "#,##0"

    Kachel ws, "D5:E8", modText.T("DB_K_KRITISCH")
    SetF ws, "D6", AnzahlAmpel("ROT"), PFX & "K_ROT", "#,##0"
    SetF ws, "E6", AnzahlAmpel("GELB"), PFX & "K_GELB", "#,##0"
    SetF ws, "E7", AnzahlAmpel("GRAU"), PFX & "K_GRAU", "#,##0"
    ws.Range("D7").Value = modListen.AmpelText("GRAU")
    ws.Range("D8").Value = modListen.AmpelText("ROT") & " / " & modListen.AmpelText("GELB")
    ws.Range("D6").Font.Color = RGB(192, 0, 0)
    ws.Range("E6").Font.Color = RGB(191, 143, 0)

    Kachel ws, "F5:G8", modText.T("DB_K_MA_KRIT")
    SetF ws, "F6", "SUM(--(" & TC(T_MA_KENNZAHL, COL_ANZ_KRITISCH) & ">0))", PFX & "K_MA_KRIT", "#,##0"
    ws.Range("F8").Value = modText.T("DB_K_MA_HINWEIS")

    ' Budgetkennzahlen ueber aktive Vertraege mit Budget
    b = "LET(b_," & MaskeN() & "*(" & K(COL_STATUS) & "=""AKTIV"")*(" & K(COL_BUDGET_EUR) & "<>""""),s_,SUM(b_*" & _
        K(COL_BUDGET_EUR) & "),IF(s_=0,"""",SUM(b_*"
    Kachel ws, "H5:I8", modText.T("DB_K_VERBRAUCH")
    SetF ws, "H6", b & K(COL_IST_EUR) & ")/s_))", PFX & "K_VERBRAUCH", "0.0%"
    ws.Range("H7").Value = modText.T("DB_K_ZEIT")
    SetF ws, "I7", b & K(COL_BUDGET_EUR) & "*" & K(COL_ZEIT_PCT) & ")/s_))", PFX & "K_ZEIT", "0.0%"

    Kachel ws, "J5:K8", modText.T("DB_K_FORECAST")
    SetF ws, "J6", b & FcOderIst() & ")/s_))", PFX & "K_FC", "0.0%"
    ws.Range("J8").Value = modText.T("DB_K_FORECAST_HINWEIS")

    Kachel ws, "L5:M8", modText.T("DB_K_MEHRKOSTEN")
    SetF ws, "L6", "SUM(" & MaskeN() & "*(" & K(COL_STATUS) & "=""AKTIV"")*" & K(COL_MEHRKOSTEN_EUR) & ")", _
         PFX & "K_MEHRKOSTEN", "#,##0 ""EUR"""
End Sub

Private Function AnzahlAmpel(ByVal code As String) As String
    AnzahlAmpel = "SUM(" & MaskeN() & "*(" & K(COL_AMPEL) & "=" & Q(code) & "))"
End Function

Private Sub Kachel(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String)
    Dim r As Range
    Set r = ws.Range(addr)
    r.Interior.Color = RGB(242, 242, 242)
    r.BorderAround xlContinuous, xlThin, , RGB(217, 217, 217)
    With r.Cells(1, 1)
        .Value = caption
        .Font.Bold = True
        .Font.Color = RGB(64, 64, 64)
    End With
    With r.Rows(2)
        .Font.Size = 20
        .Font.Bold = True
        .HorizontalAlignment = xlLeft
    End With
    r.Rows(4).Font.Size = 8
    r.Rows(4).Font.Color = RGB(118, 118, 118)
End Sub

Private Sub Termine(ByVal ws As Worksheet)
    Dim e As String, a As String
    e = "LET(e_," & MaskeN() & "*((" & K(COL_STATUS) & "=""AKTIV"")+(" & K(COL_STATUS) & "=""ENTWURF""))*(" & PFX & _
        "VERL<>""NEIN"")*(" & K(COL_ENDE) & ">" & StandN() & ")*(" & K(COL_ENTSCHEIDUNG_BIS) & "<>""""),t_," & _
        K(COL_ENTSCHEIDUNG_BIS) & "-N(" & StandN() & "),SUM(e_*"
    a = "LET(a_," & MaskeN() & "*((" & K(COL_STATUS) & "=""AKTIV"")+(" & K(COL_STATUS) & "=""ENTWURF""))*(" & _
        K(COL_START) & "<>"""")*(" & K(COL_ENDE) & "<>""""),r_," & K(COL_REST_KT) & ",SUM(a_*"
    ws.Range("B10").Value = modText.T("DB_ENTSCHEIDUNGEN")
    ws.Range("B11").Value = modText.T("DB_AUSLAUF")
    ws.Range("B10:B11").Font.Bold = True
    ws.Range("D9").Value = modText.T("LST_UEBERFAELLIG")
    ws.Range("F9").Value = modText.T("LST_BIS_TAGE", "30")
    ws.Range("H9").Value = modText.T("DB_TAGE_SPANNE", "31", "60")
    ws.Range("J9").Value = modText.T("DB_TAGE_SPANNE", "61", "90")
    ws.Range("B9:M9").Font.Color = RGB(118, 118, 118)
    SetF ws, "D10", e & "(t_<0)))", PFX & "K_UEBERFAELLIG", "0"
    SetF ws, "F10", e & "(t_>=0)*(t_<=30)))", PFX & "K_E30", "0"
    SetF ws, "H10", e & "(t_>=31)*(t_<=60)))", PFX & "K_E60", "0"
    SetF ws, "J10", e & "(t_>=61)*(t_<=90)))", PFX & "K_E90", "0"
    ws.Range("D11").Value = "-"
    SetF ws, "F11", a & "(r_>=0)*(r_<=30)))", PFX & "K_A30", "0"
    SetF ws, "H11", a & "(r_>=31)*(r_<=60)))", PFX & "K_A60", "0"
    SetF ws, "J11", a & "(r_>=61)*(r_<=90)))", PFX & "K_A90", "0"
    ws.Range("D10:J11").Font.Bold = True
    ws.Range("D9:J11").HorizontalAlignment = xlCenter    ' Zahlen unter ihren Ueberschriften
    ws.Range("D10").Font.Color = RGB(192, 0, 0)
    ws.Range("L10").Value = modText.T("DB_LISTE_AUSLAUF")
    ws.Range("L10").Font.Italic = True
End Sub

'------------------------------------------------------------------------------
' Toplisten
'------------------------------------------------------------------------------

Private Sub Toplisten(ByVal ws As Worksheet)
    Dim r As Long, m As String, x As String, kopf As Variant
    ' Top 10 Risiken
    r = ROW_TOP_RISIKO
    Ueberschrift ws, "B" & (r - 2), modText.T("DB_TOP_RISIKEN")
    kopf = Array("SP_AMPEL", "SP_ID", "SP_PROJEKT", "SP_LIEFERANT", "SP_ENDE", "DB_SP_FC_BUDGET", "SP_MEHRKOSTEN", _
                 "SP_AMPEL_GRUND")
    Kopfzeile ws, ws.Range("B" & (r - 1)), kopf
    m = "(" & K(COL_AMPEL) & "=""ROT"")+(" & K(COL_AMPEL) & "=""GELB"")+(" & K(COL_AMPEL) & "=""GRAU"")"
    x = "HSTACK(" & AmpelF(K(COL_AMPEL)) & "," & K(COL_VERTRAG_ID) & "," & K(COL_PROJEKT_ID) & "&""""," & _
        K(COL_LIEFERANT_ID) & "&""""," & Blank(K(COL_ENDE)) & ",IF(" & K(COL_FC_EUR_ENDE) & "="""",""""," & _
        "IFERROR(" & K(COL_FC_EUR_ENDE) & "/" & K(COL_BUDGET_EUR) & ",""""))," & Blank(K(COL_MEHRKOSTEN_EUR)) & "," & _
        K(COL_AMPEL_GRUND) & "&"""")"
    SetF ws, "B" & r, TopFormel(m, x, K(COL_RISIKO_SCORE), 10), PFX & "TOP_RISIKO"
    ws.Range("F" & r).Resize(10, 1).NumberFormat = "dd.mm.yyyy"
    ws.Range("G" & r).Resize(10, 1).NumberFormat = "0.0%"
    ws.Range("H" & r).Resize(10, 1).NumberFormat = "#,##0"
    modListen.AmpelFormat ws.Range("B" & r).Resize(10, 1)

    ' Top 5 Forecast-Veraenderung ggue. Vormonat
    r = ROW_TOP_KLEIN
    Ueberschrift ws, "B" & (r - 2), modText.T("DB_TOP_DELTA")
    Kopfzeile ws, ws.Range("B" & (r - 1)), Array("SP_ID", "SP_BEZEICHNUNG", "DB_SP_DELTA_EUR", "DB_SP_DELTA_PCT")
    x = "HSTACK(" & K(COL_VERTRAG_ID) & "," & K(COL_BEZEICHNUNG) & "&""""," & K(COL_FC_DELTA_EUR_1M) & "," & _
        Blank(K(COL_FC_DELTA_PCT_1M)) & ")"
    SetF ws, "B" & r, TopFormel("(" & K(COL_FC_DELTA_EUR_1M) & "<>"""")", x, "ABS(" & K(COL_FC_DELTA_EUR_1M) & ")", 5), _
         PFX & "TOP_DELTA"
    ws.Range("D" & r).Resize(5, 1).NumberFormat = "+#,##0;-#,##0;0"
    ws.Range("E" & r).Resize(5, 1).NumberFormat = "+0.0%;-0.0%;0.0%"

    ' Top 5 Kosten (Forecast EUR)
    Ueberschrift ws, "H" & (r - 2), modText.T("DB_TOP_KOSTEN")
    Kopfzeile ws, ws.Range("H" & (r - 1)), Array("SP_ID", "SP_BEZEICHNUNG", "SP_FC_EUR", "SP_BUDGET_EUR")
    x = "HSTACK(" & K(COL_VERTRAG_ID) & "," & K(COL_BEZEICHNUNG) & "&""""," & K(COL_FC_EUR_ENDE) & "," & _
        Blank(K(COL_BUDGET_EUR)) & ")"
    SetF ws, "H" & r, TopFormel("(" & K(COL_FC_EUR_ENDE) & "<>"""")", x, K(COL_FC_EUR_ENDE), 5), PFX & "TOP_KOSTEN"
    ws.Range("J" & r).Resize(5, 2).NumberFormat = "#,##0"
End Sub

' Top-n: Zeilen x mit Bedingung bed (zusaetzlich zur Filtermaske), absteigend nach schluessel, dann VERTRAG_ID
Private Function TopFormel(ByVal bed As String, ByVal x As String, ByVal schluessel As String, ByVal n As Long) As String
    TopFormel = "LET(m_," & MaskeN() & "*(" & bed & "),IF(SUM(m_)=0," & Q(modText.T("DB_KEINE")) & ",TAKE(SORTBY(FILTER(" & _
                x & ",m_),FILTER(" & schluessel & ",m_),-1,FILTER(" & K(COL_VERTRAG_ID) & ",m_),1)," & n & ")))"
End Function

Private Sub Ueberschrift(ByVal ws As Worksheet, ByVal addr As String, ByVal caption As String)
    With ws.Range(addr)
        .Value = caption
        .Font.Bold = True
        .Font.Size = 12
    End With
End Sub

Private Sub Kopfzeile(ByVal ws As Worksheet, ByVal start As Range, ByVal keys As Variant)
    Dim j As Long
    For j = LBound(keys) To UBound(keys)
        start.Offset(0, j - LBound(keys)).Value = modText.T(CStr(keys(j)))
    Next j
    With start.Resize(1, UBound(keys) - LBound(keys) + 1)
        .Font.Bold = True
        .Interior.Color = RGB(221, 235, 247)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With
End Sub

'------------------------------------------------------------------------------
' Diagramme
'------------------------------------------------------------------------------

Private Sub Diagramme(ByVal ws As Worksheet)
    Dim ch As Chart
    Set ch = NewChart(ws, ws.Range("B13:G29"), "chtAmpelArt", modText.T("DB_C_AMPEL_ART"))
    AddSerie ch, modListen.AmpelText("ROT"), "C_ROT", "C_ART", RGB(192, 0, 0)
    AddSerie ch, modListen.AmpelText("GELB"), "C_GELB", "C_ART", RGB(255, 192, 0)
    AddSerie ch, modListen.AmpelText("GRAU"), "C_GRAU", "C_ART", RGB(166, 166, 166)
    AddSerie ch, modListen.AmpelText("GRUEN"), "C_GRUEN", "C_ART", RGB(112, 173, 71)
    ch.ChartType = xlBarStacked
    Achse ch, "0", 1

    Set ch = NewChart(ws, ws.Range("H13:M29"), "chtProjekte", modText.T("DB_C_PROJEKTE"))
    AddSerie ch, modText.T("SP_BUDGET_EUR"), "C_PROJ_BUDGET", "C_PROJ", RGB(191, 191, 191)
    AddSerie ch, modText.T("SP_FC_EUR"), "C_PROJ_FC", "C_PROJ", RGB(68, 114, 196)
    ch.ChartType = xlBarClustered
    Achse ch, "#,##0"

    Set ch = NewChart(ws, ws.Range("B31:M46"), "chtVerlauf", modText.T("DB_C_VERLAUF"))
    AddSerie ch, modText.T("SP_FC_EUR"), "C_DAT_FC", "C_DAT", RGB(68, 114, 196)
    AddSerie ch, modText.T("SP_BUDGET_EUR"), "C_DAT_BUDGET", "C_DAT", RGB(127, 127, 127)
    ch.ChartType = xlLineMarkers
    ch.SeriesCollection(2).Format.Line.DashStyle = msoLineDash
    Achse ch, "#,##0"
End Sub

' Wertachse: Zahlenformat, bei Anzahlen ganzzahlige Teilung; Minimum 0
Private Sub Achse(ByVal ch As Chart, ByVal fmt As String, Optional ByVal teilung As Double = 0)
    On Error Resume Next   ' reine Darstellung - darf den Aufbau nicht abbrechen
    With ch.Axes(xlValue)
        .TickLabels.NumberFormat = fmt
        .MinimumScale = 0
        If teilung > 0 Then .MajorUnit = teilung
    End With
End Sub

Private Function NewChart(ByVal ws As Worksheet, ByVal area As Range, ByVal nm As String, ByVal title As String) As Chart
    Dim co As ChartObject
    Set co = ws.ChartObjects.Add(area.Left, area.Top, area.Width, area.Height)
    co.Name = nm
    co.Placement = xlMove
    With co.Chart
        Do While .SeriesCollection.Count > 0
            .SeriesCollection(1).Delete
        Loop
        .HasTitle = True
        .ChartTitle.Text = title
        .ChartTitle.Font.Size = 11
        .PlotVisibleOnly = False      ' Daten stehen in ausgeblendeten Hilfsspalten
        .HasLegend = True
        .Legend.Position = xlLegendPositionBottom
    End With
    Set NewChart = co.Chart
End Function

Private Sub AddSerie(ByVal ch As Chart, ByVal caption As String, ByVal valName As String, ByVal catName As String, _
                     ByVal farbe As Long)
    Dim s As Series, pre As String
    pre = "='" & ThisWorkbook.Name & "'!" & PFX
    Set s = ch.SeriesCollection.NewSeries
    s.Name = caption
    s.Values = pre & valName
    s.XValues = pre & catName
    s.Format.Fill.ForeColor.RGB = farbe
    s.Format.Line.ForeColor.RGB = farbe
End Sub

'------------------------------------------------------------------------------
' Druck und PDF
'------------------------------------------------------------------------------

Private Sub Druck(ByVal ws As Worksheet)
    On Error Resume Next   ' ohne installierten Drucker kann PageSetup scheitern - Dashboard bleibt nutzbar
    ws.PageSetup.PrintArea = "$B$1:$M$" & (ROW_TOP_KLEIN + 5)
    With ws.PageSetup
        .Orientation = xlLandscape
        .PaperSize = xlPaperA4
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = False      ' Hoehe frei, damit der manuelle Seitenumbruch gilt
        .CenterHorizontally = True
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
        .CenterFooter = "&8" & modText.T("DB_M_TITEL") & " - &P/&N"
    End With
    ' Seite 1: Kopf, Kacheln, Termine, Diagramme; Seite 2: Toplisten (Ueberschrift nicht von der Tabelle trennen)
    ws.ResetAllPageBreaks
    ws.HPageBreaks.Add Before:=ws.Range("A" & (ROW_TOP_RISIKO - 2))
End Sub

' PDF eines Dashboards im Unterordner Export neben der Arbeitsmappe; Rueckgabe: Pfad
Public Function ExportPdf(ByVal sheetName As String) As String
    Dim folder As String, path As String, ws As Worksheet, stand As Variant
    Set ws = ThisWorkbook.Worksheets(sheetName)
    If Len(ThisWorkbook.Path) = 0 Or InStr(ThisWorkbook.Path, "://") > 0 Then
        modErr.RaiseErr ERR_VALIDATION, "modDashboard.ExportPdf", modText.T("DB_PDF_NUR_LOKAL")
    End If
    folder = ThisWorkbook.Path & "\Export"
    If Len(Dir$(folder, vbDirectory)) = 0 Then MkDir folder
    stand = Empty
    On Error Resume Next
    stand = ThisWorkbook.Names(PFX & "D").RefersToRange.Value
    On Error GoTo 0
    If VarType(stand) = vbDate Then
        path = folder & "\" & sheetName & "_" & Format$(stand, "yyyy-mm-dd") & ".pdf"
    Else
        path = folder & "\" & sheetName & "_" & Format$(Now, "yyyy-mm-dd") & ".pdf"
    End If
    ws.ExportAsFixedFormat Type:=xlTypePDF, Filename:=path, Quality:=xlQualityStandard, _
                           IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=False
    ExportPdf = path
End Function
